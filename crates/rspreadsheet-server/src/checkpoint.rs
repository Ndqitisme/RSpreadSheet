//! Crash-safe two-slot room checkpoint watermark (`.rscp`) binding saved `.xlsx` snapshots
//! (by byte length + SHA-256) to their exact CRDT [`StateVector`], [`Hlc`], and 64-bit
//! worksheet/row/column axis topology whenever WAL snapshot compaction cannot complete.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::fs::{self, OpenOptions};
use std::io::Write;
use std::path::{Path, PathBuf};
use std::sync::Arc;

use rspreadsheet_collab::{
    AxisEntry, BOOTSTRAP_PEER_ID, CellContent, CellRegister, CollabReplica, FracKey, Hlc, LwwReg,
    MergeKey, OpId, OpPayload, SheetCrdt, StateVector, decode_compacted_state, decode_rsop_delta,
    encode_compacted_state,
};
use rspreadsheet_model::{
    AnchorPoint, AutoFilterState, AxisIndex, AxisMetric, CellCoord, CellStyle, ColId,
    ConditionalFormatRule, DataValidationRule, DrawingAnchor, EXCEL_MAX_COLS, EXCEL_MAX_ROWS,
    MergedRegion, PageSetup, RowId, SheetDrawing, SheetId, SheetStore, StableAxisId, StableRange,
    TableColumnDef, TableDef, UnknownPartsStore, Workbook,
};
use rspreadsheet_xlsx::{DeferredFormula, copy_preserved_sheet_protection};
use sha2::{Digest, Sha256};

use crate::error::{ServerError, StorageError};
use crate::storage::{WalEntry, WalRecordKind, atomic_rename_for_server, validate_room_id};

/// 5-byte magic header for `.rscp` v1 two-slot room checkpoint files.
pub const RSCP_MAGIC: [u8; 5] = *b"RSCP\x01";

/// Maximum number of retained checkpoint slots (`[current_xlsx, previous_xlsx]`) so a power loss
/// between renaming `.rscp.tmp -> .rscp` and renaming `.xlsx.tmp -> .xlsx` still matches the
/// previous `.xlsx` on disk without replaying already-materialized operations.
const MAX_CHECKPOINT_SLOTS: usize = 2;

/// Upper sanity ceiling on a single `.rscp` checkpoint slot payload (`64 MiB`).
const MAX_CHECKPOINT_SLOT_BYTES: usize = 64 * 1024 * 1024;

/// Compact representation of a worksheet's live and tombstoned CRDT axis topology.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum AxisCheckpoint<Id: StableAxisId> {
    /// Unmodified deterministic bootstrap axis `Id::from_peer_seq(0, 1..=len)` with standard
    /// `FracKey::between_n(None, None, len)` positions and zero tombstones (`5` bytes on disk).
    StandardBootstrap { len: u32 },
    /// Modified axis with explicit ordered live `(Id, FracKey)` entries and tombstoned `(Id, FracKey)` entries.
    Explicit {
        live: Vec<(Id, FracKey)>,
        tombstoned: Vec<(Id, FracKey)>,
    },
}

impl<Id: StableAxisId> AxisCheckpoint<Id> {
    fn live_ids(&self) -> Vec<Id> {
        match self {
            Self::StandardBootstrap { len } => (1..=u64::from(*len))
                .map(|seq| Id::from_peer_seq(BOOTSTRAP_PEER_ID, seq))
                .collect(),
            Self::Explicit { live, .. } => live.iter().map(|&(id, _)| id).collect(),
        }
    }

    fn tombstoned_entries(&self) -> &[(Id, FracKey)] {
        match self {
            Self::StandardBootstrap { .. } => &[],
            Self::Explicit { tombstoned, .. } => tombstoned,
        }
    }
}

/// Per-worksheet CRDT identity and axis topology captured at `.xlsx` snapshot time.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct SheetCheckpoint {
    pub sheet_id: SheetId,
    pub rows: AxisCheckpoint<RowId>,
    pub cols: AxisCheckpoint<ColId>,
}

/// Content-addressed CRDT checkpoint bound to a specific serialized `.xlsx` snapshot.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct RoomCheckpointSlot {
    pub xlsx_len: u64,
    pub xlsx_sha256: [u8; 32],
    pub max_hlc: Hlc,
    pub state_vector: StateVector,
    pub sheets: Vec<SheetCheckpoint>,
    pub tombstoned_sheets: Vec<SheetId>,
}

/// Pre-captured in-memory CRDT metadata ready to bind to serialized `.xlsx` bytes on the blocking pool.
#[derive(Clone, Debug)]
pub struct RoomCheckpointDraft {
    room_id: String,
    data_dir: PathBuf,
    max_hlc: Hlc,
    state_vector: StateVector,
    sheets: Vec<SheetCheckpoint>,
    tombstoned_sheets: Vec<SheetId>,
}

/// Encoded `.rscp` payload ready for quota checking and atomic disk commit before `.xlsx` replace.
#[derive(Clone, Debug)]
pub struct PreparedCheckpointWrite {
    pub path: PathBuf,
    pub tmp_path: PathBuf,
    pub bytes: Vec<u8>,
}

impl PreparedCheckpointWrite {
    /// Writes `<room>.rscp.tmp`, `fsync`s to stable storage, and atomically replaces `<room>.rscp`.
    pub fn commit(&self) -> Result<(), StorageError> {
        if let Some(parent) = self.path.parent() {
            if !parent.as_os_str().is_empty() {
                fs::create_dir_all(parent).map_err(|e| {
                    StorageError::io(
                        format!("failed to create checkpoint directory {:?}", parent),
                        e,
                    )
                })?;
            }
        }
        {
            let mut tmp_file = OpenOptions::new()
                .create(true)
                .write(true)
                .truncate(true)
                .open(&self.tmp_path)
                .map_err(|e| {
                    StorageError::io(
                        format!("failed to open temporary checkpoint {:?}", self.tmp_path),
                        e,
                    )
                })?;
            if let Err(err) = tmp_file
                .write_all(&self.bytes)
                .and_then(|()| tmp_file.flush())
                .and_then(|()| tmp_file.sync_all())
            {
                drop(tmp_file);
                let _ = fs::remove_file(&self.tmp_path);
                return Err(StorageError::io(
                    format!("failed to write/sync checkpoint {:?}", self.tmp_path),
                    err,
                ));
            }
        }
        if let Err(err) = atomic_rename_for_server(&self.tmp_path, &self.path) {
            let _ = fs::remove_file(&self.tmp_path);
            return Err(err);
        }
        Ok(())
    }
}

/// Resolves `<data_dir>/<room_id>.rscp` after validating `room_id`.
pub fn room_checkpoint_path(data_dir: &Path, room_id: &str) -> Result<PathBuf, StorageError> {
    validate_room_id(room_id)?;
    Ok(data_dir.join(format!("{room_id}.rscp")))
}

/// Removes `<data_dir>/<room_id>.rscp` once `.rswal` holds a clean self-contained `CompactedSnapshot`
/// and the corresponding `.xlsx` save has completed.
pub fn remove_room_checkpoint_if_exists(data_dir: &Path, room_id: &str) {
    if let Ok(path) = room_checkpoint_path(data_dir, room_id) {
        let _ = fs::remove_file(path);
    }
}

impl RoomCheckpointDraft {
    /// Captures the room's causal watermark and worksheet/axis CRDT topology in $O(\text{oplog} + \text{axes})$
    /// without cloning cell pools or materializing an intermediate `CompactedState`.
    pub fn capture(
        room_id: &str,
        data_dir: &Path,
        wb: &Workbook,
        replica: &CollabReplica,
    ) -> Result<Self, ServerError> {
        validate_room_id(room_id)?;
        let state_vector = StateVector::decode(&replica.encode_state_vector())?;
        let max_hlc = replica.current_hlc();
        let has_prior_compaction = replica.min_checkout_hlc().is_some();

        let mut touched_row_sheets: BTreeSet<SheetId> = BTreeSet::new();
        let mut touched_col_sheets: BTreeSet<SheetId> = BTreeSet::new();
        let mut candidate_rows_by_sheet: BTreeMap<SheetId, BTreeSet<RowId>> = BTreeMap::new();
        let mut candidate_cols_by_sheet: BTreeMap<SheetId, BTreeSet<ColId>> = BTreeMap::new();
        let mut candidate_sheets: BTreeSet<SheetId> = BTreeSet::new();

        for op in replica.oplog() {
            match &op.payload {
                OpPayload::UpsertSheet { sheet, .. } | OpPayload::SetSheetAlive { sheet, .. } => {
                    candidate_sheets.insert(*sheet);
                }
                OpPayload::UpsertRow { sheet, row, .. }
                | OpPayload::SetRowAlive { sheet, row, .. }
                | OpPayload::SetRowPos { sheet, row, .. } => {
                    touched_row_sheets.insert(*sheet);
                    candidate_rows_by_sheet
                        .entry(*sheet)
                        .or_default()
                        .insert(*row);
                }
                OpPayload::UpsertCol { sheet, col, .. }
                | OpPayload::SetColAlive { sheet, col, .. }
                | OpPayload::SetColPos { sheet, col, .. } => {
                    touched_col_sheets.insert(*sheet);
                    candidate_cols_by_sheet
                        .entry(*sheet)
                        .or_default()
                        .insert(*col);
                }
                _ => {}
            }
        }

        let live_sheet_ids: BTreeSet<SheetId> = wb.sheets.iter().map(|s| s.id).collect();
        if let Some(&max_sid) = live_sheet_ids.iter().next_back() {
            for raw in 0..max_sid.0 {
                let cand = SheetId(raw);
                if !live_sheet_ids.contains(&cand) {
                    candidate_sheets.insert(cand);
                }
            }
        }
        let tombstoned_sheets: Vec<SheetId> = candidate_sheets
            .into_iter()
            .filter(|sid| !live_sheet_ids.contains(sid))
            .collect();

        let mut sheets = Vec::with_capacity(wb.sheets.len());
        for sh in &wb.sheets {
            let row_slice = sh.rows.as_slice();
            let rows_are_std_boot = !has_prior_compaction
                && !touched_row_sheets.contains(&sh.id)
                && is_standard_bootstrap_slice(row_slice);
            let rows = if rows_are_std_boot {
                AxisCheckpoint::StandardBootstrap {
                    len: sh.rows.len(),
                }
            } else {
                let fallback_keys = FracKey::between_n(None, None, row_slice.len());
                let mut live = Vec::with_capacity(row_slice.len());
                let mut max_boot_seq = 0u64;
                for (idx, &rid) in row_slice.iter().enumerate() {
                    if rid.peer_id() == BOOTSTRAP_PEER_ID && rid.seq() > max_boot_seq {
                        max_boot_seq = rid.seq();
                    }
                    let fk = replica
                        .row_frackey(sh.id, rid)
                        .cloned()
                        .unwrap_or_else(|| fallback_keys[idx].clone());
                    live.push((rid, fk));
                }
                let mut cands = candidate_rows_by_sheet.remove(&sh.id).unwrap_or_default();
                if max_boot_seq <= u64::from(EXCEL_MAX_ROWS) {
                    for seq in 1..=max_boot_seq {
                        let boot_rid = RowId::from_peer_seq(BOOTSTRAP_PEER_ID, seq);
                        if !sh.rows.contains(boot_rid) {
                            cands.insert(boot_rid);
                        }
                    }
                }
                let mut tombstoned = Vec::new();
                for rid in cands {
                    if !sh.rows.contains(rid) {
                        if let Some(fk) = replica.row_frackey(sh.id, rid) {
                            tombstoned.push((rid, fk.clone()));
                        }
                    }
                }
                AxisCheckpoint::Explicit { live, tombstoned }
            };

            let col_slice = sh.cols.as_slice();
            let cols_are_std_boot = !has_prior_compaction
                && !touched_col_sheets.contains(&sh.id)
                && is_standard_bootstrap_slice(col_slice);
            let cols = if cols_are_std_boot {
                AxisCheckpoint::StandardBootstrap {
                    len: sh.cols.len(),
                }
            } else {
                let fallback_keys = FracKey::between_n(None, None, col_slice.len());
                let mut live = Vec::with_capacity(col_slice.len());
                let mut max_boot_seq = 0u64;
                for (idx, &cid) in col_slice.iter().enumerate() {
                    if cid.peer_id() == BOOTSTRAP_PEER_ID && cid.seq() > max_boot_seq {
                        max_boot_seq = cid.seq();
                    }
                    let fk = replica
                        .col_frackey(sh.id, cid)
                        .cloned()
                        .unwrap_or_else(|| fallback_keys[idx].clone());
                    live.push((cid, fk));
                }
                let mut cands = candidate_cols_by_sheet.remove(&sh.id).unwrap_or_default();
                if max_boot_seq <= u64::from(EXCEL_MAX_COLS) {
                    for seq in 1..=max_boot_seq {
                        let boot_cid = ColId::from_peer_seq(BOOTSTRAP_PEER_ID, seq);
                        if !sh.cols.contains(boot_cid) {
                            cands.insert(boot_cid);
                        }
                    }
                }
                let mut tombstoned = Vec::new();
                for cid in cands {
                    if !sh.cols.contains(cid) {
                        if let Some(fk) = replica.col_frackey(sh.id, cid) {
                            tombstoned.push((cid, fk.clone()));
                        }
                    }
                }
                AxisCheckpoint::Explicit { live, tombstoned }
            };

            sheets.push(SheetCheckpoint {
                sheet_id: sh.id,
                rows,
                cols,
            });
        }

        Ok(Self {
            room_id: room_id.to_owned(),
            data_dir: data_dir.to_path_buf(),
            max_hlc,
            state_vector,
            sheets,
            tombstoned_sheets,
        })
    }

    /// Binds this checkpoint draft to `serialized_xlsx` (`len + SHA-256`), retaining up to one
    /// previously committed slot in `<data_dir>/<room_id>.rscp` for two-phase crash safety.
    pub fn prepare_for_serialized_xlsx(
        self,
        serialized_xlsx: &[u8],
    ) -> Result<PreparedCheckpointWrite, StorageError> {
        let path = room_checkpoint_path(&self.data_dir, &self.room_id)?;
        let tmp_path = self.data_dir.join(format!("{}.rscp.tmp", self.room_id));
        let xlsx_len = serialized_xlsx.len() as u64;
        let xlsx_sha256: [u8; 32] = Sha256::digest(serialized_xlsx).into();

        let mut new_slot = RoomCheckpointSlot {
            xlsx_len,
            xlsx_sha256,
            max_hlc: self.max_hlc,
            state_vector: self.state_vector,
            sheets: self.sheets,
            tombstoned_sheets: self.tombstoned_sheets,
        };

        let mut prior_distinct_slot: Option<RoomCheckpointSlot> = None;
        if path.exists() {
            if let Ok(existing_raw) = fs::read(&path) {
                let prev_slots = decode_valid_checkpoint_slots(&existing_raw);
                for prev in &prev_slots {
                    carry_forward_prior_tombstones(&mut new_slot, prev);
                }
                prior_distinct_slot = prev_slots
                    .into_iter()
                    .find(|prev| prev.xlsx_len != xlsx_len || prev.xlsx_sha256 != xlsx_sha256);
            }
        }

        let mut slots = Vec::with_capacity(MAX_CHECKPOINT_SLOTS);
        slots.push(new_slot);
        if let Some(prev) = prior_distinct_slot {
            slots.push(prev);
        }

        let bytes = encode_checkpoint_file(&slots)?;
        Ok(PreparedCheckpointWrite {
            path,
            tmp_path,
            bytes,
        })
    }
}

fn carry_forward_prior_tombstones(dst: &mut RoomCheckpointSlot, prev: &RoomCheckpointSlot) {
    let live_sheet_ids: BTreeSet<SheetId> = dst.sheets.iter().map(|s| s.sheet_id).collect();
    for &dead_sid in &prev.tombstoned_sheets {
        if !live_sheet_ids.contains(&dead_sid) && !dst.tombstoned_sheets.contains(&dead_sid) {
            dst.tombstoned_sheets.push(dead_sid);
        }
    }
    for dst_sh in &mut dst.sheets {
        let Some(prev_sh) = prev.sheets.iter().find(|s| s.sheet_id == dst_sh.sheet_id) else {
            continue;
        };
        carry_forward_axis_tombstones(&mut dst_sh.rows, &prev_sh.rows);
        carry_forward_axis_tombstones(&mut dst_sh.cols, &prev_sh.cols);
    }
}

fn carry_forward_axis_tombstones<Id: StableAxisId>(
    dst: &mut AxisCheckpoint<Id>,
    prev: &AxisCheckpoint<Id>,
) {
    let prev_dead = prev.tombstoned_entries();
    if prev_dead.is_empty() {
        return;
    }
    if let AxisCheckpoint::Explicit { live, tombstoned } = dst {
        let live_set: BTreeSet<Id> = live.iter().map(|&(id, _)| id).collect();
        let mut dead_set: BTreeSet<Id> = tombstoned.iter().map(|&(id, _)| id).collect();
        for &(id, ref fk) in prev_dead {
            if !live_set.contains(&id) && dead_set.insert(id) {
                tombstoned.push((id, fk.clone()));
            }
        }
    }
}

/// Looks up a verified checkpoint slot in `<data_dir>/<room_id>.rscp` whose `(xlsx_len, xlsx_sha256)`
/// matches `xlsx_bytes` bit-for-bit.
pub fn find_matching_room_checkpoint(
    data_dir: &Path,
    room_id: &str,
    xlsx_bytes: &[u8],
) -> Option<RoomCheckpointSlot> {
    let path = room_checkpoint_path(data_dir, room_id).ok()?;
    if !path.exists() {
        return None;
    }
    let raw = match fs::read(&path) {
        Ok(b) => b,
        Err(err) => {
            eprintln!(
                "[rspreadsheet-server] Failed reading room checkpoint {:?} during recovery: {err}",
                path
            );
            return None;
        }
    };
    let target_len = xlsx_bytes.len() as u64;
    let target_sha256: [u8; 32] = Sha256::digest(xlsx_bytes).into();
    decode_valid_checkpoint_slots(&raw)
        .into_iter()
        .find(|slot| slot.xlsx_len == target_len && slot.xlsx_sha256 == target_sha256)
}

/// Remaps `wb` and `deferred` returned by `read_xlsx_bytes` from sequential `(SheetId(0..), RowId(0, 1..), ColId(0, 1..))`
/// onto the exact 64-bit CRDT `(SheetId, RowId, ColId)`s preserved in `cp`.
///
/// Returns `false` leaving `wb` and `deferred` unchanged if worksheet counts do not match `cp`.
pub fn remap_workbook_to_checkpoint(
    wb: &mut Workbook,
    deferred: &mut [DeferredFormula],
    cp: &RoomCheckpointSlot,
) -> bool {
    if wb.sheets.len() != cp.sheets.len() {
        return false;
    }

    let mut sheet_id_map: HashMap<SheetId, SheetId> = HashMap::with_capacity(wb.sheets.len());
    let mut any_sheet_id_changed = false;
    for (old_sh, cp_sh) in wb.sheets.iter().zip(&cp.sheets) {
        if old_sh.id != cp_sh.sheet_id {
            any_sheet_id_changed = true;
        }
        sheet_id_map.insert(old_sh.id, cp_sh.sheet_id);
    }

    let mut deferred_by_old_sheet: HashMap<SheetId, Vec<usize>> = HashMap::new();
    for (idx, df) in deferred.iter().enumerate() {
        deferred_by_old_sheet
            .entry(df.coord.sheet)
            .or_default()
            .push(idx);
    }

    let orig_unknown_parts = if any_sheet_id_changed {
        Some(wb.unknown_parts.clone())
    } else {
        None
    };

    let old_sheets = std::mem::take(&mut wb.sheets);
    let mut remapped_sheets = Vec::with_capacity(old_sheets.len());

    for (mut old_sheet, cp_sheet) in old_sheets.into_iter().zip(&cp.sheets) {
        let old_sid = old_sheet.id;
        let new_sid = cp_sheet.sheet_id;
        let target_rows = cp_sheet.rows.live_ids();
        let target_cols = cp_sheet.cols.live_ids();

        let same_rows = old_sheet.rows.as_slice() == target_rows.as_slice();
        let same_cols = old_sheet.cols.as_slice() == target_cols.as_slice();

        if same_rows && same_cols {
            old_sheet.id = new_sid;
            for &(dead_rid, _) in cp_sheet.rows.tombstoned_entries() {
                old_sheet.rows.reserve_id(dead_rid);
            }
            for &(dead_cid, _) in cp_sheet.cols.tombstoned_entries() {
                old_sheet.cols.reserve_id(dead_cid);
            }
            if old_sid != new_sid {
                if let Some(indices) = deferred_by_old_sheet.get(&old_sid) {
                    for &d_idx in indices {
                        deferred[d_idx].coord.sheet = new_sid;
                    }
                }
            }
            remapped_sheets.push(old_sheet);
            continue;
        }

        let Ok(mut new_rows) =
            AxisIndex::try_from_raw_order(old_sheet.rows.default_size_px(), target_rows)
        else {
            wb.sheets = remapped_sheets;
            return false;
        };
        for &(dead_rid, _) in cp_sheet.rows.tombstoned_entries() {
            new_rows.reserve_id(dead_rid);
        }
        if old_sheet.rows.len() > new_rows.len() && new_rows.try_ensure_len(old_sheet.rows.len()).is_err() {
            wb.sheets = remapped_sheets;
            return false;
        }
        for (vr, old_rid) in old_sheet.rows.iter() {
            let m = old_sheet.rows.metric_of(old_rid);
            if let Some(new_rid) = new_rows.id_at(vr) {
                new_rows.set_metric(new_rid, m);
            }
        }

        let Ok(mut new_cols) =
            AxisIndex::try_from_raw_order(old_sheet.cols.default_size_px(), target_cols)
        else {
            wb.sheets = remapped_sheets;
            return false;
        };
        for &(dead_cid, _) in cp_sheet.cols.tombstoned_entries() {
            new_cols.reserve_id(dead_cid);
        }
        if old_sheet.cols.len() > new_cols.len() && new_cols.try_ensure_len(old_sheet.cols.len()).is_err() {
            wb.sheets = remapped_sheets;
            return false;
        }
        for (vc, old_cid) in old_sheet.cols.iter() {
            let m = old_sheet.cols.metric_of(old_cid);
            if let Some(new_cid) = new_cols.id_at(vc) {
                new_cols.set_metric(new_cid, m);
            }
        }

        let mut new_sheet = SheetStore::new(new_sid, old_sheet.name.clone());
        new_sheet.visible = old_sheet.visible;
        new_sheet.tab_color_argb = old_sheet.tab_color_argb;
        new_sheet.rows = new_rows;
        new_sheet.cols = new_cols;
        new_sheet.frozen_rows = old_sheet.frozen_rows;
        new_sheet.frozen_cols = old_sheet.frozen_cols;
        new_sheet.show_gridlines = old_sheet.show_gridlines;
        new_sheet.show_formulas = old_sheet.show_formulas;

        let (remapped_merges, remapped_cfs, remapped_dvs, remapped_af, remapped_tables, remapped_drawings, remapped_ps) = {
            let try_map_row = |r: RowId| -> Option<RowId> {
                if r == RowId::FIRST || r == RowId::LAST {
                    Some(r)
                } else {
                    old_sheet
                        .rows
                        .index_of(r)
                        .and_then(|vr| new_sheet.rows.id_at(vr))
                }
            };
            let try_map_col = |c: ColId| -> Option<ColId> {
                if c == ColId::FIRST || c == ColId::LAST {
                    Some(c)
                } else {
                    old_sheet
                        .cols
                        .index_of(c)
                        .and_then(|vc| new_sheet.cols.id_at(vc))
                }
            };
            let map_row = |r: RowId| -> RowId { try_map_row(r).unwrap_or(r) };
            let map_col = |c: ColId| -> Option<ColId> { try_map_col(c) };

            if let Some(indices) = deferred_by_old_sheet.get(&old_sid) {
                for &d_idx in indices {
                    let c = deferred[d_idx].coord;
                    if let (Some(nr), Some(nc)) = (try_map_row(c.row), try_map_col(c.col)) {
                        deferred[d_idx].coord = CellCoord::new(new_sid, nr, nc);
                    }
                }
            }

            let merges = old_sheet
                .merges()
                .iter()
                .filter_map(|m| {
                    Some(MergedRegion::new(
                        try_map_row(m.top_row)?,
                        try_map_col(m.left_col)?,
                        try_map_row(m.bottom_row)?,
                        try_map_col(m.right_col)?,
                    ))
                })
                .collect();
            let cfs = old_sheet
                .conditional_formats
                .iter()
                .filter_map(|cf| remap_conditional_format(cf, &try_map_row, &try_map_col))
                .collect();
            let dvs = old_sheet
                .data_validations
                .iter()
                .filter_map(|dv| remap_data_validation(dv, &try_map_row, &try_map_col))
                .collect();
            let af = old_sheet
                .auto_filter
                .as_ref()
                .and_then(|af| remap_auto_filter(af, &try_map_row, &try_map_col));
            let map_col_lossy = |c: ColId| -> ColId { map_col(c).unwrap_or(c) };
            let tables = old_sheet
                .tables
                .iter()
                .filter_map(|t| remap_table(t, &try_map_row, &try_map_col))
                .collect();
            let drawings = old_sheet
                .drawings
                .iter()
                .map(|d| remap_drawing(d, &map_row, &map_col_lossy))
                .collect();
            let ps = remap_page_setup(&old_sheet.page_setup, &try_map_row, &try_map_col);
            (merges, cfs, dvs, af, tables, drawings, ps)
        };

        new_sheet.set_merges(remapped_merges);
        new_sheet.conditional_formats = remapped_cfs;
        new_sheet.data_bar_exts = old_sheet.data_bar_exts.clone();
        new_sheet.data_validations = remapped_dvs;
        new_sheet.auto_filter = remapped_af;
        new_sheet.tables = remapped_tables;
        new_sheet.drawings = remapped_drawings;
        new_sheet.page_setup = remapped_ps;
        new_sheet.raw_ext_lst = old_sheet.raw_ext_lst.clone();

        let mut cur_vr: Option<u32> = None;
        let mut row_buf: Vec<(u32, rspreadsheet_model::CellValue, Option<rspreadsheet_model::FormulaId>, rspreadsheet_model::StyleId)> = Vec::new();
        old_sheet.for_each_populated_cell(|vr, vc, _, _, view| {
            if cur_vr != Some(vr) {
                if let Some(prev_vr) = cur_vr.take() {
                    if !row_buf.is_empty() {
                        if let Some(dst_rid) = new_sheet.rows.id_at(prev_vr) {
                            let _ = new_sheet.try_bulk_load_row_cells(dst_rid, &mut row_buf);
                        }
                        row_buf.clear();
                    }
                }
                cur_vr = Some(vr);
            }
            if !view.value.is_empty() || view.formula.is_some() || !view.style.is_default() {
                row_buf.push((vc, view.value, view.formula, view.style));
            }
        });
        if let Some(prev_vr) = cur_vr.take() {
            if !row_buf.is_empty() {
                if let Some(dst_rid) = new_sheet.rows.id_at(prev_vr) {
                    let _ = new_sheet.try_bulk_load_row_cells(dst_rid, &mut row_buf);
                }
            }
        }

        let remapped_extras: Vec<(RowId, ColId, rspreadsheet_model::CellExtra)> = old_sheet
            .iter_extras()
            .map(|(old_r, old_c, extra)| {
                let nr = if old_r == RowId::FIRST || old_r == RowId::LAST {
                    old_r
                } else {
                    old_sheet
                        .rows
                        .index_of(old_r)
                        .and_then(|vr| new_sheet.rows.id_at(vr))
                        .unwrap_or(old_r)
                };
                let nc = if old_c == ColId::FIRST || old_c == ColId::LAST {
                    old_c
                } else {
                    old_sheet
                        .cols
                        .index_of(old_c)
                        .and_then(|vc| new_sheet.cols.id_at(vc))
                        .unwrap_or(old_c)
                };
                (nr, nc, extra.clone())
            })
            .collect();
        for (nr, nc, extra) in remapped_extras {
            if let Some(runs) = extra.rich_text {
                new_sheet.set_rich_text(nr, nc, Some(runs));
            }
            if let Some(comment) = extra.comment {
                new_sheet.set_comment(nr, nc, Some(comment));
            }
            if let Some(link) = extra.hyperlink {
                new_sheet.set_hyperlink(nr, nc, Some(link));
            }
            if extra.checkbox {
                new_sheet.set_checkbox(nr, nc, true);
            }
        }

        remapped_sheets.push(new_sheet);
    }

    for sh in remapped_sheets {
        if wb.push_sheet(sh).is_err() {
            return false;
        }
    }

    if let Some(&mapped_active) = sheet_id_map.get(&wb.active_sheet) {
        wb.active_sheet = mapped_active;
    }
    for dn in &mut wb.defined_names {
        if let Some(ref mut scope_sid) = dn.scope {
            if let Some(&mapped) = sheet_id_map.get(scope_sid) {
                *scope_sid = mapped;
            }
        }
    }

    if let Some(src_parts) = orig_unknown_parts {
        remap_roundtrip_meta_sheet_prot(&src_parts, &mut wb.unknown_parts, &sheet_id_map);
        for (&old, &new) in &sheet_id_map {
            wb.unknown_parts
                .set_outline_flags(new, src_parts.outline_flags(old));
        }
    }

    true
}

/// Overlays `cp`'s causal [`StateVector`], [`Hlc`], exact `FracKey`s, tombstoned axes/sheets, and
/// winning LWW register timestamps from committed `wal_entries` onto `replica` and `wb`.
pub fn apply_checkpoint_to_bootstrapped_replica(
    replica: &mut CollabReplica,
    wb: &mut Workbook,
    cp: &RoomCheckpointSlot,
    wal_entries: &[WalEntry],
) -> Result<(), ServerError> {
    let mut snap = decode_compacted_state(&replica.export_compacted_snapshot(wb))?;
    if cp.max_hlc > snap.max_hlc {
        snap.max_hlc = cp.max_hlc;
    }
    snap.state_vector.merge_from(&cp.state_vector);

    for cp_sheet in &cp.sheets {
        if let Some(sc) = snap.sheets.get_mut(&cp_sheet.sheet_id) {
            if let AxisCheckpoint::Explicit { live, tombstoned } = &cp_sheet.rows {
                for &(rid, ref fk) in live {
                    if let Some(re) = sc.rows.get_mut(&rid) {
                        re.pos.value = fk.clone();
                    }
                }
                let def_px = sc.baseline.default_row_px;
                for &(dead_rid, ref fk) in tombstoned {
                    sc.rows
                        .entry(dead_rid)
                        .and_modify(|re| {
                            re.alive.value = false;
                            re.pos.value = fk.clone();
                        })
                        .or_insert_with(|| AxisEntry {
                            id: dead_rid,
                            pos: LwwReg::new(fk.clone(), Hlc::BOOTSTRAP, OpId::ZERO),
                            alive: LwwReg::new(false, Hlc::BOOTSTRAP, OpId::ZERO),
                            metric: LwwReg::zero(AxisMetric::default_for(def_px)),
                        });
                }
            }
            if let AxisCheckpoint::Explicit { live, tombstoned } = &cp_sheet.cols {
                for &(cid, ref fk) in live {
                    if let Some(ce) = sc.cols.get_mut(&cid) {
                        ce.pos.value = fk.clone();
                    }
                }
                let def_px = sc.baseline.default_col_px;
                for &(dead_cid, ref fk) in tombstoned {
                    sc.cols
                        .entry(dead_cid)
                        .and_modify(|ce| {
                            ce.alive.value = false;
                            ce.pos.value = fk.clone();
                        })
                        .or_insert_with(|| AxisEntry {
                            id: dead_cid,
                            pos: LwwReg::new(fk.clone(), Hlc::BOOTSTRAP, OpId::ZERO),
                            alive: LwwReg::new(false, Hlc::BOOTSTRAP, OpId::ZERO),
                            metric: LwwReg::zero(AxisMetric::default_for(def_px)),
                        });
                }
            }
        }
    }

    for &dead_sid in &cp.tombstoned_sheets {
        snap.sheets.entry(dead_sid).or_insert_with(|| SheetCrdt {
            id: dead_sid,
            pos: LwwReg::zero(FracKey::midpoint()),
            alive: LwwReg::new(false, Hlc::BOOTSTRAP, OpId::ZERO),
            name: LwwReg::zero(format!("Sheet{}", u32::from(dead_sid.0) + 1)),
            visible: LwwReg::zero(rspreadsheet_model::SheetVisibility::Visible),
            tab_color_argb: LwwReg::zero(None),
            rows: BTreeMap::new(),
            cols: BTreeMap::new(),
            merges: BTreeMap::new(),
            freeze: LwwReg::zero(rspreadsheet_collab::FreezePanes::default()),
            auto_filter: LwwReg::zero(None),
            comments: BTreeMap::new(),
            baseline: rspreadsheet_collab::SheetBaselineMeta::default(),
        });
    }

    // Restore exact winning `(Hlc, OpId)` timestamps (and deletion tombstones for cleared items)
    // from any WAL deltas already covered by `cp.state_vector`, without re-executing mutations.
    for entry in wal_entries {
        if entry.kind != WalRecordKind::RsopDelta {
            continue;
        }
        let Ok(ops) = decode_rsop_delta(&entry.payload) else {
            continue;
        };
        for op in &ops {
            if !cp.state_vector.has_seen(op.id) {
                continue;
            }
            if op.hlc > snap.max_hlc {
                snap.max_hlc = op.hlc;
            }
            stamp_committed_op_lww(&mut snap, op);
        }
    }

    let encoded = encode_compacted_state(&snap);
    replica.import_compacted_snapshot(wb, &encoded)?;
    Ok(())
}

#[inline]
fn advance_lww_meta<T>(reg: &mut LwwReg<T>, hlc: Hlc, id: OpId) -> bool {
    if hlc > reg.hlc {
        reg.hlc = hlc;
        reg.origin_op = id;
        true
    } else {
        false
    }
}

fn stamp_committed_op_lww(snap: &mut rspreadsheet_collab::CompactedState, op: &rspreadsheet_collab::CrdtOp) {
    let hlc = op.hlc;
    let oid = op.id;
    match &op.payload {
        OpPayload::UpsertSheet { sheet, pos, .. } => {
            if let Some(sc) = snap.sheets.get_mut(sheet) {
                if advance_lww_meta(&mut sc.pos, hlc, oid) {
                    sc.pos.value = pos.clone();
                }
                let _ = advance_lww_meta(&mut sc.alive, hlc, oid);
                let _ = advance_lww_meta(&mut sc.name, hlc, oid);
                let _ = advance_lww_meta(&mut sc.visible, hlc, oid);
                let _ = advance_lww_meta(&mut sc.tab_color_argb, hlc, oid);
            }
        }
        OpPayload::SetSheetAlive { sheet, .. } => {
            if let Some(sc) = snap.sheets.get_mut(sheet) {
                let _ = advance_lww_meta(&mut sc.alive, hlc, oid);
            }
        }
        OpPayload::SetSheetName { sheet, .. } => {
            if let Some(sc) = snap.sheets.get_mut(sheet) {
                let _ = advance_lww_meta(&mut sc.name, hlc, oid);
            }
        }
        OpPayload::SetSheetPos { sheet, pos } => {
            if let Some(sc) = snap.sheets.get_mut(sheet) {
                if advance_lww_meta(&mut sc.pos, hlc, oid) {
                    sc.pos.value = pos.clone();
                }
            }
        }
        OpPayload::SetSheetVisible { sheet, .. } => {
            if let Some(sc) = snap.sheets.get_mut(sheet) {
                let _ = advance_lww_meta(&mut sc.visible, hlc, oid);
            }
        }
        OpPayload::SetSheetTabColor { sheet, .. } => {
            if let Some(sc) = snap.sheets.get_mut(sheet) {
                let _ = advance_lww_meta(&mut sc.tab_color_argb, hlc, oid);
            }
        }
        OpPayload::SetDefaultStyle { .. } => {
            let _ = advance_lww_meta(&mut snap.default_style, hlc, oid);
        }
        OpPayload::SetSheetFreeze { sheet, .. } => {
            if let Some(sc) = snap.sheets.get_mut(sheet) {
                let _ = advance_lww_meta(&mut sc.freeze, hlc, oid);
            }
        }
        OpPayload::SetAutoFilter { sheet, .. } => {
            if let Some(sc) = snap.sheets.get_mut(sheet) {
                let _ = advance_lww_meta(&mut sc.auto_filter, hlc, oid);
            }
        }
        OpPayload::SetCellComment { coord, .. } => {
            if let Some(sc) = snap.sheets.get_mut(&coord.sheet) {
                let reg = sc
                    .comments
                    .entry((coord.row, coord.col))
                    .or_insert_with(|| LwwReg::zero(None));
                let _ = advance_lww_meta(reg, hlc, oid);
            }
        }
        OpPayload::UpsertRow { sheet, row, .. } => {
            if let Some(re) = snap.sheets.get_mut(sheet).and_then(|sc| sc.rows.get_mut(row)) {
                let _ = advance_lww_meta(&mut re.pos, hlc, oid);
                let _ = advance_lww_meta(&mut re.alive, hlc, oid);
                let _ = advance_lww_meta(&mut re.metric, hlc, oid);
            }
        }
        OpPayload::SetRowAlive { sheet, row, .. } => {
            if let Some(re) = snap.sheets.get_mut(sheet).and_then(|sc| sc.rows.get_mut(row)) {
                let _ = advance_lww_meta(&mut re.alive, hlc, oid);
            }
        }
        OpPayload::SetRowPos { sheet, row, .. } => {
            if let Some(re) = snap.sheets.get_mut(sheet).and_then(|sc| sc.rows.get_mut(row)) {
                let _ = advance_lww_meta(&mut re.pos, hlc, oid);
            }
        }
        OpPayload::SetRowMetric { sheet, row, .. } => {
            if let Some(re) = snap.sheets.get_mut(sheet).and_then(|sc| sc.rows.get_mut(row)) {
                let _ = advance_lww_meta(&mut re.metric, hlc, oid);
            }
        }
        OpPayload::UpsertCol { sheet, col, .. } => {
            if let Some(ce) = snap.sheets.get_mut(sheet).and_then(|sc| sc.cols.get_mut(col)) {
                let _ = advance_lww_meta(&mut ce.pos, hlc, oid);
                let _ = advance_lww_meta(&mut ce.alive, hlc, oid);
                let _ = advance_lww_meta(&mut ce.metric, hlc, oid);
            }
        }
        OpPayload::SetColAlive { sheet, col, .. } => {
            if let Some(ce) = snap.sheets.get_mut(sheet).and_then(|sc| sc.cols.get_mut(col)) {
                let _ = advance_lww_meta(&mut ce.alive, hlc, oid);
            }
        }
        OpPayload::SetColPos { sheet, col, .. } => {
            if let Some(ce) = snap.sheets.get_mut(sheet).and_then(|sc| sc.cols.get_mut(col)) {
                let _ = advance_lww_meta(&mut ce.pos, hlc, oid);
            }
        }
        OpPayload::SetColMetric { sheet, col, .. } => {
            if let Some(ce) = snap.sheets.get_mut(sheet).and_then(|sc| sc.cols.get_mut(col)) {
                let _ = advance_lww_meta(&mut ce.metric, hlc, oid);
            }
        }
        OpPayload::SetCellContent { coord, .. } => {
            let reg = snap.cells.entry(*coord).or_insert_with(|| CellRegister {
                content: LwwReg::zero(CellContent::empty()),
                style: LwwReg::zero(CellStyle::default()),
            });
            let _ = advance_lww_meta(&mut reg.content, hlc, oid);
        }
        OpPayload::SetCellStyle { coord, .. } => {
            let reg = snap.cells.entry(*coord).or_insert_with(|| CellRegister {
                content: LwwReg::zero(CellContent::empty()),
                style: LwwReg::zero(CellStyle::default()),
            });
            let _ = advance_lww_meta(&mut reg.style, hlc, oid);
        }
        OpPayload::SetMergeAlive { sheet, region, .. } => {
            if let Some(sc) = snap.sheets.get_mut(sheet) {
                let reg = sc
                    .merges
                    .entry(MergeKey::from(*region))
                    .or_insert_with(|| LwwReg::zero(false));
                let _ = advance_lww_meta(reg, hlc, oid);
            }
        }
        OpPayload::SetRecord { key, .. } => {
            let reg = snap
                .records
                .entry(key.clone())
                .or_insert_with(|| LwwReg::zero(None));
            let _ = advance_lww_meta(reg, hlc, oid);
        }
        OpPayload::CompactedWatermark { .. }
        | OpPayload::WorkbookBaselineSync(_)
        | OpPayload::CopySheetBaseline { .. } => {}
    }
}

fn is_standard_bootstrap_slice<Id: StableAxisId>(slice: &[Id]) -> bool {
    slice
        .iter()
        .enumerate()
        .all(|(idx, id)| id.peer_id() == BOOTSTRAP_PEER_ID && id.seq() == (idx as u64) + 1)
}

fn remap_stable_range<FR, FC>(r: &StableRange, map_row: &FR, map_col: &FC) -> Option<StableRange>
where
    FR: Fn(RowId) -> Option<RowId>,
    FC: Fn(ColId) -> Option<ColId>,
{
    Some(StableRange {
        start_row: map_row(r.start_row)?,
        start_col: map_col(r.start_col)?,
        end_row: map_row(r.end_row)?,
        end_col: map_col(r.end_col)?,
    })
}

fn remap_conditional_format<FR, FC>(
    cf: &ConditionalFormatRule,
    map_row: &FR,
    map_col: &FC,
) -> Option<ConditionalFormatRule>
where
    FR: Fn(RowId) -> Option<RowId>,
    FC: Fn(ColId) -> Option<ColId>,
{
    let mut out = cf.clone();
    out.ranges = cf
        .ranges
        .iter()
        .filter_map(|r| remap_stable_range(r, map_row, map_col))
        .collect();
    (!out.ranges.is_empty()).then_some(out)
}

fn remap_data_validation<FR, FC>(
    dv: &DataValidationRule,
    map_row: &FR,
    map_col: &FC,
) -> Option<DataValidationRule>
where
    FR: Fn(RowId) -> Option<RowId>,
    FC: Fn(ColId) -> Option<ColId>,
{
    let mut out = dv.clone();
    out.ranges = dv
        .ranges
        .iter()
        .filter_map(|r| remap_stable_range(r, map_row, map_col))
        .collect();
    (!out.ranges.is_empty()).then_some(out)
}

fn remap_auto_filter<FR, FC>(
    af: &AutoFilterState,
    map_row: &FR,
    map_col: &FC,
) -> Option<AutoFilterState>
where
    FR: Fn(RowId) -> Option<RowId>,
    FC: Fn(ColId) -> Option<ColId>,
{
    let mut out = af.clone();
    out.range = remap_stable_range(&af.range, map_row, map_col)?;
    out.column_filters = af
        .column_filters
        .iter()
        .filter_map(|cf| {
            let mut next = cf.clone();
            next.col = map_col(cf.col)?;
            Some(next)
        })
        .collect();
    out.sort_specs = af
        .sort_specs
        .iter()
        .filter_map(|ss| {
            let mut next = *ss;
            next.col = map_col(ss.col)?;
            Some(next)
        })
        .collect();
    Some(out)
}

fn remap_table<FR, FC>(tbl: &TableDef, map_row: &FR, map_col: &FC) -> Option<TableDef>
where
    FR: Fn(RowId) -> Option<RowId>,
    FC: Fn(ColId) -> Option<ColId>,
{
    let mut out = tbl.clone();
    out.range = remap_stable_range(&tbl.range, map_row, map_col)?;
    out.columns = tbl
        .columns
        .iter()
        .filter_map(|c| {
            Some(TableColumnDef {
                col: map_col(c.col)?,
                ..c.clone()
            })
        })
        .collect();
    out.auto_filter = tbl
        .auto_filter
        .as_ref()
        .and_then(|af| remap_auto_filter(af, map_row, map_col));
    Some(out)
}

fn remap_anchor_point<FR, FC>(pt: AnchorPoint, map_row: &FR, map_col: &FC) -> AnchorPoint
where
    FR: Fn(RowId) -> RowId,
    FC: Fn(ColId) -> ColId,
{
    AnchorPoint {
        col: map_col(pt.col),
        col_off_emu: pt.col_off_emu,
        row: map_row(pt.row),
        row_off_emu: pt.row_off_emu,
    }
}

fn remap_drawing<FR, FC>(d: &SheetDrawing, map_row: &FR, map_col: &FC) -> SheetDrawing
where
    FR: Fn(RowId) -> RowId,
    FC: Fn(ColId) -> ColId,
{
    let mut out = d.clone();
    out.anchor = match d.anchor {
        DrawingAnchor::TwoCell { from, to, edit_as } => DrawingAnchor::TwoCell {
            from: remap_anchor_point(from, map_row, map_col),
            to: remap_anchor_point(to, map_row, map_col),
            edit_as,
        },
        DrawingAnchor::OneCell {
            from,
            ext_cx_emu,
            ext_cy_emu,
        } => DrawingAnchor::OneCell {
            from: remap_anchor_point(from, map_row, map_col),
            ext_cx_emu,
            ext_cy_emu,
        },
        DrawingAnchor::Absolute { .. } => d.anchor,
    };
    out
}

fn remap_page_setup<FR, FC>(ps: &PageSetup, map_row: &FR, map_col: &FC) -> PageSetup
where
    FR: Fn(RowId) -> Option<RowId>,
    FC: Fn(ColId) -> Option<ColId>,
{
    let mut out = ps.clone();
    out.print_area = ps
        .print_area
        .as_ref()
        .and_then(|r| remap_stable_range(r, map_row, map_col));
    out.print_title_rows = ps
        .print_title_rows
        .and_then(|(r1, r2)| Some((map_row(r1)?, map_row(r2)?)));
    out.print_title_cols = ps
        .print_title_cols
        .and_then(|(c1, c2)| Some((map_col(c1)?, map_col(c2)?)));
    out.manual_row_breaks = ps
        .manual_row_breaks
        .iter()
        .copied()
        .filter_map(map_row)
        .collect();
    out.manual_col_breaks = ps
        .manual_col_breaks
        .iter()
        .copied()
        .filter_map(map_col)
        .collect();
    out
}

fn remap_roundtrip_meta_sheet_prot(
    src_parts: &UnknownPartsStore,
    dst_parts: &mut UnknownPartsStore,
    sheet_id_map: &HashMap<SheetId, SheetId>,
) {
    const META_PATH: &str = "__rspreadsheet_internal__/roundtrip_meta.xml";
    let Some(raw) = dst_parts.raw_zip_entries.get(META_PATH).cloned() else {
        return;
    };
    let Ok(xml) = std::str::from_utf8(&raw) else {
        return;
    };
    if !xml.contains("<sheetProt ") {
        return;
    }
    let mut cleaned = String::with_capacity(xml.len());
    let mut rest = xml;
    while let Some(pos) = rest.find("<sheetProt ") {
        let Some(end_rel) = rest[pos..].find("</sheetProt>") else {
            break;
        };
        cleaned.push_str(&rest[..pos]);
        rest = &rest[pos + end_rel + "</sheetProt>".len()..];
    }
    cleaned.push_str(rest);
    dst_parts
        .raw_zip_entries
        .insert(META_PATH.to_owned(), Arc::from(cleaned.into_bytes()));

    let mut probe_wb = Workbook::empty();
    probe_wb.unknown_parts = src_parts.clone();
    let mut target_wb = Workbook::empty();
    target_wb.unknown_parts = dst_parts.clone();
    for (&old_sid, &new_sid) in sheet_id_map {
        copy_preserved_sheet_protection(&mut target_wb, old_sid, new_sid);
        if old_sid != new_sid {
            copy_one_sheet_prot(&probe_wb, &mut target_wb, old_sid, new_sid);
        } else {
            copy_one_sheet_prot(&probe_wb, &mut target_wb, old_sid, old_sid);
        }
    }
    *dst_parts = target_wb.unknown_parts;
}

fn copy_one_sheet_prot(src: &Workbook, dst: &mut Workbook, from: SheetId, to: SheetId) {
    const META_PATH: &str = "__rspreadsheet_internal__/roundtrip_meta.xml";
    let Some(src_bytes) = src.unknown_parts.raw_zip_entries.get(META_PATH) else {
        return;
    };
    let Ok(src_xml) = std::str::from_utf8(src_bytes) else {
        return;
    };
    let open = format!("<sheetProt modelId=\"{}\">", from.0);
    let Some(start) = src_xml.find(&open) else {
        return;
    };
    let body_start = start + open.len();
    let Some(rel_end) = src_xml[body_start..].find("</sheetProt>") else {
        return;
    };
    let inner = &src_xml[body_start..body_start + rel_end];

    let Some(dst_bytes) = dst.unknown_parts.raw_zip_entries.get(META_PATH) else {
        return;
    };
    let Ok(dst_xml) = std::str::from_utf8(dst_bytes) else {
        return;
    };
    let Some(close_root) = dst_xml.rfind("</roundtripMeta>") else {
        return;
    };
    let tag = format!("<sheetProt modelId=\"{}\">{inner}</sheetProt>", to.0);
    let mut out = String::with_capacity(dst_xml.len() + tag.len());
    out.push_str(&dst_xml[..close_root]);
    out.push_str(&tag);
    out.push_str(&dst_xml[close_root..]);
    dst.unknown_parts
        .raw_zip_entries
        .insert(META_PATH.to_owned(), Arc::from(out.into_bytes()));
}

/* ============================================================================
 * Binary Codec (`RSCP\x01` + per-slot CRC-32)
 * ============================================================================ */

fn encode_checkpoint_file(slots: &[RoomCheckpointSlot]) -> Result<Vec<u8>, StorageError> {
    let capped = &slots[..slots.len().min(MAX_CHECKPOINT_SLOTS)];
    let mut out = Vec::with_capacity(256);
    out.extend_from_slice(&RSCP_MAGIC);
    out.push(capped.len() as u8);

    for slot in capped {
        let payload = encode_slot_payload(slot)?;
        let len_u32 = u32::try_from(payload.len()).map_err(|_| StorageError::LimitExceeded {
            resource: "room checkpoint slot",
            requested_bytes: payload.len() as u64,
            max_bytes: MAX_CHECKPOINT_SLOT_BYTES as u64,
        })?;
        let crc = crc32fast::hash(&payload);
        out.extend_from_slice(&len_u32.to_le_bytes());
        out.extend_from_slice(&crc.to_le_bytes());
        out.extend_from_slice(&payload);
    }
    Ok(out)
}

fn encode_slot_payload(slot: &RoomCheckpointSlot) -> Result<Vec<u8>, StorageError> {
    let mut buf = Vec::with_capacity(128);
    buf.extend_from_slice(&slot.xlsx_len.to_le_bytes());
    buf.extend_from_slice(&slot.xlsx_sha256);
    buf.extend_from_slice(&slot.max_hlc.packed_time.to_le_bytes());
    buf.extend_from_slice(&slot.max_hlc.peer_id.to_le_bytes());

    let sv_bytes = slot.state_vector.encode();
    let sv_len = u32::try_from(sv_bytes.len()).map_err(|_| StorageError::LimitExceeded {
        resource: "room checkpoint state vector",
        requested_bytes: sv_bytes.len() as u64,
        max_bytes: u32::MAX as u64,
    })?;
    buf.extend_from_slice(&sv_len.to_le_bytes());
    buf.extend_from_slice(&sv_bytes);

    let sheet_count = u16::try_from(slot.sheets.len()).map_err(|_| StorageError::LimitExceeded {
        resource: "room checkpoint sheets",
        requested_bytes: slot.sheets.len() as u64,
        max_bytes: u16::MAX as u64,
    })?;
    buf.extend_from_slice(&sheet_count.to_le_bytes());
    for sh in &slot.sheets {
        buf.extend_from_slice(&sh.sheet_id.0.to_le_bytes());
        encode_axis_checkpoint(&mut buf, &sh.rows)?;
        encode_axis_checkpoint(&mut buf, &sh.cols)?;
    }

    let dead_sheet_count =
        u16::try_from(slot.tombstoned_sheets.len()).map_err(|_| StorageError::LimitExceeded {
            resource: "room checkpoint tombstoned sheets",
            requested_bytes: slot.tombstoned_sheets.len() as u64,
            max_bytes: u16::MAX as u64,
        })?;
    buf.extend_from_slice(&dead_sheet_count.to_le_bytes());
    for &sid in &slot.tombstoned_sheets {
        buf.extend_from_slice(&sid.0.to_le_bytes());
    }

    if buf.len() > MAX_CHECKPOINT_SLOT_BYTES {
        return Err(StorageError::LimitExceeded {
            resource: "room checkpoint slot",
            requested_bytes: buf.len() as u64,
            max_bytes: MAX_CHECKPOINT_SLOT_BYTES as u64,
        });
    }
    Ok(buf)
}

fn encode_axis_checkpoint<Id: StableAxisId>(
    buf: &mut Vec<u8>,
    axis: &AxisCheckpoint<Id>,
) -> Result<(), StorageError> {
    match axis {
        AxisCheckpoint::StandardBootstrap { len } => {
            buf.push(0x00);
            buf.extend_from_slice(&len.to_le_bytes());
        }
        AxisCheckpoint::Explicit { live, tombstoned } => {
            buf.push(0x01);
            let mut runs: Vec<(u64, u32)> = Vec::new();
            for &(id, _) in live {
                let raw = id.raw();
                if let Some((last_start, last_count)) = runs.last_mut() {
                    let expected = last_start.checked_add(u64::from(*last_count));
                    if expected == Some(raw) && *last_count < u32::MAX {
                        *last_count += 1;
                        continue;
                    }
                }
                runs.push((raw, 1));
            }

            let run_count = u32::try_from(runs.len()).map_err(|_| StorageError::LimitExceeded {
                resource: "room checkpoint axis runs",
                requested_bytes: runs.len() as u64,
                max_bytes: u32::MAX as u64,
            })?;
            buf.extend_from_slice(&run_count.to_le_bytes());
            for &(start_raw, count) in &runs {
                buf.extend_from_slice(&start_raw.to_le_bytes());
                buf.extend_from_slice(&count.to_le_bytes());
            }

            for (_, fk) in live {
                write_frackey_bytes(buf, fk)?;
            }

            let dead_count =
                u32::try_from(tombstoned.len()).map_err(|_| StorageError::LimitExceeded {
                    resource: "room checkpoint tombstoned axes",
                    requested_bytes: tombstoned.len() as u64,
                    max_bytes: u32::MAX as u64,
                })?;
            buf.extend_from_slice(&dead_count.to_le_bytes());
            for &(dead_id, ref fk) in tombstoned {
                buf.extend_from_slice(&dead_id.raw().to_le_bytes());
                write_frackey_bytes(buf, fk)?;
            }
        }
    }
    Ok(())
}

fn write_frackey_bytes(buf: &mut Vec<u8>, fk: &FracKey) -> Result<(), StorageError> {
    let raw = fk.as_bytes();
    let len_u16 = u16::try_from(raw.len()).map_err(|_| StorageError::LimitExceeded {
        resource: "room checkpoint FracKey",
        requested_bytes: raw.len() as u64,
        max_bytes: u16::MAX as u64,
    })?;
    buf.extend_from_slice(&len_u16.to_le_bytes());
    buf.extend_from_slice(raw);
    Ok(())
}

/// Reads the little-endian fields of a stored record. Every read is `None` past the end.
pub(crate) struct SliceCursor<'a> {
    bytes: &'a [u8],
    pub(crate) pos: usize,
}

impl<'a> SliceCursor<'a> {
    pub(crate) fn new(bytes: &'a [u8]) -> Self {
        Self { bytes, pos: 0 }
    }

    pub(crate) fn remaining(&self) -> usize {
        self.bytes.len().saturating_sub(self.pos)
    }

    pub(crate) fn read_exact(&mut self, n: usize) -> Option<&'a [u8]> {
        let end = self.pos.checked_add(n)?;
        if end > self.bytes.len() {
            return None;
        }
        let out = &self.bytes[self.pos..end];
        self.pos = end;
        Some(out)
    }

    pub(crate) fn read_u8(&mut self) -> Option<u8> {
        self.read_exact(1).map(|s| s[0])
    }

    pub(crate) fn read_u16_le(&mut self) -> Option<u16> {
        let b = self.read_exact(2)?;
        Some(u16::from_le_bytes([b[0], b[1]]))
    }

    pub(crate) fn read_u32_le(&mut self) -> Option<u32> {
        let b = self.read_exact(4)?;
        Some(u32::from_le_bytes([b[0], b[1], b[2], b[3]]))
    }

    pub(crate) fn read_u64_le(&mut self) -> Option<u64> {
        let b = self.read_exact(8)?;
        Some(u64::from_le_bytes([
            b[0], b[1], b[2], b[3], b[4], b[5], b[6], b[7],
        ]))
    }

    pub(crate) fn read_frackey(&mut self) -> Option<FracKey> {
        let len = self.read_u16_le()? as usize;
        if len == 0 {
            return None;
        }
        let raw = self.read_exact(len)?;
        FracKey::try_from_bytes(raw.to_vec()).ok()
    }
}

fn decode_valid_checkpoint_slots(raw: &[u8]) -> Vec<RoomCheckpointSlot> {
    let mut cur = SliceCursor::new(raw);
    if cur.read_exact(RSCP_MAGIC.len()) != Some(&RSCP_MAGIC) {
        return Vec::new();
    }
    let Some(slot_count) = cur.read_u8() else {
        return Vec::new();
    };
    if slot_count == 0 || (slot_count as usize) > MAX_CHECKPOINT_SLOTS {
        return Vec::new();
    }

    let mut out = Vec::with_capacity(slot_count as usize);
    for _ in 0..slot_count {
        let Some(payload_len_u32) = cur.read_u32_le() else {
            break;
        };
        let Some(expected_crc) = cur.read_u32_le() else {
            break;
        };
        let payload_len = payload_len_u32 as usize;
        if payload_len > MAX_CHECKPOINT_SLOT_BYTES {
            break;
        }
        let Some(payload) = cur.read_exact(payload_len) else {
            break;
        };
        if crc32fast::hash(payload) != expected_crc {
            continue;
        }
        if let Some(slot) = decode_slot_payload(payload) {
            out.push(slot);
        }
    }
    out
}

fn decode_slot_payload(payload: &[u8]) -> Option<RoomCheckpointSlot> {
    let mut cur = SliceCursor::new(payload);
    let xlsx_len = cur.read_u64_le()?;
    let sha_slice = cur.read_exact(32)?;
    let mut xlsx_sha256 = [0u8; 32];
    xlsx_sha256.copy_from_slice(sha_slice);

    let packed_time = cur.read_u64_le()?;
    let peer_id = cur.read_u32_le()?;
    let max_hlc = Hlc {
        packed_time,
        peer_id,
    };

    let sv_len = cur.read_u32_le()? as usize;
    let sv_bytes = cur.read_exact(sv_len)?;
    let state_vector = StateVector::decode(sv_bytes).ok()?;

    let sheet_count = cur.read_u16_le()? as usize;
    if sheet_count.saturating_mul(12) > cur.remaining() {
        return None;
    }
    let mut sheets = Vec::with_capacity(sheet_count);
    for _ in 0..sheet_count {
        let sheet_id = SheetId(cur.read_u16_le()?);
        let rows = decode_axis_checkpoint::<RowId>(&mut cur, EXCEL_MAX_ROWS)?;
        let cols = decode_axis_checkpoint::<ColId>(&mut cur, EXCEL_MAX_COLS)?;
        sheets.push(SheetCheckpoint {
            sheet_id,
            rows,
            cols,
        });
    }

    let dead_sheet_count = cur.read_u16_le()? as usize;
    if dead_sheet_count.saturating_mul(2) > cur.remaining() {
        return None;
    }
    let mut tombstoned_sheets = Vec::with_capacity(dead_sheet_count);
    for _ in 0..dead_sheet_count {
        tombstoned_sheets.push(SheetId(cur.read_u16_le()?));
    }

    if cur.remaining() != 0 {
        return None;
    }

    Some(RoomCheckpointSlot {
        xlsx_len,
        xlsx_sha256,
        max_hlc,
        state_vector,
        sheets,
        tombstoned_sheets,
    })
}

fn decode_axis_checkpoint<Id: StableAxisId>(
    cur: &mut SliceCursor<'_>,
    max_live: u32,
) -> Option<AxisCheckpoint<Id>> {
    match cur.read_u8()? {
        0x00 => {
            let len = cur.read_u32_le()?;
            if len > max_live {
                return None;
            }
            Some(AxisCheckpoint::StandardBootstrap { len })
        }
        0x01 => {
            let run_count = cur.read_u32_le()? as usize;
            if run_count.saturating_mul(12) > cur.remaining() {
                return None;
            }
            let mut runs = Vec::with_capacity(run_count);
            let mut total_live: usize = 0;
            for _ in 0..run_count {
                let start_raw = cur.read_u64_le()?;
                let count = cur.read_u32_le()?;
                if count == 0 {
                    return None;
                }
                total_live = total_live.checked_add(count as usize)?;
                if total_live > max_live as usize {
                    return None;
                }
                runs.push((start_raw, count));
            }
            if total_live.saturating_mul(3) > cur.remaining() {
                return None;
            }
            let mut live_ids = Vec::with_capacity(total_live);
            for (start_raw, count) in runs {
                for offset in 0..u64::from(count) {
                    let raw = start_raw.checked_add(offset)?;
                    let id = Id::from_raw(raw);
                    if id.seq() == 0 {
                        return None;
                    }
                    live_ids.push(id);
                }
            }
            let mut live = Vec::with_capacity(total_live);
            for id in live_ids {
                let fk = cur.read_frackey()?;
                live.push((id, fk));
            }

            let dead_count = cur.read_u32_le()? as usize;
            if dead_count > max_live as usize || dead_count.saturating_mul(11) > cur.remaining() {
                return None;
            }
            let mut tombstoned = Vec::with_capacity(dead_count);
            for _ in 0..dead_count {
                let dead_raw = cur.read_u64_le()?;
                let dead_id = Id::from_raw(dead_raw);
                if dead_id.seq() == 0 {
                    return None;
                }
                let fk = cur.read_frackey()?;
                tombstoned.push((dead_id, fk));
            }

            Some(AxisCheckpoint::Explicit { live, tombstoned })
        }
        _ => None,
    }
}

#[cfg(test)]
#[allow(clippy::unwrap_used)]
mod bug3_checkpoint_tests {
    use super::*;

    #[test]
    fn bug3_remap_page_setup_filters_dead_ids_without_colliding_with_renumbered_live_axes() {
        let mut old_sheet = SheetStore::with_dimensions(SheetId(0), "S1", 10, 5);
        let dead_r3 = old_sheet.rows.id_at(2).unwrap(); // RowId(0, 3)
        let live_r5 = old_sheet.rows.id_at(4).unwrap(); // RowId(0, 5)
        let dead_c2 = old_sheet.cols.id_at(1).unwrap(); // ColId(0, 2)
        // Remove RowId(0, 3) directly from `old_sheet.rows` while leaving stale IDs in `page_setup`
        old_sheet.rows.remove_id(dead_r3);
        old_sheet.cols.remove_id(dead_c2);

        let ps = PageSetup {
            manual_row_breaks: vec![dead_r3, live_r5],
            manual_col_breaks: vec![dead_c2],
            print_title_rows: Some((dead_r3, dead_r3)), // completely dead 1-row title
            ..Default::default()
        };

        // `new_sheet` has freshly renumbered `RowId(0, 1)..RowId(0, 9)` (which INCLUDES `RowId(0, 3)`!).
        let new_sheet =
            SheetStore::with_dimensions(SheetId(0), "S1", old_sheet.rows.len(), old_sheet.cols.len());
        assert!(
            new_sheet.rows.contains(RowId::new(0, 3)),
            "new_sheet contains renumbered RowId(0, 3)"
        );

        let try_map_row = |r: RowId| -> Option<RowId> {
            if r == RowId::FIRST || r == RowId::LAST {
                Some(r)
            } else {
                old_sheet
                    .rows
                    .index_of(r)
                    .and_then(|vr| new_sheet.rows.id_at(vr))
            }
        };
        let try_map_col = |c: ColId| -> Option<ColId> {
            if c == ColId::FIRST || c == ColId::LAST {
                Some(c)
            } else {
                old_sheet
                    .cols
                    .index_of(c)
                    .and_then(|vc| new_sheet.cols.id_at(vc))
            }
        };

        let remapped = remap_page_setup(&ps, &try_map_row, &try_map_col);
        assert_eq!(
            remapped.manual_row_breaks,
            vec![new_sheet.rows.id_at(3).unwrap()],
            "dead RowId(0, 3) must be filtered out instead of colliding with renumbered RowId(0, 3)"
        );
        assert!(remapped.manual_col_breaks.is_empty());
        assert_eq!(remapped.print_title_rows, None);
    }
}
