//! Core 2D Spreadsheet CRDT Replica (`CollabReplica`), `LocalMutation`, and `PeerPresence`.
//!
//! Guarantees 100% Strong Eventual Consistency across arbitrary out-of-order and duplicate
//! `RSOP v1` message deliveries, producing bit-for-bit identical [`Workbook`] projections
//! across all peers.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::sync::Arc;

use rspreadsheet_model::{
    AutoFilterState, AxisMetric, CellComment, CellCoord, CellError, CellExtra, CellStyle,
    CellValue, ColId, DEFAULT_COL_WIDTH_PX, DEFAULT_ROW_HEIGHT_PX, DataBarExt, EXCEL_MAX_COLS,
    EXCEL_MAX_ROWS, Hyperlink, MAX_PEER_ID, MAX_SHEET_NAME_CHARS, MergeError, MergedRegion,
    PageSetup, RowId, RuleId, SheetId, SheetStore, SheetVisibility, StableAxisId, StableRange,
    StyleId, TableDef, UnknownPartsStore, VisualRect, Workbook, WorkbookError,
    excel_names_eq_ignore_case, validate_sheet_name,
};

use crate::error::CollabError;
use crate::frackey::{FracKey, REBALANCE_TARGET_LEN, rebalance_around_index};
use crate::hlc::{Hlc, HlcClock};
use crate::oplog::{
    BorrowedCrdtValue, CellContent, CrdtOp, CrdtValue, FreezePanes, OpId, OpPayload,
    RsopStreamWriter, StateVector, decode_rsop_delta, encode_axis_metric,
    encode_borrowed_cell_content, encode_cell_style, encode_coord, encode_frackey, encode_freeze,
    encode_hlc, encode_merged_region, encode_op_header, encode_op_id, encode_opt_cell_style,
    encode_opt_comment, encode_visibility,
};
use crate::records::{
    Record, RecordKey, Records, UsedAxes, anchor_record, encode_opt_record, encode_record_key,
    project_rules, retarget_record_sheet,
};
use crate::rsws::{RswsPeerPresence, StableCellCoord, StableCellRange};
use crate::snapshot::{
    CompactedState, decode_compacted_state, encode_compacted_state_streaming,
    encode_opt_auto_filter,
};
use crate::undo::{PeerUndoManager, Relinks, UndoTarget, UndoTransition};

/// Reserved origin peer ID (`0`) used for deterministic initial workbook bootstrapping.
pub const BOOTSTRAP_PEER_ID: u32 = 0;

/// Ephemeral cursor & selection awareness record.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct PeerPresence {
    pub peer_id: u32,
    pub display_name: String,
    /// Color slot `0..=11` aligned with the 12-slot `PEER_PRESENCE_PALETTE`.
    pub color_slot: u8,
    pub active_sheet: SheetId,
    pub cursor: Option<(RowId, ColId)>,
    pub selection: Option<(RowId, ColId, RowId, ColId)>,
}

impl From<&PeerPresence> for RswsPeerPresence {
    fn from(p: &PeerPresence) -> Self {
        Self {
            peer_id: p.peer_id,
            display_name: p.display_name.clone(),
            color_slot: p.color_slot,
            active_sheet_id: p.active_sheet,
            cursor: None,
            selection: None,
            stable_cursor: p.cursor.map(|(r, c)| StableCellCoord::new(r, c)),
            stable_selection: p
                .selection
                .map(|(r1, c1, r2, c2)| StableCellRange::new(r1, c1, r2, c2)),
        }
    }
}

/// High-level spreadsheet mutations executed locally on a [`CollabReplica`].
#[derive(Clone, PartialEq, Debug)]
pub enum LocalMutation {
    SetCell {
        sheet: SheetId,
        row: RowId,
        col: ColId,
        value: CrdtValue,
        formula: Option<String>,
    },
    /// Sets a cell's full [`CellContent`], including legacy single-cell CSE array metadata.
    SetCellContent {
        sheet: SheetId,
        row: RowId,
        col: ColId,
        content: CellContent,
    },
    SetStyle {
        sheet: SheetId,
        row: RowId,
        col: ColId,
        style: CellStyle,
    },
    InsertRows {
        sheet: SheetId,
        at_visual_idx: u32,
        count: u32,
    },
    /// One blank row before each of these positions, given in ascending order. A position listed
    /// twice gets two rows.
    InsertRowsAt {
        sheet: SheetId,
        at: Vec<u32>,
    },
    DeleteRows {
        sheet: SheetId,
        rows: Vec<RowId>,
    },
    MoveRow {
        sheet: SheetId,
        row: RowId,
        target_visual_idx: u32,
    },
    SetRowMetric {
        sheet: SheetId,
        row: RowId,
        metric: AxisMetric,
    },
    InsertCols {
        sheet: SheetId,
        at_visual_idx: u32,
        count: u32,
    },
    DeleteCols {
        sheet: SheetId,
        cols: Vec<ColId>,
    },
    MoveCol {
        sheet: SheetId,
        col: ColId,
        target_visual_idx: u32,
    },
    SetColMetric {
        sheet: SheetId,
        col: ColId,
        metric: AxisMetric,
    },
    SetFreeze {
        sheet: SheetId,
        freeze: FreezePanes,
    },
    SetAutoFilter {
        sheet: SheetId,
        filter: Option<AutoFilterState>,
    },
    SetComment {
        sheet: SheetId,
        row: RowId,
        col: ColId,
        comment: Option<CellComment>,
    },
    /// Adds, replaces or (`None`) removes a record. Its formulas are A1 references in OpenXML form.
    SetRecord {
        key: RecordKey,
        record: Option<Record>,
    },
    AddMerge {
        sheet: SheetId,
        region: MergedRegion,
    },
    RemoveMerge {
        sheet: SheetId,
        region: MergedRegion,
    },
    AddSheet {
        name: String,
    },
    RenameSheet {
        sheet: SheetId,
        new_name: String,
    },
    RemoveSheet {
        sheet: SheetId,
    },
    /// Fills the new, blank sheet `to` with everything on `from`, down to the same row and column
    /// IDs, so formulas, merges and filters need no translation. Undoing the creation of `to` takes
    /// this back as well.
    CopySheetContents {
        from: SheetId,
        to: SheetId,
    },
    /// Moves a sheet so that it ends up at `target_idx` among all live sheets, hidden ones included.
    MoveSheet {
        sheet: SheetId,
        target_idx: usize,
    },
    SetSheetVisible {
        sheet: SheetId,
        visible: SheetVisibility,
    },
    SetSheetTabColor {
        sheet: SheetId,
        argb: Option<u32>,
    },
}

impl LocalMutation {
    /// Convenience constructor for setting a plain scalar value (clearing any prior formula).
    pub fn set_cell_value(
        sheet: SheetId,
        row: RowId,
        col: ColId,
        value: impl Into<CrdtValue>,
    ) -> Self {
        Self::SetCell {
            sheet,
            row,
            col,
            value: value.into(),
            formula: None,
        }
    }

    /// Convenience constructor for setting a formula string alongside its evaluated cached value.
    pub fn set_cell_formula(
        sheet: SheetId,
        row: RowId,
        col: ColId,
        formula: impl Into<String>,
        cached_value: impl Into<CrdtValue>,
    ) -> Self {
        Self::SetCell {
            sheet,
            row,
            col,
            value: cached_value.into(),
            formula: Some(formula.into()),
        }
    }
}

/// Last-Writer-Wins register stamped with [`Hlc`] and originating [`OpId`].
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct LwwReg<T> {
    pub value: T,
    pub hlc: Hlc,
    pub origin_op: OpId,
}

impl<T> LwwReg<T> {
    #[inline]
    pub const fn new(value: T, hlc: Hlc, origin_op: OpId) -> Self {
        Self {
            value,
            hlc,
            origin_op,
        }
    }

    #[inline]
    pub const fn zero(value: T) -> Self {
        Self {
            value,
            hlc: Hlc::ZERO,
            origin_op: OpId::ZERO,
        }
    }

    /// Applies `(new_val, op_hlc, op_id)` if and only if `op_hlc > self.hlc`.
    #[inline]
    pub fn apply(&mut self, new_val: T, op_hlc: Hlc, op_id: OpId) -> bool {
        if op_hlc > self.hlc {
            self.value = new_val;
            self.hlc = op_hlc;
            self.origin_op = op_id;
            true
        } else {
            false
        }
    }
}

/// Per-row or per-column CRDT entry tracking `(StableId, FracKey LWW, Tombstone LWW, AxisMetric LWW)`.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct AxisEntry<Id> {
    pub id: Id,
    pub pos: LwwReg<FracKey>,
    pub alive: LwwReg<bool>,
    pub metric: LwwReg<AxisMetric>,
}

impl<Id: Copy> AxisEntry<Id> {
    fn placeholder(id: Id, default_px: u16) -> Self {
        Self {
            id,
            pos: LwwReg::zero(FracKey::midpoint()),
            alive: LwwReg::zero(false),
            metric: LwwReg::zero(AxisMetric::default_for(default_px)),
        }
    }
}

/// Independent LWW registers for cell content (`value + formula_src`) and cell formatting (`style`).
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct CellRegister {
    pub content: LwwReg<CellContent>,
    pub style: LwwReg<CellStyle>,
}

impl Default for CellRegister {
    fn default() -> Self {
        Self {
            content: LwwReg::zero(CellContent::empty()),
            style: LwwReg::zero(CellStyle::default()),
        }
    }
}

/// Maximum total buffered bytes across all in-flight chunked attachment reassemblies in one replica
/// (`128 MiB`), bounding receiver memory against malformed or incomplete chunk streams.
const MAX_TOTAL_INFLIGHT_REASSEMBLY_BYTES: usize = 128 * 1024 * 1024;
/// Maximum number of concurrent incomplete attachment reassembly streams kept in flight.
const MAX_INFLIGHT_REASSEMBLY_STREAMS: usize = 32;
/// Maximum number of individual chunks accepted per in-flight attachment stream (caps `BTreeMap`
/// node overhead against 1-byte chunk memory amplification while supporting 64 MiB attachments).
const MAX_CHUNKS_PER_STREAM: usize = 4096;

#[derive(Clone, Debug)]
struct PendingRawZipReassembly {
    total_len: usize,
    received_bytes: usize,
    last_touch: u64,
    chunks: BTreeMap<usize, Vec<u8>>,
}

#[derive(Clone, Debug)]
struct PendingMediaReassembly {
    mime: rspreadsheet_model::MediaMime,
    deflated_meta: Option<(u64, u32)>,
    total_len: usize,
    received_bytes: usize,
    last_touch: u64,
    chunks: BTreeMap<usize, Vec<u8>>,
}

#[derive(Clone, Default, Debug)]
struct AttachmentChunkReassembler {
    raw_zip: BTreeMap<String, PendingRawZipReassembly>,
    media: BTreeMap<String, PendingMediaReassembly>,
    inflight_bytes: usize,
    touch_seq: u64,
}

#[derive(Clone, Debug)]
enum ChunkInsertUndo {
    RemoveRawZipChunk { path: String, offset: usize },
    RemoveMediaChunk { path: String, offset: usize },
    RestoreRawZipStream { path: String, state: PendingRawZipReassembly },
    RestoreMediaStream { path: String, state: PendingMediaReassembly },
}

enum ChunkCheckOutcome {
    DuplicateNoOp,
    InsertNew,
}

fn check_chunk_slot(
    chunks: &BTreeMap<usize, Vec<u8>>,
    offset: usize,
    bytes: &[u8],
) -> Result<ChunkCheckOutcome, CollabError> {
    if let Some(existing) = chunks.get(&offset) {
        if existing.as_slice() == bytes {
            return Ok(ChunkCheckOutcome::DuplicateNoOp);
        }
        return Err(CollabError::CorruptedPayload {
            context: "AttachmentChunk conflicting duplicate offset",
        });
    }
    let end = offset.saturating_add(bytes.len());
    if let Some((&prev_off, prev_bytes)) = chunks.range(..offset).next_back() {
        if prev_off.saturating_add(prev_bytes.len()) > offset {
            return Err(CollabError::CorruptedPayload {
                context: "AttachmentChunk overlapping previous range",
            });
        }
    }
    if let Some((&next_off, _)) = chunks.range(offset..).next() {
        if end > next_off {
            return Err(CollabError::CorruptedPayload {
                context: "AttachmentChunk overlapping next range",
            });
        }
    }
    Ok(ChunkCheckOutcome::InsertNew)
}

fn assemble_contiguous_chunks(
    chunks: &BTreeMap<usize, Vec<u8>>,
    total_len: usize,
) -> Result<Vec<u8>, CollabError> {
    let mut out = Vec::with_capacity(total_len);
    let mut cursor = 0usize;
    for (&off, part) in chunks {
        if off != cursor {
            return Err(CollabError::CorruptedPayload {
                context: "AttachmentChunk non-contiguous final assembly",
            });
        }
        out.extend_from_slice(part);
        cursor = cursor.saturating_add(part.len());
    }
    if cursor != total_len {
        return Err(CollabError::CorruptedPayload {
            context: "AttachmentChunk length mismatch on final assembly",
        });
    }
    Ok(out)
}

impl AttachmentChunkReassembler {
    fn next_touch(&mut self) -> u64 {
        self.touch_seq = self.touch_seq.saturating_add(1);
        self.touch_seq
    }

    fn total_streams(&self) -> usize {
        self.raw_zip.len().saturating_add(self.media.len())
    }

    fn evict_oldest_stream_except(
        &mut self,
        protect_is_media: bool,
        protect_path: &str,
        undo_log: &mut Vec<ChunkInsertUndo>,
    ) -> bool {
        let mut victim: Option<(u64, bool, String)> = None;
        for (p, st) in &self.raw_zip {
            if !protect_is_media && p == protect_path {
                continue;
            }
            if match victim {
                None => true,
                Some((t, _, _)) => st.last_touch < t,
            } {
                victim = Some((st.last_touch, false, p.clone()));
            }
        }
        for (p, st) in &self.media {
            if protect_is_media && p == protect_path {
                continue;
            }
            if match victim {
                None => true,
                Some((t, _, _)) => st.last_touch < t,
            } {
                victim = Some((st.last_touch, true, p.clone()));
            }
        }
        match victim {
            Some((_, false, p)) => {
                if let Some(removed) = self.raw_zip.remove(&p) {
                    self.inflight_bytes = self.inflight_bytes.saturating_sub(removed.received_bytes);
                    undo_log.push(ChunkInsertUndo::RestoreRawZipStream {
                        path: p,
                        state: removed,
                    });
                }
                true
            }
            Some((_, true, p)) => {
                if let Some(removed) = self.media.remove(&p) {
                    self.inflight_bytes = self.inflight_bytes.saturating_sub(removed.received_bytes);
                    undo_log.push(ChunkInsertUndo::RestoreMediaStream {
                        path: p,
                        state: removed,
                    });
                }
                true
            }
            None => false,
        }
    }

    fn ensure_capacity_for(
        &mut self,
        incoming_bytes: usize,
        need_new_stream: bool,
        protect_is_media: bool,
        protect_path: &str,
        undo_log: &mut Vec<ChunkInsertUndo>,
    ) -> Result<(), CollabError> {
        while need_new_stream && self.total_streams() >= MAX_INFLIGHT_REASSEMBLY_STREAMS {
            if !self.evict_oldest_stream_except(protect_is_media, protect_path, undo_log) {
                break;
            }
        }
        while self.inflight_bytes.saturating_add(incoming_bytes) > MAX_TOTAL_INFLIGHT_REASSEMBLY_BYTES
        {
            if !self.evict_oldest_stream_except(protect_is_media, protect_path, undo_log) {
                return Err(CollabError::CorruptedPayload {
                    context: "AttachmentChunk inflight reassembly cap exceeded",
                });
            }
        }
        Ok(())
    }

    fn rollback_inserts(&mut self, undo_log: &[ChunkInsertUndo]) {
        for item in undo_log.iter().rev() {
            match item {
                ChunkInsertUndo::RemoveRawZipChunk { path, offset } => {
                    let remove_stream = if let Some(entry) = self.raw_zip.get_mut(path) {
                        if let Some(chunk) = entry.chunks.remove(offset) {
                            entry.received_bytes = entry.received_bytes.saturating_sub(chunk.len());
                            self.inflight_bytes = self.inflight_bytes.saturating_sub(chunk.len());
                        }
                        entry.chunks.is_empty()
                    } else {
                        false
                    };
                    if remove_stream {
                        self.raw_zip.remove(path);
                    }
                }
                ChunkInsertUndo::RemoveMediaChunk { path, offset } => {
                    let remove_stream = if let Some(entry) = self.media.get_mut(path) {
                        if let Some(chunk) = entry.chunks.remove(offset) {
                            entry.received_bytes = entry.received_bytes.saturating_sub(chunk.len());
                            self.inflight_bytes = self.inflight_bytes.saturating_sub(chunk.len());
                        }
                        entry.chunks.is_empty()
                    } else {
                        false
                    };
                    if remove_stream {
                        self.media.remove(path);
                    }
                }
                ChunkInsertUndo::RestoreRawZipStream { path, state } => {
                    if let Some(prev) = self.raw_zip.insert(path.clone(), state.clone()) {
                        self.inflight_bytes = self.inflight_bytes.saturating_sub(prev.received_bytes);
                    }
                    self.inflight_bytes = self.inflight_bytes.saturating_add(state.received_bytes);
                }
                ChunkInsertUndo::RestoreMediaStream { path, state } => {
                    if let Some(prev) = self.media.insert(path.clone(), state.clone()) {
                        self.inflight_bytes = self.inflight_bytes.saturating_sub(prev.received_bytes);
                    }
                    self.inflight_bytes = self.inflight_bytes.saturating_add(state.received_bytes);
                }
            }
        }
    }

    fn ingest_raw_zip_chunk(
        &mut self,
        path: &str,
        total_len: u32,
        offset: u32,
        bytes: &[u8],
        batch_touched: &mut BTreeSet<String>,
        undo_log: &mut Vec<ChunkInsertUndo>,
    ) -> Result<Option<Arc<[u8]>>, CollabError> {
        let total = total_len as usize;
        let off = offset as usize;
        if total == 0
            || total > crate::oplog::MAX_CHUNKED_ATTACHMENT_BYTES
            || bytes.is_empty()
            || off.saturating_add(bytes.len()) > total
        {
            return Err(CollabError::CorruptedPayload {
                context: "RawZipEntryChunk bounds",
            });
        }
        if off == 0 && bytes.len() == total {
            if let Some(prev) = self.raw_zip.remove(path) {
                self.inflight_bytes = self.inflight_bytes.saturating_sub(prev.received_bytes);
                undo_log.push(ChunkInsertUndo::RestoreRawZipStream {
                    path: path.to_owned(),
                    state: prev,
                });
            }
            batch_touched.insert(path.to_owned());
            return Ok(Some(Arc::from(bytes.to_vec())));
        }

        let mut reset_stale_stream = false;
        if let Some(entry) = self.raw_zip.get(path) {
            let same_meta = entry.total_len == total;
            if same_meta {
                match check_chunk_slot(&entry.chunks, off, bytes) {
                    Ok(ChunkCheckOutcome::DuplicateNoOp) => return Ok(None),
                    Ok(ChunkCheckOutcome::InsertNew) => {
                        if entry.chunks.len() >= MAX_CHUNKS_PER_STREAM {
                            return Err(CollabError::CorruptedPayload {
                                context: "RawZipEntryChunk chunk count cap exceeded",
                            });
                        }
                    }
                    Err(err) => {
                        // A reconnect from a sender with a different chunk size restarts from
                        // offset 0; reset the stale pre-batch stream instead of failing forever.
                        if off == 0 && !batch_touched.contains(path) {
                            reset_stale_stream = true;
                        } else {
                            return Err(err);
                        }
                    }
                }
            } else if off == 0 && !batch_touched.contains(path) {
                reset_stale_stream = true;
            } else {
                return Err(CollabError::CorruptedPayload {
                    context: "RawZipEntryChunk total_len mismatch",
                });
            }
        }

        if reset_stale_stream {
            if let Some(prev) = self.raw_zip.remove(path) {
                self.inflight_bytes = self.inflight_bytes.saturating_sub(prev.received_bytes);
                undo_log.push(ChunkInsertUndo::RestoreRawZipStream {
                    path: path.to_owned(),
                    state: prev,
                });
            }
        }

        let need_new_stream = !self.raw_zip.contains_key(path);
        self.ensure_capacity_for(bytes.len(), need_new_stream, false, path, undo_log)?;
        let touch = self.next_touch();
        let entry = self
            .raw_zip
            .entry(path.to_owned())
            .or_insert_with(|| PendingRawZipReassembly {
                total_len: total,
                received_bytes: 0,
                last_touch: touch,
                chunks: BTreeMap::new(),
            });
        entry.last_touch = touch;
        entry.chunks.insert(off, bytes.to_vec());
        entry.received_bytes = entry.received_bytes.saturating_add(bytes.len());
        self.inflight_bytes = self.inflight_bytes.saturating_add(bytes.len());
        batch_touched.insert(path.to_owned());
        undo_log.push(ChunkInsertUndo::RemoveRawZipChunk {
            path: path.to_owned(),
            offset: off,
        });

        if entry.received_bytes == entry.total_len {
            let done = match self.raw_zip.remove(path) {
                Some(d) => d,
                None => return Ok(None),
            };
            self.inflight_bytes = self.inflight_bytes.saturating_sub(done.received_bytes);
            let full = assemble_contiguous_chunks(&done.chunks, done.total_len)?;
            undo_log.push(ChunkInsertUndo::RestoreRawZipStream {
                path: path.to_owned(),
                state: done,
            });
            return Ok(Some(Arc::from(full)));
        }
        Ok(None)
    }

    #[allow(clippy::too_many_arguments)]
    fn ingest_media_chunk(
        &mut self,
        path: &str,
        mime: rspreadsheet_model::MediaMime,
        deflated_meta: Option<(u64, u32)>,
        total_len: u32,
        offset: u32,
        bytes: &[u8],
        batch_touched: &mut BTreeSet<String>,
        undo_log: &mut Vec<ChunkInsertUndo>,
    ) -> Result<Option<rspreadsheet_model::MediaAsset>, CollabError> {
        let total = total_len as usize;
        let off = offset as usize;
        if total == 0
            || total > crate::oplog::MAX_CHUNKED_ATTACHMENT_BYTES
            || bytes.is_empty()
            || off.saturating_add(bytes.len()) > total
        {
            return Err(CollabError::CorruptedPayload {
                context: "MediaEntryChunk bounds",
            });
        }

        let build_asset =
            |mime: rspreadsheet_model::MediaMime,
             deflated_meta: Option<(u64, u32)>,
             buf: Vec<u8>|
             -> Result<rspreadsheet_model::MediaAsset, CollabError> {
                let payload = match deflated_meta {
                    None => rspreadsheet_model::MediaPayload::Raw(Arc::from(buf)),
                    Some((uncomp_u64, crc32)) => {
                        let Ok(uncompressed_len) = usize::try_from(uncomp_u64) else {
                            return Err(CollabError::CorruptedPayload {
                                context: "MediaEntryChunk uncompressed_len overflow",
                            });
                        };
                        rspreadsheet_model::MediaPayload::Deflated {
                            compressed: Arc::from(buf),
                            uncompressed_len,
                            crc32,
                        }
                    }
                };
                Ok(rspreadsheet_model::MediaAsset {
                    path: path.to_owned(),
                    mime,
                    payload,
                })
            };

        if off == 0 && bytes.len() == total {
            let asset = build_asset(mime, deflated_meta, bytes.to_vec())?;
            if let Some(prev) = self.media.remove(path) {
                self.inflight_bytes = self.inflight_bytes.saturating_sub(prev.received_bytes);
                undo_log.push(ChunkInsertUndo::RestoreMediaStream {
                    path: path.to_owned(),
                    state: prev,
                });
            }
            batch_touched.insert(path.to_owned());
            return Ok(Some(asset));
        }

        let mut reset_stale_stream = false;
        if let Some(entry) = self.media.get(path) {
            let same_meta =
                entry.total_len == total && entry.mime == mime && entry.deflated_meta == deflated_meta;
            if same_meta {
                match check_chunk_slot(&entry.chunks, off, bytes) {
                    Ok(ChunkCheckOutcome::DuplicateNoOp) => return Ok(None),
                    Ok(ChunkCheckOutcome::InsertNew) => {
                        if entry.chunks.len() >= MAX_CHUNKS_PER_STREAM {
                            return Err(CollabError::CorruptedPayload {
                                context: "MediaEntryChunk chunk count cap exceeded",
                            });
                        }
                    }
                    Err(err) => {
                        if off == 0 && !batch_touched.contains(path) {
                            reset_stale_stream = true;
                        } else {
                            return Err(err);
                        }
                    }
                }
            } else if off == 0 && !batch_touched.contains(path) {
                reset_stale_stream = true;
            } else {
                return Err(CollabError::CorruptedPayload {
                    context: "MediaEntryChunk metadata mismatch",
                });
            }
        }

        if reset_stale_stream {
            if let Some(prev) = self.media.remove(path) {
                self.inflight_bytes = self.inflight_bytes.saturating_sub(prev.received_bytes);
                undo_log.push(ChunkInsertUndo::RestoreMediaStream {
                    path: path.to_owned(),
                    state: prev,
                });
            }
        }

        let need_new_stream = !self.media.contains_key(path);
        self.ensure_capacity_for(bytes.len(), need_new_stream, true, path, undo_log)?;
        let touch = self.next_touch();
        let entry = self
            .media
            .entry(path.to_owned())
            .or_insert_with(|| PendingMediaReassembly {
                mime,
                deflated_meta,
                total_len: total,
                received_bytes: 0,
                last_touch: touch,
                chunks: BTreeMap::new(),
            });
        entry.last_touch = touch;
        entry.chunks.insert(off, bytes.to_vec());
        entry.received_bytes = entry.received_bytes.saturating_add(bytes.len());
        self.inflight_bytes = self.inflight_bytes.saturating_add(bytes.len());
        batch_touched.insert(path.to_owned());
        undo_log.push(ChunkInsertUndo::RemoveMediaChunk {
            path: path.to_owned(),
            offset: off,
        });

        if entry.received_bytes == entry.total_len {
            let done = match self.media.remove(path) {
                Some(d) => d,
                None => return Ok(None),
            };
            self.inflight_bytes = self.inflight_bytes.saturating_sub(done.received_bytes);
            let full = assemble_contiguous_chunks(&done.chunks, done.total_len)?;
            let asset = build_asset(done.mime, done.deflated_meta, full)?;
            undo_log.push(ChunkInsertUndo::RestoreMediaStream {
                path: path.to_owned(),
                state: done,
            });
            return Ok(Some(asset));
        }
        Ok(None)
    }
}

/// Preserved non-CRDT worksheet metadata from initial workbook load.
#[derive(Clone, PartialEq, Debug)]
pub struct SheetBaselineMeta {
    pub default_row_px: u16,
    pub default_col_px: u16,
    pub tables: Vec<TableDef>,
    pub drawings: Vec<rspreadsheet_model::SheetDrawing>,
    pub page_setup: PageSetup,
    pub raw_ext_lst: Option<Vec<u8>>,
    pub extras: BTreeMap<(RowId, ColId), CellExtra>,
    pub data_bar_exts: BTreeMap<RuleId, DataBarExt>,
}

impl Default for SheetBaselineMeta {
    fn default() -> Self {
        Self {
            default_row_px: DEFAULT_ROW_HEIGHT_PX,
            default_col_px: DEFAULT_COL_WIDTH_PX,
            tables: Vec::new(),
            drawings: Vec::new(),
            page_setup: PageSetup::default(),
            raw_ext_lst: None,
            extras: BTreeMap::new(),
            data_bar_exts: BTreeMap::new(),
        }
    }
}

/// Preserved workbook-level metadata (`date_system_1904`, `unknown_parts`, `media`).
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct WorkbookBaseline {
    pub active_sheet: SheetId,
    pub date_system_1904: bool,
    pub unknown_parts: UnknownPartsStore,
    pub media: rspreadsheet_model::MediaStore,
}

/// Total-ordered key wrapper around [`MergedRegion`] (`(top_row, left_col, bottom_row, right_col)`)
/// for deterministic `BTreeMap` storage without modifying `rspreadsheet-model`.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Debug)]
pub struct MergeKey {
    pub top_row: RowId,
    pub left_col: ColId,
    pub bottom_row: RowId,
    pub right_col: ColId,
}

impl From<MergedRegion> for MergeKey {
    #[inline]
    fn from(m: MergedRegion) -> Self {
        Self {
            top_row: m.top_row,
            left_col: m.left_col,
            bottom_row: m.bottom_row,
            right_col: m.right_col,
        }
    }
}

impl From<MergeKey> for MergedRegion {
    #[inline]
    fn from(k: MergeKey) -> Self {
        Self {
            top_row: k.top_row,
            left_col: k.left_col,
            bottom_row: k.bottom_row,
            right_col: k.right_col,
        }
    }
}

/// Per-worksheet CRDT state.
#[derive(Clone, PartialEq, Debug)]
pub struct SheetCrdt {
    pub id: SheetId,
    pub pos: LwwReg<FracKey>,
    pub alive: LwwReg<bool>,
    pub name: LwwReg<String>,
    pub visible: LwwReg<SheetVisibility>,
    pub tab_color_argb: LwwReg<Option<u32>>,
    pub rows: BTreeMap<RowId, AxisEntry<RowId>>,
    pub cols: BTreeMap<ColId, AxisEntry<ColId>>,
    pub merges: BTreeMap<MergeKey, LwwReg<bool>>,
    pub freeze: LwwReg<FreezePanes>,
    pub auto_filter: LwwReg<Option<AutoFilterState>>,
    pub comments: BTreeMap<(RowId, ColId), LwwReg<Option<CellComment>>>,
    pub baseline: SheetBaselineMeta,
}

impl SheetCrdt {
    fn placeholder(id: SheetId) -> Self {
        Self {
            id,
            pos: LwwReg::zero(FracKey::midpoint()),
            alive: LwwReg::zero(false),
            name: LwwReg::zero(format!("Sheet{}", (id.0 as u32) + 1)),
            visible: LwwReg::zero(SheetVisibility::Visible),
            tab_color_argb: LwwReg::zero(None),
            rows: BTreeMap::new(),
            cols: BTreeMap::new(),
            merges: BTreeMap::new(),
            freeze: LwwReg::zero(FreezePanes::default()),
            auto_filter: LwwReg::zero(None),
            comments: BTreeMap::new(),
            baseline: SheetBaselineMeta::default(),
        }
    }

    /// Operation that created the sheet and its clock: the oldest one still held by a register.
    pub fn created_by(&self) -> (OpId, Hlc) {
        [
            (self.alive.origin_op, self.alive.hlc),
            (self.pos.origin_op, self.pos.hlc),
            (self.name.origin_op, self.name.hlc),
            (self.visible.origin_op, self.visible.hlc),
            (self.tab_color_argb.origin_op, self.tab_color_argb.hlc),
        ]
        .into_iter()
        .min_by_key(|&(_, hlc)| hlc)
        .expect("five registers")
    }
}

#[derive(Clone, Debug)]
struct CellPools {
    /// Index 0 is always `CellStyle::default()`.
    styles: Vec<Arc<CellStyle>>,
    style_to_id: HashMap<Arc<CellStyle>, u32>,
    strings: Vec<Arc<str>>,
    string_to_id: HashMap<Arc<str>, u32>,
}

impl Default for CellPools {
    fn default() -> Self {
        let def = Arc::new(CellStyle::default());
        let mut style_to_id = HashMap::new();
        style_to_id.insert(Arc::clone(&def), 0);
        Self {
            styles: vec![def],
            style_to_id,
            strings: Vec::new(),
            string_to_id: HashMap::new(),
        }
    }
}

impl CellPools {
    fn intern_style(&mut self, style: &CellStyle) -> u32 {
        if *style == CellStyle::default() {
            return 0;
        }
        if let Some(&id) = self.style_to_id.get(style) {
            return id;
        }
        let id = self.styles.len() as u32;
        let arc = Arc::new(style.clone());
        self.styles.push(Arc::clone(&arc));
        self.style_to_id.insert(arc, id);
        id
    }

    fn style_of(&self, id: u32) -> &CellStyle {
        self.styles
            .get(id as usize)
            .map(Arc::as_ref)
            .unwrap_or_else(|| self.styles[0].as_ref())
    }

    fn intern_str(&mut self, s: &str) -> u32 {
        if let Some(&id) = self.string_to_id.get(s) {
            return id;
        }
        let id = self.strings.len() as u32;
        let arc: Arc<str> = Arc::from(s);
        self.strings.push(Arc::clone(&arc));
        self.string_to_id.insert(arc, id);
        id
    }

    /// Interns a pre-allocated `Arc<str>` (e.g. from `Workbook::strings.get_arc(sid)`) without
    /// duplicating the underlying UTF-8 heap allocation.
    fn intern_arc_str(&mut self, arc: Arc<str>) -> u32 {
        if let Some(&id) = self.string_to_id.get(&*arc) {
            return id;
        }
        let id = self.strings.len() as u32;
        self.strings.push(Arc::clone(&arc));
        self.string_to_id.insert(arc, id);
        id
    }

    fn str_of(&self, id: u32) -> &str {
        self.strings.get(id as usize).map_or("", Arc::as_ref)
    }

    #[inline]
    fn borrow_value(&self, val: CompactValue) -> BorrowedCrdtValue<'_> {
        match val {
            CompactValue::Empty => BorrowedCrdtValue::Empty,
            CompactValue::NumberBits(b) => BorrowedCrdtValue::NumberBits(b),
            CompactValue::Bool(b) => BorrowedCrdtValue::Bool(b),
            CompactValue::Text(id) => BorrowedCrdtValue::Text(self.str_of(id)),
            CompactValue::Error(e) => BorrowedCrdtValue::Error(e),
        }
    }

    fn intern_value(&mut self, val: &CrdtValue) -> CompactValue {
        match val {
            CrdtValue::Empty => CompactValue::Empty,
            CrdtValue::NumberBits(b) => CompactValue::NumberBits(*b),
            CrdtValue::Bool(b) => CompactValue::Bool(*b),
            CrdtValue::Text(s) => CompactValue::Text(self.intern_str(s)),
            CrdtValue::Error(e) => CompactValue::Error(*e),
        }
    }

    fn expand_value(&self, val: CompactValue) -> CrdtValue {
        match val {
            CompactValue::Empty => CrdtValue::Empty,
            CompactValue::NumberBits(b) => CrdtValue::NumberBits(b),
            CompactValue::Bool(b) => CrdtValue::Bool(b),
            CompactValue::Text(id) => CrdtValue::Text(self.str_of(id).to_owned()),
            CompactValue::Error(e) => CrdtValue::Error(e),
        }
    }

    fn value_to_model(&self, val: CompactValue, wb: &mut Workbook) -> CellValue {
        match val {
            CompactValue::Empty => CellValue::Empty,
            CompactValue::NumberBits(b) => CellValue::from_f64(f64::from_bits(b)),
            CompactValue::Bool(b) => CellValue::Bool(b),
            CompactValue::Text(id) => CellValue::Text(wb.strings.intern(self.str_of(id))),
            CompactValue::Error(e) => CellValue::Error(e),
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum CompactValue {
    Empty,
    NumberBits(u64),
    Bool(bool),
    Text(u32),
    Error(CellError),
}

impl CompactValue {
    #[inline]
    const fn is_empty(self) -> bool {
        matches!(self, Self::Empty)
    }
}

#[derive(Clone, PartialEq, Eq, Debug)]
struct FullCellReg {
    content_value: CompactValue,
    content_formula: Option<u32>,
    content_is_cse_array: bool,
    content_hlc: Hlc,
    content_op: OpId,
    style_id: u32,
    style_hlc: Hlc,
    style_op: OpId,
}

/// 24-byte compact cell register: unmodified bootstrap cells require zero heap allocations
/// and share interned styles/strings via [`CellPools`]. Any post-bootstrap edit or formula
/// promotes only that single cell to `Full`.
#[derive(Clone, PartialEq, Eq, Debug)]
enum CompactCellReg {
    BootstrapEmpty {
        style_id: u32,
        style_seq: u32,
    },
    BootstrapNum {
        bits: u64,
        content_seq: u32,
        style_id: u32,
        style_seq: u32,
    },
    BootstrapText {
        str_id: u32,
        content_seq: u32,
        style_id: u32,
        style_seq: u32,
    },
    BootstrapBool {
        val: bool,
        content_seq: u32,
        style_id: u32,
        style_seq: u32,
    },
    BootstrapError {
        err: CellError,
        content_seq: u32,
        style_id: u32,
        style_seq: u32,
    },
    Full(Box<FullCellReg>),
}

impl Default for CompactCellReg {
    #[inline]
    fn default() -> Self {
        Self::BootstrapEmpty {
            style_id: 0,
            style_seq: 0,
        }
    }
}

impl CompactCellReg {
    fn from_bootstrap(
        value: CompactValue,
        content_seq: u64,
        style_id: u32,
        style_seq: u64,
    ) -> Self {
        if let (Ok(cseq), Ok(sseq)) = (u32::try_from(content_seq), u32::try_from(style_seq)) {
            return match value {
                CompactValue::Empty if cseq == 0 => Self::BootstrapEmpty {
                    style_id,
                    style_seq: sseq,
                },
                CompactValue::NumberBits(bits) if cseq > 0 => Self::BootstrapNum {
                    bits,
                    content_seq: cseq,
                    style_id,
                    style_seq: sseq,
                },
                CompactValue::Text(str_id) if cseq > 0 => Self::BootstrapText {
                    str_id,
                    content_seq: cseq,
                    style_id,
                    style_seq: sseq,
                },
                CompactValue::Bool(val) if cseq > 0 => Self::BootstrapBool {
                    val,
                    content_seq: cseq,
                    style_id,
                    style_seq: sseq,
                },
                CompactValue::Error(err) if cseq > 0 => Self::BootstrapError {
                    err,
                    content_seq: cseq,
                    style_id,
                    style_seq: sseq,
                },
                _ => Self::Full(Box::new(FullCellReg {
                    content_value: value,
                    content_formula: None,
                    content_is_cse_array: false,
                    content_hlc: if content_seq > 0 { Hlc::BOOTSTRAP } else { Hlc::ZERO },
                    content_op: if content_seq > 0 {
                        OpId::new(BOOTSTRAP_PEER_ID, content_seq)
                    } else {
                        OpId::ZERO
                    },
                    style_id,
                    style_hlc: if style_seq > 0 { Hlc::BOOTSTRAP } else { Hlc::ZERO },
                    style_op: if style_seq > 0 {
                        OpId::new(BOOTSTRAP_PEER_ID, style_seq)
                    } else {
                        OpId::ZERO
                    },
                })),
            };
        }
        Self::Full(Box::new(FullCellReg {
            content_value: value,
            content_formula: None,
            content_is_cse_array: false,
            content_hlc: if content_seq > 0 { Hlc::BOOTSTRAP } else { Hlc::ZERO },
            content_op: if content_seq > 0 {
                OpId::new(BOOTSTRAP_PEER_ID, content_seq)
            } else {
                OpId::ZERO
            },
            style_id,
            style_hlc: if style_seq > 0 { Hlc::BOOTSTRAP } else { Hlc::ZERO },
            style_op: if style_seq > 0 {
                OpId::new(BOOTSTRAP_PEER_ID, style_seq)
            } else {
                OpId::ZERO
            },
        }))
    }

    fn from_cell_register(reg: &CellRegister, pools: &mut CellPools) -> Self {
        let value = pools.intern_value(&reg.content.value.value);
        let formula = reg
            .content
            .value
            .formula
            .as_deref()
            .map(|f| pools.intern_str(f));
        let is_cse_array = reg.content.value.is_cse_array;
        let style_id = pools.intern_style(&reg.style.value);

        let content_is_boot = formula.is_none()
            && !is_cse_array
            && ((reg.content.hlc == Hlc::ZERO && reg.content.origin_op == OpId::ZERO && value.is_empty())
                || (reg.content.hlc == Hlc::BOOTSTRAP
                    && reg.content.origin_op.peer_id == BOOTSTRAP_PEER_ID
                    && reg.content.origin_op.seq > 0
                    && !value.is_empty()));
        let style_is_boot = (reg.style.hlc == Hlc::ZERO
            && reg.style.origin_op == OpId::ZERO
            && style_id == 0)
            || (reg.style.hlc == Hlc::BOOTSTRAP
                && reg.style.origin_op.peer_id == BOOTSTRAP_PEER_ID
                && reg.style.origin_op.seq > 0);
        if content_is_boot && style_is_boot {
            return Self::from_bootstrap(
                value,
                reg.content.origin_op.seq,
                style_id,
                reg.style.origin_op.seq,
            );
        }
        Self::Full(Box::new(FullCellReg {
            content_value: value,
            content_formula: formula,
            content_is_cse_array: is_cse_array,
            content_hlc: reg.content.hlc,
            content_op: reg.content.origin_op,
            style_id,
            style_hlc: reg.style.hlc,
            style_op: reg.style.origin_op,
        }))
    }

    #[inline]
    fn content_value(&self) -> CompactValue {
        match *self {
            Self::BootstrapEmpty { .. } => CompactValue::Empty,
            Self::BootstrapNum { bits, .. } => CompactValue::NumberBits(bits),
            Self::BootstrapText { str_id, .. } => CompactValue::Text(str_id),
            Self::BootstrapBool { val, .. } => CompactValue::Bool(val),
            Self::BootstrapError { err, .. } => CompactValue::Error(err),
            Self::Full(ref f) => f.content_value,
        }
    }

    #[inline]
    fn content_formula(&self) -> Option<u32> {
        match self {
            Self::Full(f) => f.content_formula,
            _ => None,
        }
    }

    #[inline]
    fn content_is_cse_array(&self) -> bool {
        match self {
            Self::Full(f) => f.content_is_cse_array,
            _ => false,
        }
    }

    #[inline]
    fn content_hlc(&self) -> Hlc {
        match *self {
            Self::BootstrapEmpty { .. } => Hlc::ZERO,
            Self::BootstrapNum { .. }
            | Self::BootstrapText { .. }
            | Self::BootstrapBool { .. }
            | Self::BootstrapError { .. } => Hlc::BOOTSTRAP,
            Self::Full(ref f) => f.content_hlc,
        }
    }

    #[inline]
    fn content_op(&self) -> OpId {
        match *self {
            Self::BootstrapEmpty { .. } => OpId::ZERO,
            Self::BootstrapNum { content_seq, .. }
            | Self::BootstrapText { content_seq, .. }
            | Self::BootstrapBool { content_seq, .. }
            | Self::BootstrapError { content_seq, .. } => {
                OpId::new(BOOTSTRAP_PEER_ID, u64::from(content_seq))
            }
            Self::Full(ref f) => f.content_op,
        }
    }

    #[inline]
    fn style_id(&self) -> u32 {
        match *self {
            Self::BootstrapEmpty { style_id, .. }
            | Self::BootstrapNum { style_id, .. }
            | Self::BootstrapText { style_id, .. }
            | Self::BootstrapBool { style_id, .. }
            | Self::BootstrapError { style_id, .. } => style_id,
            Self::Full(ref f) => f.style_id,
        }
    }

    #[inline]
    fn style_hlc(&self) -> Hlc {
        match *self {
            Self::BootstrapEmpty { style_seq, .. }
            | Self::BootstrapNum { style_seq, .. }
            | Self::BootstrapText { style_seq, .. }
            | Self::BootstrapBool { style_seq, .. }
            | Self::BootstrapError { style_seq, .. } => {
                if style_seq > 0 {
                    Hlc::BOOTSTRAP
                } else {
                    Hlc::ZERO
                }
            }
            Self::Full(ref f) => f.style_hlc,
        }
    }

    #[inline]
    fn style_op(&self) -> OpId {
        match *self {
            Self::BootstrapEmpty { style_seq, .. }
            | Self::BootstrapNum { style_seq, .. }
            | Self::BootstrapText { style_seq, .. }
            | Self::BootstrapBool { style_seq, .. }
            | Self::BootstrapError { style_seq, .. } => {
                if style_seq > 0 {
                    OpId::new(BOOTSTRAP_PEER_ID, u64::from(style_seq))
                } else {
                    OpId::ZERO
                }
            }
            Self::Full(ref f) => f.style_op,
        }
    }

    #[inline]
    fn is_content_empty(&self) -> bool {
        self.content_value().is_empty() && self.content_formula().is_none()
    }

    fn to_cell_content(&self, pools: &CellPools) -> CellContent {
        CellContent {
            value: pools.expand_value(self.content_value()),
            formula: self.content_formula().map(|id| pools.str_of(id).to_owned()),
            is_cse_array: self.content_is_cse_array(),
        }
    }

    #[cfg(test)]
    fn to_cell_register(&self, pools: &CellPools) -> CellRegister {
        CellRegister {
            content: LwwReg {
                value: self.to_cell_content(pools),
                hlc: self.content_hlc(),
                origin_op: self.content_op(),
            },
            style: LwwReg {
                value: pools.style_of(self.style_id()).clone(),
                hlc: self.style_hlc(),
                origin_op: self.style_op(),
            },
        }
    }

    fn promote_to_full(&mut self) -> &mut FullCellReg {
        if !matches!(self, Self::Full(_)) {
            let full = FullCellReg {
                content_value: self.content_value(),
                content_formula: self.content_formula(),
                content_is_cse_array: self.content_is_cse_array(),
                content_hlc: self.content_hlc(),
                content_op: self.content_op(),
                style_id: self.style_id(),
                style_hlc: self.style_hlc(),
                style_op: self.style_op(),
            };
            *self = Self::Full(Box::new(full));
        }
        match self {
            Self::Full(f) => f,
            _ => unreachable!(),
        }
    }

    fn apply_content(
        &mut self,
        value: CompactValue,
        formula: Option<u32>,
        is_cse_array: bool,
        hlc: Hlc,
        op: OpId,
    ) -> bool {
        if hlc <= self.content_hlc() {
            return false;
        }
        let full = self.promote_to_full();
        full.content_value = value;
        full.content_formula = formula;
        full.content_is_cse_array = is_cse_array && formula.is_some();
        full.content_hlc = hlc;
        full.content_op = op;
        true
    }

    fn apply_style(&mut self, style_id: u32, hlc: Hlc, op: OpId) -> bool {
        if hlc <= self.style_hlc() {
            return false;
        }
        let full = self.promote_to_full();
        full.style_id = style_id;
        full.style_hlc = hlc;
        full.style_op = op;
        true
    }
}

#[derive(Clone)]
struct CrdtCoreState {
    wb_baseline: WorkbookBaseline,
    default_style: LwwReg<Option<CellStyle>>,
    sheets: BTreeMap<SheetId, SheetCrdt>,
    /// Populated cells grouped by `(SheetId, RowId)`, each inner `Vec` sorted ascending by `ColId`.
    cells: BTreeMap<(SheetId, RowId), Vec<(ColId, CompactCellReg)>>,
    pools: CellPools,
    records: Records,
}

impl Default for CrdtCoreState {
    fn default() -> Self {
        Self {
            wb_baseline: WorkbookBaseline::default(),
            default_style: LwwReg::zero(None),
            sheets: BTreeMap::new(),
            cells: BTreeMap::new(),
            pools: CellPools::default(),
            records: Records::new(),
        }
    }
}

#[derive(Clone)]
struct InternalCompactedBase {
    max_hlc: Hlc,
    state_vector: StateVector,
    core: Arc<CrdtCoreState>,
}

/// The workbook `snap` describes.
pub(crate) fn materialize(snap: &CompactedState) -> Workbook {
    CrdtCoreState::from_compacted(snap).materialize_workbook()
}

const INTERNAL_ROUNDTRIP_META_PATH: &str = "__rspreadsheet_internal__/roundtrip_meta.xml";

/// Clones any `<sheetProt modelId="{from}">...</sheetProt>` entry inside
/// `unknown_parts.raw_zip_entries["__rspreadsheet_internal__/roundtrip_meta.xml"]`
/// to `modelId="{to}"` (replacing any prior `to` entry), returning `true` if modified.
fn copy_sidecar_sheet_protection(
    unknown_parts: &mut rspreadsheet_model::UnknownPartsStore,
    from: SheetId,
    to: SheetId,
) -> bool {
    if from == to {
        return false;
    }
    let Some(raw_bytes) = unknown_parts
        .raw_zip_entries
        .get(INTERNAL_ROUNDTRIP_META_PATH)
    else {
        return false;
    };
    let Ok(xml) = std::str::from_utf8(raw_bytes) else {
        return false;
    };
    let from_open = format!("<sheetProt modelId=\"{}\">", from.0);
    let close_tag = "</sheetProt>";
    let src_inner = xml.find(&from_open).and_then(|start| {
        let body_start = start + from_open.len();
        let rel_end = xml[body_start..].find(close_tag)?;
        Some(xml[body_start..body_start + rel_end].to_owned())
    });

    // Strip any existing `<sheetProt modelId="{to}">...</sheetProt>` span first.
    let to_open = format!("<sheetProt modelId=\"{}\">", to.0);
    let mut cleaned = String::with_capacity(xml.len() + 128);
    let mut rest = xml;
    let mut removed_to = false;
    while let Some(pos) = rest.find(&to_open) {
        let after_open = &rest[pos + to_open.len()..];
        let Some(end_rel) = after_open.find(close_tag) else {
            break;
        };
        cleaned.push_str(&rest[..pos]);
        rest = &after_open[end_rel + close_tag.len()..];
        removed_to = true;
    }
    cleaned.push_str(rest);

    let Some(inner) = src_inner else {
        if removed_to {
            unknown_parts.raw_zip_entries.insert(
                INTERNAL_ROUNDTRIP_META_PATH.to_owned(),
                Arc::from(cleaned.into_bytes()),
            );
            return true;
        }
        return false;
    };

    let Some(close_root_idx) = cleaned.rfind("</roundtripMeta>") else {
        return false;
    };
    let new_entry = format!("<sheetProt modelId=\"{}\">{inner}</sheetProt>", to.0);
    let mut updated = String::with_capacity(cleaned.len() + new_entry.len());
    updated.push_str(&cleaned[..close_root_idx]);
    updated.push_str(&new_entry);
    updated.push_str(&cleaned[close_root_idx..]);
    if updated == xml {
        return false;
    }
    unknown_parts.raw_zip_entries.insert(
        INTERNAL_ROUNDTRIP_META_PATH.to_owned(),
        Arc::from(updated.into_bytes()),
    );
    true
}

impl CrdtCoreState {
    fn from_compacted(snap: &CompactedState) -> Self {
        let mut core = Self {
            wb_baseline: snap.wb_baseline.clone(),
            default_style: snap.default_style.clone(),
            sheets: snap.sheets.clone(),
            cells: BTreeMap::new(),
            pools: CellPools::default(),
            records: snap.records.clone(),
        };
        for (&coord, reg) in &snap.cells {
            let compact = CompactCellReg::from_cell_register(reg, &mut core.pools);
            core.cells
                .entry((coord.sheet, coord.row))
                .or_default()
                .push((coord.col, compact));
        }
        for row_vec in core.cells.values_mut() {
            row_vec.sort_unstable_by_key(|&(c, _)| c);
            row_vec.shrink_to_fit();
        }
        core
    }

    #[cfg(test)]
    fn to_compacted(&self, max_hlc: Hlc, state_vector: StateVector) -> CompactedState {
        let mut cells = BTreeMap::new();
        for (&(sheet, row), row_vec) in &self.cells {
            for &(col, ref reg) in row_vec {
                cells.insert(CellCoord::new(sheet, row, col), reg.to_cell_register(&self.pools));
            }
        }
        CompactedState {
            max_hlc,
            state_vector,
            wb_baseline: self.wb_baseline.clone(),
            default_style: self.default_style.clone(),
            sheets: self.sheets.clone(),
            cells,
            records: self.records.clone(),
        }
    }

    fn get_cell(&self, coord: CellCoord) -> Option<&CompactCellReg> {
        let row_vec = self.cells.get(&(coord.sheet, coord.row))?;
        let idx = row_vec.binary_search_by_key(&coord.col, |&(c, _)| c).ok()?;
        Some(&row_vec[idx].1)
    }

    fn get_or_insert_cell(&mut self, coord: CellCoord) -> &mut CompactCellReg {
        let row_vec = self.cells.entry((coord.sheet, coord.row)).or_default();
        match row_vec.binary_search_by_key(&coord.col, |&(c, _)| c) {
            Ok(idx) => &mut row_vec[idx].1,
            Err(idx) => {
                row_vec.insert(idx, (coord.col, CompactCellReg::default()));
                &mut row_vec[idx].1
            }
        }
    }

    fn apply_op(&mut self, op: &CrdtOp, dirty: &mut BTreeSet<CellCoord>) -> bool {
        self.apply_op_with_boot_cow(op, dirty, None)
    }

    fn apply_op_with_boot_cow(
        &mut self,
        op: &CrdtOp,
        dirty: &mut BTreeSet<CellCoord>,
        mut boot_overwritten: Option<&mut BTreeMap<OpId, CrdtOp>>,
    ) -> bool {
        let hlc = op.hlc;
        let oid = op.id;
        let save_boot = hlc > Hlc::BOOTSTRAP;
        let is_boot = |r_hlc: Hlc, r_op: OpId| {
            save_boot && r_hlc == Hlc::BOOTSTRAP && r_op.peer_id == BOOTSTRAP_PEER_ID && r_op.seq > 0
        };
        let save_sheet_boot = |entry: &SheetCrdt, reg_hlc: Hlc, reg_op: OpId, cow: &mut Option<&mut BTreeMap<OpId, CrdtOp>>| {
            if is_boot(reg_hlc, reg_op) {
                if let Some(map) = cow.as_deref_mut() {
                    map.entry(reg_op).or_insert_with(|| CrdtOp {
                        id: reg_op,
                        hlc: Hlc::BOOTSTRAP,
                        payload: OpPayload::UpsertSheet {
                            sheet: entry.id,
                            name: entry.name.value.clone(),
                            pos: entry.pos.value.clone(),
                            visible: entry.visible.value,
                            tab_color_argb: entry.tab_color_argb.value,
                        },
                    });
                }
            }
        };
        let save_row_boot = |sheet: SheetId, entry: &AxisEntry<RowId>, reg_hlc: Hlc, reg_op: OpId, cow: &mut Option<&mut BTreeMap<OpId, CrdtOp>>| {
            if is_boot(reg_hlc, reg_op) {
                if let Some(map) = cow.as_deref_mut() {
                    map.entry(reg_op).or_insert_with(|| CrdtOp {
                        id: reg_op,
                        hlc: Hlc::BOOTSTRAP,
                        payload: OpPayload::UpsertRow {
                            sheet,
                            row: entry.id,
                            pos: entry.pos.value.clone(),
                            metric: entry.metric.value,
                        },
                    });
                }
            }
        };
        let save_col_boot = |sheet: SheetId, entry: &AxisEntry<ColId>, reg_hlc: Hlc, reg_op: OpId, cow: &mut Option<&mut BTreeMap<OpId, CrdtOp>>| {
            if is_boot(reg_hlc, reg_op) {
                if let Some(map) = cow.as_deref_mut() {
                    map.entry(reg_op).or_insert_with(|| CrdtOp {
                        id: reg_op,
                        hlc: Hlc::BOOTSTRAP,
                        payload: OpPayload::UpsertCol {
                            sheet,
                            col: entry.id,
                            pos: entry.pos.value.clone(),
                            metric: entry.metric.value,
                        },
                    });
                }
            }
        };
        match &op.payload {
            OpPayload::UpsertSheet {
                sheet,
                name,
                pos,
                visible,
                tab_color_argb,
            } => {
                let prev_survivor = self.survivor_sheet_id();
                let entry = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                for (r_hlc, r_op) in [
                    (entry.pos.hlc, entry.pos.origin_op),
                    (entry.alive.hlc, entry.alive.origin_op),
                    (entry.name.hlc, entry.name.origin_op),
                    (entry.visible.hlc, entry.visible.origin_op),
                    (entry.tab_color_argb.hlc, entry.tab_color_argb.origin_op),
                ] {
                    save_sheet_boot(entry, r_hlc, r_op, &mut boot_overwritten);
                }
                let mut changed = false;
                changed |= entry.pos.apply(pos.clone(), hlc, oid);
                changed |= entry.alive.apply(true, hlc, oid);
                changed |= entry.name.apply(name.clone(), hlc, oid);
                changed |= entry.visible.apply(*visible, hlc, oid);
                changed |= entry.tab_color_argb.apply(*tab_color_argb, hlc, oid);
                if changed {
                    self.collect_sheet_cells(*sheet, dirty);
                    let next_survivor = self.survivor_sheet_id();
                    if prev_survivor != next_survivor {
                        if let Some(sid) = prev_survivor {
                            self.collect_sheet_cells(sid, dirty);
                        }
                        if let Some(sid) = next_survivor {
                            self.collect_sheet_cells(sid, dirty);
                        }
                    }
                }
                changed
            }
            OpPayload::SetSheetAlive { sheet, alive } => {
                let prev_survivor = self.survivor_sheet_id();
                let entry = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                save_sheet_boot(entry, entry.alive.hlc, entry.alive.origin_op, &mut boot_overwritten);
                let changed = entry.alive.apply(*alive, hlc, oid);
                if changed {
                    self.collect_sheet_cells(*sheet, dirty);
                    let next_survivor = self.survivor_sheet_id();
                    if prev_survivor != next_survivor {
                        if let Some(sid) = prev_survivor {
                            self.collect_sheet_cells(sid, dirty);
                        }
                        if let Some(sid) = next_survivor {
                            self.collect_sheet_cells(sid, dirty);
                        }
                    }
                }
                changed
            }
            OpPayload::SetSheetName { sheet, name } => {
                let entry = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                save_sheet_boot(entry, entry.name.hlc, entry.name.origin_op, &mut boot_overwritten);
                let changed = entry.name.apply(name.clone(), hlc, oid);
                if changed {
                    self.collect_sheet_cells(*sheet, dirty);
                }
                changed
            }
            OpPayload::SetSheetPos { sheet, pos } => {
                let entry = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                save_sheet_boot(entry, entry.pos.hlc, entry.pos.origin_op, &mut boot_overwritten);
                entry.pos.apply(pos.clone(), hlc, oid)
            }
            OpPayload::SetSheetVisible { sheet, visible } => {
                let entry = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                save_sheet_boot(entry, entry.visible.hlc, entry.visible.origin_op, &mut boot_overwritten);
                entry.visible.apply(*visible, hlc, oid)
            }
            OpPayload::SetSheetTabColor { sheet, argb } => {
                let entry = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                save_sheet_boot(
                    entry,
                    entry.tab_color_argb.hlc,
                    entry.tab_color_argb.origin_op,
                    &mut boot_overwritten,
                );
                entry.tab_color_argb.apply(*argb, hlc, oid)
            }
            OpPayload::SetDefaultStyle { style } => {
                if is_boot(self.default_style.hlc, self.default_style.origin_op) {
                    if let Some(map) = boot_overwritten {
                        map.entry(self.default_style.origin_op)
                            .or_insert_with(|| CrdtOp {
                                id: self.default_style.origin_op,
                                hlc: Hlc::BOOTSTRAP,
                                payload: OpPayload::SetDefaultStyle {
                                    style: self.default_style.value.clone(),
                                },
                            });
                    }
                }
                self.default_style.apply(style.clone(), hlc, oid)
            }
            OpPayload::SetSheetFreeze { sheet, freeze } => {
                let entry = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                if is_boot(entry.freeze.hlc, entry.freeze.origin_op) {
                    if let Some(map) = boot_overwritten {
                        map.entry(entry.freeze.origin_op).or_insert_with(|| CrdtOp {
                            id: entry.freeze.origin_op,
                            hlc: Hlc::BOOTSTRAP,
                            payload: OpPayload::SetSheetFreeze {
                                sheet: *sheet,
                                freeze: entry.freeze.value,
                            },
                        });
                    }
                }
                entry.freeze.apply(*freeze, hlc, oid)
            }
            OpPayload::SetAutoFilter { sheet, filter } => {
                let entry = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                if is_boot(entry.auto_filter.hlc, entry.auto_filter.origin_op) {
                    if let Some(map) = boot_overwritten {
                        map.entry(entry.auto_filter.origin_op).or_insert_with(|| CrdtOp {
                            id: entry.auto_filter.origin_op,
                            hlc: Hlc::BOOTSTRAP,
                            payload: OpPayload::SetAutoFilter {
                                sheet: *sheet,
                                filter: entry.auto_filter.value.clone(),
                            },
                        });
                    }
                }
                entry.auto_filter.apply(filter.clone(), hlc, oid)
            }
            OpPayload::SetCellComment { coord, comment } => {
                let reg = self
                    .sheets
                    .entry(coord.sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(coord.sheet))
                    .comments
                    .entry((coord.row, coord.col))
                    .or_insert_with(|| LwwReg::zero(None));
                if is_boot(reg.hlc, reg.origin_op) {
                    if let Some(map) = boot_overwritten {
                        map.entry(reg.origin_op).or_insert_with(|| CrdtOp {
                            id: reg.origin_op,
                            hlc: Hlc::BOOTSTRAP,
                            payload: OpPayload::SetCellComment {
                                coord: *coord,
                                comment: reg.value.clone(),
                            },
                        });
                    }
                }
                reg.apply(comment.clone(), hlc, oid)
            }
            OpPayload::UpsertRow {
                sheet,
                row,
                pos,
                metric,
            } => {
                let s = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                let def_px = s.baseline.default_row_px;
                let entry = s
                    .rows
                    .entry(*row)
                    .or_insert_with(|| AxisEntry::placeholder(*row, def_px));
                for (r_hlc, r_op) in [
                    (entry.pos.hlc, entry.pos.origin_op),
                    (entry.alive.hlc, entry.alive.origin_op),
                    (entry.metric.hlc, entry.metric.origin_op),
                ] {
                    save_row_boot(*sheet, entry, r_hlc, r_op, &mut boot_overwritten);
                }
                let mut changed = false;
                changed |= entry.pos.apply(pos.clone(), hlc, oid);
                changed |= entry.alive.apply(true, hlc, oid);
                changed |= entry.metric.apply(*metric, hlc, oid);
                if changed {
                    self.collect_row_cells(*sheet, *row, dirty);
                }
                changed
            }
            OpPayload::SetRowAlive { sheet, row, alive } => {
                let s = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                let def_px = s.baseline.default_row_px;
                let entry = s
                    .rows
                    .entry(*row)
                    .or_insert_with(|| AxisEntry::placeholder(*row, def_px));
                save_row_boot(*sheet, entry, entry.alive.hlc, entry.alive.origin_op, &mut boot_overwritten);
                let changed = entry.alive.apply(*alive, hlc, oid);
                if changed {
                    self.collect_row_cells(*sheet, *row, dirty);
                }
                changed
            }
            OpPayload::SetRowPos { sheet, row, pos } => {
                let s = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                let def_px = s.baseline.default_row_px;
                let entry = s
                    .rows
                    .entry(*row)
                    .or_insert_with(|| AxisEntry::placeholder(*row, def_px));
                save_row_boot(*sheet, entry, entry.pos.hlc, entry.pos.origin_op, &mut boot_overwritten);
                let changed = entry.pos.apply(pos.clone(), hlc, oid);
                if changed {
                    self.collect_row_cells(*sheet, *row, dirty);
                }
                changed
            }
            OpPayload::SetRowMetric { sheet, row, metric } => {
                let s = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                let def_px = s.baseline.default_row_px;
                let entry = s
                    .rows
                    .entry(*row)
                    .or_insert_with(|| AxisEntry::placeholder(*row, def_px));
                save_row_boot(*sheet, entry, entry.metric.hlc, entry.metric.origin_op, &mut boot_overwritten);
                entry.metric.apply(*metric, hlc, oid)
            }
            OpPayload::UpsertCol {
                sheet,
                col,
                pos,
                metric,
            } => {
                let s = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                let def_px = s.baseline.default_col_px;
                let entry = s
                    .cols
                    .entry(*col)
                    .or_insert_with(|| AxisEntry::placeholder(*col, def_px));
                for (r_hlc, r_op) in [
                    (entry.pos.hlc, entry.pos.origin_op),
                    (entry.alive.hlc, entry.alive.origin_op),
                    (entry.metric.hlc, entry.metric.origin_op),
                ] {
                    save_col_boot(*sheet, entry, r_hlc, r_op, &mut boot_overwritten);
                }
                let mut changed = false;
                changed |= entry.pos.apply(pos.clone(), hlc, oid);
                changed |= entry.alive.apply(true, hlc, oid);
                changed |= entry.metric.apply(*metric, hlc, oid);
                if changed {
                    self.collect_col_cells(*sheet, *col, dirty);
                }
                changed
            }
            OpPayload::SetColAlive { sheet, col, alive } => {
                let s = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                let def_px = s.baseline.default_col_px;
                let entry = s
                    .cols
                    .entry(*col)
                    .or_insert_with(|| AxisEntry::placeholder(*col, def_px));
                save_col_boot(*sheet, entry, entry.alive.hlc, entry.alive.origin_op, &mut boot_overwritten);
                let changed = entry.alive.apply(*alive, hlc, oid);
                if changed {
                    self.collect_col_cells(*sheet, *col, dirty);
                }
                changed
            }
            OpPayload::SetColPos { sheet, col, pos } => {
                let s = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                let def_px = s.baseline.default_col_px;
                let entry = s
                    .cols
                    .entry(*col)
                    .or_insert_with(|| AxisEntry::placeholder(*col, def_px));
                save_col_boot(*sheet, entry, entry.pos.hlc, entry.pos.origin_op, &mut boot_overwritten);
                let changed = entry.pos.apply(pos.clone(), hlc, oid);
                if changed {
                    self.collect_col_cells(*sheet, *col, dirty);
                }
                changed
            }
            OpPayload::SetColMetric { sheet, col, metric } => {
                let s = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                let def_px = s.baseline.default_col_px;
                let entry = s
                    .cols
                    .entry(*col)
                    .or_insert_with(|| AxisEntry::placeholder(*col, def_px));
                save_col_boot(*sheet, entry, entry.metric.hlc, entry.metric.origin_op, &mut boot_overwritten);
                entry.metric.apply(*metric, hlc, oid)
            }
            OpPayload::SetCellContent { coord, content } => {
                let c_val = self.pools.intern_value(&content.value);
                let c_formula = content.formula.as_deref().map(|f| self.pools.intern_str(f));
                if let Some(map) = boot_overwritten.as_deref_mut() {
                    if let Some(existing) = self.get_cell(*coord) {
                        let old_hlc = existing.content_hlc();
                        let old_op = existing.content_op();
                        if is_boot(old_hlc, old_op) {
                            let old_content = existing.to_cell_content(&self.pools);
                            map.entry(old_op).or_insert_with(|| CrdtOp {
                                id: old_op,
                                hlc: Hlc::BOOTSTRAP,
                                payload: OpPayload::SetCellContent {
                                    coord: *coord,
                                    content: old_content,
                                },
                            });
                        }
                    }
                }
                let reg = self.get_or_insert_cell(*coord);
                let changed = reg.apply_content(c_val, c_formula, content.is_cse_array, hlc, oid);
                if changed {
                    dirty.insert(*coord);
                }
                changed
            }
            OpPayload::SetCellStyle { coord, style } => {
                let s_id = self.pools.intern_style(style);
                if let Some(map) = boot_overwritten.as_deref_mut() {
                    if let Some(existing) = self.get_cell(*coord) {
                        let old_hlc = existing.style_hlc();
                        let old_op = existing.style_op();
                        if is_boot(old_hlc, old_op) {
                            let old_style = self.pools.style_of(existing.style_id()).clone();
                            map.entry(old_op).or_insert_with(|| CrdtOp {
                                id: old_op,
                                hlc: Hlc::BOOTSTRAP,
                                payload: OpPayload::SetCellStyle {
                                    coord: *coord,
                                    style: old_style,
                                },
                            });
                        }
                    }
                }
                let reg = self.get_or_insert_cell(*coord);
                let changed = reg.apply_style(s_id, hlc, oid);
                if changed {
                    dirty.insert(*coord);
                }
                changed
            }
            OpPayload::SetMergeAlive {
                sheet,
                region,
                alive,
            } => {
                let s = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                let reg = s
                    .merges
                    .entry(MergeKey::from(*region))
                    .or_insert_with(|| LwwReg::zero(false));
                if is_boot(reg.hlc, reg.origin_op) {
                    if let Some(map) = boot_overwritten {
                        map.entry(reg.origin_op).or_insert_with(|| CrdtOp {
                            id: reg.origin_op,
                            hlc: Hlc::BOOTSTRAP,
                            payload: OpPayload::SetMergeAlive {
                                sheet: *sheet,
                                region: *region,
                                alive: reg.value,
                            },
                        });
                    }
                }
                let changed = reg.apply(*alive, hlc, oid);
                if changed {
                    dirty.insert(CellCoord::new(*sheet, region.top_row, region.left_col));
                }
                changed
            }
            OpPayload::SetRecord { key, record } => {
                let reg = self
                    .records
                    .entry(key.clone())
                    .or_insert_with(|| LwwReg::zero(None));
                if is_boot(reg.hlc, reg.origin_op) {
                    if let Some(map) = boot_overwritten {
                        map.entry(reg.origin_op).or_insert_with(|| CrdtOp {
                            id: reg.origin_op,
                            hlc: Hlc::BOOTSTRAP,
                            payload: OpPayload::SetRecord {
                                key: key.clone(),
                                record: reg.value.clone(),
                            },
                        });
                    }
                }
                reg.apply(record.clone(), hlc, oid)
            }
            OpPayload::CopySheetBaseline { from, to } => {
                let mut changed = false;
                if let Some(source_sc) = self.sheets.get(from) {
                    let mut baseline = source_sc.baseline.clone();
                    baseline.raw_ext_lst = None;
                    for ext in baseline.data_bar_exts.values_mut() {
                        ext.x14_id = None;
                    }

                    // Project source tables onto live `(FracKey, Id)` bounds BEFORE copying so
                    // inserted rows/cols remain inside the copied table even if an original
                    // boundary row or column was tombstoned on `from`.
                    let mut live_rows: Vec<&AxisEntry<RowId>> =
                        source_sc.rows.values().filter(|r| r.alive.value).collect();
                    live_rows.sort_by(|a, b| a.pos.value.cmp_with_id(a.id, &b.pos.value, b.id));
                    let mut live_cols: Vec<&AxisEntry<ColId>> =
                        source_sc.cols.values().filter(|c| c.alive.value).collect();
                    live_cols.sort_by(|a, b| a.pos.value.cmp_with_id(a.id, &b.pos.value, b.id));
                    baseline.tables = project_sheet_tables(source_sc, &live_rows, &live_cols);

                    let next_table = self
                        .sheets
                        .iter()
                        .filter(|(&sid, _)| sid != *to)
                        .flat_map(|(_, s)| &s.baseline.tables)
                        .map(|t| t.id.saturating_add(1))
                        .max()
                        .unwrap_or(1);
                    let mut used_table_names_lower: Vec<String> = self
                        .sheets
                        .iter()
                        .filter(|(&sid, _)| sid != *to)
                        .flat_map(|(_, s)| &s.baseline.tables)
                        .map(|t| t.name.to_ascii_lowercase())
                        .collect();
                    for (offset, table) in baseline.tables.iter_mut().enumerate() {
                        let id = next_table.saturating_add(offset as u32);
                        let old_name = table.name.clone();
                        let new_name = rspreadsheet_model::allocate_unique_table_name(
                            &old_name,
                            id,
                            &mut used_table_names_lower,
                        );
                        table.id = id;
                        table.name = new_name.clone();
                        table.display_name = new_name.clone();
                        for col in &mut table.columns {
                            if let Some(ref mut f) = col.calculated_column_formula {
                                *f = rspreadsheet_model::rewrite_table_name_in_formula(
                                    f, &old_name, &new_name,
                                );
                            }
                            if let Some(ref mut f) = col.totals_row_formula {
                                *f = rspreadsheet_model::rewrite_table_name_in_formula(
                                    f, &old_name, &new_name,
                                );
                            }
                        }
                    }
                    let next_drawing = self
                        .sheets
                        .iter()
                        .filter(|(&sid, _)| sid != *to)
                        .flat_map(|(_, s)| &s.baseline.drawings)
                        .map(|d| d.id.saturating_add(1))
                        .max()
                        .unwrap_or(1);
                    for (offset, drawing) in baseline.drawings.iter_mut().enumerate() {
                        drawing.id = next_drawing.saturating_add(offset as u32);
                    }
                    let dst = self
                        .sheets
                        .entry(*to)
                        .or_insert_with(|| SheetCrdt::placeholder(*to));
                    if dst.baseline != baseline {
                        dst.baseline = baseline;
                        changed = true;
                    }
                }
                if copy_sidecar_sheet_protection(&mut self.wb_baseline.unknown_parts, *from, *to) {
                    changed = true;
                }
                changed
            }
            OpPayload::WorkbookBaselineSync(chunk) => self.apply_baseline_sync_chunk(chunk),
            OpPayload::CompactedWatermark { .. } => false,
        }
    }

    fn apply_baseline_sync_chunk(&mut self, chunk: &crate::oplog::BaselineSyncChunk) -> bool {
        use crate::oplog::BaselineSyncChunk;
        match chunk {
            BaselineSyncChunk::WorkbookCore {
                active_sheet,
                date_system_1904,
                workbook_ext_lst,
                preserved_content_types,
                preserved_workbook_rels,
            } => {
                self.wb_baseline.active_sheet = *active_sheet;
                self.wb_baseline.date_system_1904 = *date_system_1904;
                self.wb_baseline.unknown_parts.workbook_ext_lst = workbook_ext_lst.clone();
                self.wb_baseline.unknown_parts.preserved_content_types =
                    preserved_content_types.clone();
                self.wb_baseline.unknown_parts.preserved_workbook_rels =
                    preserved_workbook_rels.clone();
                true
            }
            BaselineSyncChunk::RawZipEntry { path, bytes } => {
                self.wb_baseline
                    .unknown_parts
                    .raw_zip_entries
                    .insert(path.clone(), Arc::clone(bytes));
                true
            }
            BaselineSyncChunk::MediaEntry(asset) => {
                self.wb_baseline.media.insert(asset.clone());
                true
            }
            BaselineSyncChunk::SheetBaseline { sheet, baseline } => {
                let dst = self
                    .sheets
                    .entry(*sheet)
                    .or_insert_with(|| SheetCrdt::placeholder(*sheet));
                dst.baseline = (**baseline).clone();
                true
            }
            BaselineSyncChunk::RawZipEntryChunk { .. }
            | BaselineSyncChunk::MediaEntryChunk { .. } => false,
        }
    }

    fn synthesize_baseline_sync_ops(&self, chunk_payload_limit: Option<usize>) -> Vec<CrdtOp> {
        use crate::oplog::{BaselineSyncChunk, MAX_CHUNKED_ATTACHMENT_BYTES};
        let mut ops = Vec::new();
        let wb_core_non_default = self.wb_baseline.active_sheet != SheetId(0)
            || self.wb_baseline.date_system_1904
            || self.wb_baseline.unknown_parts.workbook_ext_lst.is_some()
            || !self
                .wb_baseline
                .unknown_parts
                .preserved_content_types
                .is_empty()
            || !self
                .wb_baseline
                .unknown_parts
                .preserved_workbook_rels
                .is_empty();
        if wb_core_non_default {
            ops.push(CrdtOp {
                id: OpId::new(BOOTSTRAP_PEER_ID, 1),
                hlc: Hlc::ZERO,
                payload: OpPayload::WorkbookBaselineSync(Box::new(
                    BaselineSyncChunk::WorkbookCore {
                        active_sheet: self.wb_baseline.active_sheet,
                        date_system_1904: self.wb_baseline.date_system_1904,
                        workbook_ext_lst: self.wb_baseline.unknown_parts.workbook_ext_lst.clone(),
                        preserved_content_types: self
                            .wb_baseline
                            .unknown_parts
                            .preserved_content_types
                            .clone(),
                        preserved_workbook_rels: self
                            .wb_baseline
                            .unknown_parts
                            .preserved_workbook_rels
                            .clone(),
                    },
                )),
            });
        }
        for (path, bytes) in &self.wb_baseline.unknown_parts.raw_zip_entries {
            if let Some(limit) = chunk_payload_limit {
                if bytes.len() > limit && bytes.len() <= MAX_CHUNKED_ATTACHMENT_BYTES {
                    let total_len = bytes.len() as u32;
                    let mut offset = 0usize;
                    while offset < bytes.len() {
                        let end = (offset + limit).min(bytes.len());
                        ops.push(CrdtOp {
                            id: OpId::new(BOOTSTRAP_PEER_ID, 1),
                            hlc: Hlc::ZERO,
                            payload: OpPayload::WorkbookBaselineSync(Box::new(
                                BaselineSyncChunk::RawZipEntryChunk {
                                    path: path.clone(),
                                    total_len,
                                    offset: offset as u32,
                                    bytes: Arc::from(&bytes[offset..end]),
                                },
                            )),
                        });
                        offset = end;
                    }
                    continue;
                }
            }
            ops.push(CrdtOp {
                id: OpId::new(BOOTSTRAP_PEER_ID, 1),
                hlc: Hlc::ZERO,
                payload: OpPayload::WorkbookBaselineSync(Box::new(
                    BaselineSyncChunk::RawZipEntry {
                        path: path.clone(),
                        bytes: Arc::clone(bytes),
                    },
                )),
            });
        }
        for (_, asset) in self.wb_baseline.media.iter() {
            if let Some(limit) = chunk_payload_limit {
                let (payload_slice, deflated_meta) = match &asset.payload {
                    rspreadsheet_model::MediaPayload::Raw(b) => (b.as_ref(), None),
                    rspreadsheet_model::MediaPayload::Deflated {
                        compressed,
                        uncompressed_len,
                        crc32,
                    } => (compressed.as_ref(), Some((*uncompressed_len as u64, *crc32))),
                };
                if payload_slice.len() > limit
                    && payload_slice.len() <= MAX_CHUNKED_ATTACHMENT_BYTES
                {
                    let total_len = payload_slice.len() as u32;
                    let mut offset = 0usize;
                    while offset < payload_slice.len() {
                        let end = (offset + limit).min(payload_slice.len());
                        ops.push(CrdtOp {
                            id: OpId::new(BOOTSTRAP_PEER_ID, 1),
                            hlc: Hlc::ZERO,
                            payload: OpPayload::WorkbookBaselineSync(Box::new(
                                BaselineSyncChunk::MediaEntryChunk {
                                    path: asset.path.clone(),
                                    mime: asset.mime,
                                    deflated_meta,
                                    total_len,
                                    offset: offset as u32,
                                    bytes: Arc::from(&payload_slice[offset..end]),
                                },
                            )),
                        });
                        offset = end;
                    }
                    continue;
                }
            }
            ops.push(CrdtOp {
                id: OpId::new(BOOTSTRAP_PEER_ID, 1),
                hlc: Hlc::ZERO,
                payload: OpPayload::WorkbookBaselineSync(Box::new(BaselineSyncChunk::MediaEntry(
                    asset.clone(),
                ))),
            });
        }
        let default_sb = SheetBaselineMeta::default();
        for (&sid, sc) in &self.sheets {
            if sc.baseline != default_sb {
                ops.push(CrdtOp {
                    id: OpId::new(BOOTSTRAP_PEER_ID, 1),
                    hlc: Hlc::ZERO,
                    payload: OpPayload::WorkbookBaselineSync(Box::new(
                        BaselineSyncChunk::SheetBaseline {
                            sheet: sid,
                            baseline: Box::new(sc.baseline.clone()),
                        },
                    )),
                });
            }
        }
        ops
    }

    fn hyperlink(&self, coord: CellCoord) -> Option<Hyperlink> {
        match self.records.get(&RecordKey::Hyperlink(coord))?.value.as_ref()? {
            Record::Hyperlink(link) => Some(link.clone()),
            _ => None,
        }
    }

    /// When all known sheets were concurrently tombstoned offline, deterministically selects
    /// the single survivor sheet with the highest `(alive.hlc, SheetId)` so every replica
    /// maintains a consistent non-empty workbook invariant across projection and mutations.
    fn survivor_sheet_id(&self) -> Option<SheetId> {
        if self.sheets.values().any(|s| s.alive.value) {
            return None;
        }
        self.sheets
            .values()
            .max_by_key(|s| (s.alive.hlc, s.id))
            .map(|s| s.id)
    }

    fn is_sheet_effectively_alive(&self, sheet: SheetId) -> bool {
        match self.sheets.get(&sheet) {
            Some(sc) if sc.alive.value => true,
            Some(_) => self.survivor_sheet_id() == Some(sheet),
            None => false,
        }
    }

    /// Canonical list of live sheets (including the deterministic survivor fallback if all sheets
    /// were concurrently tombstoned offline), sorted by `(FracKey, SheetId)`.
    fn effective_live_sheets(&self) -> Vec<&SheetCrdt> {
        let mut live: Vec<&SheetCrdt> = self.sheets.values().filter(|s| s.alive.value).collect();
        if live.is_empty() {
            if let Some(surv_id) = self.survivor_sheet_id() {
                if let Some(sc) = self.sheets.get(&surv_id) {
                    live.push(sc);
                }
            }
        }
        live.sort_by(|a, b| {
            a.pos
                .value
                .cmp(&b.pos.value)
                .then_with(|| a.id.cmp(&b.id))
        });
        live
    }

    /// Returns `(SheetId, resolved_unique_name)` for all effectively live sheets using the exact
    /// same deduplication order as [`Self::materialize_workbook`].
    fn resolved_live_sheet_names(&self) -> Vec<(SheetId, String)> {
        let live = self.effective_live_sheets();
        let mut assigned_names: Vec<String> = Vec::with_capacity(live.len());
        let mut out: Vec<(SheetId, String)> = Vec::with_capacity(live.len());
        for sc in live {
            let unique_name = resolve_unique_sheet_name(&sc.name.value, sc.id, &assigned_names);
            assigned_names.push(unique_name.clone());
            out.push((sc.id, unique_name));
        }
        out
    }

    fn collect_sheet_cells(&self, sheet: SheetId, dirty: &mut BTreeSet<CellCoord>) {
        let lo = (sheet, RowId(0));
        let hi = (sheet, RowId(u64::MAX));
        for (&(s, row), row_vec) in self.cells.range(lo..=hi) {
            for &(col, _) in row_vec {
                dirty.insert(CellCoord::new(s, row, col));
            }
        }
    }

    fn collect_row_cells(&self, sheet: SheetId, row: RowId, dirty: &mut BTreeSet<CellCoord>) {
        if let Some(row_vec) = self.cells.get(&(sheet, row)) {
            for &(col, _) in row_vec {
                dirty.insert(CellCoord::new(sheet, row, col));
            }
        }
    }

    fn collect_col_cells(&self, sheet: SheetId, col: ColId, dirty: &mut BTreeSet<CellCoord>) {
        let lo = (sheet, RowId(0));
        let hi = (sheet, RowId(u64::MAX));
        for (&(s, row), row_vec) in self.cells.range(lo..=hi) {
            if row_vec.binary_search_by_key(&col, |&(c, _)| c).is_ok() {
                dirty.insert(CellCoord::new(s, row, col));
            }
        }
    }

    /// Deterministically projects the current CRDT state into a canonical [`Workbook`].
    ///
    /// Because sheets, axes, merges, string interning, and style interning are traversed in a
    /// canonical total order determined solely by converged CRDT keys, any two replicas with
    /// the same op set materialize 100% bit-for-bit equal [`Workbook`] instances (`wb_a == wb_b`)
    /// regardless of message arrival order!
    fn materialize_workbook(&self) -> Workbook {
        let mut wb = Workbook::empty();
        wb.date_system_1904 = self.wb_baseline.date_system_1904;
        wb.unknown_parts = self.wb_baseline.unknown_parts.clone();
        wb.media = self.wb_baseline.media.clone();

        // Collect live sheets (with deterministic survivor fallback) sorted by `(FracKey, SheetId)`.
        let live_sheets = self.effective_live_sheets();

        let mut assigned_names: Vec<String> = Vec::with_capacity(live_sheets.len());
        for sc in live_sheets {
            let unique_name = resolve_unique_sheet_name(&sc.name.value, sc.id, &assigned_names);
            assigned_names.push(unique_name.clone());

            let mut store = SheetStore::new(sc.id, unique_name);
            store.visible = sc.visible.value;
            store.tab_color_argb = sc.tab_color_argb.value;
            store.rows.set_default_size_px(sc.baseline.default_row_px);
            store.cols.set_default_size_px(sc.baseline.default_col_px);
            store.frozen_rows = sc.freeze.value.rows;
            store.frozen_cols = sc.freeze.value.cols;
            store.auto_filter = sc.auto_filter.value.clone();
            store.drawings = sc.baseline.drawings.clone();
            store.page_setup = sc.baseline.page_setup.clone();
            store.raw_ext_lst = sc.baseline.raw_ext_lst.clone();
            store.data_bar_exts = sc
                .baseline
                .data_bar_exts
                .iter()
                .map(|(&rid, ext)| (rid, ext.clone()))
                .collect();

            // Live rows sorted by `(FracKey, RowId)`.
            let mut live_rows: Vec<&AxisEntry<RowId>> =
                sc.rows.values().filter(|r| r.alive.value).collect();
            live_rows.sort_by(|a, b| a.pos.value.cmp_with_id(a.id, &b.pos.value, b.id));
            for (idx, r_entry) in live_rows.iter().enumerate() {
                store.rows.insert_with_id(idx as u32, r_entry.id);
                store.rows.set_metric(r_entry.id, r_entry.metric.value);
            }
            for r in sc.rows.values().filter(|r| !r.alive.value) {
                store.rows.reserve_id(r.id);
            }

            // Live columns sorted by `(FracKey, ColId)`.
            let mut live_cols: Vec<&AxisEntry<ColId>> =
                sc.cols.values().filter(|c| c.alive.value).collect();
            live_cols.sort_by(|a, b| a.pos.value.cmp_with_id(a.id, &b.pos.value, b.id));
            for (idx, c_entry) in live_cols.iter().enumerate() {
                store.cols.insert_with_id(idx as u32, c_entry.id);
                store.cols.set_metric(c_entry.id, c_entry.metric.value);
            }
            for c in sc.cols.values().filter(|c| !c.alive.value) {
                store.cols.reserve_id(c.id);
            }

            // Project baseline tables onto live `(FracKey, Id)` bounds so inserted rows/columns
            // remain inside the table even if an original boundary row or column was tombstoned.
            store.tables = project_sheet_tables(sc, &live_rows, &live_cols);

            // Populate live cells in canonical visual `(row_idx, col_idx)` order so
            // `wb.strings` and `wb.styles` receive identical interned IDs across all peers!
            let mut style_cache: Vec<Option<StyleId>> = vec![None; self.pools.styles.len()];
            style_cache[0] = Some(StyleId::DEFAULT);
            for r_entry in &live_rows {
                let rid = r_entry.id;
                let Some(row_vec) = self.cells.get(&(sc.id, rid)) else {
                    continue;
                };
                // Collect populated cells on this live row and sort by live visual column index.
                let mut row_cells: Vec<(u32, ColId, &CompactCellReg)> = Vec::new();
                for &(cid, ref reg) in row_vec {
                    if reg.content_value().is_empty() && reg.style_id() == 0 {
                        continue;
                    }
                    if let Some(v_col) = store.cols.index_of(cid) {
                        row_cells.push((v_col, cid, reg));
                    }
                }
                row_cells.sort_unstable_by_key(|&(vc, _, _)| vc);
                for (_, cid, reg) in row_cells {
                    let val = self.pools.value_to_model(reg.content_value(), &mut wb);
                    let sid_idx = reg.style_id() as usize;
                    let style_id = if let Some(cached) = style_cache[sid_idx] {
                        cached
                    } else {
                        let interned = wb
                            .styles
                            .try_intern(self.pools.style_of(reg.style_id()).clone())
                            .unwrap_or(StyleId::DEFAULT);
                        style_cache[sid_idx] = Some(interned);
                        interned
                    };
                    store.set_cell(rid, cid, val, None, style_id);
                }
            }

            // Restore any preserved cell extras (rich_text, checkbox) on live cells.
            for (&(rid, cid), extra) in &sc.baseline.extras {
                if store.rows.contains(rid) && store.cols.contains(cid) {
                    if let Some(runs) = &extra.rich_text {
                        store.set_rich_text(rid, cid, Some(runs.clone()));
                    }
                    if extra.checkbox {
                        store.set_checkbox(rid, cid, true);
                    }
                }
            }

            for (&(rid, cid), reg) in &sc.comments {
                if reg.value.is_some() && store.rows.contains(rid) && store.cols.contains(cid) {
                    store.set_comment(rid, cid, reg.value.clone());
                }
            }

            let first = RecordKey::Hyperlink(CellCoord::new(sc.id, RowId(0), ColId(0)));
            let last = RecordKey::Hyperlink(CellCoord::new(sc.id, RowId(u64::MAX), ColId(u64::MAX)));
            for (key, reg) in self.records.range(first..=last) {
                let (RecordKey::Hyperlink(at), Some(Record::Hyperlink(link))) = (key, &reg.value)
                else {
                    continue;
                };
                if store.rows.contains(at.row) && store.cols.contains(at.col) {
                    store.set_hyperlink(at.row, at.col, Some(link.clone()));
                }
            }

            // Resolve active merged regions deterministically: newer HLC wins on overlap!
            let mut candidate_merges: Vec<(Hlc, MergedRegion, VisualRect)> = Vec::new();
            for (&mkey, reg) in &sc.merges {
                if !reg.value {
                    continue;
                }
                let region = MergedRegion::from(mkey);
                if let Some(rect) = region.resolve_visual(&store.rows, &store.cols) {
                    if !rect.is_single_cell() {
                        candidate_merges.push((reg.hlc, region, rect));
                    }
                }
            }
            // Highest HLC first; tie-break deterministically by visual coordinates.
            candidate_merges.sort_by(|a, b| {
                b.0.cmp(&a.0).then_with(|| {
                    (
                        a.2.top_row,
                        a.2.left_col,
                        a.2.bottom_row,
                        a.2.right_col,
                    )
                        .cmp(&(
                            b.2.top_row,
                            b.2.left_col,
                            b.2.bottom_row,
                            b.2.right_col,
                        ))
                })
            });
            let mut accepted: Vec<(MergedRegion, VisualRect)> = Vec::new();
            for (_, region, rect) in candidate_merges {
                if !accepted.iter().any(|(_, prev)| prev.intersects(rect)) {
                    accepted.push((region, rect));
                }
            }
            accepted.sort_by_key(|&(_, rect)| {
                (rect.top_row, rect.left_col, rect.bottom_row, rect.right_col)
            });
            store.merges = accepted.into_iter().map(|(m, _)| m).collect();

            let _ = wb.push_sheet(store);
        }

        // Ensure at least one visible sheet if workbook was completely uninitialized.
        if wb.sheets.is_empty() {
            return Workbook::new();
        }
        project_rules(&self.records, &self.sheets, &mut wb);
        if !wb.sheets.iter().any(|s| s.visible == SheetVisibility::Visible) {
            wb.sheets[0].visible = SheetVisibility::Visible;
        }

        // Deterministically set `active_sheet` (preserving baseline `active_sheet` if still live & visible).
        if wb
            .sheet(self.wb_baseline.active_sheet)
            .is_some_and(|s| s.visible == SheetVisibility::Visible)
        {
            wb.active_sheet = self.wb_baseline.active_sheet;
        } else if let Some(first_vis) = wb
            .sheets
            .iter()
            .find(|s| s.visible == SheetVisibility::Visible)
        {
            wb.active_sheet = first_vis.id;
        } else {
            wb.active_sheet = wb.sheets[0].id;
        }

        wb
    }
}

/// Projects `sc.baseline.tables` onto `sc`'s live `(FracKey, Id)` row and column bounds so
/// rows/columns inserted inside a table remain inside the table even after an original boundary
/// row or column has been tombstoned.
fn project_sheet_tables(
    sc: &SheetCrdt,
    live_rows: &[&AxisEntry<RowId>],
    live_cols: &[&AxisEntry<ColId>],
) -> Vec<TableDef> {
    sc.baseline
        .tables
        .iter()
        .filter_map(|tbl| {
            let mut proj = tbl.clone();
            if let (Some(start_r), Some(end_r)) = (
                sc.rows.get(&tbl.range.start_row),
                sc.rows.get(&tbl.range.end_row),
            ) {
                if tbl.header_row_count > 0 && !start_r.alive.value {
                    return None;
                }
                let (lo_r, hi_r) =
                    if start_r.pos.value.cmp_with_id(start_r.id, &end_r.pos.value, end_r.id)
                        != std::cmp::Ordering::Greater
                    {
                        (start_r, end_r)
                    } else {
                        (end_r, start_r)
                    };
                let mut first_r: Option<RowId> = None;
                let mut last_r: Option<RowId> = None;
                for r_entry in live_rows {
                    let ge_lo = r_entry
                        .pos
                        .value
                        .cmp_with_id(r_entry.id, &lo_r.pos.value, lo_r.id)
                        != std::cmp::Ordering::Less;
                    let le_hi = r_entry
                        .pos
                        .value
                        .cmp_with_id(r_entry.id, &hi_r.pos.value, hi_r.id)
                        != std::cmp::Ordering::Greater;
                    if ge_lo && le_hi {
                        if first_r.is_none() {
                            first_r = Some(r_entry.id);
                        }
                        last_r = Some(r_entry.id);
                    }
                }
                let (new_start_r, new_end_r) = (first_r?, last_r?);
                proj.range.start_row = new_start_r;
                proj.range.end_row = new_end_r;
                if tbl.totals_row_count > 0 && !end_r.alive.value {
                    proj.totals_row_count = 0;
                }
            }

            if let (Some(start_c), Some(end_c)) = (
                sc.cols.get(&tbl.range.start_col),
                sc.cols.get(&tbl.range.end_col),
            ) {
                let (lo_c, hi_c) =
                    if start_c.pos.value.cmp_with_id(start_c.id, &end_c.pos.value, end_c.id)
                        != std::cmp::Ordering::Greater
                    {
                        (start_c, end_c)
                    } else {
                        (end_c, start_c)
                    };
                let mut first_c: Option<ColId> = None;
                let mut last_c: Option<ColId> = None;
                for c_entry in live_cols {
                    let ge_lo = c_entry
                        .pos
                        .value
                        .cmp_with_id(c_entry.id, &lo_c.pos.value, lo_c.id)
                        != std::cmp::Ordering::Less;
                    let le_hi = c_entry
                        .pos
                        .value
                        .cmp_with_id(c_entry.id, &hi_c.pos.value, hi_c.id)
                        != std::cmp::Ordering::Greater;
                    if ge_lo && le_hi {
                        if first_c.is_none() {
                            first_c = Some(c_entry.id);
                        }
                        last_c = Some(c_entry.id);
                    }
                }
                let (new_start_c, new_end_c) = (first_c?, last_c?);
                proj.range.start_col = new_start_c;
                proj.range.end_col = new_end_c;
                proj.columns
                    .retain(|c| sc.cols.get(&c.col).is_some_and(|e| e.alive.value));
            }

            Some(proj)
        })
        .collect()
}

/// Deterministic unique sheet name resolver (truncating safely to 31 UTF-16 code units)
/// so concurrent creation/renaming of two sheets with the same name never panics or diverges.
fn resolve_unique_sheet_name(raw_name: &str, id: SheetId, existing: &[String]) -> String {
    let base = sanitize_sheet_name(raw_name, id);
    if !existing
        .iter()
        .any(|prev| excel_names_eq_ignore_case(prev, &base))
    {
        return base;
    }
    let mut suffix_num = 2u32;
    loop {
        let suffix = format!(" ({suffix_num})");
        let suffix_u16 = suffix.encode_utf16().count();
        let max_base_u16 = MAX_SHEET_NAME_CHARS.saturating_sub(suffix_u16);
        let trimmed_base = truncate_utf16(&base, max_base_u16);
        let mut candidate = format!("{trimmed_base}{suffix}");
        if candidate.starts_with('\'') || candidate.ends_with('\'') {
            candidate = candidate.trim_matches('\'').to_owned();
        }
        if validate_sheet_name(&candidate).is_ok()
            && !existing
                .iter()
                .any(|prev| excel_names_eq_ignore_case(prev, &candidate))
        {
            return candidate;
        }
        suffix_num += 1;
    }
}

fn sanitize_sheet_name(raw: &str, id: SheetId) -> String {
    if validate_sheet_name(raw).is_ok() {
        return raw.to_owned();
    }
    let filtered: String = raw
        .chars()
        .filter(|&ch| !ch.is_control() && !matches!(ch, ':' | '\\' | '/' | '?' | '*' | '[' | ']'))
        .collect();
    let trimmed = filtered.trim_matches('\'');
    let truncated = truncate_utf16(trimmed, MAX_SHEET_NAME_CHARS);
    let clean = truncated.trim_matches('\'');
    if !clean.is_empty() && validate_sheet_name(clean).is_ok() {
        clean.to_owned()
    } else {
        format!("Sheet{}", (id.0 as u32) + 1)
    }
}

fn truncate_utf16(s: &str, max_units: usize) -> String {
    let mut used = 0usize;
    let mut out = String::new();
    for ch in s.chars() {
        let len16 = ch.len_utf16();
        if used + len16 > max_units {
            break;
        }
        used += len16;
        out.push(ch);
    }
    out
}

/// Pure-`std` 2D Spreadsheet CRDT Replica with HLC LWW registers, fractional indexing
/// with window rebalancing, tombstones, `RSOP v1` sync, per-peer undo/redo, and time-travel.
#[derive(Clone)]
pub struct CollabReplica {
    peer_id: u32,
    clock: HlcClock,
    local_op_seq: u64,
    next_axis_seq_by_peer32: HashMap<u32, u64>,
    state: Arc<CrdtCoreState>,
    compacted_base: Option<Arc<InternalCompactedBase>>,
    compacted_watermark: StateVector,
    bootstrap_watermark: StateVector,
    bootstrap_overwritten: BTreeMap<OpId, CrdtOp>,
    oplog: Vec<CrdtOp>,
    state_vector: StateVector,
    undo_mgr: PeerUndoManager,
    bootstrapped: bool,
    wb_canonicalized: bool,
    projection_deferrals: u32,
    projection_stale: bool,
    projection_epoch: u64,
    incremental_rule_epoch: u64,
    chunk_reassembler: AttachmentChunkReassembler,
}

impl CollabReplica {
    /// Creates a new replica for `peer_id`.
    pub fn new(peer_id: u32) -> Self {
        Self {
            peer_id,
            clock: HlcClock::new(peer_id),
            local_op_seq: 0,
            next_axis_seq_by_peer32: HashMap::new(),
            state: Arc::new(CrdtCoreState::default()),
            compacted_base: None,
            compacted_watermark: StateVector::new(),
            bootstrap_watermark: StateVector::new(),
            bootstrap_overwritten: BTreeMap::new(),
            oplog: Vec::new(),
            state_vector: StateVector::new(),
            undo_mgr: PeerUndoManager::new(peer_id),
            bootstrapped: false,
            wb_canonicalized: false,
            projection_deferrals: 0,
            projection_stale: false,
            projection_epoch: 0,
            incremental_rule_epoch: 0,
            chunk_reassembler: AttachmentChunkReassembler::default(),
        }
    }

    /// Accepts changes however far ahead of the local clock they are.
    #[must_use]
    pub fn without_drift_limit(mut self) -> Self {
        self.clock.set_max_drift_ms(u64::MAX);
        self
    }

    /// Disables the future clock drift ceiling in place on an existing replica.
    #[inline]
    pub fn disable_drift_limit(&mut self) {
        self.clock.set_max_drift_ms(u64::MAX);
    }

    /// Maximum tolerated future physical clock drift in milliseconds (`u64::MAX` when unbounded).
    #[inline]
    pub const fn max_drift_ms(&self) -> u64 {
        self.clock.max_drift_ms()
    }

    #[inline]
    pub const fn peer_id(&self) -> u32 {
        self.peer_id
    }

    /// Current Hybrid Logical Clock timestamp of this replica.
    #[inline]
    pub const fn current_hlc(&self) -> Hlc {
        self.clock.current()
    }

    /// Configures the maximum tolerated future physical clock drift (default `300,000` ms = 5 min).
    pub fn set_max_clock_drift_ms(&mut self, max_drift_ms: u64) {
        self.clock.set_max_drift_ms(max_drift_ms);
    }

    /// Number of uncompacted operations currently held in the in-memory `RSOP` op-log.
    #[inline]
    pub fn oplog_len(&self) -> usize {
        self.oplog.len()
    }

    /// Read-only slice of uncompacted operations in the in-memory `RSOP` op-log.
    #[inline]
    pub fn oplog(&self) -> &[CrdtOp] {
        &self.oplog
    }

    /// Immutable access to this replica's [`PeerUndoManager`].
    #[inline]
    pub const fn undo_manager(&self) -> &PeerUndoManager {
        &self.undo_mgr
    }

    /// Returns `true` when `coord` holds a non-empty winning value or formula in CRDT state.
    pub fn cell_has_content(&self, coord: CellCoord) -> bool {
        self.state
            .get_cell(coord)
            .is_some_and(|reg| !reg.is_content_empty())
    }

    /// Monotonic counter incremented whenever a winning non-cell rule or filter operation
    /// (`SetRecord` / `SetAutoFilter`) is applied incrementally without full rematerialization.
    #[inline]
    pub const fn incremental_rule_epoch(&self) -> u64 {
        self.incremental_rule_epoch
    }

    /// Returns the winning formula source string (e.g. `"=SUM(A1:A5)"`) stored on `coord`, if any.
    pub fn cell_formula(&self, coord: CellCoord) -> Option<&str> {
        let reg = self.state.get_cell(coord)?;
        let fid = reg.content_formula()?;
        Some(self.state.pools.str_of(fid))
    }

    /// Returns `true` when `coord` holds a legacy single-cell CSE array formula (`<f t="array">`).
    pub fn cell_is_cse_array(&self, coord: CellCoord) -> bool {
        self.state
            .get_cell(coord)
            .is_some_and(CompactCellReg::content_is_cse_array)
    }

    /// Returns the replicated workbook-wide default cell style (`cellXfs[0]` / Normal font), if set.
    pub fn default_style(&self) -> Option<&CellStyle> {
        self.state.default_style.value.as_ref()
    }

    /// Synchronizes preserved OPC `UnknownPartsStore` (such as internal round-trip `<sheetProtection>`
    /// sidecar entries updated during `duplicate_sheet` or `clear_unsupported_content`) onto this
    /// replica's baseline so subsequent `materialize_workbook` projections preserve them.
    pub fn sync_baseline_unknown_parts(&mut self, unknown_parts: UnknownPartsStore) {
        Arc::make_mut(&mut self.state).wb_baseline.unknown_parts = unknown_parts;
    }

    /// Re-attaches local workbook media and per-sheet drawings onto this replica's baseline after
    /// an RSSN v2 snapshot round-trip (e.g. `set_collab_peer_id`), preserving them across edits.
    pub fn restore_local_media_and_drawings(
        &mut self,
        wb: &mut Workbook,
        media: rspreadsheet_model::MediaStore,
        drawings: &[(SheetId, Vec<rspreadsheet_model::SheetDrawing>)],
    ) {
        let state = Arc::make_mut(&mut self.state);
        state.wb_baseline.media = media.clone();
        wb.media = media;
        for (sid, list) in drawings {
            if let Some(sc) = state.sheets.get_mut(sid) {
                sc.baseline.drawings = list.clone();
            }
            if let Some(sh) = wb.sheet_mut(*sid) {
                sh.drawings = list.clone();
            }
        }
    }

    /// Returns the current fractional position key of a live or tombstoned row on `sheet`.
    pub fn row_frackey(&self, sheet: SheetId, row: RowId) -> Option<&FracKey> {
        self.state
            .sheets
            .get(&sheet)
            .and_then(|s| s.rows.get(&row))
            .map(|e| &e.pos.value)
    }

    /// Returns the current fractional position key of a live or tombstoned column on `sheet`.
    pub fn col_frackey(&self, sheet: SheetId, col: ColId) -> Option<&FracKey> {
        self.state
            .sheets
            .get(&sheet)
            .and_then(|s| s.cols.get(&col))
            .map(|e| &e.pos.value)
    }

    /// Initializes deterministic CRDT state from an existing [`Workbook`] (`BOOTSTRAP_PEER_ID = 0`).
    ///
    /// Two replicas calling `bootstrap_from_workbook` on equal initial workbooks produce identical
    /// baseline operation IDs and `StateVector`s so subsequent delta exchanges transmit only edits.
    pub fn bootstrap_from_workbook(&mut self, wb: &Workbook, now_ms: u64) {
        self.local_op_seq = 0;
        self.next_axis_seq_by_peer32.clear();
        self.compacted_base = None;
        self.compacted_watermark = StateVector::new();
        self.bootstrap_watermark = StateVector::new();
        self.bootstrap_overwritten.clear();
        self.oplog.clear();
        self.state_vector = StateVector::new();
        self.undo_mgr.clear();
        self.bootstrapped = true;
        self.wb_canonicalized = true;

        let mut core = CrdtCoreState {
            wb_baseline: WorkbookBaseline {
                active_sheet: wb.active_sheet,
                date_system_1904: wb.date_system_1904,
                unknown_parts: wb.unknown_parts.clone(),
                media: wb.media.clone(),
            },
            ..Default::default()
        };

        let mut boot_seq = 0u64;
        let boot_hlc = Hlc::BOOTSTRAP;
        let sheet_keys = FracKey::between_n(None, None, wb.sheets.len());
        let mut ignored = BTreeSet::new();

        // Map local `Workbook` style/string IDs to `core.pools` indices once per unique entry.
        let mut style_id_map: Vec<Option<u32>> = vec![Some(0)];
        let mut str_id_map: Vec<Option<u32>> = Vec::new();
        let mut records: Vec<(RecordKey, Record)> = Vec::new();

        for (sheet_store, s_key) in wb.sheets.iter().zip(sheet_keys) {
            boot_seq += 1;
            core.apply_op(
                &CrdtOp {
                    id: OpId::new(BOOTSTRAP_PEER_ID, boot_seq),
                    hlc: boot_hlc,
                    payload: OpPayload::UpsertSheet {
                        sheet: sheet_store.id,
                        name: sheet_store.name.clone(),
                        pos: s_key,
                        visible: sheet_store.visible,
                        tab_color_argb: sheet_store.tab_color_argb,
                    },
                },
                &mut ignored,
            );

            // Capture preserved worksheet baseline metadata & extras.
            if let Some(sc) = core.sheets.get_mut(&sheet_store.id) {
                sc.baseline = SheetBaselineMeta {
                    default_row_px: sheet_store.rows.default_size_px(),
                    default_col_px: sheet_store.cols.default_size_px(),
                    tables: sheet_store.tables.clone(),
                    drawings: sheet_store.drawings.clone(),
                    page_setup: sheet_store.page_setup.clone(),
                    raw_ext_lst: sheet_store.raw_ext_lst.clone(),
                    extras: BTreeMap::new(),
                    data_bar_exts: sheet_store
                        .data_bar_exts
                        .iter()
                        .map(|(&rid, ext)| (rid, ext.clone()))
                        .collect(),
                };
            }

            let row_ids = sheet_store.rows.as_slice();
            let row_keys = FracKey::between_n(None, None, row_ids.len());
            if let Some(sc) = core.sheets.get_mut(&sheet_store.id) {
                for (&rid, r_key) in row_ids.iter().zip(row_keys) {
                    self.observe_axis_id(rid);
                    let metric = sheet_store.rows.metric_of(rid);
                    boot_seq += 1;
                    let oid = OpId::new(BOOTSTRAP_PEER_ID, boot_seq);
                    sc.rows.insert(
                        rid,
                        AxisEntry {
                            id: rid,
                            pos: LwwReg::new(r_key, boot_hlc, oid),
                            alive: LwwReg::new(true, boot_hlc, oid),
                            metric: LwwReg::new(metric, boot_hlc, oid),
                        },
                    );
                }

                let col_ids = sheet_store.cols.as_slice();
                let col_keys = FracKey::between_n(None, None, col_ids.len());
                for (&cid, c_key) in col_ids.iter().zip(col_keys) {
                    self.observe_axis_id(cid);
                    let metric = sheet_store.cols.metric_of(cid);
                    boot_seq += 1;
                    let oid = OpId::new(BOOTSTRAP_PEER_ID, boot_seq);
                    sc.cols.insert(
                        cid,
                        AxisEntry {
                            id: cid,
                            pos: LwwReg::new(c_key, boot_hlc, oid),
                            alive: LwwReg::new(true, boot_hlc, oid),
                            metric: LwwReg::new(metric, boot_hlc, oid),
                        },
                    );
                }
            }

            for &(region, _) in &sheet_store.active_merges() {
                boot_seq += 1;
                core.apply_op(
                    &CrdtOp {
                        id: OpId::new(BOOTSTRAP_PEER_ID, boot_seq),
                        hlc: boot_hlc,
                        payload: OpPayload::SetMergeAlive {
                            sheet: sheet_store.id,
                            region,
                            alive: true,
                        },
                    },
                    &mut ignored,
                );
            }

            let freeze = FreezePanes {
                rows: sheet_store.frozen_rows,
                cols: sheet_store.frozen_cols,
            };
            let mut view_payloads = Vec::new();
            if freeze != FreezePanes::default() {
                view_payloads.push(OpPayload::SetSheetFreeze {
                    sheet: sheet_store.id,
                    freeze,
                });
            }
            if sheet_store.auto_filter.is_some() {
                view_payloads.push(OpPayload::SetAutoFilter {
                    sheet: sheet_store.id,
                    filter: sheet_store.auto_filter.clone(),
                });
            }
            for payload in view_payloads {
                boot_seq += 1;
                core.apply_op(
                    &CrdtOp {
                        id: OpId::new(BOOTSTRAP_PEER_ID, boot_seq),
                        hlc: boot_hlc,
                        payload,
                    },
                    &mut ignored,
                );
            }

            let mut cur_rid: Option<RowId> = None;
            let mut cur_row_vec: Vec<(ColId, CompactCellReg)> = Vec::new();
            let flush_row = |cells: &mut BTreeMap<(SheetId, RowId), Vec<(ColId, CompactCellReg)>>,
                             sid: SheetId,
                             rid_opt: &mut Option<RowId>,
                             vec: &mut Vec<(ColId, CompactCellReg)>| {
                if let Some(prev_rid) = rid_opt.take() {
                    if !vec.is_empty() {
                        let mut taken = std::mem::take(vec);
                        taken.sort_unstable_by_key(|&(c, _)| c);
                        match cells.entry((sid, prev_rid)) {
                            std::collections::btree_map::Entry::Vacant(e) => {
                                taken.shrink_to_fit();
                                e.insert(taken);
                            }
                            std::collections::btree_map::Entry::Occupied(mut e) => {
                                let dst = e.get_mut();
                                dst.extend(taken);
                                dst.sort_unstable_by_key(|&(c, _)| c);
                            }
                        }
                    }
                }
            };

            sheet_store.for_each_populated_cell(|_, _, rid, cid, cell_view| {
                if cur_rid != Some(rid) {
                    flush_row(&mut core.cells, sheet_store.id, &mut cur_rid, &mut cur_row_vec);
                    cur_rid = Some(rid);
                }

                let (compact_val, content_seq) = if !cell_view.value.is_empty() {
                    boot_seq += 1;
                    let cv = match cell_view.value {
                        CellValue::Empty => CompactValue::Empty,
                        CellValue::Number(n) => {
                            if !n.is_finite() {
                                CompactValue::Error(CellError::Num)
                            } else if n == 0.0 {
                                CompactValue::NumberBits(0.0f64.to_bits())
                            } else {
                                CompactValue::NumberBits(n.to_bits())
                            }
                        }
                        CellValue::Bool(b) => CompactValue::Bool(b),
                        CellValue::Error(e) => CompactValue::Error(e),
                        CellValue::Text(sid) => {
                            let sidx = sid.0 as usize;
                            if sidx >= str_id_map.len() {
                                str_id_map.resize(sidx + 1, None);
                            }
                            let pool_id = match str_id_map[sidx] {
                                Some(id) => id,
                                None => {
                                    let id = core.pools.intern_arc_str(wb.strings.get_arc(sid));
                                    str_id_map[sidx] = Some(id);
                                    id
                                }
                            };
                            CompactValue::Text(pool_id)
                        }
                    };
                    (cv, boot_seq)
                } else {
                    (CompactValue::Empty, 0)
                };

                let (pool_style_id, style_seq) = if !cell_view.style.is_default() {
                    boot_seq += 1;
                    let st_idx = cell_view.style.0 as usize;
                    if st_idx >= style_id_map.len() {
                        style_id_map.resize(st_idx + 1, None);
                    }
                    let pid = match style_id_map[st_idx] {
                        Some(id) => id,
                        None => {
                            let id = core.pools.intern_style(wb.styles.get(cell_view.style));
                            style_id_map[st_idx] = Some(id);
                            id
                        }
                    };
                    (pid, boot_seq)
                } else {
                    (0, 0)
                };

                if content_seq > 0 || style_seq > 0 {
                    cur_row_vec.push((
                        cid,
                        CompactCellReg::from_bootstrap(
                            compact_val,
                            content_seq,
                            pool_style_id,
                            style_seq,
                        ),
                    ));
                }

                if cell_view.has_extra {
                    if let Some(extra) = sheet_store.get_extra(rid, cid) {
                        let mut extra = extra.clone();
                        let coord = CellCoord::new(sheet_store.id, rid, cid);
                        if let Some(comment) = extra.comment.take() {
                            boot_seq += 1;
                            core.apply_op(
                                &CrdtOp {
                                    id: OpId::new(BOOTSTRAP_PEER_ID, boot_seq),
                                    hlc: boot_hlc,
                                    payload: OpPayload::SetCellComment {
                                        coord,
                                        comment: Some(comment),
                                    },
                                },
                                &mut ignored,
                            );
                        }
                        if let Some(link) = extra.hyperlink.take() {
                            records.push((RecordKey::Hyperlink(coord), Record::Hyperlink(link)));
                        }
                        if !extra.is_empty() {
                            if let Some(sc) = core.sheets.get_mut(&sheet_store.id) {
                                sc.baseline.extras.insert((rid, cid), extra);
                            }
                        }
                    }
                }
            });
            flush_row(&mut core.cells, sheet_store.id, &mut cur_rid, &mut cur_row_vec);
        }

        for sheet in &wb.sheets {
            for rule in &sheet.conditional_formats {
                let key = RecordKey::ConditionalFormat(sheet.id, rule.id);
                records.push((key, Record::ConditionalFormat(rule.clone())));
            }
            for rule in &sheet.data_validations {
                let key = RecordKey::DataValidation(sheet.id, rule.id);
                records.push((key, Record::DataValidation(rule.clone())));
            }
        }
        for name in &wb.defined_names {
            let key = RecordKey::defined_name(name.scope, &name.name);
            records.push((key, Record::DefinedName(name.clone())));
        }
        for (key, record) in records {
            // All rows and columns of `wb` are registered above.
            let record = Some(anchor_record(wb, &key, record, &mut UsedAxes::new()));
            boot_seq += 1;
            core.apply_op(
                &CrdtOp {
                    id: OpId::new(BOOTSTRAP_PEER_ID, boot_seq),
                    hlc: boot_hlc,
                    payload: OpPayload::SetRecord { key, record },
                },
                &mut ignored,
            );
        }

        if boot_seq > 0 {
            self.state_vector.peers.insert(
                BOOTSTRAP_PEER_ID,
                crate::oplog::PeerProgress {
                    contiguous_seq: boot_seq,
                    out_of_order: BTreeSet::new(),
                },
            );
            self.bootstrap_watermark = self.state_vector.clone();
        }
        self.state = Arc::new(core);

        if self.peer_id == BOOTSTRAP_PEER_ID {
            self.local_op_seq = boot_seq;
        }
        let _ = self.clock.observe_unbounded(boot_hlc, now_ms);
    }

    /// Deterministically seeds formula source strings into the CRDT state right after
    /// [`Self::bootstrap_from_workbook`] without triggering a redundant full `Workbook` clone.
    pub fn seed_bootstrap_formula_ops(
        &mut self,
        ops: Vec<CrdtOp>,
        now_ms: u64,
    ) -> Result<(), CollabError> {
        if ops.is_empty() {
            return Ok(());
        }
        let mut dirty = BTreeSet::new();
        let has_boot = !self.bootstrap_watermark.is_empty();
        let state = Arc::make_mut(&mut self.state);
        for op in ops {
            let _ = self.clock.observe(op.hlc, now_ms)?;
            if !self.state_vector.mark_seen(op.id) {
                continue;
            }
            if op.id.peer_id == self.peer_id && op.id.seq > self.local_op_seq {
                self.local_op_seq = op.id.seq;
            }
            let cow = has_boot.then_some(&mut self.bootstrap_overwritten);
            state.apply_op_with_boot_cow(&op, &mut dirty, cow);
            self.oplog.push(op);
        }
        Ok(())
    }

    /// Opens a grouped transaction on the local [`PeerUndoManager`].
    #[inline]
    pub fn begin_transaction(&mut self) {
        self.undo_mgr.begin_transaction();
    }

    /// Commits the current grouped transaction on the local [`PeerUndoManager`].
    #[inline]
    pub fn commit_transaction(&mut self) {
        self.undo_mgr.commit_transaction();
    }

    /// Applies a [`LocalMutation`] at `now_ms`, updates `wb`, records per-peer undo metadata,
    /// and returns all dirty [`CellCoord`]s.
    pub fn apply_local_mutation(
        &mut self,
        wb: &mut Workbook,
        mut_cmd: LocalMutation,
        now_ms: u64,
    ) -> Vec<CellCoord> {
        self.try_apply_local_mutation(wb, mut_cmd, now_ms)
            .unwrap_or_default()
    }

    /// Fallible variant of [`Self::apply_local_mutation`] returning [`CollabError`] when a local
    /// constraint (e.g. invalid Excel sheet name, overlapping merge, or Excel row/col limit) fails.
    pub fn try_apply_local_mutation(
        &mut self,
        wb: &mut Workbook,
        mut_cmd: LocalMutation,
        now_ms: u64,
    ) -> Result<Vec<CellCoord>, CollabError> {
        if !self.bootstrapped && self.state.sheets.is_empty() && !wb.sheets.is_empty() {
            self.bootstrap_from_workbook(wb, now_ms);
        }

        // Check whether this local mutation can update `wb` in-place in O(1)/O(rows).
        let fast_patch = self.plan_fast_wb_patch(wb, &mut_cmd);

        let mut dirty = BTreeSet::new();
        // Group multi-op local mutations (such as `InsertRows` + automatic `rebalance_window`)
        // atomically inside one undo step even if the caller didn't open an explicit transaction.
        self.undo_mgr.begin_transaction();
        let ops_before = self.oplog.len();
        let res = self.execute_local_mutation(wb, mut_cmd, now_ms, &mut dirty);
        self.undo_mgr.commit_transaction();
        res?;

        if self.projection_stale
            || !self.try_apply_fast_wb_patch(wb, fast_patch, &self.oplog[ops_before..])
        {
            self.projection_stale = true;
            if self.projection_deferrals == 0 {
                self.project_if_stale(wb);
            }
        }
        Ok(dirty.into_iter().collect())
    }

    /// Starts postponing full projections of the CRDT state into `wb`, so a bulk edit rebuilds the
    /// workbook once in [`Self::flush_projection`] instead of once per cell. Until then `wb` keeps
    /// its row/column IDs but may hold stale cell contents. Calls nest.
    pub fn defer_projection(&mut self) {
        self.projection_deferrals += 1;
    }

    /// Ends the innermost [`Self::defer_projection`] and brings `wb` in line with the CRDT state.
    pub fn flush_projection(&mut self, wb: &mut Workbook) {
        self.projection_deferrals = self.projection_deferrals.saturating_sub(1);
        self.project_if_stale(wb);
    }

    /// Shows in `wb` what was changed since [`Self::defer_projection`].
    pub fn project_if_stale(&mut self, wb: &mut Workbook) {
        if std::mem::take(&mut self.projection_stale) {
            *wb = self.state.materialize_workbook();
            self.wb_canonicalized = true;
            self.projection_epoch += 1;
        }
    }

    /// Changes whenever a local edit rebuilt the whole workbook, which drops formula handles and
    /// blank rows that are not part of the shared state.
    #[must_use]
    pub const fn projection_epoch(&self) -> u64 {
        self.projection_epoch
    }

    /// Highest row and column positions on `sheet`, counting deleted ones.
    #[must_use]
    pub fn last_axis_keys(&self, sheet: SheetId) -> (Option<&FracKey>, Option<&FracKey>) {
        self.state.sheets.get(&sheet).map_or((None, None), |s| {
            (
                s.rows.values().map(|e| &e.pos.value).max(),
                s.cols.values().map(|e| &e.pos.value).max(),
            )
        })
    }

    fn execute_local_mutation(
        &mut self,
        wb: &Workbook,
        mut_cmd: LocalMutation,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        match mut_cmd {
            LocalMutation::SetCell {
                sheet,
                row,
                col,
                value,
                formula,
            } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                self.ensure_local_axes_registered(wb, sheet, Some(row), Some(col), now_ms, dirty)?;
                let coord = CellCoord::new(sheet, row, col);
                let (prev_content, prev_hlc) = self
                    .state
                    .get_cell(coord)
                    .map(|r| (r.to_cell_content(&self.state.pools), r.content_hlc()))
                    .unwrap_or_else(|| (CellContent::empty(), Hlc::ZERO));
                let next_content = CellContent {
                    value,
                    formula,
                    is_cse_array: false,
                };
                if prev_content != next_content {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetCellContent {
                            coord,
                            content: next_content.clone(),
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::CellContent {
                            coord,
                            prev: prev_content,
                            next: next_content,
                        },
                    );
                }
            }
            LocalMutation::SetCellContent {
                sheet,
                row,
                col,
                mut content,
            } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                self.ensure_local_axes_registered(wb, sheet, Some(row), Some(col), now_ms, dirty)?;
                let coord = CellCoord::new(sheet, row, col);
                let (prev_content, prev_hlc) = self
                    .state
                    .get_cell(coord)
                    .map(|r| (r.to_cell_content(&self.state.pools), r.content_hlc()))
                    .unwrap_or_else(|| (CellContent::empty(), Hlc::ZERO));
                if content.formula.is_none() {
                    content.is_cse_array = false;
                }
                if prev_content != content {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetCellContent {
                            coord,
                            content: content.clone(),
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::CellContent {
                            coord,
                            prev: prev_content,
                            next: content,
                        },
                    );
                }
            }
            LocalMutation::SetStyle {
                sheet,
                row,
                col,
                style,
            } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                self.ensure_local_axes_registered(wb, sheet, Some(row), Some(col), now_ms, dirty)?;
                let coord = CellCoord::new(sheet, row, col);
                let (prev_style, prev_hlc) = self
                    .state
                    .get_cell(coord)
                    .map(|r| (self.state.pools.style_of(r.style_id()).clone(), r.style_hlc()))
                    .unwrap_or_else(|| (CellStyle::default(), Hlc::ZERO));
                if prev_style != style {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetCellStyle {
                            coord,
                            style: style.clone(),
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::CellStyle {
                            coord,
                            prev: prev_style,
                            next: style,
                        },
                    );
                }
            }
            LocalMutation::InsertRows {
                sheet,
                at_visual_idx,
                count,
            } => {
                if count == 0 {
                    return Ok(());
                }
                self.ensure_sheet_exists(sheet)?;
                let (live_len, mut left_key, mut right_key, tied) =
                    self.row_insert_bounds(sheet, at_visual_idx);
                let total = (live_len as u64).saturating_add(count as u64);
                if total > EXCEL_MAX_ROWS as u64 {
                    return Err(CollabError::GridBounds(
                        rspreadsheet_model::GridBoundsError::RowOutOfBounds {
                            requested: total,
                            max: EXCEL_MAX_ROWS,
                        },
                    ));
                }
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;

                // If left and right neighbors currently share the exact same FracKey (concurrent tie),
                // separate ONLY the tied cluster inside `[tie_key, next_distinct_key)` without touching
                // any neighboring untied rows.
                if tied {
                    if let Some(ref tie_key) = left_key {
                        self.resolve_row_tie_for_key(sheet, tie_key, None, now_ms, dirty)?;
                    }
                    let (_, lk, rk, _) = self.row_insert_bounds(sheet, at_visual_idx);
                    left_key = lk;
                    right_key = rk;
                }

                let new_keys =
                    FracKey::try_between_n(left_key.as_ref(), right_key.as_ref(), count as usize)?;
                let need_rebalance = new_keys.iter().any(FracKey::needs_rebalance);
                let default_px = self.sheet_default_row_px(sheet);
                let default_metric = AxisMetric::default_for(default_px);

                for key in new_keys {
                    let rid: RowId = self.mint_axis_id()?;
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::UpsertRow {
                            sheet,
                            row: rid,
                            pos: key.clone(),
                            metric: default_metric,
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        Hlc::ZERO,
                        hlc,
                        UndoTransition::RowAlive {
                            sheet,
                            row: rid,
                            prev: false,
                            next: true,
                        },
                    );
                }

                if need_rebalance {
                    self.rebalance_overlong_rows(sheet, now_ms, dirty)?;
                }
            }
            LocalMutation::InsertRowsAt { sheet, at } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let mut live = self.live_rows(sheet);
                let total = live.len() as u64 + at.len() as u64;
                if total > EXCEL_MAX_ROWS as u64 {
                    return Err(CollabError::GridBounds(
                        rspreadsheet_model::GridBoundsError::RowOutOfBounds {
                            requested: total,
                            max: EXCEL_MAX_ROWS,
                        },
                    ));
                }
                // Rows inserted at the same place by two people share a key; separate them first.
                for &row in &at {
                    let pair = (row as usize).checked_sub(1).map(|i| (live.get(i), live.get(i + 1)));
                    if let Some((Some((_, left)), Some((_, right)))) = pair {
                        if left >= right {
                            let key = left.clone();
                            self.resolve_row_tie_for_key(sheet, &key, None, now_ms, dirty)?;
                            live = self.live_rows(sheet);
                        }
                    }
                }
                let metric = AxisMetric::default_for(self.sheet_default_row_px(sheet));
                let mut need_rebalance = false;
                let mut start = 0;
                while start < at.len() {
                    let row = at[start] as usize;
                    let count = at[start..].iter().take_while(|&&a| a as usize == row).count();
                    start += count;
                    let left = row.checked_sub(1).and_then(|i| live.get(i)).map(|(_, k)| k);
                    let right = live.get(row).map(|(_, k)| k);
                    for pos in FracKey::try_between_n(left, right, count)? {
                        need_rebalance |= pos.needs_rebalance();
                        let row: RowId = self.mint_axis_id()?;
                        let hlc = self.emit_local_op(
                            now_ms,
                            OpPayload::UpsertRow {
                                sheet,
                                row,
                                pos,
                                metric,
                            },
                            dirty,
                        )?;
                        self.undo_mgr.record_local_change(
                            Hlc::ZERO,
                            hlc,
                            UndoTransition::RowAlive {
                                sheet,
                                row,
                                prev: false,
                                next: true,
                            },
                        );
                    }
                }
                if need_rebalance {
                    self.rebalance_overlong_rows(sheet, now_ms, dirty)?;
                }
            }
            LocalMutation::DeleteRows { sheet, rows } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                for rid in rows {
                    // Shrink or dissolve any active merges referencing `rid` before tombstoning `rid`.
                    self.adjust_merges_for_deleted_row(sheet, rid, now_ms, dirty)?;
                    let Some((was_alive, prev_hlc)) = self
                        .state
                        .sheets
                        .get(&sheet)
                        .and_then(|s| s.rows.get(&rid))
                        .map(|e| (e.alive.value, e.alive.hlc))
                    else {
                        continue;
                    };
                    if was_alive {
                        let hlc = self.emit_local_op(
                            now_ms,
                            OpPayload::SetRowAlive {
                                sheet,
                                row: rid,
                                alive: false,
                            },
                            dirty,
                        )?;
                        self.undo_mgr.record_local_change(
                            prev_hlc,
                            hlc,
                            UndoTransition::RowAlive {
                                sheet,
                                row: rid,
                                prev: true,
                                next: false,
                            },
                        );
                    }
                }
            }
            LocalMutation::MoveRow {
                sheet,
                row,
                target_visual_idx,
            } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let Some((is_alive, prev_pos, prev_pos_hlc)) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .and_then(|s| s.rows.get(&row))
                    .map(|e| (e.alive.value, e.pos.value.clone(), e.pos.hlc))
                else {
                    return Ok(());
                };
                if !is_alive {
                    return Ok(());
                }

                let all_live = self.live_rows(sheet);
                let Some(from_idx) = all_live.iter().position(|(id, _)| *id == row) else {
                    return Ok(());
                };
                let mut others: Vec<(RowId, FracKey)> = all_live
                    .into_iter()
                    .filter(|(id, _)| *id != row)
                    .collect();
                if others.is_empty() {
                    return Ok(());
                }
                let to = (target_visual_idx as usize).min(others.len());
                if from_idx != to {
                    self.dissolve_merges_broken_by_row_move(
                        sheet,
                        from_idx as u32,
                        to as u32,
                        now_ms,
                        dirty,
                    )?;
                    let mut after: Vec<RowId> = others.iter().map(|(id, _)| *id).collect();
                    after.insert(to, row);
                    let split = |range: &StableRange| {
                        let ends = (range.start_row, range.end_row);
                        let runs = runs_after_move(&after, ends, from_idx, to)?;
                        let part = |(start_row, end_row)| StableRange {
                            start_row,
                            end_row,
                            ..*range
                        };
                        Some(runs.into_iter().map(part).collect())
                    };
                    self.move_rule_ranges(sheet, split, now_ms, dirty)?;
                }
                if to > 0 && to < others.len() && others[to - 1].1 >= others[to].1 {
                    let tie_key = others[to - 1].1.clone();
                    self.resolve_row_tie_for_key(sheet, &tie_key, Some(row), now_ms, dirty)?;
                    others = self
                        .live_rows(sheet)
                        .into_iter()
                        .filter(|(id, _)| *id != row)
                        .collect();
                }

                let left_key = if to == 0 { None } else { Some(&others[to - 1].1) };
                let right_key = others.get(to).map(|(_, k)| k);
                let new_key = FracKey::try_between(left_key, right_key)?;
                let needs_reb = new_key.needs_rebalance();

                if new_key != prev_pos {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetRowPos {
                            sheet,
                            row,
                            pos: new_key.clone(),
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_pos_hlc,
                        hlc,
                        UndoTransition::RowPos {
                            sheet,
                            row,
                            prev: prev_pos,
                            next: new_key,
                        },
                    );
                }
                if needs_reb {
                    self.rebalance_overlong_rows(sheet, now_ms, dirty)?;
                }
            }
            LocalMutation::SetRowMetric { sheet, row, metric } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                self.ensure_local_axes_registered(wb, sheet, Some(row), None, now_ms, dirty)?;
                let default_px = self.sheet_default_row_px(sheet);
                let (prev_metric, prev_hlc) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .and_then(|s| s.rows.get(&row))
                    .map(|e| (e.metric.value, e.metric.hlc))
                    .unwrap_or_else(|| (AxisMetric::default_for(default_px), Hlc::ZERO));
                if prev_metric != metric {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetRowMetric { sheet, row, metric },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::RowMetric {
                            sheet,
                            row,
                            prev: prev_metric,
                            next: metric,
                        },
                    );
                }
            }
            LocalMutation::InsertCols {
                sheet,
                at_visual_idx,
                count,
            } => {
                if count == 0 {
                    return Ok(());
                }
                self.ensure_sheet_exists(sheet)?;
                let (live_len, mut left_key, mut right_key, tied) =
                    self.col_insert_bounds(sheet, at_visual_idx);
                let total = (live_len as u64).saturating_add(count as u64);
                if total > EXCEL_MAX_COLS as u64 {
                    return Err(CollabError::GridBounds(
                        rspreadsheet_model::GridBoundsError::ColOutOfBounds {
                            requested: total,
                            max: EXCEL_MAX_COLS,
                        },
                    ));
                }
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;

                if tied {
                    if let Some(ref tie_key) = left_key {
                        self.resolve_col_tie_for_key(sheet, tie_key, None, now_ms, dirty)?;
                    }
                    let (_, lk, rk, _) = self.col_insert_bounds(sheet, at_visual_idx);
                    left_key = lk;
                    right_key = rk;
                }

                let new_keys =
                    FracKey::try_between_n(left_key.as_ref(), right_key.as_ref(), count as usize)?;
                let need_rebalance = new_keys.iter().any(FracKey::needs_rebalance);
                let default_px = self.sheet_default_col_px(sheet);
                let default_metric = AxisMetric::default_for(default_px);

                for key in new_keys {
                    let cid: ColId = self.mint_axis_id()?;
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::UpsertCol {
                            sheet,
                            col: cid,
                            pos: key.clone(),
                            metric: default_metric,
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        Hlc::ZERO,
                        hlc,
                        UndoTransition::ColAlive {
                            sheet,
                            col: cid,
                            prev: false,
                            next: true,
                        },
                    );
                }

                if need_rebalance {
                    self.rebalance_overlong_cols(sheet, now_ms, dirty)?;
                }
            }
            LocalMutation::DeleteCols { sheet, cols } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                for cid in cols {
                    self.adjust_merges_for_deleted_col(sheet, cid, now_ms, dirty)?;
                    let Some((was_alive, prev_hlc)) = self
                        .state
                        .sheets
                        .get(&sheet)
                        .and_then(|s| s.cols.get(&cid))
                        .map(|e| (e.alive.value, e.alive.hlc))
                    else {
                        continue;
                    };
                    if was_alive {
                        let hlc = self.emit_local_op(
                            now_ms,
                            OpPayload::SetColAlive {
                                sheet,
                                col: cid,
                                alive: false,
                            },
                            dirty,
                        )?;
                        self.undo_mgr.record_local_change(
                            prev_hlc,
                            hlc,
                            UndoTransition::ColAlive {
                                sheet,
                                col: cid,
                                prev: true,
                                next: false,
                            },
                        );
                    }
                }
            }
            LocalMutation::MoveCol {
                sheet,
                col,
                target_visual_idx,
            } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let Some((is_alive, prev_pos, prev_pos_hlc)) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .and_then(|s| s.cols.get(&col))
                    .map(|e| (e.alive.value, e.pos.value.clone(), e.pos.hlc))
                else {
                    return Ok(());
                };
                if !is_alive {
                    return Ok(());
                }

                let all_live = self.live_cols(sheet);
                let Some(from_idx) = all_live.iter().position(|(id, _)| *id == col) else {
                    return Ok(());
                };
                let mut others: Vec<(ColId, FracKey)> = all_live
                    .into_iter()
                    .filter(|(id, _)| *id != col)
                    .collect();
                if others.is_empty() {
                    return Ok(());
                }
                let to = (target_visual_idx as usize).min(others.len());
                if from_idx != to {
                    self.dissolve_merges_broken_by_col_move(
                        sheet,
                        from_idx as u32,
                        to as u32,
                        now_ms,
                        dirty,
                    )?;
                    let mut after: Vec<ColId> = others.iter().map(|(id, _)| *id).collect();
                    after.insert(to, col);
                    let split = |range: &StableRange| {
                        let ends = (range.start_col, range.end_col);
                        let runs = runs_after_move(&after, ends, from_idx, to)?;
                        let part = |(start_col, end_col)| StableRange {
                            start_col,
                            end_col,
                            ..*range
                        };
                        Some(runs.into_iter().map(part).collect())
                    };
                    self.move_rule_ranges(sheet, split, now_ms, dirty)?;
                }
                if to > 0 && to < others.len() && others[to - 1].1 >= others[to].1 {
                    let tie_key = others[to - 1].1.clone();
                    self.resolve_col_tie_for_key(sheet, &tie_key, Some(col), now_ms, dirty)?;
                    others = self
                        .live_cols(sheet)
                        .into_iter()
                        .filter(|(id, _)| *id != col)
                        .collect();
                }

                let left_key = if to == 0 { None } else { Some(&others[to - 1].1) };
                let right_key = others.get(to).map(|(_, k)| k);
                let new_key = FracKey::try_between(left_key, right_key)?;
                let needs_reb = new_key.needs_rebalance();

                if new_key != prev_pos {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetColPos {
                            sheet,
                            col,
                            pos: new_key.clone(),
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_pos_hlc,
                        hlc,
                        UndoTransition::ColPos {
                            sheet,
                            col,
                            prev: prev_pos,
                            next: new_key,
                        },
                    );
                }
                if needs_reb {
                    self.rebalance_overlong_cols(sheet, now_ms, dirty)?;
                }
            }
            LocalMutation::SetColMetric { sheet, col, metric } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                self.ensure_local_axes_registered(wb, sheet, None, Some(col), now_ms, dirty)?;
                let default_px = self.sheet_default_col_px(sheet);
                let (prev_metric, prev_hlc) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .and_then(|s| s.cols.get(&col))
                    .map(|e| (e.metric.value, e.metric.hlc))
                    .unwrap_or_else(|| (AxisMetric::default_for(default_px), Hlc::ZERO));
                if prev_metric != metric {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetColMetric { sheet, col, metric },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::ColMetric {
                            sheet,
                            col,
                            prev: prev_metric,
                            next: metric,
                        },
                    );
                }
            }
            // Freeze Panes is a view setting: like Excel, it is shared but never enters Undo history.
            LocalMutation::SetFreeze { sheet, freeze } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                if self.state.sheets.get(&sheet).map(|s| s.freeze.value) != Some(freeze) {
                    self.emit_local_op(
                        now_ms,
                        OpPayload::SetSheetFreeze { sheet, freeze },
                        dirty,
                    )?;
                }
            }
            LocalMutation::SetAutoFilter { sheet, filter } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let (prev, prev_hlc) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .map(|s| (s.auto_filter.value.clone(), s.auto_filter.hlc))
                    .unwrap_or((None, Hlc::ZERO));
                if prev != filter {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetAutoFilter {
                            sheet,
                            filter: filter.clone(),
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::AutoFilter {
                            sheet,
                            prev,
                            next: filter,
                        },
                    );
                }
            }
            LocalMutation::SetComment {
                sheet,
                row,
                col,
                comment,
            } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                self.ensure_local_axes_registered(wb, sheet, Some(row), Some(col), now_ms, dirty)?;
                let coord = CellCoord::new(sheet, row, col);
                let (prev, prev_hlc) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .and_then(|s| s.comments.get(&(row, col)))
                    .map(|r| (r.value.clone(), r.hlc))
                    .unwrap_or((None, Hlc::ZERO));
                if prev != comment {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetCellComment {
                            coord,
                            comment: comment.clone(),
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::CellComment {
                            coord,
                            prev,
                            next: comment,
                        },
                    );
                }
            }
            LocalMutation::SetRecord { key, record } => {
                if let Some(sheet) = key.sheet() {
                    self.ensure_sheet_exists(sheet)?;
                }
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let mut used = UsedAxes::new();
                let next = record.map(|record| anchor_record(wb, &key, record, &mut used));
                for (sheet, row, col) in used {
                    self.ensure_local_axes_registered(wb, sheet, row, col, now_ms, dirty)?;
                }
                self.set_record(key, next, now_ms, dirty)?;
            }
            LocalMutation::AddMerge { sheet, region } => {
                self.ensure_sheet_exists(sheet)?;
                self.ensure_local_axes_registered(
                    wb,
                    sheet,
                    Some(region.top_row),
                    Some(region.left_col),
                    now_ms,
                    dirty,
                )?;
                self.ensure_local_axes_registered(
                    wb,
                    sheet,
                    Some(region.bottom_row),
                    Some(region.right_col),
                    now_ms,
                    dirty,
                )?;
                let canonical = self.validate_and_canonicalize_merge(sheet, region)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let (prev_alive, prev_hlc) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .and_then(|s| s.merges.get(&MergeKey::from(canonical)))
                    .map(|r| (r.value, r.hlc))
                    .unwrap_or((false, Hlc::ZERO));
                if !prev_alive {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetMergeAlive {
                            sheet,
                            region: canonical,
                            alive: true,
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::MergeAlive {
                            sheet,
                            region: canonical,
                            prev: false,
                            next: true,
                        },
                    );
                }
            }
            LocalMutation::RemoveMerge { sheet, region } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let target_regions = self.find_matching_live_merges(sheet, region);
                for target in target_regions {
                    let (prev_alive, prev_hlc) = self
                        .state
                        .sheets
                        .get(&sheet)
                        .and_then(|s| s.merges.get(&MergeKey::from(target)))
                        .map(|r| (r.value, r.hlc))
                        .unwrap_or((false, Hlc::ZERO));
                    if prev_alive {
                        let hlc = self.emit_local_op(
                            now_ms,
                            OpPayload::SetMergeAlive {
                                sheet,
                                region: target,
                                alive: false,
                            },
                            dirty,
                        )?;
                        self.undo_mgr.record_local_change(
                            prev_hlc,
                            hlc,
                            UndoTransition::MergeAlive {
                                sheet,
                                region: target,
                                prev: true,
                                next: false,
                            },
                        );
                    }
                }
            }
            LocalMutation::AddSheet { name } => {
                validate_sheet_name(&name)?;
                if self
                    .state
                    .resolved_live_sheet_names()
                    .iter()
                    .any(|(_, resolved)| excel_names_eq_ignore_case(resolved, &name))
                {
                    return Err(CollabError::Workbook(WorkbookError::DuplicateSheetName(
                        name,
                    )));
                }
                let sid = self.mint_sheet_id()?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let last_key = self.live_sheets().last().map(|s| s.pos.value.clone());
                let pos = FracKey::try_between(last_key.as_ref(), None)?;
                let hlc = self.emit_local_op(
                    now_ms,
                    OpPayload::UpsertSheet {
                        sheet: sid,
                        name,
                        pos,
                        visible: SheetVisibility::Visible,
                        tab_color_argb: None,
                    },
                    dirty,
                )?;
                self.undo_mgr.record_local_change(
                    Hlc::ZERO,
                    hlc,
                    UndoTransition::SheetAlive {
                        sheet: sid,
                        prev: false,
                        next: true,
                    },
                );
            }
            LocalMutation::RenameSheet { sheet, new_name } => {
                self.ensure_sheet_exists(sheet)?;
                validate_sheet_name(&new_name)?;
                if self
                    .state
                    .resolved_live_sheet_names()
                    .iter()
                    .any(|(id, resolved)| {
                        *id != sheet && excel_names_eq_ignore_case(resolved, &new_name)
                    })
                {
                    return Err(CollabError::Workbook(WorkbookError::DuplicateSheetName(
                        new_name,
                    )));
                }
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let (prev_name, prev_hlc) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .map(|s| (s.name.value.clone(), s.name.hlc))
                    .ok_or(CollabError::Workbook(WorkbookError::SheetNotFound(sheet)))?;
                if prev_name != new_name {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetSheetName {
                            sheet,
                            name: new_name.clone(),
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::SheetName {
                            sheet,
                            prev: prev_name,
                            next: new_name,
                        },
                    );
                }
            }
            LocalMutation::RemoveSheet { sheet } => {
                self.ensure_sheet_exists(sheet)?;
                if !self.has_other_visible_live_sheet(sheet) {
                    return Err(CollabError::Workbook(
                        WorkbookError::CannotRemoveLastVisibleSheet,
                    ));
                }
                let (prev_alive, prev_hlc) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .map(|s| (s.alive.value, s.alive.hlc))
                    .unwrap_or((false, Hlc::ZERO));
                if prev_alive {
                    let hlc = self.emit_local_op(
                        now_ms,
                        OpPayload::SetSheetAlive {
                            sheet,
                            alive: false,
                        },
                        dirty,
                    )?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::SheetAlive {
                            sheet,
                            prev: true,
                            next: false,
                        },
                    );
                }
            }
            LocalMutation::CopySheetContents { from, to } => {
                self.ensure_sheet_exists(to)?;
                let source = self
                    .state
                    .sheets
                    .get(&from)
                    .cloned()
                    .ok_or(CollabError::Workbook(WorkbookError::SheetNotFound(from)))?;
                let mut ops = Vec::new();
                for row in source.rows.values().filter(|r| r.alive.value) {
                    ops.push(OpPayload::UpsertRow {
                        sheet: to,
                        row: row.id,
                        pos: row.pos.value.clone(),
                        metric: row.metric.value,
                    });
                }
                for col in source.cols.values().filter(|c| c.alive.value) {
                    ops.push(OpPayload::UpsertCol {
                        sheet: to,
                        col: col.id,
                        pos: col.pos.value.clone(),
                        metric: col.metric.value,
                    });
                }
                let lo = (from, RowId(0));
                let hi = (from, RowId(u64::MAX));
                for (&(_, row), row_vec) in self.state.cells.range(lo..=hi) {
                    for &(col, ref reg) in row_vec {
                        let coord = CellCoord::new(to, row, col);
                        if !reg.is_content_empty() {
                            ops.push(OpPayload::SetCellContent {
                                coord,
                                content: reg.to_cell_content(&self.state.pools),
                            });
                        }
                        if reg.style_id() != 0 {
                            ops.push(OpPayload::SetCellStyle {
                                coord,
                                style: self.state.pools.style_of(reg.style_id()).clone(),
                            });
                        }
                    }
                }
                for (&(row, col), comment) in &source.comments {
                    if comment.value.is_some() {
                        ops.push(OpPayload::SetCellComment {
                            coord: CellCoord::new(to, row, col),
                            comment: comment.value.clone(),
                        });
                    }
                }
                for (key, _) in source.merges.iter().filter(|(_, alive)| alive.value) {
                    ops.push(OpPayload::SetMergeAlive {
                        sheet: to,
                        region: (*key).into(),
                        alive: true,
                    });
                }
                ops.push(OpPayload::SetSheetFreeze {
                    sheet: to,
                    freeze: source.freeze.value,
                });
                ops.push(OpPayload::SetAutoFilter {
                    sheet: to,
                    filter: source.auto_filter.value.clone(),
                });
                ops.push(OpPayload::SetSheetTabColor {
                    sheet: to,
                    argb: source.tab_color_argb.value,
                });
                for (key, reg) in &self.state.records {
                    let key = match key {
                        RecordKey::ConditionalFormat(sheet, id) if *sheet == from => {
                            RecordKey::ConditionalFormat(to, *id)
                        }
                        RecordKey::DataValidation(sheet, id) if *sheet == from => {
                            RecordKey::DataValidation(to, *id)
                        }
                        RecordKey::Hyperlink(at) if at.sheet == from => {
                            RecordKey::Hyperlink(CellCoord::new(to, at.row, at.col))
                        }
                        RecordKey::DefinedName(Some(sheet), name_lower) if *sheet == from => {
                            RecordKey::DefinedName(Some(to), name_lower.clone())
                        }
                        _ => continue,
                    };
                    if let Some(mut record) = reg.value.clone() {
                        retarget_record_sheet(&mut record, from, to);
                        ops.push(OpPayload::SetRecord {
                            key,
                            record: Some(record),
                        });
                    }
                }
                ops.push(OpPayload::CopySheetBaseline { from, to });
                for op in ops {
                    self.emit_local_op(now_ms, op, dirty)?;
                }
            }
            LocalMutation::MoveSheet { sheet, target_idx } => {
                self.ensure_sheet_exists(sheet)?;
                self.heal_survivor_sheet_if_needed(now_ms, dirty)?;
                let mut order: Vec<(SheetId, FracKey)> = self
                    .live_sheets()
                    .iter()
                    .map(|s| (s.id, s.pos.value.clone()))
                    .collect();
                let Some(from) = order.iter().position(|(id, _)| *id == sheet) else {
                    return Ok(());
                };
                let moved = order.remove(from);
                let to = target_idx.min(order.len());
                if to == from {
                    return Ok(());
                }
                let left = to.checked_sub(1).map(|i| &order[i].1);
                let right = order.get(to).map(|(_, key)| key);
                let new_keys = match FracKey::try_between(left, right) {
                    Ok(key) => vec![(sheet, key)],
                    // Sheets added by two peers at once share a key: nothing fits between them.
                    Err(_) => {
                        order.insert(to, moved);
                        let keys = FracKey::try_between_n(None, None, order.len())?;
                        order.into_iter().map(|(id, _)| id).zip(keys).collect()
                    }
                };
                for (id, pos) in new_keys {
                    let (prev, prev_hlc) = self
                        .state
                        .sheets
                        .get(&id)
                        .map(|s| (s.pos.value.clone(), s.pos.hlc))
                        .ok_or(CollabError::Workbook(WorkbookError::SheetNotFound(id)))?;
                    let next = pos.clone();
                    let op = OpPayload::SetSheetPos { sheet: id, pos };
                    let hlc = self.emit_local_op(now_ms, op, dirty)?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::SheetPos {
                            sheet: id,
                            prev,
                            next,
                        },
                    );
                }
            }
            LocalMutation::SetSheetVisible { sheet, visible } => {
                self.ensure_sheet_exists(sheet)?;
                if visible != SheetVisibility::Visible && !self.has_other_visible_live_sheet(sheet)
                {
                    return Err(CollabError::Workbook(
                        WorkbookError::CannotRemoveLastVisibleSheet,
                    ));
                }
                let (prev, prev_hlc) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .map(|s| (s.visible.value, s.visible.hlc))
                    .ok_or(CollabError::Workbook(WorkbookError::SheetNotFound(sheet)))?;
                if prev != visible {
                    let op = OpPayload::SetSheetVisible { sheet, visible };
                    let hlc = self.emit_local_op(now_ms, op, dirty)?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::SheetVisible {
                            sheet,
                            prev,
                            next: visible,
                        },
                    );
                }
            }
            LocalMutation::SetSheetTabColor { sheet, argb } => {
                self.ensure_sheet_exists(sheet)?;
                let (prev, prev_hlc) = self
                    .state
                    .sheets
                    .get(&sheet)
                    .map(|s| (s.tab_color_argb.value, s.tab_color_argb.hlc))
                    .ok_or(CollabError::Workbook(WorkbookError::SheetNotFound(sheet)))?;
                if prev != argb {
                    let op = OpPayload::SetSheetTabColor { sheet, argb };
                    let hlc = self.emit_local_op(now_ms, op, dirty)?;
                    self.undo_mgr.record_local_change(
                        prev_hlc,
                        hlc,
                        UndoTransition::SheetTabColor {
                            sheet,
                            prev,
                            next: argb,
                        },
                    );
                }
            }
        }
        Ok(())
    }

    /// Applies `split`, which returns `None` for a range that stays the same, to every conditional
    /// format and data validation of `sheet`.
    fn move_rule_ranges(
        &mut self,
        sheet: SheetId,
        split: impl Fn(&StableRange) -> Option<Vec<StableRange>>,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        let mut changed = Vec::new();
        for (key, reg) in &self.state.records {
            let mut record = match &reg.value {
                Some(record) if key.sheet() == Some(sheet) => record.clone(),
                _ => continue,
            };
            let ranges = match &mut record {
                Record::ConditionalFormat(rule) => &mut rule.ranges,
                Record::DataValidation(rule) => &mut rule.ranges,
                _ => continue,
            };
            let moved: Vec<_> = ranges.iter().map(&split).collect();
            if moved.iter().any(Option::is_some) {
                *ranges = ranges
                    .iter()
                    .zip(moved)
                    .flat_map(|(range, parts)| parts.unwrap_or_else(|| vec![*range]))
                    .collect();
                changed.push((key.clone(), record));
            }
        }
        for (key, record) in changed {
            self.set_record(key, Some(record), now_ms, dirty)?;
        }
        Ok(())
    }

    fn set_record(
        &mut self,
        key: RecordKey,
        next: Option<Record>,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        let (prev, prev_hlc) = self
            .state
            .records
            .get(&key)
            .map_or((None, Hlc::ZERO), |r| (r.value.clone(), r.hlc));
        if prev != next {
            let payload = OpPayload::SetRecord {
                key: key.clone(),
                record: next.clone(),
            };
            let hlc = self.emit_local_op(now_ms, payload, dirty)?;
            self.undo_mgr
                .record_local_change(prev_hlc, hlc, UndoTransition::Record { key, prev, next });
        }
        Ok(())
    }

    /// Id for a conditional format or data validation about to be added by this peer.
    #[must_use]
    pub fn next_rule_id(&self) -> RuleId {
        let seq = self
            .local_op_seq
            .max(self.state_vector.max_seq_for_peer(self.peer_id))
            + 1;
        RuleId(u64::from(self.peer_id) << 32 | (seq & 0xFFFF_FFFF))
    }

    /// Reverts the latest local transaction for this peer, skipping any register whose current
    /// winning [`Hlc`] was modified more recently by a collaborator.
    pub fn undo(&mut self, wb: &mut Workbook, now_ms: u64) -> Vec<CellCoord> {
        let Some(mut tx) = self.undo_mgr.pop_for_undo() else {
            return Vec::new();
        };

        let pre_survivor = self.state.survivor_sheet_id();
        let oplog_start = self.oplog.len();
        let mut dirty = BTreeSet::new();
        let mut any_emitted = false;
        let mut relinks = Relinks::new();
        for rec in tx.records.iter_mut().rev() {
            let Some(expected_hlc) = rec.applied_hlc else {
                continue;
            };
            let target = rec.transition.target();
            if self.current_target_hlc(&target) != expected_hlc
                || !self.can_safely_apply_transition(&rec.transition, true, expected_hlc)
            {
                // Another peer (or newer causal op) modified this register or populated dependent cells -> DO NOT OVERWRITE!
                rec.applied_hlc = None;
                continue;
            }
            let old_prev_hlc = rec.prev_hlc;
            let payload = Self::build_transition_payload(&rec.transition, true);
            match self.emit_local_op(now_ms, payload, &mut dirty) {
                Ok(new_hlc) => {
                    relinks.insert(target, (old_prev_hlc, new_hlc));
                    rec.prev_hlc = expected_hlc;
                    rec.applied_hlc = Some(new_hlc);
                    any_emitted = true;
                }
                Err(_) => rec.applied_hlc = None,
            }
        }

        if any_emitted {
            if let Some(surv_id) = pre_survivor {
                if self
                    .state
                    .sheets
                    .get(&surv_id)
                    .is_some_and(|s| !s.alive.value)
                {
                    let _ = self.emit_local_op(
                        now_ms,
                        OpPayload::SetSheetAlive {
                            sheet: surv_id,
                            alive: true,
                        },
                        &mut dirty,
                    );
                }
            }
        }

        self.undo_mgr.relink_undo_targets(relinks);
        self.undo_mgr.push_to_redo(tx);
        if any_emitted {
            let applied_indices: Vec<usize> = (oplog_start..self.oplog.len()).collect();
            if !self.try_apply_ops_incrementally(wb, &applied_indices) {
                *wb = self.state.materialize_workbook();
                self.wb_canonicalized = true;
                self.projection_epoch += 1;
            }
        }
        dirty.into_iter().collect()
    }

    /// Re-applies the latest undone transaction for this peer, skipping any register that was
    /// modified by a collaborator since the undo occurred or whose re-application would hide
    /// newly written collaborator data or remove the last visible sheet.
    pub fn redo(&mut self, wb: &mut Workbook, now_ms: u64) -> Vec<CellCoord> {
        let Some(mut tx) = self.undo_mgr.pop_for_redo() else {
            return Vec::new();
        };

        let pre_survivor = self.state.survivor_sheet_id();
        // Pre-scan for any row/col tombstoning in this transaction blocked by newer collaborator
        // edits so side-effect merge adjustments in the same DeleteRows/DeleteCols transaction do
        // not tear merges on protected rows/columns.
        let mut sheets_with_protected_axes = BTreeSet::new();
        for rec in &tx.records {
            let Some(expected_hlc) = rec.applied_hlc else {
                continue;
            };
            match rec.transition {
                UndoTransition::RowAlive {
                    sheet,
                    next: false,
                    ..
                }
                | UndoTransition::ColAlive {
                    sheet,
                    next: false,
                    ..
                } if self.current_target_hlc(&rec.transition.target()) != expected_hlc
                    || !self.can_safely_apply_transition(&rec.transition, false, expected_hlc) =>
                {
                    sheets_with_protected_axes.insert(sheet);
                }
                _ => {}
            }
        }

        let oplog_start = self.oplog.len();
        let mut dirty = BTreeSet::new();
        let mut any_emitted = false;
        let mut relinks = Relinks::new();
        for rec in &mut tx.records {
            let Some(expected_hlc) = rec.applied_hlc else {
                continue;
            };
            if let UndoTransition::MergeAlive { sheet, .. } = rec.transition {
                if sheets_with_protected_axes.contains(&sheet) {
                    rec.applied_hlc = None;
                    continue;
                }
            }
            let target = rec.transition.target();
            if self.current_target_hlc(&target) != expected_hlc
                || !self.can_safely_apply_transition(&rec.transition, false, expected_hlc)
            {
                rec.applied_hlc = None;
                continue;
            }
            let old_prev_hlc = rec.prev_hlc;
            let payload = Self::build_transition_payload(&rec.transition, false);
            match self.emit_local_op(now_ms, payload, &mut dirty) {
                Ok(new_hlc) => {
                    relinks.insert(target, (old_prev_hlc, new_hlc));
                    rec.prev_hlc = expected_hlc;
                    rec.applied_hlc = Some(new_hlc);
                    any_emitted = true;
                }
                Err(_) => rec.applied_hlc = None,
            }
        }

        if any_emitted {
            if let Some(surv_id) = pre_survivor {
                if self
                    .state
                    .sheets
                    .get(&surv_id)
                    .is_some_and(|s| !s.alive.value)
                {
                    let _ = self.emit_local_op(
                        now_ms,
                        OpPayload::SetSheetAlive {
                            sheet: surv_id,
                            alive: true,
                        },
                        &mut dirty,
                    );
                }
            }
        }

        self.undo_mgr.relink_redo_targets(relinks);
        self.undo_mgr.push_restored_undo(tx);
        if any_emitted {
            let applied_indices: Vec<usize> = (oplog_start..self.oplog.len()).collect();
            if !self.try_apply_ops_incrementally(wb, &applied_indices) {
                *wb = self.state.materialize_workbook();
                self.wb_canonicalized = true;
                self.projection_epoch += 1;
            }
        }
        dirty.into_iter().collect()
    }

    /// Encodes this replica's current [`StateVector`] in compact `RSSV v1` binary format.
    pub fn encode_state_vector(&self) -> Vec<u8> {
        self.state_vector.encode()
    }

    /// Exports all operations missing from `remote_state_vector` as an `RSOP v1` binary delta.
    ///
    /// Even if this replica previously ran [`Self::compact_oplog`] or loaded from a compacted
    /// snapshot, missing state for older peers is synthesized cleanly with original `(OpId, Hlc)`
    /// alongside a causal compaction watermark so the receiver's [`StateVector`] never retains
    /// permanent `out_of_order` gaps for garbage-collected superseded operations.
    pub fn export_delta_since(&self, remote_state_vector: &[u8]) -> Result<Vec<u8>, CollabError> {
        let est_cells: usize = self.state.cells.values().map(Vec::len).sum();
        let mut writer = RsopStreamWriter::new_single(
            64 + self.oplog.len().saturating_mul(24)
                + if remote_state_vector.is_empty() {
                    est_cells.saturating_mul(28)
                } else {
                    0
                },
        );
        self.stream_ops_since(remote_state_vector, None, false, &mut writer)?;
        Ok(writer.finish_single())
    }

    /// Exports the same operations as [`Self::export_delta_since`] in deltas of up to `max_bytes`,
    /// splitting large preserved ZIP parts and media assets (`<= MAX_CHUNKED_ATTACHMENT_BYTES`)
    /// into sequential chunks so each delta fits within `max_bytes`.
    pub fn export_deltas_since(
        &self,
        remote_state_vector: &[u8],
        max_bytes: usize,
    ) -> Result<Vec<Vec<u8>>, CollabError> {
        // Reserve comfortable headroom for RSOP/op/path/mime framing so every chunk stays <= max_bytes.
        let chunk_payload_limit = max_bytes.saturating_sub(4096).max(512);
        let mut writer = RsopStreamWriter::new_chunked(max_bytes);
        self.stream_ops_since(
            remote_state_vector,
            Some(chunk_payload_limit),
            false,
            &mut writer,
        )?;
        Ok(writer.finish_chunked())
    }

    /// Like [`Self::export_deltas_since`], omitting preserved `.xlsx` attachment parts, media, and
    /// drawings while preserving core worksheet metadata (`tables`, `page_setup`, default axis sizes,
    /// and cell extras) inside `SheetBaseline`.
    pub fn export_deltas_without_attachments(
        &self,
        remote_state_vector: &[u8],
        max_bytes: usize,
    ) -> Result<Vec<Vec<u8>>, CollabError> {
        let mut writer = RsopStreamWriter::new_chunked(max_bytes);
        self.stream_ops_since(remote_state_vector, None, true, &mut writer)?;
        Ok(writer.finish_chunked())
    }

    fn stream_ops_since(
        &self,
        remote_state_vector: &[u8],
        chunk_payload_limit: Option<usize>,
        strip_attachments: bool,
        writer: &mut RsopStreamWriter,
    ) -> Result<(), CollabError> {
        use crate::oplog::BaselineSyncChunk;

        let remote_sv = StateVector::decode(remote_state_vector)?;

        let needs_baseline_sync = remote_sv.is_empty()
            || match self.compacted_base {
                Some(ref base) => !remote_sv.covers(&base.state_vector),
                None => {
                    !self.bootstrap_watermark.is_empty()
                        && !remote_sv.covers(&self.bootstrap_watermark)
                }
            };
        if needs_baseline_sync {
            let baseline_src = match self.compacted_base {
                Some(ref base) => &base.core,
                None => &self.state,
            };
            for mut op in baseline_src.synthesize_baseline_sync_ops(chunk_payload_limit) {
                if strip_attachments {
                    if let OpPayload::WorkbookBaselineSync(ref mut chunk) = op.payload {
                        match &mut **chunk {
                            BaselineSyncChunk::WorkbookCore {
                                workbook_ext_lst,
                                preserved_content_types,
                                preserved_workbook_rels,
                                ..
                            } => {
                                *workbook_ext_lst = None;
                                preserved_content_types.clear();
                                preserved_workbook_rels.clear();
                            }
                            BaselineSyncChunk::SheetBaseline { baseline, .. } => {
                                baseline.drawings.clear();
                                baseline.raw_ext_lst = None;
                            }
                            BaselineSyncChunk::RawZipEntry { .. }
                            | BaselineSyncChunk::RawZipEntryChunk { .. }
                            | BaselineSyncChunk::MediaEntry(_)
                            | BaselineSyncChunk::MediaEntryChunk { .. } => continue,
                        }
                    }
                }
                writer.emit_op(&op);
            }
        }

        if let Some(ref base) = self.compacted_base {
            if !remote_sv.covers(&base.state_vector) {
                stream_core_ops_into(&base.core, false, &remote_sv, None, writer);
            }
        } else if !self.bootstrap_watermark.is_empty()
            && !remote_sv.covers(&self.bootstrap_watermark)
        {
            for op in self.bootstrap_overwritten.values() {
                if !remote_sv.has_seen(op.id) {
                    writer.emit_op(op);
                }
            }
            stream_core_ops_into(
                &self.state,
                true,
                &remote_sv,
                Some(&self.bootstrap_overwritten),
                writer,
            );
        }

        for op in &self.oplog {
            if !remote_sv.has_seen(op.id) {
                writer.emit_op(op);
            }
        }

        if !self.compacted_watermark.is_empty() && !remote_sv.covers(&self.compacted_watermark) {
            writer.emit_with(|w| {
                encode_op_header(w, OpId::new(BOOTSTRAP_PEER_ID, 1), Hlc::ZERO, 0x7F);
                self.compacted_watermark.encode_body(w);
            });
        }

        Ok(())
    }

    fn reconstruct_bootstrap_ops(&self) -> Vec<CrdtOp> {
        let mut by_id = self.bootstrap_overwritten.clone();
        for op in synthesize_ops_from_core(&self.state, true) {
            by_id.entry(op.id).or_insert(op);
        }
        let mut ops: Vec<CrdtOp> = by_id.into_values().collect();
        ops.sort_by_key(|op| (op.hlc, op.id));
        ops
    }

    /// Atomically decodes, validates, deduplicates by `(origin_peer, op_seq)`, and applies a
    /// remote `RSOP v1` binary delta, updating `wb` and returning all dirty [`CellCoord`]s.
    ///
    /// Completely idempotent and commutative: applying deltas twice or in any permutation order
    /// yields the exact same CRDT state and [`Workbook`].
    pub fn import_remote_delta(
        &mut self,
        wb: &mut Workbook,
        delta_bytes: &[u8],
        now_ms: u64,
    ) -> Result<Vec<CellCoord>, CollabError> {
        // 1. Decode and validate ALL fallible operations (HLC drift/observe AND chunked
        //    attachment reassembly) BEFORE mutating `self.state`, `self.oplog`, `self.state_vector`,
        //    or `self.clock`, ensuring strict all-or-nothing batch atomicity.
        let incoming_ops = decode_rsop_delta(delta_bytes)?;
        let mut clock_sim = self.clock;
        for op in &incoming_ops {
            if !matches!(
                op.payload,
                OpPayload::CompactedWatermark { .. } | OpPayload::WorkbookBaselineSync(_)
            ) {
                clock_sim.observe(op.hlc, now_ms)?;
            }
        }

        let mut chunk_undo_log: Vec<ChunkInsertUndo> = Vec::new();
        let mut batch_touched_raw_zip: BTreeSet<String> = BTreeSet::new();
        let mut batch_touched_media: BTreeSet<String> = BTreeSet::new();
        let mut staged_raw_zips: Vec<(String, Arc<[u8]>)> = Vec::new();
        let mut staged_media: Vec<rspreadsheet_model::MediaAsset> = Vec::new();
        for op in &incoming_ops {
            let OpPayload::WorkbookBaselineSync(ref chunk) = op.payload else {
                continue;
            };
            match &**chunk {
                crate::oplog::BaselineSyncChunk::RawZipEntryChunk {
                    path,
                    total_len,
                    offset,
                    bytes,
                } => {
                    let already_installed = self
                        .state
                        .wb_baseline
                        .unknown_parts
                        .raw_zip_entries
                        .get(path)
                        .is_some_and(|existing| existing.len() == *total_len as usize)
                        || staged_raw_zips
                            .iter()
                            .any(|(p, b)| p == path && b.len() == *total_len as usize);
                    if !already_installed {
                        match self.chunk_reassembler.ingest_raw_zip_chunk(
                            path,
                            *total_len,
                            *offset,
                            bytes,
                            &mut batch_touched_raw_zip,
                            &mut chunk_undo_log,
                        ) {
                            Ok(Some(full_bytes)) => {
                                staged_raw_zips.push((path.clone(), full_bytes));
                            }
                            Ok(None) => {}
                            Err(err) => {
                                self.chunk_reassembler.rollback_inserts(&chunk_undo_log);
                                return Err(err);
                            }
                        }
                    }
                }
                crate::oplog::BaselineSyncChunk::MediaEntryChunk {
                    path,
                    mime,
                    deflated_meta,
                    total_len,
                    offset,
                    bytes,
                } => {
                    let already_installed = self
                        .state
                        .wb_baseline
                        .media
                        .id_by_path(path)
                        .and_then(|id| self.state.wb_baseline.media.get(id))
                        .is_some_and(|asset| {
                            let stored_len = match &asset.payload {
                                rspreadsheet_model::MediaPayload::Raw(b) => b.len(),
                                rspreadsheet_model::MediaPayload::Deflated {
                                    compressed, ..
                                } => compressed.len(),
                            };
                            stored_len == *total_len as usize && asset.mime == *mime
                        })
                        || staged_media.iter().any(|asset| {
                            let stored_len = match &asset.payload {
                                rspreadsheet_model::MediaPayload::Raw(b) => b.len(),
                                rspreadsheet_model::MediaPayload::Deflated {
                                    compressed, ..
                                } => compressed.len(),
                            };
                            asset.path == *path
                                && stored_len == *total_len as usize
                                && asset.mime == *mime
                        });
                    if !already_installed {
                        match self.chunk_reassembler.ingest_media_chunk(
                            path,
                            *mime,
                            *deflated_meta,
                            *total_len,
                            *offset,
                            bytes,
                            &mut batch_touched_media,
                            &mut chunk_undo_log,
                        ) {
                            Ok(Some(asset)) => {
                                staged_media.push(asset);
                            }
                            Ok(None) => {}
                            Err(err) => {
                                self.chunk_reassembler.rollback_inserts(&chunk_undo_log);
                                return Err(err);
                            }
                        }
                    }
                }
                _ => {}
            }
        }

        // 2. Commit validated clock, staged completed attachments, and all unseen register ops
        //    infallibly, deferring compaction watermarks until all ops in the batch are applied.
        self.clock = clock_sim;
        let mut dirty = BTreeSet::new();
        let mut winning_ops: Vec<usize> = Vec::new();
        let mut any_applied = false;
        let mut baseline_synced = false;
        let mut deferred_watermarks: Vec<StateVector> = Vec::new();
        let has_boot = !self.bootstrap_watermark.is_empty();

        if !staged_raw_zips.is_empty() || !staged_media.is_empty() {
            let state_mut = Arc::make_mut(&mut self.state);
            for (path, full_bytes) in staged_raw_zips {
                state_mut
                    .wb_baseline
                    .unknown_parts
                    .raw_zip_entries
                    .insert(path, full_bytes);
            }
            for asset in staged_media {
                state_mut.wb_baseline.media.insert(asset);
            }
            baseline_synced = true;
            any_applied = true;
        }

        for op in incoming_ops {
            if let OpPayload::CompactedWatermark { state_vector } = op.payload {
                deferred_watermarks.push(state_vector);
                continue;
            }
            if let OpPayload::WorkbookBaselineSync(ref chunk) = op.payload {
                if !matches!(
                    **chunk,
                    crate::oplog::BaselineSyncChunk::RawZipEntryChunk { .. }
                        | crate::oplog::BaselineSyncChunk::MediaEntryChunk { .. }
                ) && Arc::make_mut(&mut self.state).apply_baseline_sync_chunk(chunk)
                {
                    baseline_synced = true;
                    any_applied = true;
                }
                continue;
            }
            if !self.state_vector.mark_seen(op.id) {
                // Exact duplicate `(origin_peer, op_seq)` -> idempotent no-op!
                continue;
            }
            self.observe_op_ids(&op);
            let cow = has_boot.then_some(&mut self.bootstrap_overwritten);
            let changed =
                Arc::make_mut(&mut self.state).apply_op_with_boot_cow(&op, &mut dirty, cow);
            let op_idx = self.oplog.len();
            self.oplog.push(op);
            if changed {
                winning_ops.push(op_idx);
            }
            any_applied = true;
        }

        let mut watermark_advanced = false;
        for wm in deferred_watermarks {
            self.compacted_watermark.merge_from(&wm);
            if self.state_vector.merge_from(&wm) {
                watermark_advanced = true;
            }
        }
        if watermark_advanced {
            self.local_op_seq = self
                .local_op_seq
                .max(self.state_vector.max_seq_for_peer(self.peer_id));
        }

        if any_applied || wb.sheets.is_empty() {
            self.bootstrapped = true;
            if baseline_synced
                || wb.sheets.is_empty()
                || !self.wb_canonicalized
                || (!winning_ops.is_empty()
                    && !self.try_apply_ops_incrementally(wb, &winning_ops))
            {
                *wb = self.state.materialize_workbook();
                self.wb_canonicalized = true;
                self.projection_epoch += 1;
            }
        }
        Ok(dirty.into_iter().collect())
    }

    /// Earliest [`Hlc`] horizon available for exact [`Self::try_checkout_at`] reconstruction
    /// (`Some(compacted_base.max_hlc)` after compaction/snapshot load, or `None` when full
    /// uncompacted history from [`Hlc::ZERO`] is retained).
    #[inline]
    pub fn min_checkout_hlc(&self) -> Option<Hlc> {
        self.compacted_base.as_ref().map(|b| b.max_hlc)
    }

    /// Fallible Time-Travel: reconstructs an exact immutable [`Workbook`] snapshot as of
    /// `target_hlc`, returning [`CollabError::HistoryCompacted`] if `target_hlc` precedes
    /// [`Self::min_checkout_hlc`].
    pub fn try_checkout_at(&self, target_hlc: Hlc) -> Result<Workbook, CollabError> {
        if let Some(ref base) = self.compacted_base {
            if target_hlc < base.max_hlc {
                return Err(CollabError::HistoryCompacted {
                    requested_hlc: target_hlc,
                    min_available_hlc: base.max_hlc,
                });
            }
        }
        Ok(self.checkout_at_clamped(target_hlc))
    }

    /// Time-Travel: reconstructs an immutable [`Workbook`] snapshot as of `target_hlc`
    /// (`op.hlc <= target_hlc`), clamping cleanly to [`Self::min_checkout_hlc`] when earlier
    /// history was compacted so a partially zeroed ghost workbook is never synthesized.
    pub fn checkout_at(&self, target_hlc: Hlc) -> Workbook {
        self.checkout_at_clamped(target_hlc)
    }

    fn checkout_at_clamped(&self, target_hlc: Hlc) -> Workbook {
        let mut ignored = BTreeSet::new();
        let (mut temp, effective_hlc) = if let Some(ref base) = self.compacted_base {
            ((*base.core).clone(), target_hlc.max(base.max_hlc))
        } else {
            let mut init = CrdtCoreState {
                wb_baseline: self.state.wb_baseline.clone(),
                ..Default::default()
            };
            // Copy baseline non-CRDT worksheet metadata (frozen panes, page setup, extLst, extras).
            for (&sid, sc) in &self.state.sheets {
                let mut placeholder = SheetCrdt::placeholder(sid);
                placeholder.baseline = sc.baseline.clone();
                init.sheets.insert(sid, placeholder);
            }
            if !self.bootstrap_watermark.is_empty() && target_hlc >= Hlc::BOOTSTRAP {
                for op in self.reconstruct_bootstrap_ops() {
                    if op.hlc <= target_hlc {
                        init.apply_op(&op, &mut ignored);
                    }
                }
            }
            (init, target_hlc)
        };

        for op in &self.oplog {
            if op.hlc <= effective_hlc {
                temp.apply_op(op, &mut ignored);
            }
        }

        // Remove any unmaterialized placeholder sheets that had no op <= effective_hlc.
        temp.sheets
            .retain(|_, s| s.alive.hlc > Hlc::ZERO || s.pos.hlc > Hlc::ZERO);
        temp.materialize_workbook()
    }

    /// Exports a compacted binary snapshot (`RSSN v2`) of the current winning CRDT state
    /// without historical op-log overhead or intermediate `CompactedState::cells` cloning.
    pub fn export_compacted_snapshot(&self, _wb: &Workbook) -> Vec<u8> {
        let max_hlc = self.compute_max_hlc();
        let cell_count: usize = self.state.cells.values().map(Vec::len).sum();
        encode_compacted_state_streaming(
            max_hlc,
            &self.state_vector,
            &self.state.wb_baseline,
            &self.state.default_style,
            &self.state.sheets,
            &self.state.records,
            cell_count,
            |w| {
                for (&(sheet, row), row_vec) in &self.state.cells {
                    for &(col, ref reg) in row_vec {
                        encode_coord(w, CellCoord::new(sheet, row, col));
                        encode_hlc(w, reg.content_hlc());
                        encode_op_id(w, reg.content_op());
                        encode_borrowed_cell_content(
                            w,
                            self.state.pools.borrow_value(reg.content_value()),
                            reg.content_formula().map(|id| self.state.pools.str_of(id)),
                            reg.content_is_cse_array(),
                        );
                        encode_hlc(w, reg.style_hlc());
                        encode_op_id(w, reg.style_op());
                        encode_cell_style(w, self.state.pools.style_of(reg.style_id()));
                    }
                }
            },
        )
    }

    /// Loads a compacted binary snapshot (`RSSN v2`) into this replica and synchronizes `wb`,
    /// resetting the in-memory op-log so RAM remains strictly bounded.
    pub fn import_compacted_snapshot(
        &mut self,
        wb: &mut Workbook,
        snapshot_bytes: &[u8],
    ) -> Result<(), CollabError> {
        let snap = decode_compacted_state(snapshot_bytes)?;
        let _ = self
            .clock
            .observe_unbounded(snap.max_hlc, snap.max_hlc.wall_ms());

        self.next_axis_seq_by_peer32.clear();
        for sc in snap.sheets.values() {
            for &rid in sc.rows.keys() {
                self.observe_axis_id(rid);
            }
            for &cid in sc.cols.keys() {
                self.observe_axis_id(cid);
            }
        }
        for &coord in snap.cells.keys() {
            self.observe_axis_id(coord.row);
            self.observe_axis_id(coord.col);
        }

        self.local_op_seq = self
            .local_op_seq
            .max(snap.state_vector.max_seq_for_peer(self.peer_id));
        self.state_vector = snap.state_vector.clone();
        self.compacted_watermark = snap.state_vector.clone();
        self.bootstrap_watermark = StateVector::new();
        self.bootstrap_overwritten.clear();
        let core = Arc::new(CrdtCoreState::from_compacted(&snap));
        self.compacted_base = Some(Arc::new(InternalCompactedBase {
            max_hlc: snap.max_hlc,
            state_vector: snap.state_vector,
            core: Arc::clone(&core),
        }));
        self.state = core;
        self.oplog.clear();
        self.undo_mgr.clear();
        self.bootstrapped = true;

        *wb = self.state.materialize_workbook();
        self.wb_canonicalized = true;
        self.projection_epoch += 1;
        Ok(())
    }

    /// Folds all currently buffered `oplog` entries into `compacted_base` in-place, freeing
    /// `O(total_ops)` historical op-log memory down to `O(cells + axes)`.
    pub fn compact_oplog(&mut self) {
        let max_hlc = self.compute_max_hlc();
        self.compacted_watermark.merge_from(&self.state_vector);
        self.bootstrap_watermark = StateVector::new();
        self.bootstrap_overwritten.clear();
        self.compacted_base = Some(Arc::new(InternalCompactedBase {
            max_hlc,
            state_vector: self.state_vector.clone(),
            core: Arc::clone(&self.state),
        }));
        self.oplog.clear();
        self.oplog.shrink_to_fit();
    }

    /* ============================================================================
     * Internal Helpers
     * ============================================================================ */

    fn compute_max_hlc(&self) -> Hlc {
        let mut max_hlc = self.clock.current();
        if let Some(ref prev_base) = self.compacted_base {
            if prev_base.max_hlc > max_hlc {
                max_hlc = prev_base.max_hlc;
            }
        }
        for op in &self.oplog {
            if op.hlc > max_hlc {
                max_hlc = op.hlc;
            }
        }
        if self.state.default_style.hlc > max_hlc {
            max_hlc = self.state.default_style.hlc;
        }
        for sc in self.state.sheets.values() {
            for h in [
                sc.pos.hlc,
                sc.alive.hlc,
                sc.name.hlc,
                sc.visible.hlc,
                sc.tab_color_argb.hlc,
                sc.freeze.hlc,
                sc.auto_filter.hlc,
            ] {
                if h > max_hlc {
                    max_hlc = h;
                }
            }
            for re in sc.rows.values() {
                for h in [re.pos.hlc, re.alive.hlc, re.metric.hlc] {
                    if h > max_hlc {
                        max_hlc = h;
                    }
                }
            }
            for ce in sc.cols.values() {
                for h in [ce.pos.hlc, ce.alive.hlc, ce.metric.hlc] {
                    if h > max_hlc {
                        max_hlc = h;
                    }
                }
            }
            for reg in sc.merges.values() {
                if reg.hlc > max_hlc {
                    max_hlc = reg.hlc;
                }
            }
            for reg in sc.comments.values() {
                if reg.hlc > max_hlc {
                    max_hlc = reg.hlc;
                }
            }
        }
        for row_vec in self.state.cells.values() {
            for (_, reg) in row_vec {
                let c_hlc = reg.content_hlc();
                if c_hlc > max_hlc {
                    max_hlc = c_hlc;
                }
                let s_hlc = reg.style_hlc();
                if s_hlc > max_hlc {
                    max_hlc = s_hlc;
                }
            }
        }
        for reg in self.state.records.values() {
            max_hlc = max_hlc.max(reg.hlc);
        }
        max_hlc
    }

    #[cfg(test)]
    fn build_compacted_state(&self) -> CompactedState {
        let max_hlc = self.compute_max_hlc();
        self.state.to_compacted(max_hlc, self.state_vector.clone())
    }

    fn emit_local_op(
        &mut self,
        now_ms: u64,
        payload: OpPayload,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<Hlc, CollabError> {
        let hlc = self.clock.try_tick(now_ms)?;
        self.local_op_seq = self
            .local_op_seq
            .max(self.state_vector.max_seq_for_peer(self.peer_id))
            .checked_add(1)
            .ok_or(CollabError::CorruptedPayload {
                context: "local op_seq u64 overflow",
            })?;
        let id = OpId::new(self.peer_id, self.local_op_seq);
        let op = CrdtOp { id, hlc, payload };
        self.observe_op_ids(&op);
        self.state_vector.mark_seen(id);
        let cow = (!self.bootstrap_watermark.is_empty()).then_some(&mut self.bootstrap_overwritten);
        Arc::make_mut(&mut self.state).apply_op_with_boot_cow(&op, dirty, cow);
        self.oplog.push(op);
        Ok(hlc)
    }

    fn observe_axis_id<Id: StableAxisId>(&mut self, id: Id) {
        let p24 = id.peer_id() & MAX_PEER_ID;
        let seq40 = id.seq();
        let hi8 = ((seq40 >> 32) & 0xFF) as u32;
        let owner_peer32 = p24 | (hi8 << 24);
        let seq32 = seq40 & 0xFFFF_FFFF;
        let next = seq32.saturating_add(1).max(1);
        self.next_axis_seq_by_peer32
            .entry(owner_peer32)
            .and_modify(|cur| {
                if *cur < next {
                    *cur = next;
                }
            })
            .or_insert(next);
    }

    fn observe_op_ids(&mut self, op: &CrdtOp) {
        if op.id.peer_id == self.peer_id && op.id.seq > self.local_op_seq {
            self.local_op_seq = op.id.seq;
        }
        match &op.payload {
            OpPayload::UpsertRow { row, .. }
            | OpPayload::SetRowAlive { row, .. }
            | OpPayload::SetRowPos { row, .. }
            | OpPayload::SetRowMetric { row, .. } => self.observe_axis_id(*row),
            OpPayload::UpsertCol { col, .. }
            | OpPayload::SetColAlive { col, .. }
            | OpPayload::SetColPos { col, .. }
            | OpPayload::SetColMetric { col, .. } => self.observe_axis_id(*col),
            OpPayload::SetCellContent { coord, .. }
            | OpPayload::SetCellStyle { coord, .. }
            | OpPayload::SetCellComment { coord, .. } => {
                self.observe_axis_id(coord.row);
                self.observe_axis_id(coord.col);
            }
            OpPayload::SetMergeAlive { region, .. } => {
                self.observe_axis_id(region.top_row);
                self.observe_axis_id(region.bottom_row);
                self.observe_axis_id(region.left_col);
                self.observe_axis_id(region.right_col);
            }
            _ => {}
        }
    }

    fn axis_raw_id_in_use(&self, raw_id: u64) -> bool {
        self.state.sheets.values().any(|sc| {
            sc.rows.contains_key(&RowId(raw_id)) || sc.cols.contains_key(&ColId(raw_id))
        })
    }

    fn mint_axis_id<Id: StableAxisId>(&mut self) -> Result<Id, CollabError> {
        // Lossless 32-bit `peer_id` embedding into 64-bit `(peer24 << 40) | (peer_hi8 << 32) | seq32`:
        // - `peer_id` in `0..=0x00FF_FFFF` uses `hi8 = 0` (`p24 = peer_id`, so `0` and `1` never collide!)
        // - `peer_id` in `0x0100_0000..=u32::MAX` places its upper 8 bits into `bits 39..32` of the
        //   40-bit sequence field, leaving `2^32 - 1` (> 4.29 billion) collision-free IDs per peer!
        let p24 = self.peer_id & MAX_PEER_ID;
        let hi8 = ((self.peer_id >> 24) & 0xFF) as u64;
        loop {
            let entry = self.next_axis_seq_by_peer32.entry(self.peer_id).or_insert(1);
            let seq32 = *entry;
            if seq32 > u32::MAX as u64 {
                return Err(CollabError::GridBounds(
                    rspreadsheet_model::GridBoundsError::Axis(
                        rspreadsheet_model::AxisError::SequenceExhausted { peer_id: p24 },
                    ),
                ));
            }
            *entry = seq32 + 1;
            let seq40 = (hi8 << 32) | seq32;
            let candidate = Id::from_peer_seq(p24, seq40);
            if !self.axis_raw_id_in_use(candidate.raw()) {
                return Ok(candidate);
            }
        }
    }

    fn mint_sheet_id(&self) -> Result<SheetId, CollabError> {
        if self.state.sheets.len() > u16::MAX as usize {
            return Err(CollabError::Workbook(WorkbookError::SheetLimitExceeded));
        }
        // Deterministic FNV-1a 16-bit hash of `(self.peer_id, self.local_op_seq + 1)` so two peers
        // concurrently adding sheets offline virtually never collide on `SheetId(u16)`.
        let mut h: u32 = 0x811c_9dc5;
        for &b in &self.peer_id.to_le_bytes() {
            h ^= b as u32;
            h = h.wrapping_mul(0x0100_0193);
        }
        for &b in &(self.local_op_seq + 1).to_le_bytes() {
            h ^= b as u32;
            h = h.wrapping_mul(0x0100_0193);
        }
        let folded = ((h >> 16) ^ (h & 0xFFFF)) as u16;
        let start = if folded == 0 { 1 } else { folded };
        for offset in 0..=u16::MAX {
            let cand = SheetId(start.wrapping_add(offset));
            if cand.0 != 0 && !self.state.sheets.contains_key(&cand) {
                return Ok(cand);
            }
        }
        if !self.state.sheets.contains_key(&SheetId(0)) {
            return Ok(SheetId(0));
        }
        Err(CollabError::Workbook(WorkbookError::SheetLimitExceeded))
    }

    fn ensure_sheet_exists(&self, sheet: SheetId) -> Result<(), CollabError> {
        if self.state.is_sheet_effectively_alive(sheet) {
            Ok(())
        } else {
            Err(CollabError::Workbook(WorkbookError::SheetNotFound(sheet)))
        }
    }

    /// When all sheets were concurrently tombstoned offline and a deterministic survivor sheet is
    /// being projected, heals the CRDT invariant (`SetSheetAlive { sheet: survivor, alive: true }`)
    /// before applying a valid local mutation so the survivor can be edited normally and never
    /// disappears when new sheets are added.
    fn heal_survivor_sheet_if_needed(
        &mut self,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        if let Some(surv_id) = self.state.survivor_sheet_id() {
            let _ = self.emit_local_op(
                now_ms,
                OpPayload::SetSheetAlive {
                    sheet: surv_id,
                    alive: true,
                },
                dirty,
            )?;
        }
        Ok(())
    }

    fn has_other_visible_live_sheet(&self, excluded_sheet: SheetId) -> bool {
        let live = self.live_sheets();
        let any_explicitly_visible = live
            .iter()
            .any(|s| s.visible.value == SheetVisibility::Visible);
        if any_explicitly_visible {
            live.into_iter().any(|s| {
                s.id != excluded_sheet && s.visible.value == SheetVisibility::Visible
            })
        } else {
            live.into_iter().any(|s| s.id != excluded_sheet)
        }
    }

    /// Registers the rows and columns up to `coord` at once. Writing many new cells one by one would
    /// look for unregistered ones every time.
    pub fn register_axes(
        &mut self,
        wb: &Workbook,
        coord: CellCoord,
        now_ms: u64,
    ) -> Result<(), CollabError> {
        let (row, col) = (Some(coord.row), Some(coord.col));
        self.ensure_local_axes_registered(wb, coord.sheet, row, col, now_ms, &mut BTreeSet::new())
    }

    /// Registers any axis IDs that the caller allocated directly on `wb.sheet(sheet)` after
    /// `bootstrap_from_workbook` so those rows/columns replicate properly to remote peers.
    fn ensure_local_axes_registered(
        &mut self,
        wb: &Workbook,
        sheet: SheetId,
        target_row: Option<RowId>,
        target_col: Option<ColId>,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        self.ensure_sheet_exists(sheet)?;

        if let Some(rid) = target_row {
            let known = self
                .state
                .sheets
                .get(&sheet)
                .is_some_and(|s| s.rows.contains_key(&rid));
            if !known {
                if let Some(wb_sheet) = wb.sheet(sheet) {
                    self.sync_missing_wb_rows(wb_sheet, rid, now_ms, dirty)?;
                }
            }
        }

        if let Some(cid) = target_col {
            let known = self
                .state
                .sheets
                .get(&sheet)
                .is_some_and(|s| s.cols.contains_key(&cid));
            if !known {
                if let Some(wb_sheet) = wb.sheet(sheet) {
                    self.sync_missing_wb_cols(wb_sheet, cid, now_ms, dirty)?;
                }
            }
        }
        Ok(())
    }

    /// Registers the unregistered tail of `wb_sheet` up to and including `target`.
    fn sync_missing_wb_rows(
        &mut self,
        wb_sheet: &SheetStore,
        target: RowId,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        let sheet = wb_sheet.id;
        let Some(end) = wb_sheet.rows.index_of(target) else {
            return Err(CollabError::UnknownAxisId);
        };
        let missing: Vec<RowId> = wb_sheet.rows.as_slice()[..=end as usize]
            .iter()
            .copied()
            .filter(|id| {
                !self
                    .state
                    .sheets
                    .get(&sheet)
                    .is_some_and(|s| s.rows.contains_key(id))
            })
            .collect();
        // Deleted ones count, so that Undo brings them back where they were.
        let mut last_key = self.last_axis_keys(sheet).0.cloned();
        for row in missing {
            let pos = FracKey::for_tail(row, last_key.as_ref());
            last_key = Some(pos.clone());
            let metric = wb_sheet.rows.metric_of(row);
            let _ = self.emit_local_op(
                now_ms,
                OpPayload::UpsertRow {
                    sheet,
                    row,
                    pos,
                    metric,
                },
                dirty,
            )?;
        }
        Ok(())
    }

    /// Registers the unregistered tail of `wb_sheet` up to and including `target`.
    fn sync_missing_wb_cols(
        &mut self,
        wb_sheet: &SheetStore,
        target: ColId,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        let sheet = wb_sheet.id;
        let Some(end) = wb_sheet.cols.index_of(target) else {
            return Err(CollabError::UnknownAxisId);
        };
        let missing: Vec<ColId> = wb_sheet.cols.as_slice()[..=end as usize]
            .iter()
            .copied()
            .filter(|id| {
                !self
                    .state
                    .sheets
                    .get(&sheet)
                    .is_some_and(|s| s.cols.contains_key(id))
            })
            .collect();
        // Deleted ones count, so that Undo brings them back where they were.
        let mut last_key = self.last_axis_keys(sheet).1.cloned();
        for col in missing {
            let pos = FracKey::for_tail(col, last_key.as_ref());
            last_key = Some(pos.clone());
            let metric = wb_sheet.cols.metric_of(col);
            let _ = self.emit_local_op(
                now_ms,
                OpPayload::UpsertCol {
                    sheet,
                    col,
                    pos,
                    metric,
                },
                dirty,
            )?;
        }
        Ok(())
    }

    fn live_sheets(&self) -> Vec<&SheetCrdt> {
        self.state.effective_live_sheets()
    }

    fn live_rows(&self, sheet: SheetId) -> Vec<(RowId, FracKey)> {
        let Some(sc) = self.state.sheets.get(&sheet) else {
            return Vec::new();
        };
        let mut live_refs: Vec<(RowId, &FracKey)> = sc
            .rows
            .values()
            .filter(|r| r.alive.value)
            .map(|r| (r.id, &r.pos.value))
            .collect();
        live_refs.sort_by(|a, b| a.1.cmp_with_id(a.0, b.1, b.0));
        live_refs
            .into_iter()
            .map(|(id, k)| (id, k.clone()))
            .collect()
    }

    /// Zero-clone neighbor lookup returning `(total_live_rows, left_key, right_key, tied_neighbors)`
    /// for inserting at `at_visual_idx` without cloning all 2,000+ `FracKey` byte vectors!
    fn row_insert_bounds(
        &self,
        sheet: SheetId,
        at_visual_idx: u32,
    ) -> (usize, Option<FracKey>, Option<FracKey>, bool) {
        let Some(sc) = self.state.sheets.get(&sheet) else {
            return (0, None, None, false);
        };
        let mut live_refs: Vec<(RowId, &FracKey)> = sc
            .rows
            .values()
            .filter(|r| r.alive.value)
            .map(|r| (r.id, &r.pos.value))
            .collect();
        live_refs.sort_by(|a, b| a.1.cmp_with_id(a.0, b.1, b.0));
        let len = live_refs.len();
        let idx = (at_visual_idx as usize).min(len);
        let left = if idx == 0 {
            None
        } else {
            Some(live_refs[idx - 1].1.clone())
        };
        let right = live_refs.get(idx).map(|(_, k)| (*k).clone());
        let tied = match (&left, &right) {
            (Some(l), Some(r)) => l >= r,
            _ => false,
        };
        (len, left, right, tied)
    }

    fn col_insert_bounds(
        &self,
        sheet: SheetId,
        at_visual_idx: u32,
    ) -> (usize, Option<FracKey>, Option<FracKey>, bool) {
        let Some(sc) = self.state.sheets.get(&sheet) else {
            return (0, None, None, false);
        };
        let mut live_refs: Vec<(ColId, &FracKey)> = sc
            .cols
            .values()
            .filter(|c| c.alive.value)
            .map(|c| (c.id, &c.pos.value))
            .collect();
        live_refs.sort_by(|a, b| a.1.cmp_with_id(a.0, b.1, b.0));
        let len = live_refs.len();
        let idx = (at_visual_idx as usize).min(len);
        let left = if idx == 0 {
            None
        } else {
            Some(live_refs[idx - 1].1.clone())
        };
        let right = live_refs.get(idx).map(|(_, k)| (*k).clone());
        let tied = match (&left, &right) {
            (Some(l), Some(r)) => l >= r,
            _ => false,
        };
        (len, left, right, tied)
    }

    fn live_cols(&self, sheet: SheetId) -> Vec<(ColId, FracKey)> {
        let Some(sc) = self.state.sheets.get(&sheet) else {
            return Vec::new();
        };
        let mut live_refs: Vec<(ColId, &FracKey)> = sc
            .cols
            .values()
            .filter(|c| c.alive.value)
            .map(|c| (c.id, &c.pos.value))
            .collect();
        live_refs.sort_by(|a, b| a.1.cmp_with_id(a.0, b.1, b.0));
        live_refs
            .into_iter()
            .map(|(id, k)| (id, k.clone()))
            .collect()
    }

    fn sheet_default_row_px(&self, sheet: SheetId) -> u16 {
        self.state
            .sheets
            .get(&sheet)
            .map_or(DEFAULT_ROW_HEIGHT_PX, |s| s.baseline.default_row_px)
    }

    fn sheet_default_col_px(&self, sheet: SheetId) -> u16 {
        self.state
            .sheets
            .get(&sheet)
            .map_or(DEFAULT_COL_WIDTH_PX, |s| s.baseline.default_col_px)
    }

    /// Checks whether a local mutation can safely update `wb` in-place in `O(1)`/`O(rows)`.
    /// The patched workbook reads the same as `materialize_workbook()`; only the internal order of
    /// interned strings and styles may differ.
    fn plan_fast_wb_patch(&self, wb: &Workbook, cmd: &LocalMutation) -> FastWbPatch {
        if !self.wb_canonicalized || self.state.survivor_sheet_id().is_some() {
            return FastWbPatch::FullRebuild;
        }
        match cmd {
            LocalMutation::SetCell {
                sheet, row, col, ..
            }
            | LocalMutation::SetCellContent {
                sheet, row, col, ..
            } => {
                let Some(s) = wb.sheet(*sheet) else {
                    return FastWbPatch::FullRebuild;
                };
                if !s.rows.contains(*row) || !s.cols.contains(*col) {
                    return FastWbPatch::FullRebuild;
                }
                FastWbPatch::SetCell {
                    sheet: *sheet,
                    row: *row,
                    col: *col,
                }
            }
            LocalMutation::InsertRows {
                sheet,
                at_visual_idx,
                ..
            } => {
                if wb.sheet(*sheet).is_some() {
                    FastWbPatch::InsertRows {
                        sheet: *sheet,
                        at_visual_idx: *at_visual_idx,
                    }
                } else {
                    FastWbPatch::FullRebuild
                }
            }
            LocalMutation::InsertCols {
                sheet,
                at_visual_idx,
                ..
            } => {
                if wb.sheet(*sheet).is_some() {
                    FastWbPatch::InsertCols {
                        sheet: *sheet,
                        at_visual_idx: *at_visual_idx,
                    }
                } else {
                    FastWbPatch::FullRebuild
                }
            }
            LocalMutation::SetRowMetric { sheet, row, metric } => {
                if wb.sheet(*sheet).is_some_and(|s| s.rows.contains(*row)) {
                    FastWbPatch::SetRowMetric {
                        sheet: *sheet,
                        row: *row,
                        metric: *metric,
                    }
                } else {
                    FastWbPatch::FullRebuild
                }
            }
            LocalMutation::SetColMetric { sheet, col, metric } => {
                if wb.sheet(*sheet).is_some_and(|s| s.cols.contains(*col)) {
                    FastWbPatch::SetColMetric {
                        sheet: *sheet,
                        col: *col,
                        metric: *metric,
                    }
                } else {
                    FastWbPatch::FullRebuild
                }
            }
            LocalMutation::SetStyle {
                sheet, row, col, ..
            } => {
                if wb
                    .sheet(*sheet)
                    .is_some_and(|s| s.rows.contains(*row) && s.cols.contains(*col))
                {
                    FastWbPatch::SetStyle(CellCoord::new(*sheet, *row, *col))
                } else {
                    FastWbPatch::FullRebuild
                }
            }
            LocalMutation::SetComment {
                sheet, row, col, ..
            } => {
                if wb
                    .sheet(*sheet)
                    .is_some_and(|s| s.rows.contains(*row) && s.cols.contains(*col))
                {
                    FastWbPatch::SetComment(CellCoord::new(*sheet, *row, *col))
                } else {
                    FastWbPatch::FullRebuild
                }
            }
            LocalMutation::SetFreeze { sheet, .. } | LocalMutation::SetAutoFilter { sheet, .. } => {
                FastWbPatch::SetView(*sheet)
            }
            LocalMutation::SetRecord {
                key: RecordKey::Hyperlink(at),
                ..
            } => FastWbPatch::SetHyperlink(*at),
            LocalMutation::SetRecord { .. } => FastWbPatch::SetRule,
            _ => FastWbPatch::FullRebuild,
        }
    }

    /// Whether `ops` are all `is_edit`, apart from registering rows and columns that `wb` already
    /// shows in the same place.
    fn only_registers_axes_of(
        &self,
        wb: &Workbook,
        ops: &[CrdtOp],
        is_edit: impl Fn(&OpPayload) -> bool,
    ) -> bool {
        let (mut last_row, mut last_col) = (None, None);
        for op in ops {
            match &op.payload {
                OpPayload::UpsertRow { sheet, row, .. } => last_row = Some((*sheet, *row)),
                OpPayload::UpsertCol { sheet, col, .. } => last_col = Some((*sheet, *col)),
                other if is_edit(other) => {}
                _ => return false,
            }
        }
        last_row.map_or(true, |(sheet, row)| {
            let shown = wb.sheet(sheet).and_then(|s| s.rows.index_of(row));
            shown.is_some_and(|i| i as usize + 1 == self.live_rows(sheet).len())
        }) && last_col.map_or(true, |(sheet, col)| {
            let shown = wb.sheet(sheet).and_then(|s| s.cols.index_of(col));
            shown.is_some_and(|i| i as usize + 1 == self.live_cols(sheet).len())
        })
    }

    /// Attempts to patch `wb` in place from the current winning CRDT registers in `self.state`
    /// for a batch of purely non-structural winning ops (`op_indices` into `self.oplog`, used by
    /// `undo`, `redo`, and `import_remote_delta`) without bumping `projection_epoch`.
    ///
    /// Only ops that actually won LWW (matching the current register's `(hlc, origin_op)`) are
    /// patched so out-of-order LWW-losing ops never overwrite live formula handles, computed
    /// values, or dynamic-array spill ghosts.
    ///
    /// Returns `false` (leaving `wb` completely untouched) if `wb` is uncanonicalized/empty, a
    /// survivor sheet fallback is active, or any winning op touches structure (`Upsert*`,
    /// `Set*Alive`, `Set*Pos`, `SetSheetName/Visible/TabColor`, `SetDefaultStyle`,
    /// `SetMergeAlive`, `DefinedName`), or references a sheet/row/col not live in `wb`.
    fn try_apply_ops_incrementally(&mut self, wb: &mut Workbook, op_indices: &[usize]) -> bool {
        if !self.wb_canonicalized
            || self.state.survivor_sheet_id().is_some()
            || wb.sheets.is_empty()
        {
            return false;
        }

        // Phase 1: Validate ALL winning ops before mutating `wb` so fallback leaves `wb` untouched.
        for &idx in op_indices {
            let op = &self.oplog[idx];
            match &op.payload {
                OpPayload::SetCellContent { coord, .. }
                | OpPayload::SetCellStyle { coord, .. }
                | OpPayload::SetCellComment { coord, .. } => {
                    let Some(store) = wb.sheet(coord.sheet) else {
                        return false;
                    };
                    if !store.rows.contains(coord.row) || !store.cols.contains(coord.col) {
                        return false;
                    }
                }
                OpPayload::SetRowMetric { sheet, row, .. } => {
                    let Some(store) = wb.sheet(*sheet) else {
                        return false;
                    };
                    if !store.rows.contains(*row) {
                        return false;
                    }
                    if !self
                        .state
                        .sheets
                        .get(sheet)
                        .and_then(|sc| sc.rows.get(row))
                        .is_some_and(|e| e.alive.value)
                    {
                        return false;
                    }
                }
                OpPayload::SetColMetric { sheet, col, .. } => {
                    let Some(store) = wb.sheet(*sheet) else {
                        return false;
                    };
                    if !store.cols.contains(*col) {
                        return false;
                    }
                    if !self
                        .state
                        .sheets
                        .get(sheet)
                        .and_then(|sc| sc.cols.get(col))
                        .is_some_and(|e| e.alive.value)
                    {
                        return false;
                    }
                }
                OpPayload::SetSheetFreeze { sheet, .. }
                | OpPayload::SetAutoFilter { sheet, .. } => {
                    if wb.sheet(*sheet).is_none()
                        || !self
                            .state
                            .sheets
                            .get(sheet)
                            .is_some_and(|sc| sc.alive.value)
                    {
                        return false;
                    }
                }
                OpPayload::SetRecord { key, .. } => match key {
                    RecordKey::Hyperlink(coord) => {
                        let Some(store) = wb.sheet(coord.sheet) else {
                            return false;
                        };
                        if !store.rows.contains(coord.row) || !store.cols.contains(coord.col) {
                            return false;
                        }
                    }
                    // DefinedName changes may invalidate arbitrary formula evaluations across the
                    // workbook without populating `dirty` coords -> fall back to full recalc!
                    RecordKey::DefinedName(..) => return false,
                    _ => {}
                },
                OpPayload::CompactedWatermark { .. } => {}
                _ => return false,
            }
        }

        // Phase 2: Apply ONLY currently-winning LWW register values from `self.state` into `wb`.
        let mut needs_project_rules = false;
        let mut touched_non_cell_rules = false;
        for &idx in op_indices {
            let op = &self.oplog[idx];
            match &op.payload {
                OpPayload::SetCellContent { coord, .. } => {
                    let Some(reg) = self.state.get_cell(*coord) else {
                        continue;
                    };
                    if reg.content_hlc() != op.hlc || reg.content_op() != op.id {
                        continue;
                    }
                    let val = self.state.pools.value_to_model(reg.content_value(), wb);
                    if let Some(store) = wb.sheet_mut(coord.sheet) {
                        let cur_style = store.get_style(coord.row, coord.col);
                        store.set_cell(coord.row, coord.col, val, None, cur_style);
                    }
                }
                OpPayload::SetCellStyle { coord, .. } => {
                    let Some(reg) = self.state.get_cell(*coord) else {
                        continue;
                    };
                    if reg.style_hlc() != op.hlc || reg.style_op() != op.id {
                        continue;
                    }
                    let style = self.state.pools.style_of(reg.style_id()).clone();
                    let style_id = wb.styles.try_intern(style).unwrap_or(StyleId::DEFAULT);
                    if let Some(store) = wb.sheet_mut(coord.sheet) {
                        store.set_style(coord.row, coord.col, style_id);
                    }
                }
                OpPayload::SetCellComment { coord, .. } => {
                    let Some(reg) = self
                        .state
                        .sheets
                        .get(&coord.sheet)
                        .and_then(|sc| sc.comments.get(&(coord.row, coord.col)))
                    else {
                        continue;
                    };
                    if reg.hlc != op.hlc || reg.origin_op != op.id {
                        continue;
                    }
                    if let Some(store) = wb.sheet_mut(coord.sheet) {
                        store.set_comment(coord.row, coord.col, reg.value.clone());
                    }
                }
                OpPayload::SetRowMetric { sheet, row, .. } => {
                    let Some(metric) = self
                        .state
                        .sheets
                        .get(sheet)
                        .and_then(|sc| sc.rows.get(row))
                        .filter(|e| e.metric.hlc == op.hlc && e.metric.origin_op == op.id)
                        .map(|e| e.metric.value)
                    else {
                        continue;
                    };
                    if let Some(store) = wb.sheet_mut(*sheet) {
                        store.rows.set_metric(*row, metric);
                    }
                }
                OpPayload::SetColMetric { sheet, col, .. } => {
                    let Some(metric) = self
                        .state
                        .sheets
                        .get(sheet)
                        .and_then(|sc| sc.cols.get(col))
                        .filter(|e| e.metric.hlc == op.hlc && e.metric.origin_op == op.id)
                        .map(|e| e.metric.value)
                    else {
                        continue;
                    };
                    if let Some(store) = wb.sheet_mut(*sheet) {
                        store.cols.set_metric(*col, metric);
                    }
                }
                OpPayload::SetSheetFreeze { sheet, .. } => {
                    let Some(freeze) = self
                        .state
                        .sheets
                        .get(sheet)
                        .filter(|sc| sc.freeze.hlc == op.hlc && sc.freeze.origin_op == op.id)
                        .map(|sc| sc.freeze.value)
                    else {
                        continue;
                    };
                    if let Some(store) = wb.sheet_mut(*sheet) {
                        store.frozen_rows = freeze.rows;
                        store.frozen_cols = freeze.cols;
                    }
                }
                OpPayload::SetAutoFilter { sheet, .. } => {
                    let Some(filter) = self
                        .state
                        .sheets
                        .get(sheet)
                        .filter(|sc| {
                            sc.auto_filter.hlc == op.hlc && sc.auto_filter.origin_op == op.id
                        })
                        .map(|sc| sc.auto_filter.value.clone())
                    else {
                        continue;
                    };
                    if let Some(store) = wb.sheet_mut(*sheet) {
                        store.auto_filter = filter;
                    }
                    touched_non_cell_rules = true;
                }
                OpPayload::SetRecord { key, .. } => {
                    if !self
                        .state
                        .records
                        .get(key)
                        .is_some_and(|reg| reg.hlc == op.hlc && reg.origin_op == op.id)
                    {
                        continue;
                    }
                    match key {
                        RecordKey::Hyperlink(coord) => {
                            if let Some(store) = wb.sheet_mut(coord.sheet) {
                                store.set_hyperlink(
                                    coord.row,
                                    coord.col,
                                    self.state.hyperlink(*coord),
                                );
                            }
                        }
                        _ => {
                            needs_project_rules = true;
                        }
                    }
                    touched_non_cell_rules = true;
                }
                OpPayload::CompactedWatermark { .. } => {}
                _ => unreachable!("validated in phase 1"),
            }
        }

        if needs_project_rules {
            project_rules(&self.state.records, &self.state.sheets, wb);
        }
        if touched_non_cell_rules {
            self.incremental_rule_epoch = self.incremental_rule_epoch.wrapping_add(1);
        }
        true
    }

    fn try_apply_fast_wb_patch(
        &self,
        wb: &mut Workbook,
        plan: FastWbPatch,
        emitted_ops: &[CrdtOp],
    ) -> bool {
        match plan {
            FastWbPatch::FullRebuild => false,
            FastWbPatch::SetCell { sheet, row, col } => {
                if !self.only_registers_axes_of(wb, emitted_ops, |op| {
                    matches!(op, OpPayload::SetCellContent { .. })
                }) {
                    return false;
                }
                let coord = CellCoord::new(sheet, row, col);
                let val = self
                    .state
                    .get_cell(coord)
                    .map(|r| self.state.pools.value_to_model(r.content_value(), wb))
                    .unwrap_or(rspreadsheet_model::CellValue::Empty);
                let Some(store) = wb.sheet_mut(sheet) else {
                    return false;
                };
                let cur_style = store.get_style(row, col);
                store.set_cell(row, col, val, None, cur_style);
                true
            }
            FastWbPatch::SetStyle(coord) => {
                if !self.only_registers_axes_of(wb, emitted_ops, |op| {
                    matches!(op, OpPayload::SetCellStyle { .. })
                }) {
                    return false;
                }
                let Some(style) = self
                    .state
                    .get_cell(coord)
                    .map(|r| self.state.pools.style_of(r.style_id()).clone())
                else {
                    return true;
                };
                let style_id = wb.styles.try_intern(style).unwrap_or(StyleId::DEFAULT);
                if let Some(store) = wb.sheet_mut(coord.sheet) {
                    store.set_style(coord.row, coord.col, style_id);
                }
                true
            }
            FastWbPatch::SetComment(coord) => {
                if !self.only_registers_axes_of(wb, emitted_ops, |op| {
                    matches!(op, OpPayload::SetCellComment { .. })
                }) {
                    return false;
                }
                let comment = self
                    .state
                    .sheets
                    .get(&coord.sheet)
                    .and_then(|sc| sc.comments.get(&(coord.row, coord.col)))
                    .and_then(|reg| reg.value.clone());
                if let Some(store) = wb.sheet_mut(coord.sheet) {
                    store.set_comment(coord.row, coord.col, comment);
                }
                true
            }
            FastWbPatch::SetView(sheet) => {
                let (Some(sc), Some(store)) = (self.state.sheets.get(&sheet), wb.sheet_mut(sheet))
                else {
                    return false;
                };
                store.frozen_rows = sc.freeze.value.rows;
                store.frozen_cols = sc.freeze.value.cols;
                store.auto_filter = sc.auto_filter.value.clone();
                true
            }
            FastWbPatch::SetHyperlink(coord) => {
                if !self.only_registers_axes_of(wb, emitted_ops, |op| {
                    matches!(op, OpPayload::SetRecord { .. })
                }) {
                    return false;
                }
                if let Some(store) = wb.sheet_mut(coord.sheet) {
                    store.set_hyperlink(coord.row, coord.col, self.state.hyperlink(coord));
                }
                true
            }
            FastWbPatch::SetRule => {
                if !self.only_registers_axes_of(wb, emitted_ops, |op| {
                    matches!(op, OpPayload::SetRecord { .. })
                }) {
                    return false;
                }
                project_rules(&self.state.records, &self.state.sheets, wb);
                true
            }
            FastWbPatch::InsertRows {
                sheet,
                at_visual_idx,
            } => {
                let Some(store) = wb.sheet_mut(sheet) else {
                    return false;
                };
                let mut idx = at_visual_idx.min(store.rows.len());
                for op in emitted_ops {
                    match &op.payload {
                        OpPayload::UpsertRow {
                            sheet: op_s,
                            row,
                            metric,
                            ..
                        } if *op_s == sheet => {
                            store.rows.insert_with_id(idx, *row);
                            store.rows.set_metric(*row, *metric);
                            idx += 1;
                        }
                        // Window rebalance `SetRowPos` preserves exact visual row order, so `store.rows` needs no reorder!
                        OpPayload::SetRowPos { sheet: op_s, .. } if *op_s == sheet => {}
                        _ => return false,
                    }
                }
                project_rules(&self.state.records, &self.state.sheets, wb);
                true
            }
            FastWbPatch::InsertCols {
                sheet,
                at_visual_idx,
            } => {
                let Some(store) = wb.sheet_mut(sheet) else {
                    return false;
                };
                let mut idx = at_visual_idx.min(store.cols.len());
                for op in emitted_ops {
                    match &op.payload {
                        OpPayload::UpsertCol {
                            sheet: op_s,
                            col,
                            metric,
                            ..
                        } if *op_s == sheet => {
                            store.cols.insert_with_id(idx, *col);
                            store.cols.set_metric(*col, *metric);
                            idx += 1;
                        }
                        OpPayload::SetColPos { sheet: op_s, .. } if *op_s == sheet => {}
                        _ => return false,
                    }
                }
                project_rules(&self.state.records, &self.state.sheets, wb);
                true
            }
            FastWbPatch::SetRowMetric { sheet, row, metric } => {
                let Some(store) = wb.sheet_mut(sheet) else {
                    return false;
                };
                store.rows.set_metric(row, metric);
                true
            }
            FastWbPatch::SetColMetric { sheet, col, metric } => {
                let Some(store) = wb.sheet_mut(sheet) else {
                    return false;
                };
                store.cols.set_metric(col, metric);
                true
            }
        }
    }

    fn live_rows_with_pos_owner(&self, sheet: SheetId) -> Vec<(RowId, FracKey, u32)> {
        let Some(sc) = self.state.sheets.get(&sheet) else {
            return Vec::new();
        };
        let mut live_refs: Vec<(RowId, &FracKey, u32)> = sc
            .rows
            .values()
            .filter(|r| r.alive.value)
            .map(|r| (r.id, &r.pos.value, r.pos.origin_op.peer_id))
            .collect();
        live_refs.sort_by(|a, b| a.1.cmp_with_id(a.0, b.1, b.0));
        live_refs
            .into_iter()
            .map(|(id, k, owner)| (id, k.clone(), owner))
            .collect()
    }

    fn live_cols_with_pos_owner(&self, sheet: SheetId) -> Vec<(ColId, FracKey, u32)> {
        let Some(sc) = self.state.sheets.get(&sheet) else {
            return Vec::new();
        };
        let mut live_refs: Vec<(ColId, &FracKey, u32)> = sc
            .cols
            .values()
            .filter(|c| c.alive.value)
            .map(|c| (c.id, &c.pos.value, c.pos.origin_op.peer_id))
            .collect();
        live_refs.sort_by(|a, b| a.1.cmp_with_id(a.0, b.1, b.0));
        live_refs
            .into_iter()
            .map(|(id, k, owner)| (id, k.clone(), owner))
            .collect()
    }

    /// Separates ONLY rows sharing `tie_key` strictly inside `(tie_key, next_distinct_key)` so
    /// untied neighbor rows are never touched or inverted across offline peers, and internal
    /// maintenance never pushes `UndoTransition::RowPos` onto `PeerUndoManager`.
    fn resolve_row_tie_for_key(
        &mut self,
        sheet: SheetId,
        tie_key: &FracKey,
        excluded_row: Option<RowId>,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        let live: Vec<(RowId, FracKey)> = self
            .live_rows(sheet)
            .into_iter()
            .filter(|(id, _)| Some(*id) != excluded_row)
            .collect();
        let Some(t_lo) = live.iter().position(|(_, k)| k == tie_key) else {
            return Ok(());
        };
        let mut t_hi = t_lo + 1;
        while t_hi < live.len() && &live[t_hi].1 == tie_key {
            t_hi += 1;
        }
        if t_hi - t_lo <= 1 {
            return Ok(());
        }
        let right_bound = live.get(t_hi).map(|(_, k)| k);
        let fresh = FracKey::try_between_n(Some(tie_key), right_bound, t_hi - t_lo - 1)?;
        let mut any_overlong = false;
        for ((rid, old_key), new_key) in live[t_lo + 1..t_hi].iter().zip(fresh) {
            if *old_key == new_key {
                continue;
            }
            if new_key.needs_rebalance() {
                any_overlong = true;
            }
            let prev_hlc = self
                .state
                .sheets
                .get(&sheet)
                .and_then(|s| s.rows.get(rid))
                .map_or(Hlc::ZERO, |e| e.pos.hlc);
            let hlc = self.emit_local_op(
                now_ms,
                OpPayload::SetRowPos {
                    sheet,
                    row: *rid,
                    pos: new_key.clone(),
                },
                dirty,
            )?;
            self.undo_mgr.on_internal_rebalance_pos(
                UndoTarget::RowPos(sheet, *rid),
                prev_hlc,
                hlc,
                &new_key,
            );
        }
        if any_overlong {
            self.rebalance_overlong_rows(sheet, now_ms, dirty)?;
        }
        Ok(())
    }

    fn resolve_col_tie_for_key(
        &mut self,
        sheet: SheetId,
        tie_key: &FracKey,
        excluded_col: Option<ColId>,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        let live: Vec<(ColId, FracKey)> = self
            .live_cols(sheet)
            .into_iter()
            .filter(|(id, _)| Some(*id) != excluded_col)
            .collect();
        let Some(t_lo) = live.iter().position(|(_, k)| k == tie_key) else {
            return Ok(());
        };
        let mut t_hi = t_lo + 1;
        while t_hi < live.len() && &live[t_hi].1 == tie_key {
            t_hi += 1;
        }
        if t_hi - t_lo <= 1 {
            return Ok(());
        }
        let right_bound = live.get(t_hi).map(|(_, k)| k);
        let fresh = FracKey::try_between_n(Some(tie_key), right_bound, t_hi - t_lo - 1)?;
        let mut any_overlong = false;
        for ((cid, old_key), new_key) in live[t_lo + 1..t_hi].iter().zip(fresh) {
            if *old_key == new_key {
                continue;
            }
            if new_key.needs_rebalance() {
                any_overlong = true;
            }
            let prev_hlc = self
                .state
                .sheets
                .get(&sheet)
                .and_then(|s| s.cols.get(cid))
                .map_or(Hlc::ZERO, |e| e.pos.hlc);
            let hlc = self.emit_local_op(
                now_ms,
                OpPayload::SetColPos {
                    sheet,
                    col: *cid,
                    pos: new_key.clone(),
                },
                dirty,
            )?;
            self.undo_mgr.on_internal_rebalance_pos(
                UndoTarget::ColPos(sheet, *cid),
                prev_hlc,
                hlc,
                &new_key,
            );
        }
        if any_overlong {
            self.rebalance_overlong_cols(sheet, now_ms, dirty)?;
        }
        Ok(())
    }

    /// Rebalances any live row [`FracKey`] exceeding `MAX_FRACKEY_LEN` (`24` bytes), pinning
    /// foreign/bootstrap anchor rows untouched whenever self-owned bounds have headroom and never
    /// recording internal maintenance `RowPos` transitions into `PeerUndoManager`.
    fn rebalance_overlong_rows(
        &mut self,
        sheet: SheetId,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        loop {
            let live = self.live_rows_with_pos_owner(sheet);
            let Some(bad_idx) = live.iter().position(|(_, k, _)| k.needs_rebalance()) else {
                return Ok(());
            };
            let (lo, hi, new_keys) = plan_safe_axis_rebalance(&live, bad_idx, self.peer_id)?;
            let mut progressed = false;
            for ((rid, old_key, _), new_key) in live[lo..hi].iter().zip(new_keys) {
                if *old_key == new_key {
                    continue;
                }
                progressed = true;
                let prev_hlc = self
                    .state
                    .sheets
                    .get(&sheet)
                    .and_then(|s| s.rows.get(rid))
                    .map_or(Hlc::ZERO, |e| e.pos.hlc);
                let hlc = self.emit_local_op(
                    now_ms,
                    OpPayload::SetRowPos {
                        sheet,
                        row: *rid,
                        pos: new_key.clone(),
                    },
                    dirty,
                )?;
                self.undo_mgr.on_internal_rebalance_pos(
                    UndoTarget::RowPos(sheet, *rid),
                    prev_hlc,
                    hlc,
                    &new_key,
                );
            }
            if !progressed {
                return Ok(());
            }
        }
    }

    fn rebalance_overlong_cols(
        &mut self,
        sheet: SheetId,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        loop {
            let live = self.live_cols_with_pos_owner(sheet);
            let Some(bad_idx) = live.iter().position(|(_, k, _)| k.needs_rebalance()) else {
                return Ok(());
            };
            let (lo, hi, new_keys) = plan_safe_axis_rebalance(&live, bad_idx, self.peer_id)?;
            let mut progressed = false;
            for ((cid, old_key, _), new_key) in live[lo..hi].iter().zip(new_keys) {
                if *old_key == new_key {
                    continue;
                }
                progressed = true;
                let prev_hlc = self
                    .state
                    .sheets
                    .get(&sheet)
                    .and_then(|s| s.cols.get(cid))
                    .map_or(Hlc::ZERO, |e| e.pos.hlc);
                let hlc = self.emit_local_op(
                    now_ms,
                    OpPayload::SetColPos {
                        sheet,
                        col: *cid,
                        pos: new_key.clone(),
                    },
                    dirty,
                )?;
                self.undo_mgr.on_internal_rebalance_pos(
                    UndoTarget::ColPos(sheet, *cid),
                    prev_hlc,
                    hlc,
                    &new_key,
                );
            }
            if !progressed {
                return Ok(());
            }
        }
    }

    fn validate_and_canonicalize_merge(
        &self,
        sheet: SheetId,
        region: MergedRegion,
    ) -> Result<MergedRegion, CollabError> {
        let rows: Vec<RowId> = self.live_rows(sheet).into_iter().map(|(id, _)| id).collect();
        let cols: Vec<ColId> = self.live_cols(sheet).into_iter().map(|(id, _)| id).collect();

        let r1 = rows
            .iter()
            .position(|&r| r == region.top_row)
            .ok_or(CollabError::Merge(MergeError::MissingAnchorAxis))? as u32;
        let r2 = rows
            .iter()
            .position(|&r| r == region.bottom_row)
            .ok_or(CollabError::Merge(MergeError::MissingAnchorAxis))? as u32;
        let c1 = cols
            .iter()
            .position(|&c| c == region.left_col)
            .ok_or(CollabError::Merge(MergeError::MissingAnchorAxis))? as u32;
        let c2 = cols
            .iter()
            .position(|&c| c == region.right_col)
            .ok_or(CollabError::Merge(MergeError::MissingAnchorAxis))? as u32;

        let rect = VisualRect::normalized(r1, c1, r2, c2);
        if rect.is_single_cell() {
            return Err(CollabError::Merge(MergeError::SingleCellRegion));
        }

        if let Some(sc) = self.state.sheets.get(&sheet) {
            for (idx, (&existing_key, reg)) in sc.merges.iter().enumerate() {
                if !reg.value {
                    continue;
                }
                let existing = MergedRegion::from(existing_key);
                if let (Some(er1), Some(er2), Some(ec1), Some(ec2)) = (
                    rows.iter().position(|&r| r == existing.top_row),
                    rows.iter().position(|&r| r == existing.bottom_row),
                    cols.iter().position(|&c| c == existing.left_col),
                    cols.iter().position(|&c| c == existing.right_col),
                ) {
                    let erect =
                        VisualRect::normalized(er1 as u32, ec1 as u32, er2 as u32, ec2 as u32);
                    if !erect.is_single_cell() && rect.intersects(erect) {
                        // Allow idempotent re-merge of exact same normalized rect.
                        if rect == erect {
                            return Ok(existing);
                        }
                        return Err(CollabError::Merge(MergeError::OverlapsExisting {
                            existing_index: idx,
                        }));
                    }
                }
            }
        }

        Ok(MergedRegion {
            top_row: rows[rect.top_row as usize],
            left_col: cols[rect.left_col as usize],
            bottom_row: rows[rect.bottom_row as usize],
            right_col: cols[rect.right_col as usize],
        })
    }

    fn find_matching_live_merges(&self, sheet: SheetId, region: MergedRegion) -> Vec<MergedRegion> {
        let Some(sc) = self.state.sheets.get(&sheet) else {
            return Vec::new();
        };
        if sc
            .merges
            .get(&MergeKey::from(region))
            .is_some_and(|r| r.value)
        {
            return vec![region];
        }
        let rows: Vec<RowId> = self.live_rows(sheet).into_iter().map(|(id, _)| id).collect();
        let cols: Vec<ColId> = self.live_cols(sheet).into_iter().map(|(id, _)| id).collect();
        let (Some(r1), Some(r2), Some(c1), Some(c2)) = (
            rows.iter().position(|&r| r == region.top_row),
            rows.iter().position(|&r| r == region.bottom_row),
            cols.iter().position(|&c| c == region.left_col),
            cols.iter().position(|&c| c == region.right_col),
        ) else {
            return Vec::new();
        };
        let target_rect = VisualRect::normalized(r1 as u32, c1 as u32, r2 as u32, c2 as u32);
        let mut matches = Vec::new();
        for (&existing_key, reg) in &sc.merges {
            if !reg.value {
                continue;
            }
            let existing = MergedRegion::from(existing_key);
            if let (Some(er1), Some(er2), Some(ec1), Some(ec2)) = (
                rows.iter().position(|&r| r == existing.top_row),
                rows.iter().position(|&r| r == existing.bottom_row),
                cols.iter().position(|&c| c == existing.left_col),
                cols.iter().position(|&c| c == existing.right_col),
            ) {
                let erect =
                    VisualRect::normalized(er1 as u32, ec1 as u32, er2 as u32, ec2 as u32);
                if erect.intersects(target_rect) {
                    matches.push(existing);
                }
            }
        }
        matches
    }

    fn adjust_merges_for_deleted_row(
        &mut self,
        sheet: SheetId,
        deleted_row: RowId,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        // Finding the row below orders every row of the sheet.
        let merged = self.state.sheets.get(&sheet).is_some_and(|s| s.merges.values().any(|m| m.value));
        if !merged {
            return Ok(());
        }
        let rows: Vec<RowId> = self.live_rows(sheet).into_iter().map(|(id, _)| id).collect();
        let cols: Vec<ColId> = self.live_cols(sheet).into_iter().map(|(id, _)| id).collect();
        let Some(v_row) = rows.iter().position(|&r| r == deleted_row) else {
            return Ok(());
        };
        let v_row = v_row as u32;

        let active: Vec<(MergedRegion, Hlc)> = self
            .state
            .sheets
            .get(&sheet)
            .map(|sc| {
                sc.merges
                    .iter()
                    .filter_map(|(&mk, r)| {
                        if r.value {
                            Some((MergedRegion::from(mk), r.hlc))
                        } else {
                            None
                        }
                    })
                    .collect()
            })
            .unwrap_or_default();

        for (m, prev_hlc) in active {
            let (Some(r1), Some(r2), Some(c1), Some(c2)) = (
                rows.iter().position(|&r| r == m.top_row),
                rows.iter().position(|&r| r == m.bottom_row),
                cols.iter().position(|&c| c == m.left_col),
                cols.iter().position(|&c| c == m.right_col),
            ) else {
                continue;
            };
            let rect = VisualRect::normalized(r1 as u32, c1 as u32, r2 as u32, c2 as u32);
            if v_row != rect.top_row && v_row != rect.bottom_row {
                continue;
            }
            // Remove old boundary merge
            let hlc_rem = self.emit_local_op(
                now_ms,
                OpPayload::SetMergeAlive {
                    sheet,
                    region: m,
                    alive: false,
                },
                dirty,
            )?;
            self.undo_mgr.record_local_change(
                prev_hlc,
                hlc_rem,
                UndoTransition::MergeAlive {
                    sheet,
                    region: m,
                    prev: true,
                    next: false,
                },
            );

            // Re-add shrunk merge if still larger than 1x1
            if rect.top_row < rect.bottom_row {
                let new_top = if v_row == rect.top_row {
                    rect.top_row + 1
                } else {
                    rect.top_row
                };
                let new_bot = if v_row == rect.bottom_row {
                    rect.bottom_row - 1
                } else {
                    rect.bottom_row
                };
                if new_top < new_bot || rect.left_col < rect.right_col {
                    let shrunk = MergedRegion {
                        top_row: rows[new_top as usize],
                        left_col: cols[rect.left_col as usize],
                        bottom_row: rows[new_bot as usize],
                        right_col: cols[rect.right_col as usize],
                    };
                    let (shrunk_prev_alive, shrunk_prev_hlc) = self
                        .state
                        .sheets
                        .get(&sheet)
                        .and_then(|s| s.merges.get(&MergeKey::from(shrunk)))
                        .map(|r| (r.value, r.hlc))
                        .unwrap_or((false, Hlc::ZERO));
                    if !shrunk_prev_alive {
                        let hlc_add = self.emit_local_op(
                            now_ms,
                            OpPayload::SetMergeAlive {
                                sheet,
                                region: shrunk,
                                alive: true,
                            },
                            dirty,
                        )?;
                        self.undo_mgr.record_local_change(
                            shrunk_prev_hlc,
                            hlc_add,
                            UndoTransition::MergeAlive {
                                sheet,
                                region: shrunk,
                                prev: false,
                                next: true,
                            },
                        );
                    }
                }
            }
        }
        Ok(())
    }

    fn dissolve_merges_broken_by_row_move(
        &mut self,
        sheet: SheetId,
        from: u32,
        to: u32,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        let rows: Vec<RowId> = self.live_rows(sheet).into_iter().map(|(id, _)| id).collect();
        let cols: Vec<ColId> = self.live_cols(sheet).into_iter().map(|(id, _)| id).collect();
        let active: Vec<(MergedRegion, Hlc)> = self
            .state
            .sheets
            .get(&sheet)
            .map(|sc| {
                sc.merges
                    .iter()
                    .filter_map(|(&mk, r)| {
                        if r.value {
                            Some((MergedRegion::from(mk), r.hlc))
                        } else {
                            None
                        }
                    })
                    .collect()
            })
            .unwrap_or_default();

        for (m, prev_hlc) in active {
            let (Some(r1), Some(r2), Some(c1), Some(c2)) = (
                rows.iter().position(|&r| r == m.top_row),
                rows.iter().position(|&r| r == m.bottom_row),
                cols.iter().position(|&c| c == m.left_col),
                cols.iter().position(|&c| c == m.right_col),
            ) else {
                continue;
            };
            let top = r1 as u32;
            let bot = r2 as u32;
            if top > bot || (c1 as u32) > (c2 as u32) {
                continue;
            }
            let new_top = map_moved_index(top, from, to);
            let new_bot = map_moved_index(bot, from, to);
            if new_top > new_bot || (new_bot - new_top) != (bot - top) {
                let hlc_rem = self.emit_local_op(
                    now_ms,
                    OpPayload::SetMergeAlive {
                        sheet,
                        region: m,
                        alive: false,
                    },
                    dirty,
                )?;
                self.undo_mgr.record_local_change(
                    prev_hlc,
                    hlc_rem,
                    UndoTransition::MergeAlive {
                        sheet,
                        region: m,
                        prev: true,
                        next: false,
                    },
                );
            }
        }
        Ok(())
    }

    fn dissolve_merges_broken_by_col_move(
        &mut self,
        sheet: SheetId,
        from: u32,
        to: u32,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        let rows: Vec<RowId> = self.live_rows(sheet).into_iter().map(|(id, _)| id).collect();
        let cols: Vec<ColId> = self.live_cols(sheet).into_iter().map(|(id, _)| id).collect();
        let active: Vec<(MergedRegion, Hlc)> = self
            .state
            .sheets
            .get(&sheet)
            .map(|sc| {
                sc.merges
                    .iter()
                    .filter_map(|(&mk, r)| {
                        if r.value {
                            Some((MergedRegion::from(mk), r.hlc))
                        } else {
                            None
                        }
                    })
                    .collect()
            })
            .unwrap_or_default();

        for (m, prev_hlc) in active {
            let (Some(r1), Some(r2), Some(c1), Some(c2)) = (
                rows.iter().position(|&r| r == m.top_row),
                rows.iter().position(|&r| r == m.bottom_row),
                cols.iter().position(|&c| c == m.left_col),
                cols.iter().position(|&c| c == m.right_col),
            ) else {
                continue;
            };
            let left = c1 as u32;
            let right = c2 as u32;
            if (r1 as u32) > (r2 as u32) || left > right {
                continue;
            }
            let new_left = map_moved_index(left, from, to);
            let new_right = map_moved_index(right, from, to);
            if new_left > new_right || (new_right - new_left) != (right - left) {
                let hlc_rem = self.emit_local_op(
                    now_ms,
                    OpPayload::SetMergeAlive {
                        sheet,
                        region: m,
                        alive: false,
                    },
                    dirty,
                )?;
                self.undo_mgr.record_local_change(
                    prev_hlc,
                    hlc_rem,
                    UndoTransition::MergeAlive {
                        sheet,
                        region: m,
                        prev: true,
                        next: false,
                    },
                );
            }
        }
        Ok(())
    }

    /// Protects collaborator data and workbook invariants on both `undo()` (`revert_to_prev = true`)
    /// and `redo()` (`revert_to_prev = false`): whenever a transition would tombstone a row,
    /// column, or sheet (`target_alive == false`), refuses to tombstone if any newer collaborator
    /// edit populated that container after `expected_hlc` or if tombstoning a sheet would remove
    /// the last visible live sheet.
    fn can_safely_apply_transition(
        &self,
        trans: &UndoTransition,
        revert_to_prev: bool,
        expected_hlc: Hlc,
    ) -> bool {
        let by_others = |hlc: Hlc, op: OpId| hlc > expected_hlc && op.peer_id != self.peer_id;
        // Another person's newer content in a cell of the container about to be hidden.
        let holds_newer = |lo: CellCoord, hi: CellCoord, col: Option<ColId>| {
            let inside = |c: ColId| col.map_or(true, |only| only == c);
            self.state
                .cells
                .range((lo.sheet, lo.row)..=(hi.sheet, hi.row))
                .any(|(_, row_vec)| {
                    row_vec.iter().any(|&(c, ref reg)| {
                        inside(c)
                            && ((!reg.is_content_empty()
                                && by_others(reg.content_hlc(), reg.content_op()))
                                || (reg.style_id() != 0
                                    && by_others(reg.style_hlc(), reg.style_op())))
                    })
                }) || self.state.sheets.get(&lo.sheet).is_some_and(|s| {
                s.comments
                    .range((lo.row, ColId(0))..=(hi.row, ColId(u64::MAX)))
                    .any(|(&(_, c), reg)| {
                        inside(c) && reg.value.is_some() && by_others(reg.hlc, reg.origin_op)
                    })
            }) || self
                .state
                .records
                .range(RecordKey::Hyperlink(lo)..=RecordKey::Hyperlink(hi))
                .any(|(key, reg)| {
                    matches!(key, RecordKey::Hyperlink(at) if inside(at.col))
                        && reg.value.is_some()
                        && by_others(reg.hlc, reg.origin_op)
                })
        };
        match *trans {
            UndoTransition::RowAlive {
                sheet,
                row,
                prev,
                next,
            } => {
                let target_alive = if revert_to_prev { prev } else { next };
                if target_alive {
                    return true;
                }
                let lo = CellCoord::new(sheet, row, ColId(0));
                let hi = CellCoord::new(sheet, row, ColId(u64::MAX));
                !holds_newer(lo, hi, None)
            }
            UndoTransition::ColAlive {
                sheet,
                col,
                prev,
                next,
            } => {
                let target_alive = if revert_to_prev { prev } else { next };
                if target_alive {
                    return true;
                }
                let lo = CellCoord::new(sheet, RowId(0), ColId(0));
                let hi = CellCoord::new(sheet, RowId(u64::MAX), ColId(u64::MAX));
                !holds_newer(lo, hi, Some(col))
            }
            UndoTransition::SheetAlive {
                sheet,
                prev,
                next,
            } => {
                let target_alive = if revert_to_prev { prev } else { next };
                if target_alive {
                    return true;
                }
                if !self.has_other_visible_live_sheet(sheet) {
                    return false;
                }
                let lo = CellCoord::new(sheet, RowId(0), ColId(0));
                let hi = CellCoord::new(sheet, RowId(u64::MAX), ColId(u64::MAX));
                if holds_newer(lo, hi, None) {
                    return false;
                }
                if let Some(sc) = self.state.sheets.get(&sheet) {
                    if by_others(sc.name.hlc, sc.name.origin_op)
                        || sc
                            .rows
                            .values()
                            .any(|r| r.alive.value && by_others(r.alive.hlc, r.alive.origin_op))
                        || sc
                            .cols
                            .values()
                            .any(|c| c.alive.value && by_others(c.alive.hlc, c.alive.origin_op))
                        || sc
                            .merges
                            .values()
                            .any(|m| m.value && by_others(m.hlc, m.origin_op))
                    {
                        return false;
                    }
                }
                true
            }
            _ => true,
        }
    }

    fn adjust_merges_for_deleted_col(
        &mut self,
        sheet: SheetId,
        deleted_col: ColId,
        now_ms: u64,
        dirty: &mut BTreeSet<CellCoord>,
    ) -> Result<(), CollabError> {
        let rows: Vec<RowId> = self.live_rows(sheet).into_iter().map(|(id, _)| id).collect();
        let cols: Vec<ColId> = self.live_cols(sheet).into_iter().map(|(id, _)| id).collect();
        let Some(v_col) = cols.iter().position(|&c| c == deleted_col) else {
            return Ok(());
        };
        let v_col = v_col as u32;

        let active: Vec<(MergedRegion, Hlc)> = self
            .state
            .sheets
            .get(&sheet)
            .map(|sc| {
                sc.merges
                    .iter()
                    .filter_map(|(&mk, r)| {
                        if r.value {
                            Some((MergedRegion::from(mk), r.hlc))
                        } else {
                            None
                        }
                    })
                    .collect()
            })
            .unwrap_or_default();

        for (m, prev_hlc) in active {
            let (Some(r1), Some(r2), Some(c1), Some(c2)) = (
                rows.iter().position(|&r| r == m.top_row),
                rows.iter().position(|&r| r == m.bottom_row),
                cols.iter().position(|&c| c == m.left_col),
                cols.iter().position(|&c| c == m.right_col),
            ) else {
                continue;
            };
            let rect = VisualRect::normalized(r1 as u32, c1 as u32, r2 as u32, c2 as u32);
            if v_col != rect.left_col && v_col != rect.right_col {
                continue;
            }
            let hlc_rem = self.emit_local_op(
                now_ms,
                OpPayload::SetMergeAlive {
                    sheet,
                    region: m,
                    alive: false,
                },
                dirty,
            )?;
            self.undo_mgr.record_local_change(
                prev_hlc,
                hlc_rem,
                UndoTransition::MergeAlive {
                    sheet,
                    region: m,
                    prev: true,
                    next: false,
                },
            );

            if rect.left_col < rect.right_col {
                let new_left = if v_col == rect.left_col {
                    rect.left_col + 1
                } else {
                    rect.left_col
                };
                let new_right = if v_col == rect.right_col {
                    rect.right_col - 1
                } else {
                    rect.right_col
                };
                if rect.top_row < rect.bottom_row || new_left < new_right {
                    let shrunk = MergedRegion {
                        top_row: rows[rect.top_row as usize],
                        left_col: cols[new_left as usize],
                        bottom_row: rows[rect.bottom_row as usize],
                        right_col: cols[new_right as usize],
                    };
                    let (shrunk_prev_alive, shrunk_prev_hlc) = self
                        .state
                        .sheets
                        .get(&sheet)
                        .and_then(|s| s.merges.get(&MergeKey::from(shrunk)))
                        .map(|r| (r.value, r.hlc))
                        .unwrap_or((false, Hlc::ZERO));
                    if !shrunk_prev_alive {
                        let hlc_add = self.emit_local_op(
                            now_ms,
                            OpPayload::SetMergeAlive {
                                sheet,
                                region: shrunk,
                                alive: true,
                            },
                            dirty,
                        )?;
                        self.undo_mgr.record_local_change(
                            shrunk_prev_hlc,
                            hlc_add,
                            UndoTransition::MergeAlive {
                                sheet,
                                region: shrunk,
                                prev: false,
                                next: true,
                            },
                        );
                    }
                }
            }
        }
        Ok(())
    }

    fn current_target_hlc(&self, target: &UndoTarget) -> Hlc {
        match *target {
            UndoTarget::SheetAlive(s) => self
                .state
                .sheets
                .get(&s)
                .map_or(Hlc::ZERO, |sc| sc.alive.hlc),
            UndoTarget::SheetName(s) => self
                .state
                .sheets
                .get(&s)
                .map_or(Hlc::ZERO, |sc| sc.name.hlc),
            UndoTarget::SheetPos(s) => self
                .state
                .sheets
                .get(&s)
                .map_or(Hlc::ZERO, |sc| sc.pos.hlc),
            UndoTarget::SheetVisible(s) => self
                .state
                .sheets
                .get(&s)
                .map_or(Hlc::ZERO, |sc| sc.visible.hlc),
            UndoTarget::SheetTabColor(s) => self
                .state
                .sheets
                .get(&s)
                .map_or(Hlc::ZERO, |sc| sc.tab_color_argb.hlc),
            UndoTarget::RowAlive(s, r) => self
                .state
                .sheets
                .get(&s)
                .and_then(|sc| sc.rows.get(&r))
                .map_or(Hlc::ZERO, |e| e.alive.hlc),
            UndoTarget::RowPos(s, r) => self
                .state
                .sheets
                .get(&s)
                .and_then(|sc| sc.rows.get(&r))
                .map_or(Hlc::ZERO, |e| e.pos.hlc),
            UndoTarget::RowMetric(s, r) => self
                .state
                .sheets
                .get(&s)
                .and_then(|sc| sc.rows.get(&r))
                .map_or(Hlc::ZERO, |e| e.metric.hlc),
            UndoTarget::ColAlive(s, c) => self
                .state
                .sheets
                .get(&s)
                .and_then(|sc| sc.cols.get(&c))
                .map_or(Hlc::ZERO, |e| e.alive.hlc),
            UndoTarget::ColPos(s, c) => self
                .state
                .sheets
                .get(&s)
                .and_then(|sc| sc.cols.get(&c))
                .map_or(Hlc::ZERO, |e| e.pos.hlc),
            UndoTarget::ColMetric(s, c) => self
                .state
                .sheets
                .get(&s)
                .and_then(|sc| sc.cols.get(&c))
                .map_or(Hlc::ZERO, |e| e.metric.hlc),
            UndoTarget::CellContent(coord) => self
                .state
                .get_cell(coord)
                .map_or(Hlc::ZERO, CompactCellReg::content_hlc),
            UndoTarget::CellStyle(coord) => self
                .state
                .get_cell(coord)
                .map_or(Hlc::ZERO, CompactCellReg::style_hlc),
            UndoTarget::CellComment(coord) => self
                .state
                .sheets
                .get(&coord.sheet)
                .and_then(|sc| sc.comments.get(&(coord.row, coord.col)))
                .map_or(Hlc::ZERO, |reg| reg.hlc),
            UndoTarget::AutoFilter(s) => self
                .state
                .sheets
                .get(&s)
                .map_or(Hlc::ZERO, |sc| sc.auto_filter.hlc),
            UndoTarget::MergeAlive(s, m) => self
                .state
                .sheets
                .get(&s)
                .and_then(|sc| sc.merges.get(&MergeKey::from(m)))
                .map_or(Hlc::ZERO, |reg| reg.hlc),
            UndoTarget::Record(ref key) => self
                .state
                .records
                .get(key)
                .map_or(Hlc::ZERO, |reg| reg.hlc),
        }
    }

    fn build_transition_payload(trans: &UndoTransition, revert_to_prev: bool) -> OpPayload {
        match trans {
            UndoTransition::SheetAlive { sheet, prev, next } => OpPayload::SetSheetAlive {
                sheet: *sheet,
                alive: if revert_to_prev { *prev } else { *next },
            },
            UndoTransition::SheetName { sheet, prev, next } => OpPayload::SetSheetName {
                sheet: *sheet,
                name: if revert_to_prev {
                    prev.clone()
                } else {
                    next.clone()
                },
            },
            UndoTransition::SheetPos { sheet, prev, next } => OpPayload::SetSheetPos {
                sheet: *sheet,
                pos: if revert_to_prev {
                    prev.clone()
                } else {
                    next.clone()
                },
            },
            UndoTransition::SheetVisible { sheet, prev, next } => OpPayload::SetSheetVisible {
                sheet: *sheet,
                visible: if revert_to_prev { *prev } else { *next },
            },
            UndoTransition::SheetTabColor { sheet, prev, next } => OpPayload::SetSheetTabColor {
                sheet: *sheet,
                argb: if revert_to_prev { *prev } else { *next },
            },
            UndoTransition::RowAlive {
                sheet,
                row,
                prev,
                next,
            } => OpPayload::SetRowAlive {
                sheet: *sheet,
                row: *row,
                alive: if revert_to_prev { *prev } else { *next },
            },
            UndoTransition::RowPos {
                sheet,
                row,
                prev,
                next,
            } => OpPayload::SetRowPos {
                sheet: *sheet,
                row: *row,
                pos: if revert_to_prev {
                    prev.clone()
                } else {
                    next.clone()
                },
            },
            UndoTransition::RowMetric {
                sheet,
                row,
                prev,
                next,
            } => OpPayload::SetRowMetric {
                sheet: *sheet,
                row: *row,
                metric: if revert_to_prev { *prev } else { *next },
            },
            UndoTransition::ColAlive {
                sheet,
                col,
                prev,
                next,
            } => OpPayload::SetColAlive {
                sheet: *sheet,
                col: *col,
                alive: if revert_to_prev { *prev } else { *next },
            },
            UndoTransition::ColPos {
                sheet,
                col,
                prev,
                next,
            } => OpPayload::SetColPos {
                sheet: *sheet,
                col: *col,
                pos: if revert_to_prev {
                    prev.clone()
                } else {
                    next.clone()
                },
            },
            UndoTransition::ColMetric {
                sheet,
                col,
                prev,
                next,
            } => OpPayload::SetColMetric {
                sheet: *sheet,
                col: *col,
                metric: if revert_to_prev { *prev } else { *next },
            },
            UndoTransition::CellContent { coord, prev, next } => OpPayload::SetCellContent {
                coord: *coord,
                content: if revert_to_prev {
                    prev.clone()
                } else {
                    next.clone()
                },
            },
            UndoTransition::CellStyle { coord, prev, next } => OpPayload::SetCellStyle {
                coord: *coord,
                style: if revert_to_prev {
                    prev.clone()
                } else {
                    next.clone()
                },
            },
            UndoTransition::CellComment { coord, prev, next } => OpPayload::SetCellComment {
                coord: *coord,
                comment: if revert_to_prev {
                    prev.clone()
                } else {
                    next.clone()
                },
            },
            UndoTransition::AutoFilter { sheet, prev, next } => OpPayload::SetAutoFilter {
                sheet: *sheet,
                filter: if revert_to_prev {
                    prev.clone()
                } else {
                    next.clone()
                },
            },
            UndoTransition::MergeAlive {
                sheet,
                region,
                prev,
                next,
            } => OpPayload::SetMergeAlive {
                sheet: *sheet,
                region: *region,
                alive: if revert_to_prev { *prev } else { *next },
            },
            UndoTransition::Record { key, prev, next } => OpPayload::SetRecord {
                key: key.clone(),
                record: if revert_to_prev {
                    prev.clone()
                } else {
                    next.clone()
                },
            },
        }
    }
}

#[derive(Clone, Copy)]
enum FastWbPatch {
    FullRebuild,
    SetCell {
        sheet: SheetId,
        row: RowId,
        col: ColId,
    },
    SetStyle(CellCoord),
    SetComment(CellCoord),
    /// Freeze Panes and AutoFilter of one sheet.
    SetView(SheetId),
    SetHyperlink(CellCoord),
    /// Conditional formats, data validations and defined names of the whole workbook.
    SetRule,
    InsertRows {
        sheet: SheetId,
        at_visual_idx: u32,
    },
    InsertCols {
        sheet: SheetId,
        at_visual_idx: u32,
    },
    SetRowMetric {
        sheet: SheetId,
        row: RowId,
        metric: AxisMetric,
    },
    SetColMetric {
        sheet: SheetId,
        col: ColId,
        metric: AxisMetric,
    },
}

#[inline]
const fn map_moved_index(idx: u32, from: u32, to: u32) -> u32 {
    if idx == from {
        to
    } else if from < to && idx > from && idx <= to {
        idx - 1
    } else if to < from && idx >= to && idx < from {
        idx + 1
    } else {
        idx
    }
}

/// Runs of `after`, the order once the entry at `from` moved to `to`, that hold what the range from
/// `ends.0` to `ends.1` held before. `None` when the range keeps its ends or has a deleted one.
fn runs_after_move<Id: StableAxisId>(
    after: &[Id],
    ends: (Id, Id),
    from: usize,
    to: usize,
) -> Option<Vec<(Id, Id)>> {
    let index = |id| after.iter().position(|&other| other == id);
    // Moving back gives the index before the move.
    let (a, b) = (index(ends.0)?, index(ends.1)?);
    let before = |i: usize| map_moved_index(i as u32, to as u32, from as u32);
    let (top, bottom) = (before(a).min(before(b)), before(a).max(before(b)));
    let mut runs: Vec<(usize, usize)> = Vec::new();
    for i in (0..after.len()).filter(|&i| (top..=bottom).contains(&before(i))) {
        match runs.last_mut() {
            Some((_, end)) if *end + 1 == i => *end = i,
            _ => runs.push((i, i)),
        }
    }
    let runs: Vec<(Id, Id)> = runs.into_iter().map(|(a, b)| (after[a], after[b])).collect();
    (runs != [ends]).then_some(runs)
}

/// Plans a safe `FracKey` rebalance window around `bad_idx`:
/// 1. First attempts depth-gated rebalancing strictly inside the contiguous self-owned span
///    (`pos_owner == local_peer_id`), leaving every bootstrap/remote anchor row untouched so
///    concurrent offline rebalances cannot shift or invert shared unmoved rows.
/// 2. Falls back to [`rebalance_around_index`] only when two adjacent foreign bounds themselves
///    sit closer than `256^{-16}` (`max_len > 16`).
fn plan_safe_axis_rebalance<Id: Copy>(
    live: &[(Id, FracKey, u32)],
    bad_idx: usize,
    local_peer_id: u32,
) -> Result<(usize, usize, Vec<FracKey>), CollabError> {
    if live[bad_idx].2 == local_peer_id {
        let mut s_lo = bad_idx;
        while s_lo > 0 && live[s_lo - 1].2 == local_peer_id {
            s_lo -= 1;
        }
        let mut s_hi = bad_idx + 1;
        while s_hi < live.len() && live[s_hi].2 == local_peer_id {
            s_hi += 1;
        }

        for min_absorb_len in [24usize, 20, 16, 13, 10, 7, 4, 3, 2, 1] {
            let mut lo = bad_idx;
            let mut hi = bad_idx + 1;
            loop {
                let prev = (lo, hi);
                while lo > s_lo
                    && (live[lo - 1].1.len() >= min_absorb_len || live[lo - 1].1 >= live[lo].1)
                {
                    lo -= 1;
                }
                while hi < s_hi
                    && (live[hi].1.len() >= min_absorb_len || live[hi - 1].1 >= live[hi].1)
                {
                    hi += 1;
                }
                if (lo, hi) == prev {
                    break;
                }
            }

            let left_bound = if lo == 0 { None } else { Some(&live[lo - 1].1) };
            let right_bound = live.get(hi).map(|(_, k, _)| k);
            if let Ok(cand) = FracKey::try_between_n(left_bound, right_bound, hi - lo) {
                let max_len = cand.iter().map(FracKey::len).max().unwrap_or(0);
                let bound_len = left_bound
                    .map_or(0, FracKey::len)
                    .max(right_bound.map_or(0, FracKey::len));
                let limit = REBALANCE_TARGET_LEN
                    .max(bound_len.saturating_add(2))
                    .min(20);
                if max_len <= limit {
                    return Ok((lo, hi, cand));
                }
            }
        }
    }

    let keys: Vec<FracKey> = live.iter().map(|(_, k, _)| k.clone()).collect();
    rebalance_around_index(&keys, bad_idx, REBALANCE_TARGET_LEN)
}

/// Stream-encodes operations directly from [`CrdtCoreState`] into an [`RsopStreamWriter`]
/// without allocating intermediate `BTreeMap<OpId, CrdtOp>`, `Vec<CrdtOp>`, or cloning cell
/// `String`s / `CellStyle`s — avoiding multi-gigabyte OOM on 2M+ cell workbooks.
fn stream_core_ops_into(
    base: &CrdtCoreState,
    only_bootstrap: bool,
    remote_sv: &StateVector,
    skip_ids: Option<&BTreeMap<OpId, CrdtOp>>,
    writer: &mut RsopStreamWriter,
) {
    let keep = |id: OpId, hlc: Hlc| -> bool {
        id.seq > 0
            && (!only_bootstrap || (hlc == Hlc::BOOTSTRAP && id.peer_id == BOOTSTRAP_PEER_ID))
            && !remote_sv.has_seen(id)
            && !skip_ids.is_some_and(|m| m.contains_key(&id))
    };

    for sc in base.sheets.values() {
        let (created, created_hlc) = sc.created_by();
        if keep(created, created_hlc) {
            writer.emit_with(|w| {
                encode_op_header(w, created, created_hlc, 0x01);
                w.write_u16_le(sc.id.0);
                w.write_str(&sc.name.value);
                encode_frackey(w, &sc.pos.value);
                encode_visibility(w, sc.visible.value);
                w.write_opt_u32_le(sc.tab_color_argb.value);
            });
        }
        if keep(sc.pos.origin_op, sc.pos.hlc) && sc.pos.origin_op != created {
            writer.emit_with(|w| {
                encode_op_header(w, sc.pos.origin_op, sc.pos.hlc, 0x04);
                w.write_u16_le(sc.id.0);
                encode_frackey(w, &sc.pos.value);
            });
        }
        if keep(sc.name.origin_op, sc.name.hlc) && sc.name.origin_op != created {
            writer.emit_with(|w| {
                encode_op_header(w, sc.name.origin_op, sc.name.hlc, 0x03);
                w.write_u16_le(sc.id.0);
                w.write_str(&sc.name.value);
            });
        }
        if keep(sc.alive.origin_op, sc.alive.hlc) && sc.alive.origin_op != created {
            writer.emit_with(|w| {
                encode_op_header(w, sc.alive.origin_op, sc.alive.hlc, 0x02);
                w.write_u16_le(sc.id.0);
                w.write_bool(sc.alive.value);
            });
        }
        if keep(sc.visible.origin_op, sc.visible.hlc) && sc.visible.origin_op != created {
            writer.emit_with(|w| {
                encode_op_header(w, sc.visible.origin_op, sc.visible.hlc, 0x07);
                w.write_u16_le(sc.id.0);
                encode_visibility(w, sc.visible.value);
            });
        }
        if keep(sc.tab_color_argb.origin_op, sc.tab_color_argb.hlc)
            && sc.tab_color_argb.origin_op != created
        {
            writer.emit_with(|w| {
                encode_op_header(w, sc.tab_color_argb.origin_op, sc.tab_color_argb.hlc, 0x08);
                w.write_u16_le(sc.id.0);
                w.write_opt_u32_le(sc.tab_color_argb.value);
            });
        }

        for re in sc.rows.values() {
            let shared_upsert = if re.alive.value
                && re.alive.origin_op.seq > 0
                && (re.alive.origin_op == re.pos.origin_op
                    || re.alive.origin_op == re.metric.origin_op)
            {
                Some((re.alive.origin_op, re.alive.hlc))
            } else if re.pos.origin_op.seq > 0 && re.pos.origin_op == re.metric.origin_op {
                Some((re.pos.origin_op, re.pos.hlc))
            } else {
                None
            };

            if let Some((uid, uhlc)) = shared_upsert {
                if keep(uid, uhlc) {
                    writer.emit_with(|w| {
                        encode_op_header(w, uid, uhlc, 0x10);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(re.id.0);
                        encode_frackey(w, &re.pos.value);
                        encode_axis_metric(w, re.metric.value);
                    });
                }
                if keep(re.pos.origin_op, re.pos.hlc) && re.pos.origin_op != uid {
                    writer.emit_with(|w| {
                        encode_op_header(w, re.pos.origin_op, re.pos.hlc, 0x12);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(re.id.0);
                        encode_frackey(w, &re.pos.value);
                    });
                }
                if keep(re.metric.origin_op, re.metric.hlc) && re.metric.origin_op != uid {
                    writer.emit_with(|w| {
                        encode_op_header(w, re.metric.origin_op, re.metric.hlc, 0x13);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(re.id.0);
                        encode_axis_metric(w, re.metric.value);
                    });
                }
                if keep(re.alive.origin_op, re.alive.hlc) && re.alive.origin_op != uid {
                    writer.emit_with(|w| {
                        encode_op_header(w, re.alive.origin_op, re.alive.hlc, 0x11);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(re.id.0);
                        w.write_bool(re.alive.value);
                    });
                }
            } else {
                if keep(re.pos.origin_op, re.pos.hlc) {
                    writer.emit_with(|w| {
                        encode_op_header(w, re.pos.origin_op, re.pos.hlc, 0x12);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(re.id.0);
                        encode_frackey(w, &re.pos.value);
                    });
                }
                if keep(re.metric.origin_op, re.metric.hlc) {
                    writer.emit_with(|w| {
                        encode_op_header(w, re.metric.origin_op, re.metric.hlc, 0x13);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(re.id.0);
                        encode_axis_metric(w, re.metric.value);
                    });
                }
                if keep(re.alive.origin_op, re.alive.hlc) {
                    writer.emit_with(|w| {
                        encode_op_header(w, re.alive.origin_op, re.alive.hlc, 0x11);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(re.id.0);
                        w.write_bool(re.alive.value);
                    });
                }
            }
        }

        for ce in sc.cols.values() {
            let shared_upsert = if ce.alive.value
                && ce.alive.origin_op.seq > 0
                && (ce.alive.origin_op == ce.pos.origin_op
                    || ce.alive.origin_op == ce.metric.origin_op)
            {
                Some((ce.alive.origin_op, ce.alive.hlc))
            } else if ce.pos.origin_op.seq > 0 && ce.pos.origin_op == ce.metric.origin_op {
                Some((ce.pos.origin_op, ce.pos.hlc))
            } else {
                None
            };

            if let Some((uid, uhlc)) = shared_upsert {
                if keep(uid, uhlc) {
                    writer.emit_with(|w| {
                        encode_op_header(w, uid, uhlc, 0x20);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(ce.id.0);
                        encode_frackey(w, &ce.pos.value);
                        encode_axis_metric(w, ce.metric.value);
                    });
                }
                if keep(ce.pos.origin_op, ce.pos.hlc) && ce.pos.origin_op != uid {
                    writer.emit_with(|w| {
                        encode_op_header(w, ce.pos.origin_op, ce.pos.hlc, 0x22);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(ce.id.0);
                        encode_frackey(w, &ce.pos.value);
                    });
                }
                if keep(ce.metric.origin_op, ce.metric.hlc) && ce.metric.origin_op != uid {
                    writer.emit_with(|w| {
                        encode_op_header(w, ce.metric.origin_op, ce.metric.hlc, 0x23);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(ce.id.0);
                        encode_axis_metric(w, ce.metric.value);
                    });
                }
                if keep(ce.alive.origin_op, ce.alive.hlc) && ce.alive.origin_op != uid {
                    writer.emit_with(|w| {
                        encode_op_header(w, ce.alive.origin_op, ce.alive.hlc, 0x21);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(ce.id.0);
                        w.write_bool(ce.alive.value);
                    });
                }
            } else {
                if keep(ce.pos.origin_op, ce.pos.hlc) {
                    writer.emit_with(|w| {
                        encode_op_header(w, ce.pos.origin_op, ce.pos.hlc, 0x22);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(ce.id.0);
                        encode_frackey(w, &ce.pos.value);
                    });
                }
                if keep(ce.metric.origin_op, ce.metric.hlc) {
                    writer.emit_with(|w| {
                        encode_op_header(w, ce.metric.origin_op, ce.metric.hlc, 0x23);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(ce.id.0);
                        encode_axis_metric(w, ce.metric.value);
                    });
                }
                if keep(ce.alive.origin_op, ce.alive.hlc) {
                    writer.emit_with(|w| {
                        encode_op_header(w, ce.alive.origin_op, ce.alive.hlc, 0x21);
                        w.write_u16_le(sc.id.0);
                        w.write_u64_le(ce.id.0);
                        w.write_bool(ce.alive.value);
                    });
                }
            }
        }

        if keep(sc.freeze.origin_op, sc.freeze.hlc) {
            writer.emit_with(|w| {
                encode_op_header(w, sc.freeze.origin_op, sc.freeze.hlc, 0x05);
                w.write_u16_le(sc.id.0);
                encode_freeze(w, sc.freeze.value);
            });
        }
        if keep(sc.auto_filter.origin_op, sc.auto_filter.hlc) {
            writer.emit_with(|w| {
                encode_op_header(w, sc.auto_filter.origin_op, sc.auto_filter.hlc, 0x06);
                w.write_u16_le(sc.id.0);
                encode_opt_auto_filter(w, sc.auto_filter.value.as_ref());
            });
        }
        for (&(row, col), reg) in &sc.comments {
            if keep(reg.origin_op, reg.hlc) {
                writer.emit_with(|w| {
                    encode_op_header(w, reg.origin_op, reg.hlc, 0x32);
                    encode_coord(w, CellCoord::new(sc.id, row, col));
                    encode_opt_comment(w, reg.value.as_ref());
                });
            }
        }
        for (&mkey, reg) in &sc.merges {
            if keep(reg.origin_op, reg.hlc) {
                writer.emit_with(|w| {
                    encode_op_header(w, reg.origin_op, reg.hlc, 0x40);
                    w.write_u16_le(sc.id.0);
                    encode_merged_region(w, MergedRegion::from(mkey));
                    w.write_bool(reg.value);
                });
            }
        }
    }

    for (&(sheet, row), row_vec) in &base.cells {
        for &(col, ref reg) in row_vec {
            let coord = CellCoord::new(sheet, row, col);
            let c_op = reg.content_op();
            let c_hlc = reg.content_hlc();
            if keep(c_op, c_hlc) {
                writer.emit_with(|w| {
                    encode_op_header(w, c_op, c_hlc, 0x30);
                    encode_coord(w, coord);
                    encode_borrowed_cell_content(
                        w,
                        base.pools.borrow_value(reg.content_value()),
                        reg.content_formula().map(|id| base.pools.str_of(id)),
                        reg.content_is_cse_array(),
                    );
                });
            }
            let s_op = reg.style_op();
            let s_hlc = reg.style_hlc();
            if keep(s_op, s_hlc) {
                writer.emit_with(|w| {
                    encode_op_header(w, s_op, s_hlc, 0x31);
                    encode_coord(w, coord);
                    encode_cell_style(w, base.pools.style_of(reg.style_id()));
                });
            }
        }
    }

    for (key, reg) in &base.records {
        if keep(reg.origin_op, reg.hlc) {
            writer.emit_with(|w| {
                encode_op_header(w, reg.origin_op, reg.hlc, 0x50);
                encode_record_key(w, key);
                encode_opt_record(w, reg.value.as_ref());
            });
        }
    }

    if keep(base.default_style.origin_op, base.default_style.hlc) {
        writer.emit_with(|w| {
            encode_op_header(
                w,
                base.default_style.origin_op,
                base.default_style.hlc,
                0x09,
            );
            encode_opt_cell_style(w, base.default_style.value.as_ref());
        });
    }
}

/// Synthesizes strictly unique-`OpId` [`CrdtOp`]s from a [`CrdtCoreState`] so even a brand-new
/// peer connecting via `RSOP` delta sync after compaction or bootstrap converges 100%.
///
/// When `only_bootstrap == true`, emits only registers still at `(Hlc::BOOTSTRAP, BOOTSTRAP_PEER_ID)`.
fn synthesize_ops_from_core(base: &CrdtCoreState, only_bootstrap: bool) -> Vec<CrdtOp> {
    let mut by_id: BTreeMap<OpId, CrdtOp> = BTreeMap::new();
    let keep = |id: OpId, hlc: Hlc| -> bool {
        id.seq > 0
            && (!only_bootstrap || (hlc == Hlc::BOOTSTRAP && id.peer_id == BOOTSTRAP_PEER_ID))
    };

    for sc in base.sheets.values() {
        let (created, created_hlc) = sc.created_by();
        if keep(created, created_hlc) {
            by_id.insert(
                created,
                CrdtOp {
                    id: created,
                    hlc: created_hlc,
                    payload: OpPayload::UpsertSheet {
                        sheet: sc.id,
                        name: sc.name.value.clone(),
                        pos: sc.pos.value.clone(),
                        visible: sc.visible.value,
                        tab_color_argb: sc.tab_color_argb.value,
                    },
                },
            );
        }
        if keep(sc.pos.origin_op, sc.pos.hlc) && sc.pos.origin_op != created {
            by_id.insert(
                sc.pos.origin_op,
                CrdtOp {
                    id: sc.pos.origin_op,
                    hlc: sc.pos.hlc,
                    payload: OpPayload::SetSheetPos {
                        sheet: sc.id,
                        pos: sc.pos.value.clone(),
                    },
                },
            );
        }
        if keep(sc.name.origin_op, sc.name.hlc) && sc.name.origin_op != created {
            by_id.insert(
                sc.name.origin_op,
                CrdtOp {
                    id: sc.name.origin_op,
                    hlc: sc.name.hlc,
                    payload: OpPayload::SetSheetName {
                        sheet: sc.id,
                        name: sc.name.value.clone(),
                    },
                },
            );
        }
        if keep(sc.alive.origin_op, sc.alive.hlc) && sc.alive.origin_op != created {
            by_id.insert(
                sc.alive.origin_op,
                CrdtOp {
                    id: sc.alive.origin_op,
                    hlc: sc.alive.hlc,
                    payload: OpPayload::SetSheetAlive {
                        sheet: sc.id,
                        alive: sc.alive.value,
                    },
                },
            );
        }
        if keep(sc.visible.origin_op, sc.visible.hlc) && sc.visible.origin_op != created {
            by_id.insert(
                sc.visible.origin_op,
                CrdtOp {
                    id: sc.visible.origin_op,
                    hlc: sc.visible.hlc,
                    payload: OpPayload::SetSheetVisible {
                        sheet: sc.id,
                        visible: sc.visible.value,
                    },
                },
            );
        }
        if keep(sc.tab_color_argb.origin_op, sc.tab_color_argb.hlc)
            && sc.tab_color_argb.origin_op != created
        {
            by_id.insert(
                sc.tab_color_argb.origin_op,
                CrdtOp {
                    id: sc.tab_color_argb.origin_op,
                    hlc: sc.tab_color_argb.hlc,
                    payload: OpPayload::SetSheetTabColor {
                        sheet: sc.id,
                        argb: sc.tab_color_argb.value,
                    },
                },
            );
        }

        for re in sc.rows.values() {
            let shared_upsert = if re.alive.value
                && re.alive.origin_op.seq > 0
                && (re.alive.origin_op == re.pos.origin_op
                    || re.alive.origin_op == re.metric.origin_op)
            {
                Some((re.alive.origin_op, re.alive.hlc))
            } else if re.pos.origin_op.seq > 0 && re.pos.origin_op == re.metric.origin_op {
                Some((re.pos.origin_op, re.pos.hlc))
            } else {
                None
            };

            if let Some((uid, uhlc)) = shared_upsert {
                if keep(uid, uhlc) {
                    by_id.insert(
                        uid,
                        CrdtOp {
                            id: uid,
                            hlc: uhlc,
                            payload: OpPayload::UpsertRow {
                                sheet: sc.id,
                                row: re.id,
                                pos: re.pos.value.clone(),
                                metric: re.metric.value,
                            },
                        },
                    );
                }
                if keep(re.pos.origin_op, re.pos.hlc) && re.pos.origin_op != uid {
                    by_id.insert(
                        re.pos.origin_op,
                        CrdtOp {
                            id: re.pos.origin_op,
                            hlc: re.pos.hlc,
                            payload: OpPayload::SetRowPos {
                                sheet: sc.id,
                                row: re.id,
                                pos: re.pos.value.clone(),
                            },
                        },
                    );
                }
                if keep(re.metric.origin_op, re.metric.hlc) && re.metric.origin_op != uid {
                    by_id.insert(
                        re.metric.origin_op,
                        CrdtOp {
                            id: re.metric.origin_op,
                            hlc: re.metric.hlc,
                            payload: OpPayload::SetRowMetric {
                                sheet: sc.id,
                                row: re.id,
                                metric: re.metric.value,
                            },
                        },
                    );
                }
                if keep(re.alive.origin_op, re.alive.hlc) && re.alive.origin_op != uid {
                    by_id.insert(
                        re.alive.origin_op,
                        CrdtOp {
                            id: re.alive.origin_op,
                            hlc: re.alive.hlc,
                            payload: OpPayload::SetRowAlive {
                                sheet: sc.id,
                                row: re.id,
                                alive: re.alive.value,
                            },
                        },
                    );
                }
            } else {
                if keep(re.pos.origin_op, re.pos.hlc) {
                    by_id.insert(
                        re.pos.origin_op,
                        CrdtOp {
                            id: re.pos.origin_op,
                            hlc: re.pos.hlc,
                            payload: OpPayload::SetRowPos {
                                sheet: sc.id,
                                row: re.id,
                                pos: re.pos.value.clone(),
                            },
                        },
                    );
                }
                if keep(re.metric.origin_op, re.metric.hlc) {
                    by_id.insert(
                        re.metric.origin_op,
                        CrdtOp {
                            id: re.metric.origin_op,
                            hlc: re.metric.hlc,
                            payload: OpPayload::SetRowMetric {
                                sheet: sc.id,
                                row: re.id,
                                metric: re.metric.value,
                            },
                        },
                    );
                }
                if keep(re.alive.origin_op, re.alive.hlc) {
                    by_id.insert(
                        re.alive.origin_op,
                        CrdtOp {
                            id: re.alive.origin_op,
                            hlc: re.alive.hlc,
                            payload: OpPayload::SetRowAlive {
                                sheet: sc.id,
                                row: re.id,
                                alive: re.alive.value,
                            },
                        },
                    );
                }
            }
        }

        for ce in sc.cols.values() {
            let shared_upsert = if ce.alive.value
                && ce.alive.origin_op.seq > 0
                && (ce.alive.origin_op == ce.pos.origin_op
                    || ce.alive.origin_op == ce.metric.origin_op)
            {
                Some((ce.alive.origin_op, ce.alive.hlc))
            } else if ce.pos.origin_op.seq > 0 && ce.pos.origin_op == ce.metric.origin_op {
                Some((ce.pos.origin_op, ce.pos.hlc))
            } else {
                None
            };

            if let Some((uid, uhlc)) = shared_upsert {
                if keep(uid, uhlc) {
                    by_id.insert(
                        uid,
                        CrdtOp {
                            id: uid,
                            hlc: uhlc,
                            payload: OpPayload::UpsertCol {
                                sheet: sc.id,
                                col: ce.id,
                                pos: ce.pos.value.clone(),
                                metric: ce.metric.value,
                            },
                        },
                    );
                }
                if keep(ce.pos.origin_op, ce.pos.hlc) && ce.pos.origin_op != uid {
                    by_id.insert(
                        ce.pos.origin_op,
                        CrdtOp {
                            id: ce.pos.origin_op,
                            hlc: ce.pos.hlc,
                            payload: OpPayload::SetColPos {
                                sheet: sc.id,
                                col: ce.id,
                                pos: ce.pos.value.clone(),
                            },
                        },
                    );
                }
                if keep(ce.metric.origin_op, ce.metric.hlc) && ce.metric.origin_op != uid {
                    by_id.insert(
                        ce.metric.origin_op,
                        CrdtOp {
                            id: ce.metric.origin_op,
                            hlc: ce.metric.hlc,
                            payload: OpPayload::SetColMetric {
                                sheet: sc.id,
                                col: ce.id,
                                metric: ce.metric.value,
                            },
                        },
                    );
                }
                if keep(ce.alive.origin_op, ce.alive.hlc) && ce.alive.origin_op != uid {
                    by_id.insert(
                        ce.alive.origin_op,
                        CrdtOp {
                            id: ce.alive.origin_op,
                            hlc: ce.alive.hlc,
                            payload: OpPayload::SetColAlive {
                                sheet: sc.id,
                                col: ce.id,
                                alive: ce.alive.value,
                            },
                        },
                    );
                }
            } else {
                if keep(ce.pos.origin_op, ce.pos.hlc) {
                    by_id.insert(
                        ce.pos.origin_op,
                        CrdtOp {
                            id: ce.pos.origin_op,
                            hlc: ce.pos.hlc,
                            payload: OpPayload::SetColPos {
                                sheet: sc.id,
                                col: ce.id,
                                pos: ce.pos.value.clone(),
                            },
                        },
                    );
                }
                if keep(ce.metric.origin_op, ce.metric.hlc) {
                    by_id.insert(
                        ce.metric.origin_op,
                        CrdtOp {
                            id: ce.metric.origin_op,
                            hlc: ce.metric.hlc,
                            payload: OpPayload::SetColMetric {
                                sheet: sc.id,
                                col: ce.id,
                                metric: ce.metric.value,
                            },
                        },
                    );
                }
                if keep(ce.alive.origin_op, ce.alive.hlc) {
                    by_id.insert(
                        ce.alive.origin_op,
                        CrdtOp {
                            id: ce.alive.origin_op,
                            hlc: ce.alive.hlc,
                            payload: OpPayload::SetColAlive {
                                sheet: sc.id,
                                col: ce.id,
                                alive: ce.alive.value,
                            },
                        },
                    );
                }
            }
        }

        let mut push = |id: OpId, hlc: Hlc, payload: OpPayload| {
            if keep(id, hlc) {
                by_id.insert(id, CrdtOp { id, hlc, payload });
            }
        };
        push(
            sc.freeze.origin_op,
            sc.freeze.hlc,
            OpPayload::SetSheetFreeze {
                sheet: sc.id,
                freeze: sc.freeze.value,
            },
        );
        push(
            sc.auto_filter.origin_op,
            sc.auto_filter.hlc,
            OpPayload::SetAutoFilter {
                sheet: sc.id,
                filter: sc.auto_filter.value.clone(),
            },
        );
        for (&(row, col), reg) in &sc.comments {
            push(
                reg.origin_op,
                reg.hlc,
                OpPayload::SetCellComment {
                    coord: CellCoord::new(sc.id, row, col),
                    comment: reg.value.clone(),
                },
            );
        }

        for (&mkey, reg) in &sc.merges {
            if keep(reg.origin_op, reg.hlc) {
                by_id.insert(
                    reg.origin_op,
                    CrdtOp {
                        id: reg.origin_op,
                        hlc: reg.hlc,
                        payload: OpPayload::SetMergeAlive {
                            sheet: sc.id,
                            region: MergedRegion::from(mkey),
                            alive: reg.value,
                        },
                    },
                );
            }
        }
    }

    for (&(sheet, row), row_vec) in &base.cells {
        for &(col, ref reg) in row_vec {
            let coord = CellCoord::new(sheet, row, col);
            let c_op = reg.content_op();
            let c_hlc = reg.content_hlc();
            if keep(c_op, c_hlc) {
                by_id.insert(
                    c_op,
                    CrdtOp {
                        id: c_op,
                        hlc: c_hlc,
                        payload: OpPayload::SetCellContent {
                            coord,
                            content: reg.to_cell_content(&base.pools),
                        },
                    },
                );
            }
            let s_op = reg.style_op();
            let s_hlc = reg.style_hlc();
            if keep(s_op, s_hlc) {
                by_id.insert(
                    s_op,
                    CrdtOp {
                        id: s_op,
                        hlc: s_hlc,
                        payload: OpPayload::SetCellStyle {
                            coord,
                            style: base.pools.style_of(reg.style_id()).clone(),
                        },
                    },
                );
            }
        }
    }

    for (key, reg) in &base.records {
        if keep(reg.origin_op, reg.hlc) {
            by_id.insert(
                reg.origin_op,
                CrdtOp {
                    id: reg.origin_op,
                    hlc: reg.hlc,
                    payload: OpPayload::SetRecord {
                        key: key.clone(),
                        record: reg.value.clone(),
                    },
                },
            );
        }
    }

    if keep(base.default_style.origin_op, base.default_style.hlc) {
        by_id.insert(
            base.default_style.origin_op,
            CrdtOp {
                id: base.default_style.origin_op,
                hlc: base.default_style.hlc,
                payload: OpPayload::SetDefaultStyle {
                    style: base.default_style.value.clone(),
                },
            },
        );
    }

    let mut ops: Vec<CrdtOp> = by_id.into_values().collect();
    ops.sort_by_key(|op| (op.hlc, op.id));
    ops
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::oplog::encode_rsop_delta;
    use rspreadsheet_model::{CellStyle, SheetStore, StyleTable};

    #[test]
    fn style_table_overflow_never_panics_across_import_materialize_snapshot_and_local_patch() {
        const TOTAL_STYLES: u32 = 65_600;
        const COLS_PER_ROW: u32 = 100;
        const ROWS_NEEDED: u32 = TOTAL_STYLES.div_ceil(COLS_PER_ROW);

        let mut wb = Workbook::empty();
        let sheet = SheetStore::with_dimensions(SheetId(0), "Sheet1", ROWS_NEEDED, COLS_PER_ROW);
        assert!(wb.push_sheet(sheet).is_ok());

        let mut replica = CollabReplica::new(1);
        replica.bootstrap_from_workbook(&wb, 1_700_000_000_000);

        let row_ids: Vec<RowId> = wb
            .sheet(SheetId(0))
            .expect("sheet 0")
            .rows
            .iter()
            .map(|(_, id)| id)
            .collect();
        let col_ids: Vec<ColId> = wb
            .sheet(SheetId(0))
            .expect("sheet 0")
            .cols
            .iter()
            .map(|(_, id)| id)
            .collect();

        // Build 65,600 distinct `SetCellStyle` ops (> StyleTable::MAX_CAPACITY = 65,536)
        // in a single remote RSOP delta targeting 65,600 distinct cells.
        let mut ops = Vec::with_capacity(TOTAL_STYLES as usize);
        let remote_peer = 2u32;
        for i in 0..TOTAL_STYLES {
            let r = row_ids[(i / COLS_PER_ROW) as usize];
            let c = col_ids[(i % COLS_PER_ROW) as usize];
            let seq = u64::from(i) + 1;
            let style = CellStyle {
                fg_argb: Some(0xFF00_0000 | (i + 1)),
                ..CellStyle::default()
            };
            ops.push(CrdtOp {
                id: OpId::new(remote_peer, seq),
                hlc: Hlc::new(
                    1_700_000_001_000 + u64::from(i / 65_536),
                    (i % 65_536) as u16,
                    remote_peer,
                ),
                payload: OpPayload::SetCellStyle {
                    coord: CellCoord::new(SheetId(0), r, c),
                    style,
                },
            });
        }
        let encoded_delta = encode_rsop_delta(&ops);

        // 1. `import_remote_delta` -> hits `try_apply_ops_incrementally` (`wb.styles.try_intern`).
        let import_res = replica.import_remote_delta(&mut wb, &encoded_delta, 1_700_000_002_000);
        assert!(
            import_res.is_ok(),
            "import_remote_delta must not panic or fail on >65,536 styles: {import_res:?}"
        );
        assert_eq!(wb.styles.len(), StyleTable::MAX_CAPACITY);

        // Overflow cell falls back cleanly to `StyleId::DEFAULT`.
        let last_r = row_ids[((TOTAL_STYLES - 1) / COLS_PER_ROW) as usize];
        let last_c = col_ids[((TOTAL_STYLES - 1) % COLS_PER_ROW) as usize];
        assert_eq!(
            wb.sheet(SheetId(0)).expect("sheet 0").get_style(last_r, last_c),
            StyleId::DEFAULT
        );

        // 2. `materialize_workbook` -> hits full materialization path (`wb.styles.try_intern`).
        let mat_wb = replica.state.materialize_workbook();
        assert_eq!(mat_wb.styles.len(), StyleTable::MAX_CAPACITY);
        assert_eq!(
            mat_wb
                .sheet(SheetId(0))
                .expect("sheet 0")
                .get_style(last_r, last_c),
            StyleId::DEFAULT
        );

        // 3. `export_compacted_snapshot` + `import_compacted_snapshot` -> full snapshot roundtrip.
        let snap_bytes = replica.export_compacted_snapshot(&wb);
        let mut wb_replayed = Workbook::empty();
        let mut rep_replayed = CollabReplica::new(3);
        let snap_res = rep_replayed.import_compacted_snapshot(&mut wb_replayed, &snap_bytes);
        assert!(snap_res.is_ok(), "import_compacted_snapshot must succeed: {snap_res:?}");
        assert_eq!(wb_replayed.styles.len(), StyleTable::MAX_CAPACITY);

        // 4. `try_apply_local_mutation(SetStyle)` when `wb.styles` is already at MAX_CAPACITY
        //    -> hits `FastWbPatch::SetStyle` (`wb.styles.try_intern`).
        let overflow_local_style = CellStyle {
            fg_argb: Some(0xFFEE_DDCC),
            bold: true,
            ..CellStyle::default()
        };
        let local_res = replica.try_apply_local_mutation(
            &mut wb,
            LocalMutation::SetStyle {
                sheet: SheetId(0),
                row: row_ids[0],
                col: col_ids[0],
                style: overflow_local_style,
            },
            1_700_000_003_000,
        );
        assert!(
            local_res.is_ok(),
            "local SetCellStyle at StyleTable::MAX_CAPACITY must not panic: {local_res:?}"
        );
        assert_eq!(wb.styles.len(), StyleTable::MAX_CAPACITY);
        assert_eq!(
            wb.sheet(SheetId(0))
                .expect("sheet 0")
                .get_style(row_ids[0], col_ids[0]),
            StyleId::DEFAULT
        );

        // 5. Also verify 65,600 sequential distinct `SetCellStyle` ops targeting the SAME cell A1
        //    across deltas (matching single-cell poisoning vector) never panics!
        let mut wb_a1 = Workbook::empty();
        assert!(
            wb_a1
                .push_sheet(SheetStore::with_dimensions(SheetId(0), "Sheet1", 4, 4))
                .is_ok()
        );
        let mut rep_a1 = CollabReplica::new(1);
        rep_a1.bootstrap_from_workbook(&wb_a1, 1_700_000_000_000);
        let a1_r = wb_a1.sheet(SheetId(0)).expect("sheet 0").rows.id_at(0).expect("r0");
        let a1_c = wb_a1.sheet(SheetId(0)).expect("sheet 0").cols.id_at(0).expect("c0");
        let a1_coord = CellCoord::new(SheetId(0), a1_r, a1_c);

        // Apply 1 op per delta in batches? Even sending 1-op deltas 65,600 times hits
        // `try_apply_ops_incrementally` 65,600 times on A1! Keep it super fast with pre-allocated vec.
        for i in 0..TOTAL_STYLES {
            let seq = u64::from(i) + 1;
            let op = CrdtOp {
                id: OpId::new(remote_peer, seq),
                hlc: Hlc::new(
                    1_700_000_010_000 + u64::from(i / 65_536),
                    (i % 65_536) as u16,
                    remote_peer,
                ),
                payload: OpPayload::SetCellStyle {
                    coord: a1_coord,
                    style: CellStyle {
                        bg_argb: Some(0xFF00_0000 | (i + 1)),
                        ..CellStyle::default()
                    },
                },
            };
            let delta = encode_rsop_delta(&[op]);
            assert!(
                rep_a1
                    .import_remote_delta(&mut wb_a1, &delta, 1_700_000_011_000)
                    .is_ok()
            );
        }
        assert_eq!(wb_a1.styles.len(), StyleTable::MAX_CAPACITY);
        assert_eq!(
            wb_a1.sheet(SheetId(0)).expect("sheet 0").get_style(a1_r, a1_c),
            StyleId::DEFAULT
        );
        let mat_a1 = rep_a1.state.materialize_workbook();
        assert!(mat_a1.styles.len() <= StyleTable::MAX_CAPACITY);
    }

    #[test]
    fn bootstrap_shares_arc_str_and_streaming_export_matches_snapshot_and_deltas() {
        use crate::snapshot::encode_compacted_state;

        let mut wb = Workbook::empty();
        let bold = wb.styles.intern(CellStyle {
            bold: true,
            bg_argb: Some(0xFFDD_EEFF),
            ..CellStyle::default()
        });
        let s1 = wb.strings.intern("Công ty cổ phần ABC");
        let s2 = wb.strings.intern("Sản phẩm 001");
        let mut sheet = SheetStore::with_dimensions(SheetId(0), "Trang 1", 64, 8);
        for r in 0..64u32 {
            let rid = sheet.rows.id_at(r).unwrap();
            let mut row_cells = vec![
                (0, CellValue::Text(s1), None, bold),
                (1, CellValue::Text(s2), None, StyleId::DEFAULT),
                (2, CellValue::Number(f64::from(r) * 1.5), None, bold),
                (3, CellValue::Bool(r % 2 == 0), None, StyleId::DEFAULT),
            ];
            sheet.try_bulk_load_row_cells(rid, &mut row_cells).unwrap();
        }
        wb.push_sheet(sheet).unwrap();

        let mut rep_a = CollabReplica::new(1);
        rep_a.bootstrap_from_workbook(&wb, 1_700_000_000_000);

        // 1. Verify Arc<str> pointer sharing between Workbook::strings and CollabReplica pools.
        let wb_arc = wb.strings.get_arc(s1);
        let pool_id = *rep_a.state.pools.string_to_id.get(&*wb_arc).unwrap();
        assert!(Arc::ptr_eq(&wb_arc, &rep_a.state.pools.strings[pool_id as usize]));

        // 2. Post-bootstrap edit (triggers bootstrap_overwritten) + streaming snapshot bit-for-bit parity.
        let r0 = wb.sheets[0].rows.id_at(0).unwrap();
        let c0 = wb.sheets[0].cols.id_at(0).unwrap();
        let _ = rep_a.apply_local_mutation(
            &mut wb,
            LocalMutation::SetCellContent {
                sheet: SheetId(0),
                row: r0,
                col: c0,
                content: CellContent {
                    value: CrdtValue::Text("Đã cập nhật".to_string()),
                    formula: None,
                    is_cse_array: false,
                },
            },
            1_700_000_001_000,
        );

        let streamed_snap = rep_a.export_compacted_snapshot(&wb);
        let legacy_snap = encode_compacted_state(&rep_a.build_compacted_state());
        assert_eq!(streamed_snap, legacy_snap);

        // 3. Streaming single delta + chunked deltas + without-attachments convergence.
        let delta_all = rep_a.export_delta_since(&[]).unwrap();
        let mut wb_b = Workbook::empty();
        let mut rep_b = CollabReplica::new(2);
        rep_b
            .import_remote_delta(&mut wb_b, &delta_all, 1_700_000_002_000)
            .unwrap();
        let text_at = |book: &Workbook, r: u32, c: u32| match book.sheets[0].get_value_at(r, c) {
            CellValue::Text(sid) => book.strings.get(sid).to_owned(),
            other => panic!("expected Text, got {other:?}"),
        };
        assert_eq!(text_at(&wb_b, 0, 0), "Đã cập nhật");
        assert_eq!(text_at(&wb_b, 1, 0), "Công ty cổ phần ABC");
        assert_eq!(wb_b.sheets[0].get_value_at(63, 2), CellValue::Number(63.0 * 1.5));

        let chunks = rep_a.export_deltas_since(&[], 4096).unwrap();
        assert!(chunks.len() >= 2);
        let mut wb_c = Workbook::empty();
        let mut rep_c = CollabReplica::new(3);
        for chunk in &chunks {
            assert!(chunk.len() <= 4096);
            rep_c
                .import_remote_delta(&mut wb_c, chunk, 1_700_000_003_000)
                .unwrap();
        }
        assert_eq!(
            rep_c.state.materialize_workbook(),
            rep_b.state.materialize_workbook()
        );
        let dec_b = decode_compacted_state(&rep_b.export_compacted_snapshot(&wb_b)).unwrap();
        let dec_c = decode_compacted_state(&rep_c.export_compacted_snapshot(&wb_c)).unwrap();
        assert_eq!(dec_c.state_vector, dec_b.state_vector);
        assert_eq!(dec_c.cells, dec_b.cells);
        assert_eq!(dec_c.sheets, dec_b.sheets);

        // 4. Compacted-base streaming delta convergence.
        rep_a.compact_oplog();
        let delta_compacted = rep_a.export_delta_since(&[]).unwrap();
        let mut wb_d = Workbook::empty();
        let mut rep_d = CollabReplica::new(4);
        rep_d
            .import_remote_delta(&mut wb_d, &delta_compacted, 1_700_000_004_000)
            .unwrap();
        assert_eq!(
            rep_d.state.materialize_workbook(),
            rep_b.state.materialize_workbook()
        );
    }
}
