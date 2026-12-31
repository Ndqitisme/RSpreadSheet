//! Time-Travel (`checkout_at`) & Compacted Snapshot Binary Serialization (`RSSN v2`)
//! preventing unbounded RAM op-log growth in long-running collaborative sessions.

use std::collections::{BTreeMap, HashSet};

use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    AnchorPoint, AutoFilterState, AxisMetric, BorderEdge, BorderStyle, CellBorders, CellComment,
    CellCoord, CellExtra, CellStyle, CfValueObject, ColId, ColumnFilter, ColumnFilterKind,
    ComparisonOperator, ConditionalFormatKind, ConditionalFormatRule, DataBarAxisPosition,
    DataBarDirection, DataBarExt, DataValidationKind, DataValidationRule, DefinedName,
    DrawingAnchor, DrawingEditAs, DrawingHAlign, DrawingKind, DrawingVAlign, DxfStyle,
    FilterCondition, FilterPeriod, HeaderFooterSetup, Hyperlink, IconSetKind, InitialAnchorCoords, MediaAsset,
    MediaId, MediaMime, MediaPayload, MediaStore, PageMargins, PageOrder, PageOrientation,
    PageSetup, PaperSize, RichTextRun, RowId, RuleId, SheetDrawing, SheetId, SheetVisibility,
    SortOrder, SortSpec, StableRange, TableColumnDef, TableDef, TableStyleInfo, TextOperator,
    TimePeriod, TotalsRowFunction, UnderlineStyle, UnknownPartsStore, ValidationErrorStyle,
};

use crate::error::CollabError;
use crate::frackey::FracKey;
use crate::hlc::Hlc;
use crate::oplog::{
    CellContent, FreezePanes, OpId, StateVector, chart_of_content, content_of_chart, VarReader, VarWriter, decode_axis_metric, decode_cell_content,
    decode_cell_style, decode_coord, decode_frackey, decode_freeze, decode_opt_cell_style, decode_opt_comment, decode_hlc, decode_merged_region,
    decode_op_id, decode_visibility, encode_axis_metric, encode_cell_content, encode_cell_style,
    encode_coord, encode_frackey, encode_freeze, encode_opt_cell_style, encode_opt_comment, encode_hlc, encode_merged_region, encode_op_id,
    encode_visibility,
};
use crate::records::{
    Record, RecordKey, Records, UsedAxes, anchor_record, chart_cell, chart_key_of_cell, decode_opt_record, decode_record_key, encode_opt_record, encode_record_key,
};
use crate::replica::{
    AxisEntry, BOOTSTRAP_PEER_ID, CellRegister, LwwReg, MergeKey, SheetBaselineMeta, SheetCrdt,
    WorkbookBaseline, materialize,
};

/// 5-byte magic header for `RSSN v2` compacted snapshots.
pub const RSSN_MAGIC: [u8; 5] = *b"RSSN\x02";
/// Written by 0.1.0, which kept frozen panes, the filter and notes outside the shared registers.
const RSSN_V1_MAGIC: [u8; 5] = *b"RSSN\x01";
/// Optional backwards-compatible `RSSN v2` trailer storing `wb_baseline.media` + per-sheet `drawings`.
const RSSN_MEDIA_DRAWINGS_MAGIC: [u8; 5] = *b"RSMD\x01";
/// Optional backwards-compatible `RSSN v2` trailer storing per-sheet `x14:dataBar` extension metadata.
const RSSN_DATABAR_EXTS_MAGIC: [u8; 5] = *b"RSDB\x01";

/// Compacted CRDT snapshot capturing the exact winning LWW register states, tombstones,
/// [`StateVector`], maximum [`Hlc`], and baseline workbook metadata in $O(\text{cells + axes})$
/// space without historical op-log bloat.
#[derive(Clone, PartialEq, Debug)]
pub struct CompactedState {
    pub max_hlc: Hlc,
    pub state_vector: StateVector,
    pub wb_baseline: WorkbookBaseline,
    pub default_style: LwwReg<Option<CellStyle>>,
    pub sheets: BTreeMap<SheetId, SheetCrdt>,
    pub cells: BTreeMap<CellCoord, CellRegister>,
    pub records: Records,
}

impl Default for CompactedState {
    fn default() -> Self {
        Self {
            max_hlc: Hlc::ZERO,
            state_vector: StateVector::new(),
            wb_baseline: WorkbookBaseline::default(),
            default_style: LwwReg::zero(None),
            sheets: BTreeMap::new(),
            cells: BTreeMap::new(),
            records: Records::new(),
        }
    }
}

/// Encodes a [`CompactedState`] into `RSSN v2` binary format.
pub fn encode_compacted_state(snap: &CompactedState) -> Vec<u8> {
    encode_compacted_state_streaming(
        snap.max_hlc,
        &snap.state_vector,
        &snap.wb_baseline,
        &snap.default_style,
        &snap.sheets,
        &snap.records,
        snap.cells.len(),
        |w| {
            for (&coord, reg) in &snap.cells {
                encode_coord(w, coord);
                encode_lww(w, &reg.content, encode_cell_content);
                encode_lww(w, &reg.style, encode_cell_style);
            }
        },
    )
}

/// Streams a compacted snapshot (`RSSN v2`) directly into a single wire buffer without
/// materializing an intermediate `CompactedState::cells: BTreeMap<CellCoord, CellRegister>`.
///
/// The caller must emit exactly `cell_count` cells inside `emit_cells` in strictly ascending
/// `CellCoord` order, matching `encode_compacted_state` bit-for-bit.
#[allow(clippy::too_many_arguments)]
pub(crate) fn encode_compacted_state_streaming<F>(
    max_hlc: Hlc,
    state_vector: &StateVector,
    wb_baseline: &WorkbookBaseline,
    default_style: &LwwReg<Option<CellStyle>>,
    sheets: &BTreeMap<SheetId, SheetCrdt>,
    records: &Records,
    cell_count: usize,
    emit_cells: F,
) -> Vec<u8>
where
    F: FnOnce(&mut VarWriter),
{
    let mut w = VarWriter::with_capacity(64 + cell_count.saturating_mul(24));
    w.write_raw(&RSSN_MAGIC);
    encode_hlc(&mut w, max_hlc);
    state_vector.encode_body(&mut w);
    encode_workbook_baseline(&mut w, wb_baseline);
    encode_lww(&mut w, default_style, |w, st| {
        encode_opt_cell_style(w, st.as_ref());
    });

    w.write_var_u32(sheets.len() as u32);
    for sheet in sheets.values() {
        encode_sheet_crdt(&mut w, sheet);
    }

    let charts: Vec<_> = records.iter().filter_map(|(key, reg)| Some((chart_cell(key)?, reg))).collect();
    w.write_var_u32((cell_count + charts.len()) as u32);
    emit_cells(&mut w);
    for (coord, reg) in &charts {
        encode_coord(&mut w, *coord);
        encode_lww(&mut w, reg, |w, record| encode_cell_content(w, &content_of_chart(record.as_ref())));
        encode_lww(&mut w, &LwwReg::zero(CellStyle::default()), encode_cell_style);
    }

    w.write_var_u32((records.len() - charts.len()) as u32);
    for (key, reg) in records.iter().filter(|(key, _)| chart_cell(key).is_none()) {
        encode_record_key(&mut w, key);
        encode_lww(&mut w, reg, |w, record| encode_opt_record(w, record.as_ref()));
    }

    let has_drawings = sheets.values().any(|s| !s.baseline.drawings.is_empty());
    if !wb_baseline.media.is_empty() || has_drawings {
        w.write_raw(&RSSN_MEDIA_DRAWINGS_MAGIC);
        encode_media_store(&mut w, &wb_baseline.media);
        let drawing_sheets: Vec<(&SheetId, &Vec<SheetDrawing>)> = sheets
            .iter()
            .filter(|(_, s)| !s.baseline.drawings.is_empty())
            .map(|(id, s)| (id, &s.baseline.drawings))
            .collect();
        w.write_var_u32(drawing_sheets.len() as u32);
        for (sid, drawings) in drawing_sheets {
            w.write_u16_le(sid.0);
            encode_sheet_drawings(&mut w, drawings);
        }
    }

    let databar_sheets: Vec<(&SheetId, &BTreeMap<RuleId, DataBarExt>)> = sheets
        .iter()
        .filter(|(_, s)| !s.baseline.data_bar_exts.is_empty())
        .map(|(id, s)| (id, &s.baseline.data_bar_exts))
        .collect();
    if !databar_sheets.is_empty() {
        w.write_raw(&RSSN_DATABAR_EXTS_MAGIC);
        w.write_var_u32(databar_sheets.len() as u32);
        for (sid, exts) in databar_sheets {
            w.write_u16_le(sid.0);
            encode_data_bar_exts(&mut w, exts);
        }
    }

    w.into_bytes()
}

/// Decodes a [`CompactedState`] from `RSSN v2` (or the older `v1`) binary format with strict bounds checking.
pub fn decode_compacted_state(bytes: &[u8]) -> Result<CompactedState, CollabError> {
    let mut r = VarReader::new(bytes);
    let v1 = bytes.starts_with(&RSSN_V1_MAGIC);
    r.expect_magic(if v1 { &RSSN_V1_MAGIC } else { &RSSN_MAGIC }, "RSSN v2")?;
    let max_hlc = decode_hlc(&mut r)?;
    let mut state_vector = StateVector::decode_body(&mut r)?;
    let mut old_records = Vec::new();
    let mut wb_baseline = decode_workbook_baseline(&mut r, v1.then_some(&mut old_records))?;
    let default_style = if v1 {
        LwwReg::zero(None)
    } else {
        decode_lww(&mut r, decode_opt_cell_style)?
    };

    let sheet_count = r.read_var_u32("CompactedState.sheet_count")? as usize;
    if sheet_count.saturating_mul(16) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "CompactedState.sheets",
        });
    }
    let mut sheets = BTreeMap::new();
    for _ in 0..sheet_count {
        let s = if v1 {
            decode_sheet_crdt_v1(&mut r, &mut state_vector, &mut old_records)?
        } else {
            decode_sheet_crdt(&mut r, None)?
        };
        if sheets.insert(s.id, s).is_some() {
            return Err(CollabError::CorruptedPayload {
                context: "duplicate SheetId in RSSN snapshot",
            });
        }
    }

    let cell_count = r.read_var_u32("CompactedState.cell_count")? as usize;
    // Each cell record uses >= 18 bytes (`coord:18 + 2 LWW registers`).
    if cell_count.saturating_mul(18) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "CompactedState.cells",
        });
    }
    let mut cells = BTreeMap::new();
    let mut charts = Records::new();
    for _ in 0..cell_count {
        let coord = decode_coord(&mut r)?;
        let content: LwwReg<CellContent> = decode_lww(&mut r, decode_cell_content)?;
        let style: LwwReg<CellStyle> = decode_lww(&mut r, decode_cell_style)?;
        if let Some(key) = chart_key_of_cell(coord) {
            let chart = chart_of_content(&content.value)?;
            charts.insert(key, LwwReg::new(chart, content.hlc, content.origin_op));
            continue;
        }
        if cells.insert(coord, CellRegister { content, style }).is_some() {
            return Err(CollabError::CorruptedPayload {
                context: "duplicate CellCoord in RSSN snapshot",
            });
        }
    }

    let record_count = match v1 {
        true => 0,
        false => r.read_var_u32("CompactedState.record_count")? as usize,
    };
    if record_count.saturating_mul(14) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "CompactedState.records",
        });
    }
    let mut records = charts;
    for _ in 0..record_count {
        let key = decode_record_key(&mut r)?;
        let reg = decode_lww(&mut r, |r| decode_opt_record(r, &key))?;
        if records.insert(key, reg).is_some() {
            return Err(CollabError::CorruptedPayload {
                context: "duplicate record in RSSN snapshot",
            });
        }
    }

    if !v1 && r.has_prefix(&RSSN_MEDIA_DRAWINGS_MAGIC) {
        r.expect_magic(&RSSN_MEDIA_DRAWINGS_MAGIC, "RSMD v1")?;
        wb_baseline.media = decode_media_store(&mut r)?;
        let ds_count = r.read_var_u32("RSMD.sheet_count")? as usize;
        if ds_count.saturating_mul(3) > r.remaining() {
            return Err(CollabError::TruncatedBuffer {
                context: "RSMD.sheets",
            });
        }
        for _ in 0..ds_count {
            let sid = SheetId(r.read_u16_le("RSMD.sheet_id")?);
            let drawings = decode_sheet_drawings(&mut r)?;
            if let Some(sc) = sheets.get_mut(&sid) {
                sc.baseline.drawings = drawings;
            }
        }
    }

    if !v1 && r.has_prefix(&RSSN_DATABAR_EXTS_MAGIC) {
        r.expect_magic(&RSSN_DATABAR_EXTS_MAGIC, "RSDB v1")?;
        let db_count = r.read_var_u32("RSDB.sheet_count")? as usize;
        if db_count.saturating_mul(3) > r.remaining() {
            return Err(CollabError::TruncatedBuffer {
                context: "RSDB.sheets",
            });
        }
        for _ in 0..db_count {
            let sid = SheetId(r.read_u16_le("RSDB.sheet_id")?);
            let exts = decode_data_bar_exts(&mut r)?;
            if let Some(sc) = sheets.get_mut(&sid) {
                sc.baseline.data_bar_exts = exts;
            }
        }
    }

    r.expect_eof()?;
    let mut snap = CompactedState {
        max_hlc,
        state_vector,
        wb_baseline,
        default_style,
        sheets,
        cells,
        records,
    };
    if !old_records.is_empty() {
        let wb = materialize(&snap);
        for (key, record) in old_records {
            let record = anchor_record(&wb, &key, record, &mut UsedAxes::new());
            let op = next_bootstrap_op(&mut snap.state_vector);
            snap.records
                .insert(key, LwwReg::new(Some(record), Hlc::BOOTSTRAP, op));
        }
    }
    Ok(snap)
}

/* ============================================================================
 * Helpers for LWW Register & Baseline Metadata Encoding
 * ============================================================================ */

fn encode_lww<T, F>(w: &mut VarWriter, reg: &LwwReg<T>, encode_val: F)
where
    F: FnOnce(&mut VarWriter, &T),
{
    encode_hlc(w, reg.hlc);
    encode_op_id(w, reg.origin_op);
    encode_val(w, &reg.value);
}

fn decode_lww<T, F>(r: &mut VarReader<'_>, decode_val: F) -> Result<LwwReg<T>, CollabError>
where
    F: FnOnce(&mut VarReader<'_>) -> Result<T, CollabError>,
{
    let hlc = decode_hlc(r)?;
    let origin_op = decode_op_id(r)?;
    let value = decode_val(r)?;
    Ok(LwwReg {
        value,
        hlc,
        origin_op,
    })
}

fn encode_workbook_baseline(w: &mut VarWriter, base: &WorkbookBaseline) {
    w.write_u16_le(base.active_sheet.0);
    w.write_bool(base.date_system_1904);
    // Preserved OpenXML UnknownPartsStore
    w.write_var_u32(base.unknown_parts.raw_zip_entries.len() as u32);
    for (path, data) in &base.unknown_parts.raw_zip_entries {
        w.write_str(path);
        w.write_bytes(data);
    }
    match &base.unknown_parts.workbook_ext_lst {
        Some(ext) => {
            w.write_u8(1);
            w.write_bytes(ext);
        }
        None => w.write_u8(0),
    }
    w.write_bytes(&base.unknown_parts.preserved_content_types);
    w.write_bytes(&base.unknown_parts.preserved_workbook_rels);
}

pub(crate) fn encode_defined_name(w: &mut VarWriter, dn: &DefinedName) {
    w.write_str(&dn.name);
    match dn.scope {
        Some(sid) => {
            w.write_u8(1);
            w.write_u16_le(sid.0);
        }
        None => w.write_u8(0),
    }
    w.write_str(&dn.formula);
    w.write_opt_str(dn.comment.as_deref());
    w.write_bool(dn.hidden);
}

pub(crate) fn decode_defined_name(r: &mut VarReader<'_>) -> Result<DefinedName, CollabError> {
    Ok(DefinedName {
        name: r.read_str("DefinedName.name")?,
        scope: match r.read_u8("DefinedName.scope_flag")? {
            0 => None,
            1 => Some(SheetId(r.read_u16_le("DefinedName.scope")?)),
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "DefinedName.scope_flag",
                });
            }
        },
        formula: r.read_str("DefinedName.formula")?,
        comment: r.read_opt_str("DefinedName.comment")?,
        hidden: r.read_bool("DefinedName.hidden")?,
    })
}

/// `names` receives the defined names, which `v1` stored here.
fn decode_workbook_baseline(
    r: &mut VarReader<'_>,
    names: Option<&mut Vec<(RecordKey, Record)>>,
) -> Result<WorkbookBaseline, CollabError> {
    let active_sheet = SheetId(r.read_u16_le("WorkbookBaseline.active_sheet")?);
    let date_system_1904 = r.read_bool("WorkbookBaseline.date_system_1904")?;
    if let Some(names) = names {
        for _ in 0..r.read_var_u32("WorkbookBaseline.defined_names")? {
            let name = decode_defined_name(r)?;
            let key = RecordKey::defined_name(name.scope, &name.name);
            names.push((key, Record::DefinedName(name)));
        }
    }

    let zip_count = r.read_var_u32("UnknownPartsStore.raw_zip_entries")? as usize;
    if zip_count.saturating_mul(2) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "UnknownPartsStore.raw_zip_entries",
        });
    }
    let mut raw_zip_entries = BTreeMap::new();
    for _ in 0..zip_count {
        let path = r.read_str("UnknownPartsStore.path")?;
        let data = r.read_bytes("UnknownPartsStore.data")?;
        raw_zip_entries.insert(path, std::sync::Arc::from(data));
    }
    let workbook_ext_lst = match r.read_u8("UnknownPartsStore.workbook_ext_lst_flag")? {
        0 => None,
        1 => Some(r.read_bytes("UnknownPartsStore.workbook_ext_lst")?),
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "UnknownPartsStore.workbook_ext_lst_flag",
            });
        }
    };
    let preserved_content_types = r.read_bytes("UnknownPartsStore.preserved_content_types")?;
    let preserved_workbook_rels = r.read_bytes("UnknownPartsStore.preserved_workbook_rels")?;

    Ok(WorkbookBaseline {
        active_sheet,
        date_system_1904,
        unknown_parts: UnknownPartsStore {
            raw_zip_entries,
            workbook_ext_lst,
            preserved_content_types,
            preserved_workbook_rels,
        },
        media: rspreadsheet_model::MediaStore::default(),
    })
}

fn encode_sheet_crdt(w: &mut VarWriter, sheet: &SheetCrdt) {
    w.write_u16_le(sheet.id.0);
    encode_lww(w, &sheet.pos, encode_frackey);
    encode_lww(w, &sheet.alive, |w, &b| w.write_bool(b));
    encode_lww(w, &sheet.name, |w, s| w.write_str(s));
    encode_lww(w, &sheet.visible, |w, &v| encode_visibility(w, v));
    encode_lww(w, &sheet.tab_color_argb, |w, &c| w.write_opt_u32_le(c));

    // Baseline sheet settings
    w.write_u16_le(sheet.baseline.default_row_px);
    w.write_u16_le(sheet.baseline.default_col_px);
    match &sheet.baseline.raw_ext_lst {
        Some(ext) => {
            w.write_u8(1);
            w.write_bytes(ext);
        }
        None => w.write_u8(0),
    }
    encode_page_setup(w, &sheet.baseline.page_setup);
    encode_cell_extras(w, &sheet.baseline.extras);
    encode_tables(w, &sheet.baseline.tables);

    w.write_var_u32(sheet.rows.len() as u32);
    for entry in sheet.rows.values() {
        w.write_u64_le(entry.id.0);
        encode_lww(w, &entry.pos, encode_frackey);
        encode_lww(w, &entry.alive, |w, &b| w.write_bool(b));
        encode_lww(w, &entry.metric, |w, &m| encode_axis_metric(w, m));
    }

    w.write_var_u32(sheet.cols.len() as u32);
    for entry in sheet.cols.values() {
        w.write_u64_le(entry.id.0);
        encode_lww(w, &entry.pos, encode_frackey);
        encode_lww(w, &entry.alive, |w, &b| w.write_bool(b));
        encode_lww(w, &entry.metric, |w, &m| encode_axis_metric(w, m));
    }

    w.write_var_u32(sheet.merges.len() as u32);
    for (&mkey, reg) in &sheet.merges {
        encode_merged_region(w, mkey.into());
        encode_lww(w, reg, |w, &b| w.write_bool(b));
    }

    encode_lww(w, &sheet.freeze, |w, &f| encode_freeze(w, f));
    encode_lww(w, &sheet.auto_filter, |w, f| {
        encode_opt_auto_filter(w, f.as_ref())
    });
    w.write_var_u32(sheet.comments.len() as u32);
    for (&(rid, cid), reg) in &sheet.comments {
        w.write_u64_le(rid.0);
        w.write_u64_le(cid.0);
        encode_lww(w, reg, |w, c| encode_opt_comment(w, c.as_ref()));
    }
}

/// Turns what `v1` kept as plain settings into registers, as if the bootstrap peer had set them.
fn decode_sheet_crdt_v1(
    r: &mut VarReader<'_>,
    seen: &mut StateVector,
    records: &mut Vec<(RecordKey, Record)>,
) -> Result<SheetCrdt, CollabError> {
    let mut settings = V1Settings::default();
    let mut sheet = decode_sheet_crdt(r, Some(&mut settings))?;
    records.append(&mut settings.records);
    let mut origin = || next_bootstrap_op(seen);
    if settings.freeze != FreezePanes::default() {
        sheet.freeze = LwwReg::new(settings.freeze, Hlc::BOOTSTRAP, origin());
    }
    if settings.auto_filter.is_some() {
        sheet.auto_filter = LwwReg::new(settings.auto_filter, Hlc::BOOTSTRAP, origin());
    }
    for (&at, extra) in &mut sheet.baseline.extras {
        if let Some(comment) = extra.comment.take() {
            let reg = LwwReg::new(Some(comment), Hlc::BOOTSTRAP, origin());
            sheet.comments.insert(at, reg);
        }
        if let Some(link) = extra.hyperlink.take() {
            let at = CellCoord::new(sheet.id, at.0, at.1);
            records.push((RecordKey::Hyperlink(at), Record::Hyperlink(link)));
        }
    }
    Ok(sheet)
}

#[derive(Default)]
struct V1Settings {
    freeze: FreezePanes,
    auto_filter: Option<AutoFilterState>,
    records: Vec<(RecordKey, Record)>,
}

fn next_bootstrap_op(seen: &mut StateVector) -> OpId {
    let op = OpId::new(BOOTSTRAP_PEER_ID, seen.max_seq_for_peer(BOOTSTRAP_PEER_ID) + 1);
    seen.mark_seen(op);
    op
}

/// `v1` receives the settings that version stored with the sheet; it has none of the registers.
fn decode_sheet_crdt(
    r: &mut VarReader<'_>,
    mut v1: Option<&mut V1Settings>,
) -> Result<SheetCrdt, CollabError> {
    let id = SheetId(r.read_u16_le("SheetCrdt.id")?);
    let pos: LwwReg<FracKey> = decode_lww(r, decode_frackey)?;
    let alive: LwwReg<bool> = decode_lww(r, |r| r.read_bool("SheetCrdt.alive"))?;
    let name: LwwReg<String> = decode_lww(r, |r| r.read_str("SheetCrdt.name"))?;
    let visible: LwwReg<SheetVisibility> = decode_lww(r, decode_visibility)?;
    let tab_color_argb: LwwReg<Option<u32>> =
        decode_lww(r, |r| r.read_opt_u32_le("SheetCrdt.tab_color"))?;

    let default_row_px = r.read_u16_le("SheetBaseline.default_row_px")?;
    let default_col_px = r.read_u16_le("SheetBaseline.default_col_px")?;
    if let Some(v1) = &mut v1 {
        v1.freeze = decode_freeze(r)?;
    }
    let raw_ext_lst = match r.read_u8("SheetBaseline.raw_ext_lst_flag")? {
        0 => None,
        1 => Some(r.read_bytes("SheetBaseline.raw_ext_lst")?),
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "SheetBaseline.raw_ext_lst_flag",
            });
        }
    };
    let page_setup = decode_page_setup(r)?;
    let extras = decode_cell_extras(r)?;
    if let Some(v1) = &mut v1 {
        for nth in 1..=r.read_var_u32("ConditionalFormats.count")? {
            let rule = decode_conditional_format(r, RuleId(nth.into()))?;
            let key = RecordKey::ConditionalFormat(id, rule.id);
            v1.records.push((key, Record::ConditionalFormat(rule)));
        }
        for nth in 1..=r.read_var_u32("DataValidations.count")? {
            let rule = decode_data_validation(r, RuleId(nth.into()))?;
            let key = RecordKey::DataValidation(id, rule.id);
            v1.records.push((key, Record::DataValidation(rule)));
        }
        v1.auto_filter = decode_opt_auto_filter(r)?;
    }
    let tables = decode_tables(r)?;

    let row_count = r.read_var_u32("SheetCrdt.row_count")? as usize;
    if row_count.saturating_mul(20) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "SheetCrdt.rows",
        });
    }
    let mut rows = BTreeMap::new();
    for _ in 0..row_count {
        let rid = RowId(r.read_u64_le("RowId")?);
        let r_pos = decode_lww(r, decode_frackey)?;
        let r_alive = decode_lww(r, |r| r.read_bool("Row.alive"))?;
        let r_metric: LwwReg<AxisMetric> = decode_lww(r, decode_axis_metric)?;
        if rows
            .insert(
                rid,
                AxisEntry {
                    id: rid,
                    pos: r_pos,
                    alive: r_alive,
                    metric: r_metric,
                },
            )
            .is_some()
        {
            return Err(CollabError::CorruptedPayload {
                context: "duplicate RowId in RSSN snapshot",
            });
        }
    }

    let col_count = r.read_var_u32("SheetCrdt.col_count")? as usize;
    if col_count.saturating_mul(20) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "SheetCrdt.cols",
        });
    }
    let mut cols = BTreeMap::new();
    for _ in 0..col_count {
        let cid = ColId(r.read_u64_le("ColId")?);
        let c_pos = decode_lww(r, decode_frackey)?;
        let c_alive = decode_lww(r, |r| r.read_bool("Col.alive"))?;
        let c_metric: LwwReg<AxisMetric> = decode_lww(r, decode_axis_metric)?;
        if cols
            .insert(
                cid,
                AxisEntry {
                    id: cid,
                    pos: c_pos,
                    alive: c_alive,
                    metric: c_metric,
                },
            )
            .is_some()
        {
            return Err(CollabError::CorruptedPayload {
                context: "duplicate ColId in RSSN snapshot",
            });
        }
    }

    let merge_count = r.read_var_u32("SheetCrdt.merge_count")? as usize;
    if merge_count.saturating_mul(32) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "SheetCrdt.merges",
        });
    }
    let mut merges = BTreeMap::new();
    for _ in 0..merge_count {
        let region = decode_merged_region(r)?;
        let reg = decode_lww(r, |r| r.read_bool("Merge.alive"))?;
        if merges.insert(MergeKey::from(region), reg).is_some() {
            return Err(CollabError::CorruptedPayload {
                context: "duplicate MergedRegion in RSSN snapshot",
            });
        }
    }

    let (freeze, auto_filter, comment_count) = if v1.is_some() {
        (LwwReg::zero(FreezePanes::default()), LwwReg::zero(None), 0)
    } else {
        (
            decode_lww(r, decode_freeze)?,
            decode_lww(r, decode_opt_auto_filter)?,
            r.read_var_u32("SheetCrdt.comment_count")? as usize,
        )
    };
    if comment_count.saturating_mul(17) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "SheetCrdt.comments",
        });
    }
    let mut comments = BTreeMap::new();
    for _ in 0..comment_count {
        let rid = RowId(r.read_u64_le("Comment.row")?);
        let cid = ColId(r.read_u64_le("Comment.col")?);
        let reg = decode_lww(r, decode_opt_comment)?;
        if comments.insert((rid, cid), reg).is_some() {
            return Err(CollabError::CorruptedPayload {
                context: "duplicate cell comment in RSSN snapshot",
            });
        }
    }

    Ok(SheetCrdt {
        id,
        pos,
        alive,
        name,
        visible,
        tab_color_argb,
        rows,
        cols,
        merges,
        freeze,
        auto_filter,
        comments,
        baseline: SheetBaselineMeta {
            default_row_px,
            default_col_px,
            tables,
            drawings: Vec::new(),
            page_setup,
            raw_ext_lst,
            extras,
            data_bar_exts: BTreeMap::new(),
        },
    })
}

pub(crate) fn encode_page_setup(w: &mut VarWriter, ps: &PageSetup) {
    if *ps == PageSetup::default() {
        w.write_u8(0);
        return;
    }
    w.write_u8(1);
    match ps.paper_size {
        PaperSize::Letter => w.write_u8(0),
        PaperSize::Legal => w.write_u8(1),
        PaperSize::A3 => w.write_u8(2),
        PaperSize::A4 => w.write_u8(3),
        PaperSize::CustomMm {
            width_mm,
            height_mm,
        } => {
            w.write_u8(4);
            w.write_u32_le(width_mm.to_bits());
            w.write_u32_le(height_mm.to_bits());
        }
    }
    w.write_u8(match ps.orientation {
        PageOrientation::Portrait => 0,
        PageOrientation::Landscape => 1,
    });
    w.write_u16_le(ps.scale_percent);
    let flags = (if ps.use_fit_to_page { 0x01 } else { 0 })
        | (if ps.print_gridlines { 0x02 } else { 0 })
        | (if ps.print_headings { 0x04 } else { 0 })
        | (if ps.black_and_white { 0x08 } else { 0 })
        | (if ps.center_horizontally { 0x10 } else { 0 })
        | (if ps.center_vertically { 0x20 } else { 0 })
        | (if matches!(ps.page_order, PageOrder::OverThenDown) {
            0x40
        } else {
            0
        });
    w.write_u8(flags);
    encode_opt_u16(w, ps.fit_to_width);
    encode_opt_u16(w, ps.fit_to_height);
    w.write_u64_le(ps.margins.left_in.to_bits());
    w.write_u64_le(ps.margins.right_in.to_bits());
    w.write_u64_le(ps.margins.top_in.to_bits());
    w.write_u64_le(ps.margins.bottom_in.to_bits());
    w.write_u64_le(ps.margins.header_in.to_bits());
    w.write_u64_le(ps.margins.footer_in.to_bits());
    match ps.print_area {
        Some(sr) => {
            w.write_u8(1);
            w.write_u64_le(sr.start_row.0);
            w.write_u64_le(sr.start_col.0);
            w.write_u64_le(sr.end_row.0);
            w.write_u64_le(sr.end_col.0);
        }
        None => w.write_u8(0),
    }
    match ps.print_title_rows {
        Some((r1, r2)) => {
            w.write_u8(1);
            w.write_u64_le(r1.0);
            w.write_u64_le(r2.0);
        }
        None => w.write_u8(0),
    }
    match ps.print_title_cols {
        Some((c1, c2)) => {
            w.write_u8(1);
            w.write_u64_le(c1.0);
            w.write_u64_le(c2.0);
        }
        None => w.write_u8(0),
    }
    w.write_var_u32(ps.manual_row_breaks.len() as u32);
    for &rid in &ps.manual_row_breaks {
        w.write_u64_le(rid.0);
    }
    w.write_var_u32(ps.manual_col_breaks.len() as u32);
    for &cid in &ps.manual_col_breaks {
        w.write_u64_le(cid.0);
    }
    w.write_bool(ps.header_footer.different_odd_even);
    w.write_bool(ps.header_footer.different_first);
    w.write_opt_str(ps.header_footer.odd_header.as_deref());
    w.write_opt_str(ps.header_footer.odd_footer.as_deref());
    w.write_opt_str(ps.header_footer.even_header.as_deref());
    w.write_opt_str(ps.header_footer.even_footer.as_deref());
    w.write_opt_str(ps.header_footer.first_header.as_deref());
    w.write_opt_str(ps.header_footer.first_footer.as_deref());
}

pub(crate) fn decode_page_setup(r: &mut VarReader<'_>) -> Result<PageSetup, CollabError> {
    match r.read_u8("PageSetup.flag")? {
        0 => Ok(PageSetup::default()),
        1 => {
            let paper_size = match r.read_u8("PageSetup.paper_size")? {
                0 => PaperSize::Letter,
                1 => PaperSize::Legal,
                2 => PaperSize::A3,
                3 => PaperSize::A4,
                4 => PaperSize::CustomMm {
                    width_mm: f32::from_bits(r.read_u32_le("PaperSize.width_mm")?),
                    height_mm: f32::from_bits(r.read_u32_le("PaperSize.height_mm")?),
                },
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "PageSetup.paper_size",
                    });
                }
            };
            let orientation = match r.read_u8("PageSetup.orientation")? {
                0 => PageOrientation::Portrait,
                1 => PageOrientation::Landscape,
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "PageSetup.orientation",
                    });
                }
            };
            let scale_percent = r.read_u16_le("PageSetup.scale_percent")?;
            let flags = r.read_u8("PageSetup.flags")?;
            if (flags & 0x80) != 0 {
                return Err(CollabError::CorruptedPayload {
                    context: "PageSetup.flags reserved bit",
                });
            }
            let fit_to_width = decode_opt_u16(r, "PageSetup.fit_to_width")?;
            let fit_to_height = decode_opt_u16(r, "PageSetup.fit_to_height")?;
            let margins = PageMargins {
                left_in: f64::from_bits(r.read_u64_le("PageMargins.left_in")?),
                right_in: f64::from_bits(r.read_u64_le("PageMargins.right_in")?),
                top_in: f64::from_bits(r.read_u64_le("PageMargins.top_in")?),
                bottom_in: f64::from_bits(r.read_u64_le("PageMargins.bottom_in")?),
                header_in: f64::from_bits(r.read_u64_le("PageMargins.header_in")?),
                footer_in: f64::from_bits(r.read_u64_le("PageMargins.footer_in")?),
            };
            let print_area = match r.read_u8("PageSetup.print_area_flag")? {
                0 => None,
                1 => Some(StableRange {
                    start_row: RowId(r.read_u64_le("print_area.start_row")?),
                    start_col: ColId(r.read_u64_le("print_area.start_col")?),
                    end_row: RowId(r.read_u64_le("print_area.end_row")?),
                    end_col: ColId(r.read_u64_le("print_area.end_col")?),
                }),
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "PageSetup.print_area_flag",
                    });
                }
            };
            let print_title_rows = match r.read_u8("PageSetup.print_title_rows_flag")? {
                0 => None,
                1 => Some((
                    RowId(r.read_u64_le("print_title_rows.0")?),
                    RowId(r.read_u64_le("print_title_rows.1")?),
                )),
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "PageSetup.print_title_rows_flag",
                    });
                }
            };
            let print_title_cols = match r.read_u8("PageSetup.print_title_cols_flag")? {
                0 => None,
                1 => Some((
                    ColId(r.read_u64_le("print_title_cols.0")?),
                    ColId(r.read_u64_le("print_title_cols.1")?),
                )),
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "PageSetup.print_title_cols_flag",
                    });
                }
            };
            let rb_count = r.read_var_u32("PageSetup.manual_row_breaks")? as usize;
            if rb_count.saturating_mul(8) > r.remaining() {
                return Err(CollabError::TruncatedBuffer {
                    context: "PageSetup.manual_row_breaks",
                });
            }
            let mut manual_row_breaks = Vec::with_capacity(rb_count);
            for _ in 0..rb_count {
                manual_row_breaks.push(RowId(r.read_u64_le("manual_row_break")?));
            }
            let cb_count = r.read_var_u32("PageSetup.manual_col_breaks")? as usize;
            if cb_count.saturating_mul(8) > r.remaining() {
                return Err(CollabError::TruncatedBuffer {
                    context: "PageSetup.manual_col_breaks",
                });
            }
            let mut manual_col_breaks = Vec::with_capacity(cb_count);
            for _ in 0..cb_count {
                manual_col_breaks.push(ColId(r.read_u64_le("manual_col_break")?));
            }
            let header_footer = HeaderFooterSetup {
                different_odd_even: r.read_bool("HeaderFooter.different_odd_even")?,
                different_first: r.read_bool("HeaderFooter.different_first")?,
                odd_header: r.read_opt_str("HeaderFooter.odd_header")?,
                odd_footer: r.read_opt_str("HeaderFooter.odd_footer")?,
                even_header: r.read_opt_str("HeaderFooter.even_header")?,
                even_footer: r.read_opt_str("HeaderFooter.even_footer")?,
                first_header: r.read_opt_str("HeaderFooter.first_header")?,
                first_footer: r.read_opt_str("HeaderFooter.first_footer")?,
            };
            Ok(PageSetup {
                paper_size,
                orientation,
                scale_percent,
                use_fit_to_page: (flags & 0x01) != 0,
                fit_to_width,
                fit_to_height,
                margins,
                print_area,
                print_title_rows,
                print_title_cols,
                manual_row_breaks,
                manual_col_breaks,
                print_gridlines: (flags & 0x02) != 0,
                print_headings: (flags & 0x04) != 0,
                black_and_white: (flags & 0x08) != 0,
                center_horizontally: (flags & 0x10) != 0,
                center_vertically: (flags & 0x20) != 0,
                page_order: if (flags & 0x40) != 0 {
                    PageOrder::OverThenDown
                } else {
                    PageOrder::DownThenOver
                },
                header_footer,
            })
        }
        _ => Err(CollabError::CorruptedPayload {
            context: "PageSetup.flag",
        }),
    }
}

fn encode_opt_u16(w: &mut VarWriter, opt: Option<u16>) {
    match opt {
        Some(v) => {
            w.write_u8(1);
            w.write_u16_le(v);
        }
        None => w.write_u8(0),
    }
}

fn decode_opt_u16(r: &mut VarReader<'_>, context: &'static str) -> Result<Option<u16>, CollabError> {
    match r.read_u8(context)? {
        0 => Ok(None),
        1 => Ok(Some(r.read_u16_le(context)?)),
        _ => Err(CollabError::CorruptedPayload { context }),
    }
}

fn encode_cell_extras(w: &mut VarWriter, extras: &BTreeMap<(RowId, ColId), CellExtra>) {
    w.write_var_u32(extras.len() as u32);
    for (&(rid, cid), extra) in extras {
        w.write_u64_le(rid.0);
        w.write_u64_le(cid.0);
        w.write_bool(extra.checkbox);
        match &extra.comment {
            Some(c) => {
                w.write_u8(1);
                w.write_str(&c.author);
                w.write_str(&c.text);
                w.write_bool(c.resolved);
            }
            None => w.write_u8(0),
        }
        match &extra.hyperlink {
            Some(h) => {
                w.write_u8(1);
                encode_hyperlink(w, h);
            }
            None => w.write_u8(0),
        }
        match &extra.rich_text {
            Some(runs) => {
                w.write_u8(1);
                w.write_var_u32(runs.len() as u32);
                for run in runs {
                    w.write_str(&run.text);
                    w.write_opt_str(run.font_family.as_deref());
                    match run.font_size_pt {
                        Some(pt) => {
                            w.write_u8(1);
                            w.write_u32_le(pt.to_bits());
                        }
                        None => w.write_u8(0),
                    }
                    let rf = (if run.bold { 0x01 } else { 0 })
                        | (if run.italic { 0x02 } else { 0 })
                        | (if run.strike { 0x04 } else { 0 });
                    w.write_u8(rf);
                    w.write_u8(run.underline as u8);
                    w.write_opt_u32_le(run.fg_argb);
                }
            }
            None => w.write_u8(0),
        }
    }
}

fn decode_cell_extras(
    r: &mut VarReader<'_>,
) -> Result<BTreeMap<(RowId, ColId), CellExtra>, CollabError> {
    let count = r.read_var_u32("CellExtras.count")? as usize;
    if count.saturating_mul(20) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "CellExtras",
        });
    }
    let mut out = BTreeMap::new();
    for _ in 0..count {
        let rid = RowId(r.read_u64_le("CellExtra.row")?);
        let cid = ColId(r.read_u64_le("CellExtra.col")?);
        let checkbox = r.read_bool("CellExtra.checkbox")?;
        let comment = match r.read_u8("CellExtra.comment_flag")? {
            0 => None,
            1 => Some(CellComment {
                author: r.read_str("CellComment.author")?,
                text: r.read_str("CellComment.text")?,
                resolved: r.read_bool("CellComment.resolved")?,
            }),
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "CellExtra.comment_flag",
                });
            }
        };
        let hyperlink = match r.read_u8("CellExtra.hyperlink_flag")? {
            0 => None,
            1 => Some(decode_hyperlink(r)?),
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "CellExtra.hyperlink_flag",
                });
            }
        };
        let rich_text = match r.read_u8("CellExtra.rich_text_flag")? {
            0 => None,
            1 => {
                let run_count = r.read_var_u32("RichText.run_count")? as usize;
                if run_count.saturating_mul(6) > r.remaining() {
                    return Err(CollabError::TruncatedBuffer {
                        context: "RichText.runs",
                    });
                }
                let mut runs = Vec::with_capacity(run_count);
                for _ in 0..run_count {
                    let text = r.read_str("RichTextRun.text")?;
                    let font_family = r.read_opt_str("RichTextRun.font_family")?;
                    let font_size_pt = match r.read_u8("RichTextRun.font_size_flag")? {
                        0 => None,
                        1 => Some(f32::from_bits(r.read_u32_le("RichTextRun.font_size_pt")?)),
                        _ => {
                            return Err(CollabError::CorruptedPayload {
                                context: "RichTextRun.font_size_flag",
                            });
                        }
                    };
                    let rf = r.read_u8("RichTextRun.flags")?;
                    if (rf & !0x07) != 0 {
                        return Err(CollabError::CorruptedPayload {
                            context: "RichTextRun.flags reserved bit",
                        });
                    }
                    let underline = match r.read_u8("RichTextRun.underline")? {
                        0 => UnderlineStyle::None,
                        1 => UnderlineStyle::Single,
                        2 => UnderlineStyle::Double,
                        3 => UnderlineStyle::SingleAccounting,
                        4 => UnderlineStyle::DoubleAccounting,
                        _ => {
                            return Err(CollabError::CorruptedPayload {
                                context: "RichTextRun.underline",
                            });
                        }
                    };
                    let fg_argb = r.read_opt_u32_le("RichTextRun.fg_argb")?;
                    runs.push(RichTextRun {
                        text,
                        font_family,
                        font_size_pt,
                        bold: (rf & 0x01) != 0,
                        italic: (rf & 0x02) != 0,
                        underline,
                        strike: (rf & 0x04) != 0,
                        fg_argb,
                    });
                }
                Some(runs)
            }
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "CellExtra.rich_text_flag",
                });
            }
        };
        out.insert(
            (rid, cid),
            CellExtra {
                rich_text,
                comment,
                hyperlink,
                checkbox,
            },
        );
    }
    Ok(out)
}

pub(crate) fn encode_hyperlink(w: &mut VarWriter, h: &Hyperlink) {
    w.write_str(&h.target);
    w.write_opt_str(h.location.as_deref());
    w.write_opt_str(h.tooltip.as_deref());
    w.write_opt_str(h.display.as_deref());
}

pub(crate) fn decode_hyperlink(r: &mut VarReader<'_>) -> Result<Hyperlink, CollabError> {
    Ok(Hyperlink {
        target: r.read_str("Hyperlink.target")?,
        location: r.read_opt_str("Hyperlink.location")?,
        tooltip: r.read_opt_str("Hyperlink.tooltip")?,
        display: r.read_opt_str("Hyperlink.display")?,
    })
}

/* ============================================================================
 * Worksheet Rules Encoding: Conditional Formatting, Validation, AutoFilter, Tables
 * ============================================================================ */

fn encode_stable_range(w: &mut VarWriter, sr: StableRange) {
    w.write_u64_le(sr.start_row.0);
    w.write_u64_le(sr.start_col.0);
    w.write_u64_le(sr.end_row.0);
    w.write_u64_le(sr.end_col.0);
}

fn decode_stable_range(r: &mut VarReader<'_>) -> Result<StableRange, CollabError> {
    Ok(StableRange {
        start_row: RowId(r.read_u64_le("StableRange.start_row")?),
        start_col: ColId(r.read_u64_le("StableRange.start_col")?),
        end_row: RowId(r.read_u64_le("StableRange.end_row")?),
        end_col: ColId(r.read_u64_le("StableRange.end_col")?),
    })
}

fn encode_cmp_op(w: &mut VarWriter, op: ComparisonOperator) {
    w.write_u8(match op {
        ComparisonOperator::Between => 0,
        ComparisonOperator::NotBetween => 1,
        ComparisonOperator::Equal => 2,
        ComparisonOperator::NotEqual => 3,
        ComparisonOperator::GreaterThan => 4,
        ComparisonOperator::LessThan => 5,
        ComparisonOperator::GreaterOrEqual => 6,
        ComparisonOperator::LessOrEqual => 7,
    });
}

fn decode_cmp_op(r: &mut VarReader<'_>) -> Result<ComparisonOperator, CollabError> {
    match r.read_u8("ComparisonOperator")? {
        0 => Ok(ComparisonOperator::Between),
        1 => Ok(ComparisonOperator::NotBetween),
        2 => Ok(ComparisonOperator::Equal),
        3 => Ok(ComparisonOperator::NotEqual),
        4 => Ok(ComparisonOperator::GreaterThan),
        5 => Ok(ComparisonOperator::LessThan),
        6 => Ok(ComparisonOperator::GreaterOrEqual),
        7 => Ok(ComparisonOperator::LessOrEqual),
        _ => Err(CollabError::CorruptedPayload {
            context: "ComparisonOperator",
        }),
    }
}

fn encode_opt_bool(w: &mut VarWriter, opt: Option<bool>) {
    match opt {
        None => w.write_u8(0),
        Some(false) => w.write_u8(1),
        Some(true) => w.write_u8(2),
    }
}

fn decode_opt_bool(r: &mut VarReader<'_>, context: &'static str) -> Result<Option<bool>, CollabError> {
    match r.read_u8(context)? {
        0 => Ok(None),
        1 => Ok(Some(false)),
        2 => Ok(Some(true)),
        _ => Err(CollabError::CorruptedPayload { context }),
    }
}

fn encode_dxf_edge(w: &mut VarWriter, edge: BorderEdge) {
    w.write_u8(edge.style as u8);
    if !edge.is_none() {
        w.write_opt_u32_le(edge.color_argb);
    }
}

fn decode_dxf_edge(r: &mut VarReader<'_>) -> Result<BorderEdge, CollabError> {
    let style = match r.read_u8("Dxf.BorderEdge.style")? {
        0 => BorderStyle::None,
        1 => BorderStyle::Thin,
        2 => BorderStyle::Medium,
        3 => BorderStyle::Thick,
        4 => BorderStyle::Dashed,
        5 => BorderStyle::Dotted,
        6 => BorderStyle::Double,
        7 => BorderStyle::Hair,
        8 => BorderStyle::MediumDashed,
        9 => BorderStyle::DashDot,
        10 => BorderStyle::MediumDashDot,
        11 => BorderStyle::DashDotDot,
        12 => BorderStyle::MediumDashDotDot,
        13 => BorderStyle::SlantDashDot,
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "Dxf.BorderStyle",
            });
        }
    };
    let color_argb = if matches!(style, BorderStyle::None) {
        None
    } else {
        r.read_opt_u32_le("Dxf.BorderEdge.color")?
    };
    Ok(BorderEdge { style, color_argb })
}

fn encode_dxf_style(w: &mut VarWriter, dxf: &DxfStyle) {
    encode_opt_bool(w, dxf.bold);
    encode_opt_bool(w, dxf.italic);
    match dxf.underline {
        Some(u) => {
            w.write_u8(1);
            w.write_u8(u as u8);
        }
        None => w.write_u8(0),
    }
    encode_opt_bool(w, dxf.strike);
    w.write_opt_u32_le(dxf.fg_argb);
    w.write_opt_u32_le(dxf.bg_argb);
    match dxf.borders {
        Some(b) => {
            w.write_u8(1);
            encode_dxf_edge(w, b.top);
            encode_dxf_edge(w, b.right);
            encode_dxf_edge(w, b.bottom);
            encode_dxf_edge(w, b.left);
        }
        None => w.write_u8(0),
    }
    w.write_opt_str(dxf.num_fmt_code.as_deref());
}

fn decode_dxf_style(r: &mut VarReader<'_>) -> Result<DxfStyle, CollabError> {
    let bold = decode_opt_bool(r, "DxfStyle.bold")?;
    let italic = decode_opt_bool(r, "DxfStyle.italic")?;
    let underline = match r.read_u8("DxfStyle.underline_flag")? {
        0 => None,
        1 => Some(match r.read_u8("DxfStyle.underline")? {
            0 => UnderlineStyle::None,
            1 => UnderlineStyle::Single,
            2 => UnderlineStyle::Double,
            3 => UnderlineStyle::SingleAccounting,
            4 => UnderlineStyle::DoubleAccounting,
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "DxfStyle.underline",
                });
            }
        }),
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "DxfStyle.underline_flag",
            });
        }
    };
    let strike = decode_opt_bool(r, "DxfStyle.strike")?;
    let fg_argb = r.read_opt_u32_le("DxfStyle.fg_argb")?;
    let bg_argb = r.read_opt_u32_le("DxfStyle.bg_argb")?;
    let borders = match r.read_u8("DxfStyle.borders_flag")? {
        0 => None,
        1 => Some(CellBorders {
            top: decode_dxf_edge(r)?,
            right: decode_dxf_edge(r)?,
            bottom: decode_dxf_edge(r)?,
            left: decode_dxf_edge(r)?,
        }),
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "DxfStyle.borders_flag",
            });
        }
    };
    let num_fmt_code = r.read_opt_str("DxfStyle.num_fmt_code")?;
    Ok(DxfStyle {
        bold,
        italic,
        underline,
        strike,
        fg_argb,
        bg_argb,
        borders,
        num_fmt_code,
    })
}

fn encode_cfvo(w: &mut VarWriter, cfvo: &CfValueObject) {
    match cfvo {
        CfValueObject::Min => w.write_u8(0),
        CfValueObject::Max => w.write_u8(1),
        CfValueObject::Number(v) => {
            w.write_u8(2);
            w.write_u64_le(v.to_bits());
        }
        CfValueObject::Percent(v) => {
            w.write_u8(3);
            w.write_u64_le(v.to_bits());
        }
        CfValueObject::Percentile(v) => {
            w.write_u8(4);
            w.write_u64_le(v.to_bits());
        }
        CfValueObject::Formula(s) => {
            w.write_u8(5);
            w.write_str(s);
        }
    }
}

fn decode_cfvo(r: &mut VarReader<'_>) -> Result<CfValueObject, CollabError> {
    match r.read_u8("CfValueObject.tag")? {
        0 => Ok(CfValueObject::Min),
        1 => Ok(CfValueObject::Max),
        2 => Ok(CfValueObject::Number(f64::from_bits(
            r.read_u64_le("CfValueObject.Number")?,
        ))),
        3 => Ok(CfValueObject::Percent(f64::from_bits(
            r.read_u64_le("CfValueObject.Percent")?,
        ))),
        4 => Ok(CfValueObject::Percentile(f64::from_bits(
            r.read_u64_le("CfValueObject.Percentile")?,
        ))),
        5 => Ok(CfValueObject::Formula(
            r.read_str("CfValueObject.Formula")?,
        )),
        _ => Err(CollabError::CorruptedPayload {
            context: "CfValueObject.tag",
        }),
    }
}

pub(crate) fn encode_conditional_format(w: &mut VarWriter, rule: &ConditionalFormatRule) {
    w.write_var_u32(rule.ranges.len() as u32);
    for &sr in &rule.ranges {
        encode_stable_range(w, sr);
    }
    w.write_u32_le(rule.priority as u32);
    w.write_bool(rule.stop_if_true);
    match &rule.kind {
        ConditionalFormatKind::CellValue {
            operator,
            formula1,
            formula2,
            style,
        } => {
            w.write_u8(0);
            encode_cmp_op(w, *operator);
            w.write_str(formula1);
            w.write_opt_str(formula2.as_deref());
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Formula { formula, style } => {
            w.write_u8(1);
            w.write_str(formula);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::ColorScale { min, mid, max } => {
            w.write_u8(2);
            encode_cfvo(w, &min.0);
            w.write_u32_le(min.1);
            match mid {
                Some((m_vo, m_c)) => {
                    w.write_u8(1);
                    encode_cfvo(w, m_vo);
                    w.write_u32_le(*m_c);
                }
                None => w.write_u8(0),
            }
            encode_cfvo(w, &max.0);
            w.write_u32_le(max.1);
        }
        ConditionalFormatKind::DataBar {
            min,
            max,
            fill_argb,
            border_argb,
            negative_fill_argb,
            show_value,
        } => {
            w.write_u8(3);
            encode_cfvo(w, min);
            encode_cfvo(w, max);
            w.write_u32_le(*fill_argb);
            w.write_opt_u32_le(*border_argb);
            w.write_opt_u32_le(*negative_fill_argb);
            w.write_bool(*show_value);
        }
        ConditionalFormatKind::IconSet {
            kind,
            thresholds,
            reverse,
            show_value,
        } => {
            w.write_u8(4);
            w.write_u8(*kind as u8);
            w.write_var_u32(thresholds.len() as u32);
            for (vo, gte) in thresholds {
                encode_cfvo(w, vo);
                w.write_bool(*gte);
            }
            w.write_bool(*reverse);
            w.write_bool(*show_value);
        }
        ConditionalFormatKind::Text {
            operator,
            text,
            style,
        } => {
            w.write_u8(5);
            w.write_u8(match operator {
                TextOperator::Contains => 0,
                TextOperator::NotContains => 1,
                TextOperator::BeginsWith => 2,
                TextOperator::EndsWith => 3,
            });
            w.write_str(text);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Blanks { blank, style } => {
            w.write_u8(6);
            w.write_bool(*blank);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Errors { error, style } => {
            w.write_u8(7);
            w.write_bool(*error);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Duplicates { unique, style } => {
            w.write_u8(8);
            w.write_bool(*unique);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Top {
            rank,
            percent,
            bottom,
            style,
        } => {
            w.write_u8(9);
            w.write_var_u32(*rank);
            w.write_bool(*percent);
            w.write_bool(*bottom);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Average {
            below,
            or_equal,
            std_dev,
            style,
        } => {
            w.write_u8(10);
            w.write_bool(*below);
            w.write_bool(*or_equal);
            w.write_var_u32(*std_dev);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::TimePeriod { period, style } => {
            w.write_u8(11);
            w.write_str(period.name());
            encode_dxf_style(w, style);
        }
    }
}

/// Reads a rule body; its `id` is not part of it.
pub(crate) fn decode_conditional_format(
    r: &mut VarReader<'_>,
    id: RuleId,
) -> Result<ConditionalFormatRule, CollabError> {
    let rc = r.read_var_u32("ConditionalFormat.ranges")? as usize;
    if rc.saturating_mul(32) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "ConditionalFormat.ranges",
        });
    }
    let mut ranges = Vec::with_capacity(rc);
    for _ in 0..rc {
        ranges.push(decode_stable_range(r)?);
    }
    let priority = r.read_u32_le("ConditionalFormat.priority")? as i32;
    let stop_if_true = r.read_bool("ConditionalFormat.stop_if_true")?;
    let kind = match r.read_u8("ConditionalFormat.kind")? {
        0 => ConditionalFormatKind::CellValue {
            operator: decode_cmp_op(r)?,
            formula1: r.read_str("CF.formula1")?,
            formula2: r.read_opt_str("CF.formula2")?,
            style: decode_dxf_style(r)?,
        },
        1 => ConditionalFormatKind::Formula {
            formula: r.read_str("CF.formula")?,
            style: decode_dxf_style(r)?,
        },
        2 => {
            let min = (decode_cfvo(r)?, r.read_u32_le("CF.min_color")?);
            let mid = match r.read_u8("CF.mid_flag")? {
                0 => None,
                1 => Some((decode_cfvo(r)?, r.read_u32_le("CF.mid_color")?)),
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "CF.mid_flag",
                    });
                }
            };
            let max = (decode_cfvo(r)?, r.read_u32_le("CF.max_color")?);
            ConditionalFormatKind::ColorScale { min, mid, max }
        }
        3 => ConditionalFormatKind::DataBar {
            min: decode_cfvo(r)?,
            max: decode_cfvo(r)?,
            fill_argb: r.read_u32_le("CF.fill_argb")?,
            border_argb: r.read_opt_u32_le("CF.border_argb")?,
            negative_fill_argb: r.read_opt_u32_le("CF.negative_fill_argb")?,
            show_value: r.read_bool("CF.show_value")?,
        },
        4 => {
            let icon_kind = decode_icon_set(r)?;
            let tc = r.read_var_u32("CF.thresholds")? as usize;
            if tc.saturating_mul(2) > r.remaining() {
                return Err(CollabError::TruncatedBuffer {
                    context: "CF.thresholds",
                });
            }
            let mut thresholds = Vec::with_capacity(tc);
            for _ in 0..tc {
                thresholds.push((decode_cfvo(r)?, r.read_bool("CF.threshold_gte")?));
            }
            let reverse = r.read_bool("CF.reverse")?;
            let show_value = r.read_bool("CF.show_value")?;
            ConditionalFormatKind::IconSet {
                kind: icon_kind,
                thresholds,
                reverse,
                show_value,
            }
        }
        5 => ConditionalFormatKind::Text {
            operator: match r.read_u8("CF.text_operator")? {
                0 => TextOperator::Contains,
                1 => TextOperator::NotContains,
                2 => TextOperator::BeginsWith,
                3 => TextOperator::EndsWith,
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "CF.text_operator",
                    });
                }
            },
            text: r.read_str("CF.text")?,
            style: decode_dxf_style(r)?,
        },
        6 => ConditionalFormatKind::Blanks {
            blank: r.read_bool("CF.blank")?,
            style: decode_dxf_style(r)?,
        },
        7 => ConditionalFormatKind::Errors {
            error: r.read_bool("CF.error")?,
            style: decode_dxf_style(r)?,
        },
        8 => ConditionalFormatKind::Duplicates {
            unique: r.read_bool("CF.unique")?,
            style: decode_dxf_style(r)?,
        },
        9 => ConditionalFormatKind::Top {
            rank: r.read_var_u32("CF.rank")?,
            percent: r.read_bool("CF.percent")?,
            bottom: r.read_bool("CF.bottom")?,
            style: decode_dxf_style(r)?,
        },
        10 => ConditionalFormatKind::Average {
            below: r.read_bool("CF.below")?,
            or_equal: r.read_bool("CF.or_equal")?,
            std_dev: r.read_var_u32("CF.std_dev")?,
            style: decode_dxf_style(r)?,
        },
        11 => ConditionalFormatKind::TimePeriod {
            period: TimePeriod::from_name(&r.read_str("CF.period")?).ok_or(
                CollabError::CorruptedPayload {
                    context: "CF.period",
                },
            )?,
            style: decode_dxf_style(r)?,
        },
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "ConditionalFormat.kind",
            });
        }
    };
    Ok(ConditionalFormatRule {
        id,
        ranges,
        priority,
        stop_if_true,
        kind,
    })
}

pub(crate) fn encode_data_validation(w: &mut VarWriter, rule: &DataValidationRule) {
    w.write_var_u32(rule.ranges.len() as u32);
    for &sr in &rule.ranges {
        encode_stable_range(w, sr);
    }
    match &rule.kind {
        DataValidationKind::List {
            source,
            show_dropdown,
        } => {
            w.write_u8(0);
            w.write_str(source);
            w.write_bool(*show_dropdown);
        }
        DataValidationKind::Whole {
            operator,
            formula1,
            formula2,
        } => {
            w.write_u8(1);
            encode_cmp_op(w, *operator);
            w.write_str(formula1);
            w.write_opt_str(formula2.as_deref());
        }
        DataValidationKind::Decimal {
            operator,
            formula1,
            formula2,
        } => {
            w.write_u8(2);
            encode_cmp_op(w, *operator);
            w.write_str(formula1);
            w.write_opt_str(formula2.as_deref());
        }
        DataValidationKind::Date {
            operator,
            formula1,
            formula2,
        } => {
            w.write_u8(3);
            encode_cmp_op(w, *operator);
            w.write_str(formula1);
            w.write_opt_str(formula2.as_deref());
        }
        DataValidationKind::Time {
            operator,
            formula1,
            formula2,
        } => {
            w.write_u8(5);
            encode_cmp_op(w, *operator);
            w.write_str(formula1);
            w.write_opt_str(formula2.as_deref());
        }
        DataValidationKind::TextLength {
            operator,
            formula1,
            formula2,
        } => {
            w.write_u8(6);
            encode_cmp_op(w, *operator);
            w.write_str(formula1);
            w.write_opt_str(formula2.as_deref());
        }
        DataValidationKind::Any => w.write_u8(7),
        DataValidationKind::Custom { formula } => {
            w.write_u8(4);
            w.write_str(formula);
        }
    }
    w.write_bool(rule.allow_blank);
    w.write_bool(rule.show_input_message);
    w.write_opt_str(rule.prompt_title.as_deref());
    w.write_opt_str(rule.prompt_message.as_deref());
    w.write_bool(rule.show_error_message);
    w.write_u8(match rule.error_style {
        ValidationErrorStyle::Stop => 0,
        ValidationErrorStyle::Warning => 1,
        ValidationErrorStyle::Information => 2,
    });
    w.write_opt_str(rule.error_title.as_deref());
    w.write_opt_str(rule.error_message.as_deref());
}

/// Reads a rule body; its `id` is not part of it.
pub(crate) fn decode_data_validation(
    r: &mut VarReader<'_>,
    id: RuleId,
) -> Result<DataValidationRule, CollabError> {
    let rc = r.read_var_u32("DataValidation.ranges")? as usize;
    if rc.saturating_mul(32) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "DataValidation.ranges",
        });
    }
    let mut ranges = Vec::with_capacity(rc);
    for _ in 0..rc {
        ranges.push(decode_stable_range(r)?);
    }
    let kind = match r.read_u8("DataValidation.kind")? {
        0 => DataValidationKind::List {
            source: r.read_str("DV.source")?,
            show_dropdown: r.read_bool("DV.show_dropdown")?,
        },
        1 => DataValidationKind::Whole {
            operator: decode_cmp_op(r)?,
            formula1: r.read_str("DV.formula1")?,
            formula2: r.read_opt_str("DV.formula2")?,
        },
        2 => DataValidationKind::Decimal {
            operator: decode_cmp_op(r)?,
            formula1: r.read_str("DV.formula1")?,
            formula2: r.read_opt_str("DV.formula2")?,
        },
        3 => DataValidationKind::Date {
            operator: decode_cmp_op(r)?,
            formula1: r.read_str("DV.formula1")?,
            formula2: r.read_opt_str("DV.formula2")?,
        },
        4 => DataValidationKind::Custom {
            formula: r.read_str("DV.formula")?,
        },
        5 => DataValidationKind::Time {
            operator: decode_cmp_op(r)?,
            formula1: r.read_str("DV.formula1")?,
            formula2: r.read_opt_str("DV.formula2")?,
        },
        6 => DataValidationKind::TextLength {
            operator: decode_cmp_op(r)?,
            formula1: r.read_str("DV.formula1")?,
            formula2: r.read_opt_str("DV.formula2")?,
        },
        7 => DataValidationKind::Any,
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "DataValidation.kind",
            });
        }
    };
    let allow_blank = r.read_bool("DV.allow_blank")?;
    let show_input_message = r.read_bool("DV.show_input_message")?;
    let prompt_title = r.read_opt_str("DV.prompt_title")?;
    let prompt_message = r.read_opt_str("DV.prompt_message")?;
    let show_error_message = r.read_bool("DV.show_error_message")?;
    let error_style = match r.read_u8("DV.error_style")? {
        0 => ValidationErrorStyle::Stop,
        1 => ValidationErrorStyle::Warning,
        2 => ValidationErrorStyle::Information,
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "DV.error_style",
            });
        }
    };
    let error_title = r.read_opt_str("DV.error_title")?;
    let error_message = r.read_opt_str("DV.error_message")?;
    Ok(DataValidationRule {
        id,
        ranges,
        kind,
        allow_blank,
        show_input_message,
        prompt_title,
        prompt_message,
        show_error_message,
        error_style,
        error_title,
        error_message,
    })
}

fn decode_icon_set(r: &mut VarReader<'_>) -> Result<IconSetKind, CollabError> {
    IconSetKind::from_code(r.read_u8("IconSetKind")?).ok_or(CollabError::CorruptedPayload {
        context: "IconSetKind",
    })
}

fn encode_icon(w: &mut VarWriter, icon: Option<u8>) {
    w.write_bool(icon.is_some());
    if let Some(icon) = icon {
        w.write_u8(icon);
    }
}

fn decode_icon(r: &mut VarReader<'_>) -> Result<Option<u8>, CollabError> {
    Ok(if r.read_bool("ColumnFilter.icon_flag")? {
        Some(r.read_u8("ColumnFilter.icon")?)
    } else {
        None
    })
}

pub(crate) fn encode_opt_auto_filter(w: &mut VarWriter, opt: Option<&AutoFilterState>) {
    match opt {
        None => w.write_u8(0),
        Some(af) => {
            w.write_u8(1);
            encode_stable_range(w, af.range);
            w.write_var_u32(af.column_filters.len() as u32);
            for cf in &af.column_filters {
                w.write_u64_le(cf.col.0);
                match &cf.kind {
                    ColumnFilterKind::Values {
                        allowed,
                        include_blanks,
                        dates,
                    } => {
                        w.write_u8(if dates.is_empty() { 0 } else { 3 });
                        let mut sorted: Vec<&str> = allowed.iter().map(String::as_str).collect();
                        sorted.compact_sort();
                        w.write_var_u32(sorted.len() as u32);
                        for s in sorted {
                            w.write_str(s);
                        }
                        w.write_bool(*include_blanks);
                        if !dates.is_empty() {
                            w.write_var_u32(dates.len() as u32);
                            for parts in dates {
                                w.write_var_u32(parts.len() as u32);
                                for part in parts {
                                    w.write_u16_le(*part);
                                }
                            }
                        }
                    }
                    ColumnFilterKind::Custom { conditions, any } => {
                        w.write_u8(4);
                        w.write_bool(*any);
                        w.write_var_u32(conditions.len() as u32);
                        for condition in conditions {
                            encode_cmp_op(w, condition.operator);
                            w.write_str(&condition.value);
                        }
                    }
                    ColumnFilterKind::Top {
                        count,
                        percent,
                        bottom,
                    } => {
                        w.write_u8(5);
                        w.write_u64_le(count.to_bits());
                        w.write_bool(*percent);
                        w.write_bool(*bottom);
                    }
                    ColumnFilterKind::Average { above } => {
                        w.write_u8(6);
                        w.write_bool(*above);
                    }
                    ColumnFilterKind::Color {
                        cell_color,
                        color_argb,
                    } => {
                        w.write_u8(7);
                        w.write_bool(*cell_color);
                        match color_argb {
                            Some(argb) => {
                                w.write_u8(1);
                                w.write_u32_le(*argb);
                            }
                            None => w.write_u8(0),
                        }
                    }
                    ColumnFilterKind::Period { period, window } => {
                        w.write_u8(8);
                        w.write_u8(period.code());
                        w.write_bool(window.is_some());
                        if let Some((first, end)) = window {
                            w.write_u64_le(first.to_bits());
                            w.write_u64_le(end.to_bits());
                        }
                    }
                    ColumnFilterKind::Icon { set, icon } => {
                        w.write_u8(9);
                        w.write_u8(*set as u8);
                        encode_icon(w, *icon);
                    }
                    ColumnFilterKind::ForeignIcon { set, icon } => {
                        w.write_u8(10);
                        w.write_str(set);
                        encode_icon(w, *icon);
                    }
                }
            }
            w.write_var_u32(af.sort_specs.len() as u32);
            for ss in &af.sort_specs {
                w.write_u64_le(ss.col.0);
                w.write_u8(match ss.order {
                    SortOrder::Ascending => 0,
                    SortOrder::Descending => 1,
                });
            }
        }
    }
}

pub(crate) fn decode_opt_auto_filter(r: &mut VarReader<'_>) -> Result<Option<AutoFilterState>, CollabError> {
    match r.read_u8("AutoFilter.flag")? {
        0 => Ok(None),
        1 => {
            let range = decode_stable_range(r)?;
            let fc = r.read_var_u32("AutoFilter.column_filters")? as usize;
            if fc.saturating_mul(10) > r.remaining() {
                return Err(CollabError::TruncatedBuffer {
                    context: "AutoFilter.column_filters",
                });
            }
            let mut column_filters = Vec::with_capacity(fc);
            for _ in 0..fc {
                let col = ColId(r.read_u64_le("ColumnFilter.col")?);
                let kind = match r.read_u8("ColumnFilter.kind")? {
                    tag @ (0 | 3) => {
                        let vc = r.read_var_u32("ColumnFilter.allowed_count")? as usize;
                        if vc > r.remaining() {
                            return Err(CollabError::TruncatedBuffer {
                                context: "ColumnFilter.allowed",
                            });
                        }
                        let mut allowed = HashSet::with_capacity(vc);
                        for _ in 0..vc {
                            allowed.insert(r.read_str("ColumnFilter.val")?);
                        }
                        let include_blanks = r.read_bool("ColumnFilter.include_blanks")?;
                        let mut dates = Vec::new();
                        if tag == 3 {
                            for _ in 0..r.read_var_u32("ColumnFilter.dates")? {
                                let mut parts = Vec::new();
                                for _ in 0..r.read_var_u32("ColumnFilter.date_parts")? {
                                    parts.push(r.read_u16_le("ColumnFilter.date_part")?);
                                }
                                dates.push(parts);
                            }
                        }
                        ColumnFilterKind::Values {
                            allowed,
                            include_blanks,
                            dates,
                        }
                    }
                    // 0.1.0 stored "contains" and a single comparison in kinds of their own.
                    1 => {
                        let query = r.read_str("ColumnFilter.query")?;
                        let _case_sensitive = r.read_bool("ColumnFilter.case_sensitive")?;
                        ColumnFilterKind::Custom {
                            conditions: vec![FilterCondition {
                                operator: ComparisonOperator::Equal,
                                value: format!("*{query}*"),
                            }],
                            any: false,
                        }
                    }
                    2 => {
                        use ComparisonOperator as Op;
                        let (operator, any, upper) = match decode_cmp_op(r)? {
                            Op::Between => (Op::GreaterOrEqual, false, Op::LessOrEqual),
                            Op::NotBetween => (Op::LessThan, true, Op::GreaterThan),
                            op => (op, false, op),
                        };
                        let value = f64::from_bits(r.read_u64_le("ColumnFilter.value1")?).to_string();
                        let mut conditions = vec![FilterCondition { operator, value }];
                        if r.read_bool("ColumnFilter.value2_flag")? {
                            let value = f64::from_bits(r.read_u64_le("ColumnFilter.value2")?).to_string();
                            conditions.push(FilterCondition { operator: upper, value });
                        }
                        ColumnFilterKind::Custom { conditions, any }
                    }
                    4 => {
                        let any = r.read_bool("ColumnFilter.any")?;
                        let mut conditions = Vec::new();
                        for _ in 0..r.read_var_u32("ColumnFilter.conditions")? {
                            conditions.push(FilterCondition {
                                operator: decode_cmp_op(r)?,
                                value: r.read_str("ColumnFilter.value")?,
                            });
                        }
                        ColumnFilterKind::Custom { conditions, any }
                    }
                    5 => ColumnFilterKind::Top {
                        count: f64::from_bits(r.read_u64_le("ColumnFilter.count")?),
                        percent: r.read_bool("ColumnFilter.percent")?,
                        bottom: r.read_bool("ColumnFilter.bottom")?,
                    },
                    6 => ColumnFilterKind::Average {
                        above: r.read_bool("ColumnFilter.above")?,
                    },
                    7 => {
                        let cell_color = r.read_bool("ColumnFilter.cell_color")?;
                        let color_argb = match r.read_u8("ColumnFilter.color_flag")? {
                            0 => None,
                            1 => Some(r.read_u32_le("ColumnFilter.color_argb")?),
                            _ => {
                                return Err(CollabError::CorruptedPayload {
                                    context: "ColumnFilter.color_flag",
                                });
                            }
                        };
                        ColumnFilterKind::Color {
                            cell_color,
                            color_argb,
                        }
                    }
                    8 => {
                        let code = r.read_u8("ColumnFilter.period")?;
                        let period =
                            FilterPeriod::from_code(code).ok_or(CollabError::CorruptedPayload {
                                context: "ColumnFilter.period",
                            })?;
                        let window = if r.read_bool("ColumnFilter.window_flag")? {
                            Some((
                                f64::from_bits(r.read_u64_le("ColumnFilter.first")?),
                                f64::from_bits(r.read_u64_le("ColumnFilter.end")?),
                            ))
                        } else {
                            None
                        };
                        ColumnFilterKind::Period { period, window }
                    }
                    9 => ColumnFilterKind::Icon {
                        set: decode_icon_set(r)?,
                        icon: decode_icon(r)?,
                    },
                    10 => ColumnFilterKind::ForeignIcon {
                        set: r.read_str("ColumnFilter.icon_set")?,
                        icon: decode_icon(r)?,
                    },
                    _ => {
                        return Err(CollabError::CorruptedPayload {
                            context: "ColumnFilter.kind",
                        });
                    }
                };
                column_filters.push(ColumnFilter { col, kind });
            }
            let sc = r.read_var_u32("AutoFilter.sort_specs")? as usize;
            if sc.saturating_mul(9) > r.remaining() {
                return Err(CollabError::TruncatedBuffer {
                    context: "AutoFilter.sort_specs",
                });
            }
            let mut sort_specs = Vec::with_capacity(sc);
            for _ in 0..sc {
                let col = ColId(r.read_u64_le("SortSpec.col")?);
                let order = match r.read_u8("SortSpec.order")? {
                    0 => SortOrder::Ascending,
                    1 => SortOrder::Descending,
                    _ => {
                        return Err(CollabError::CorruptedPayload {
                            context: "SortSpec.order",
                        });
                    }
                };
                sort_specs.push(SortSpec { col, order });
            }
            Ok(Some(AutoFilterState {
                range,
                column_filters,
                sort_specs,
            }))
        }
        _ => Err(CollabError::CorruptedPayload {
            context: "AutoFilter.flag",
        }),
    }
}

fn encode_tables(w: &mut VarWriter, tables: &[TableDef]) {
    w.write_var_u32(tables.len() as u32);
    for t in tables {
        w.write_u32_le(t.id);
        w.write_str(&t.name);
        w.write_str(&t.display_name);
        encode_stable_range(w, t.range);
        w.write_u32_le(t.header_row_count);
        w.write_u32_le(t.totals_row_count);
        w.write_var_u32(t.columns.len() as u32);
        for c in &t.columns {
            w.write_u32_le(c.id);
            w.write_u64_le(c.col.0);
            w.write_str(&c.name);
            w.write_opt_str(c.calculated_column_formula.as_deref());
            w.write_opt_str(c.totals_row_label.as_deref());
            match c.totals_row_function {
                None => w.write_u8(0),
                Some(fn_kind) => {
                    w.write_u8(1);
                    w.write_u8(match fn_kind {
                        TotalsRowFunction::None => 0,
                        TotalsRowFunction::Sum => 1,
                        TotalsRowFunction::Average => 2,
                        TotalsRowFunction::Count => 3,
                        TotalsRowFunction::CountNums => 4,
                        TotalsRowFunction::Min => 5,
                        TotalsRowFunction::Max => 6,
                        TotalsRowFunction::StdDev => 7,
                        TotalsRowFunction::Var => 8,
                        TotalsRowFunction::Custom => 9,
                    });
                }
            }
            w.write_opt_str(c.totals_row_formula.as_deref());
        }
        w.write_opt_str(t.style_info.style_name.as_deref());
        let sf = (if t.style_info.show_first_column {
            0x01
        } else {
            0
        }) | (if t.style_info.show_last_column {
            0x02
        } else {
            0
        }) | (if t.style_info.show_row_stripes {
            0x04
        } else {
            0
        }) | (if t.style_info.show_column_stripes {
            0x08
        } else {
            0
        });
        w.write_u8(sf);
        encode_opt_auto_filter(w, t.auto_filter.as_ref());
    }
}

fn decode_tables(r: &mut VarReader<'_>) -> Result<Vec<TableDef>, CollabError> {
    let count = r.read_var_u32("Tables.count")? as usize;
    if count.saturating_mul(48) > r.remaining() {
        return Err(CollabError::TruncatedBuffer { context: "Tables" });
    }
    let mut out = Vec::with_capacity(count);
    for _ in 0..count {
        let id = r.read_u32_le("TableDef.id")?;
        let name = r.read_str("TableDef.name")?;
        let display_name = r.read_str("TableDef.display_name")?;
        let range = decode_stable_range(r)?;
        let header_row_count = r.read_u32_le("TableDef.header_row_count")?;
        let totals_row_count = r.read_u32_le("TableDef.totals_row_count")?;
        let cc = r.read_var_u32("TableDef.columns")? as usize;
        if cc.saturating_mul(16) > r.remaining() {
            return Err(CollabError::TruncatedBuffer {
                context: "TableDef.columns",
            });
        }
        let mut columns = Vec::with_capacity(cc);
        for _ in 0..cc {
            let cid_num = r.read_u32_le("TableColumnDef.id")?;
            let col = ColId(r.read_u64_le("TableColumnDef.col")?);
            let cname = r.read_str("TableColumnDef.name")?;
            let calculated_column_formula = r.read_opt_str("TableColumnDef.calc_formula")?;
            let totals_row_label = r.read_opt_str("TableColumnDef.totals_label")?;
            let totals_row_function = match r.read_u8("TableColumnDef.totals_fn_flag")? {
                0 => None,
                1 => Some(match r.read_u8("TableColumnDef.totals_fn")? {
                    0 => TotalsRowFunction::None,
                    1 => TotalsRowFunction::Sum,
                    2 => TotalsRowFunction::Average,
                    3 => TotalsRowFunction::Count,
                    4 => TotalsRowFunction::CountNums,
                    5 => TotalsRowFunction::Min,
                    6 => TotalsRowFunction::Max,
                    7 => TotalsRowFunction::StdDev,
                    8 => TotalsRowFunction::Var,
                    9 => TotalsRowFunction::Custom,
                    _ => {
                        return Err(CollabError::CorruptedPayload {
                            context: "TableColumnDef.totals_fn",
                        });
                    }
                }),
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "TableColumnDef.totals_fn_flag",
                    });
                }
            };
            let totals_row_formula = r.read_opt_str("TableColumnDef.totals_formula")?;
            columns.push(TableColumnDef {
                id: cid_num,
                col,
                name: cname,
                calculated_column_formula,
                totals_row_label,
                totals_row_function,
                totals_row_formula,
            });
        }
        let style_name = r.read_opt_str("TableStyleInfo.style_name")?;
        let sf = r.read_u8("TableStyleInfo.flags")?;
        if (sf & !0x0F) != 0 {
            return Err(CollabError::CorruptedPayload {
                context: "TableStyleInfo.flags reserved bit",
            });
        }
        let style_info = TableStyleInfo {
            style_name,
            show_first_column: (sf & 0x01) != 0,
            show_last_column: (sf & 0x02) != 0,
            show_row_stripes: (sf & 0x04) != 0,
            show_column_stripes: (sf & 0x08) != 0,
        };
        let auto_filter = decode_opt_auto_filter(r)?;
        out.push(TableDef {
            id,
            name,
            display_name,
            range,
            header_row_count,
            totals_row_count,
            columns,
            style_info,
            auto_filter,
        });
    }
    Ok(out)
}

/* ============================================================================
 * MediaStore & SheetDrawing Binary Serialization (`RSMD v1` & `RSOP v1` 0x7E)
 * ============================================================================ */

pub(crate) fn encode_media_mime(w: &mut VarWriter, mime: MediaMime) {
    let code = match mime {
        MediaMime::Png => 1u8,
        MediaMime::Jpeg => 2,
        MediaMime::Bmp => 3,
        MediaMime::Gif => 4,
        MediaMime::Webp => 5,
        MediaMime::Emf => 6,
        MediaMime::Wmf => 7,
        MediaMime::Unknown => 0,
    };
    w.write_u8(code);
}

pub(crate) fn decode_media_mime(r: &mut VarReader<'_>) -> Result<MediaMime, CollabError> {
    match r.read_u8("MediaMime")? {
        0 => Ok(MediaMime::Unknown),
        1 => Ok(MediaMime::Png),
        2 => Ok(MediaMime::Jpeg),
        3 => Ok(MediaMime::Bmp),
        4 => Ok(MediaMime::Gif),
        5 => Ok(MediaMime::Webp),
        6 => Ok(MediaMime::Emf),
        7 => Ok(MediaMime::Wmf),
        _ => Err(CollabError::CorruptedPayload {
            context: "MediaMime",
        }),
    }
}

pub(crate) fn encode_media_asset(w: &mut VarWriter, asset: &MediaAsset) {
    w.write_str(&asset.path);
    encode_media_mime(w, asset.mime);
    match &asset.payload {
        MediaPayload::Raw(bytes) => {
            w.write_u8(0);
            w.write_bytes(bytes);
        }
        MediaPayload::Deflated {
            compressed,
            uncompressed_len,
            crc32,
        } => {
            w.write_u8(1);
            w.write_bytes(compressed);
            w.write_var_u64(*uncompressed_len as u64);
            w.write_u32_le(*crc32);
        }
    }
}

pub(crate) fn decode_media_asset(r: &mut VarReader<'_>) -> Result<MediaAsset, CollabError> {
    let path = r.read_str("MediaAsset.path")?;
    let mime = decode_media_mime(r)?;
    let payload = match r.read_u8("MediaAsset.payload_tag")? {
        0 => {
            let raw = r.read_bytes("MediaPayload.raw")?;
            MediaPayload::Raw(std::sync::Arc::from(raw))
        }
        1 => {
            let comp = r.read_bytes("MediaPayload.compressed")?;
            let uncomp_u64 = r.read_var_u64("MediaPayload.uncompressed_len")?;
            let Ok(uncompressed_len) = usize::try_from(uncomp_u64) else {
                return Err(CollabError::CorruptedPayload {
                    context: "MediaPayload.uncompressed_len overflow",
                });
            };
            let crc32 = r.read_u32_le("MediaPayload.crc32")?;
            MediaPayload::Deflated {
                compressed: std::sync::Arc::from(comp),
                uncompressed_len,
                crc32,
            }
        }
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "MediaAsset.payload_tag",
            });
        }
    };
    Ok(MediaAsset {
        path,
        mime,
        payload,
    })
}

fn encode_media_store(w: &mut VarWriter, store: &MediaStore) {
    w.write_var_u32(store.len() as u32);
    for (_, asset) in store.iter() {
        encode_media_asset(w, asset);
    }
}

fn decode_media_store(r: &mut VarReader<'_>) -> Result<MediaStore, CollabError> {
    let count = r.read_var_u32("MediaStore.count")? as usize;
    if count.saturating_mul(3) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "MediaStore.assets",
        });
    }
    let mut store = MediaStore::new();
    for _ in 0..count {
        store.insert(decode_media_asset(r)?);
    }
    Ok(store)
}

pub(crate) fn encode_anchor_coords(w: &mut VarWriter, coords: &InitialAnchorCoords) {
    w.write_u32_le(coords.from_row);
    w.write_u32_le(coords.from_col);
    w.write_opt_u32_le(coords.to_row);
    w.write_opt_u32_le(coords.to_col);
}

pub(crate) fn decode_anchor_coords(
    r: &mut VarReader<'_>,
) -> Result<InitialAnchorCoords, CollabError> {
    Ok(InitialAnchorCoords {
        from_row: r.read_u32_le("InitialAnchorCoords.from_row")?,
        from_col: r.read_u32_le("InitialAnchorCoords.from_col")?,
        to_row: r.read_opt_u32_le("InitialAnchorCoords.to_row")?,
        to_col: r.read_opt_u32_le("InitialAnchorCoords.to_col")?,
    })
}

pub(crate) fn encode_drawing_anchor(w: &mut VarWriter, anchor: &DrawingAnchor) {
    match *anchor {
        DrawingAnchor::TwoCell { from, to, edit_as } => {
            w.write_u8(0);
            encode_anchor_point(w, from);
            encode_anchor_point(w, to);
            w.write_u8(match edit_as {
                DrawingEditAs::TwoCell => 0,
                DrawingEditAs::OneCell => 1,
                DrawingEditAs::Absolute => 2,
            });
        }
        DrawingAnchor::OneCell {
            from,
            ext_cx_emu,
            ext_cy_emu,
        } => {
            w.write_u8(1);
            encode_anchor_point(w, from);
            w.write_u64_le(ext_cx_emu as u64);
            w.write_u64_le(ext_cy_emu as u64);
        }
        DrawingAnchor::Absolute {
            x_emu,
            y_emu,
            cx_emu,
            cy_emu,
        } => {
            w.write_u8(2);
            for emu in [x_emu, y_emu, cx_emu, cy_emu] {
                w.write_u64_le(emu as u64);
            }
        }
    }
}

fn encode_anchor_point(w: &mut VarWriter, pt: AnchorPoint) {
    w.write_u64_le(pt.col.0);
    w.write_u64_le(pt.col_off_emu as u64);
    w.write_u64_le(pt.row.0);
    w.write_u64_le(pt.row_off_emu as u64);
}

fn decode_anchor_point(r: &mut VarReader<'_>) -> Result<AnchorPoint, CollabError> {
    Ok(AnchorPoint {
        col: ColId(r.read_u64_le("AnchorPoint.col")?),
        col_off_emu: r.read_u64_le("AnchorPoint.col_off_emu")? as i64,
        row: RowId(r.read_u64_le("AnchorPoint.row")?),
        row_off_emu: r.read_u64_le("AnchorPoint.row_off_emu")? as i64,
    })
}

pub(crate) fn decode_drawing_anchor(r: &mut VarReader<'_>) -> Result<DrawingAnchor, CollabError> {
    Ok(match r.read_u8("SheetDrawing.anchor_tag")? {
        0 => {
            let from = decode_anchor_point(r)?;
            let to = decode_anchor_point(r)?;
            let edit_as = match r.read_u8("DrawingEditAs")? {
                0 => DrawingEditAs::TwoCell,
                1 => DrawingEditAs::OneCell,
                2 => DrawingEditAs::Absolute,
                _ => {
                    return Err(CollabError::CorruptedPayload {
                        context: "DrawingEditAs",
                    });
                }
            };
            DrawingAnchor::TwoCell { from, to, edit_as }
        }
        1 => DrawingAnchor::OneCell {
            from: decode_anchor_point(r)?,
            ext_cx_emu: r.read_u64_le("OneCell.ext_cx_emu")? as i64,
            ext_cy_emu: r.read_u64_le("OneCell.ext_cy_emu")? as i64,
        },
        2 => DrawingAnchor::Absolute {
            x_emu: r.read_u64_le("Absolute.x_emu")? as i64,
            y_emu: r.read_u64_le("Absolute.y_emu")? as i64,
            cx_emu: r.read_u64_le("Absolute.cx_emu")? as i64,
            cy_emu: r.read_u64_le("Absolute.cy_emu")? as i64,
        },
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "SheetDrawing.anchor_tag",
            });
        }
    })
}

pub(crate) fn encode_sheet_drawings(w: &mut VarWriter, drawings: &[SheetDrawing]) {
    w.write_var_u32(drawings.len() as u32);
    for d in drawings {
        w.write_u32_le(d.id);
        w.write_u32_le(d.z_order);
        encode_drawing_anchor(w, &d.anchor);
        match &d.kind {
            DrawingKind::Picture {
                media_id,
                crop_ltrb,
                rot_deg,
                flip_h,
                flip_v,
                name,
                descr,
            } => {
                w.write_u8(0);
                w.write_u32_le(media_id.0);
                match crop_ltrb {
                    None => w.write_u8(0),
                    Some(arr) => {
                        w.write_u8(1);
                        for &v in arr {
                            w.write_u32_le(v.to_bits());
                        }
                    }
                }
                w.write_u32_le(rot_deg.to_bits());
                w.write_bool(*flip_h);
                w.write_bool(*flip_v);
                w.write_str(name);
                w.write_str(descr);
            }
            DrawingKind::Shape {
                prst_geom,
                text,
                fill_argb,
                stroke_argb,
                stroke_width_px,
                font_argb,
                font_size_pt,
                bold,
                h_align,
                v_align,
                rot_deg,
                flip_h,
                flip_v,
            } => {
                w.write_u8(1);
                w.write_str(prst_geom);
                w.write_str(text);
                w.write_opt_u32_le(*fill_argb);
                w.write_opt_u32_le(*stroke_argb);
                w.write_u32_le(stroke_width_px.to_bits());
                w.write_opt_u32_le(*font_argb);
                w.write_u32_le(font_size_pt.to_bits());
                w.write_bool(*bold);
                let ha = match h_align {
                    DrawingHAlign::Left => 0u8,
                    DrawingHAlign::Center => 1,
                    DrawingHAlign::Right => 2,
                };
                let va = match v_align {
                    DrawingVAlign::Top => 0u8,
                    DrawingVAlign::Middle => 1,
                    DrawingVAlign::Bottom => 2,
                };
                w.write_u8(ha);
                w.write_u8(va);
                w.write_u32_le(rot_deg.to_bits());
                w.write_bool(*flip_h);
                w.write_bool(*flip_v);
            }
            DrawingKind::Connector {
                prst_geom,
                stroke_argb,
                stroke_width_px,
                rot_deg,
                flip_h,
                flip_v,
            } => {
                w.write_u8(2);
                w.write_str(prst_geom);
                w.write_opt_u32_le(*stroke_argb);
                w.write_u32_le(stroke_width_px.to_bits());
                w.write_u32_le(rot_deg.to_bits());
                w.write_bool(*flip_h);
                w.write_bool(*flip_v);
            }
            DrawingKind::Placeholder { kind_label, title } => {
                w.write_u8(3);
                w.write_str(kind_label);
                w.write_opt_str(title.as_deref());
            }
        }
        w.write_u8(d.state_byte());
        match d.group_sub_rect {
            None => w.write_u8(0),
            Some(arr) => {
                w.write_u8(1);
                for v in arr {
                    w.write_u32_le(v.to_bits());
                }
            }
        }
        w.write_opt_str(d.source_part.as_deref());
        match d.source_anchor_index {
            None => w.write_u8(0),
            Some(idx) => {
                w.write_u8(1);
                w.write_var_u64(idx as u64);
            }
        }
        match d.initial_anchor_coords {
            None => w.write_u8(0),
            Some(ic) => {
                w.write_u8(1);
                encode_anchor_coords(w, &ic);
            }
        }
    }
}

pub(crate) fn decode_sheet_drawings(
    r: &mut VarReader<'_>,
) -> Result<Vec<SheetDrawing>, CollabError> {
    let count = r.read_var_u32("SheetDrawings.count")? as usize;
    if count.saturating_mul(16) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "SheetDrawings",
        });
    }
    let mut out = Vec::with_capacity(count);
    for _ in 0..count {
        let id = r.read_u32_le("SheetDrawing.id")?;
        let z_order = r.read_u32_le("SheetDrawing.z_order")?;
        let anchor = decode_drawing_anchor(r)?;
        let kind = match r.read_u8("SheetDrawing.kind_tag")? {
            0 => {
                let media_id = MediaId(r.read_u32_le("Picture.media_id")?);
                let crop_ltrb = match r.read_u8("Picture.crop_flag")? {
                    0 => None,
                    1 => Some([
                        f32::from_bits(r.read_u32_le("Picture.crop_l")?),
                        f32::from_bits(r.read_u32_le("Picture.crop_t")?),
                        f32::from_bits(r.read_u32_le("Picture.crop_r")?),
                        f32::from_bits(r.read_u32_le("Picture.crop_b")?),
                    ]),
                    _ => {
                        return Err(CollabError::CorruptedPayload {
                            context: "Picture.crop_flag",
                        });
                    }
                };
                let rot_deg = f32::from_bits(r.read_u32_le("Picture.rot_deg")?);
                let flip_h = r.read_bool("Picture.flip_h")?;
                let flip_v = r.read_bool("Picture.flip_v")?;
                let name = r.read_str("Picture.name")?;
                let descr = r.read_str("Picture.descr")?;
                DrawingKind::Picture {
                    media_id,
                    crop_ltrb,
                    rot_deg,
                    flip_h,
                    flip_v,
                    name,
                    descr,
                }
            }
            1 => {
                let prst_geom = r.read_str("Shape.prst_geom")?;
                let text = r.read_str("Shape.text")?;
                let fill_argb = r.read_opt_u32_le("Shape.fill_argb")?;
                let stroke_argb = r.read_opt_u32_le("Shape.stroke_argb")?;
                let stroke_width_px = f32::from_bits(r.read_u32_le("Shape.stroke_width_px")?);
                let font_argb = r.read_opt_u32_le("Shape.font_argb")?;
                let font_size_pt = f32::from_bits(r.read_u32_le("Shape.font_size_pt")?);
                let bold = r.read_bool("Shape.bold")?;
                let h_align = match r.read_u8("Shape.h_align")? {
                    0 => DrawingHAlign::Left,
                    1 => DrawingHAlign::Center,
                    2 => DrawingHAlign::Right,
                    _ => {
                        return Err(CollabError::CorruptedPayload {
                            context: "Shape.h_align",
                        });
                    }
                };
                let v_align = match r.read_u8("Shape.v_align")? {
                    0 => DrawingVAlign::Top,
                    1 => DrawingVAlign::Middle,
                    2 => DrawingVAlign::Bottom,
                    _ => {
                        return Err(CollabError::CorruptedPayload {
                            context: "Shape.v_align",
                        });
                    }
                };
                let rot_deg = f32::from_bits(r.read_u32_le("Shape.rot_deg")?);
                let flip_h = r.read_bool("Shape.flip_h")?;
                let flip_v = r.read_bool("Shape.flip_v")?;
                DrawingKind::Shape {
                    prst_geom,
                    text,
                    fill_argb,
                    stroke_argb,
                    stroke_width_px,
                    font_argb,
                    font_size_pt,
                    bold,
                    h_align,
                    v_align,
                    rot_deg,
                    flip_h,
                    flip_v,
                }
            }
            2 => DrawingKind::Connector {
                prst_geom: r.read_str("Connector.prst_geom")?,
                stroke_argb: r.read_opt_u32_le("Connector.stroke_argb")?,
                stroke_width_px: f32::from_bits(r.read_u32_le("Connector.stroke_width_px")?),
                rot_deg: f32::from_bits(r.read_u32_le("Connector.rot_deg")?),
                flip_h: r.read_bool("Connector.flip_h")?,
                flip_v: r.read_bool("Connector.flip_v")?,
            },
            3 => DrawingKind::Placeholder {
                kind_label: r.read_str("Placeholder.kind_label")?,
                title: r.read_opt_str("Placeholder.title")?,
            },
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "SheetDrawing.kind_tag",
                });
            }
        };
        let (hidden, edit) = SheetDrawing::state_from_byte(r.read_u8("SheetDrawing.state")?)
            .ok_or(CollabError::CorruptedPayload {
                context: "SheetDrawing.state",
            })?;
        let group_sub_rect = match r.read_u8("SheetDrawing.group_sub_rect_flag")? {
            0 => None,
            1 => Some([
                f32::from_bits(r.read_u32_le("group_sub_rect.0")?),
                f32::from_bits(r.read_u32_le("group_sub_rect.1")?),
                f32::from_bits(r.read_u32_le("group_sub_rect.2")?),
                f32::from_bits(r.read_u32_le("group_sub_rect.3")?),
            ]),
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "SheetDrawing.group_sub_rect_flag",
                });
            }
        };
        let source_part = r.read_opt_str("SheetDrawing.source_part")?;
        let source_anchor_index = match r.read_u8("SheetDrawing.source_anchor_index_flag")? {
            0 => None,
            1 => {
                let raw = r.read_var_u64("SheetDrawing.source_anchor_index")?;
                let Ok(idx) = usize::try_from(raw) else {
                    return Err(CollabError::CorruptedPayload {
                        context: "SheetDrawing.source_anchor_index overflow",
                    });
                };
                Some(idx)
            }
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "SheetDrawing.source_anchor_index_flag",
                });
            }
        };
        let initial_anchor_coords = match r.read_u8("SheetDrawing.initial_anchor_coords_flag")? {
            0 => None,
            1 => Some(decode_anchor_coords(r)?),
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "SheetDrawing.initial_anchor_coords_flag",
                });
            }
        };
        out.push(SheetDrawing {
            id,
            z_order,
            anchor,
            kind,
            hidden,
            group_sub_rect,
            source_part,
            source_anchor_index,
            initial_anchor_coords,
            edit,
            chart: None,
        });
    }
    Ok(out)
}

pub(crate) fn encode_sheet_baseline_meta(w: &mut VarWriter, base: &SheetBaselineMeta) {
    w.write_u16_le(base.default_row_px);
    w.write_u16_le(base.default_col_px);
    match &base.raw_ext_lst {
        Some(ext) => {
            w.write_u8(1);
            w.write_bytes(ext);
        }
        None => w.write_u8(0),
    }
    encode_page_setup(w, &base.page_setup);
    encode_cell_extras(w, &base.extras);
    encode_tables(w, &base.tables);
    encode_sheet_drawings(w, &base.drawings);
}

pub(crate) fn decode_sheet_baseline_meta(
    r: &mut VarReader<'_>,
) -> Result<SheetBaselineMeta, CollabError> {
    let default_row_px = r.read_u16_le("SheetBaselineMeta.default_row_px")?;
    let default_col_px = r.read_u16_le("SheetBaselineMeta.default_col_px")?;
    let raw_ext_lst = match r.read_u8("SheetBaselineMeta.raw_ext_lst_flag")? {
        0 => None,
        1 => Some(r.read_bytes("SheetBaselineMeta.raw_ext_lst")?),
        _ => {
            return Err(CollabError::CorruptedPayload {
                context: "SheetBaselineMeta.raw_ext_lst_flag",
            });
        }
    };
    let page_setup = decode_page_setup(r)?;
    let extras = decode_cell_extras(r)?;
    let tables = decode_tables(r)?;
    let drawings = decode_sheet_drawings(r)?;
    Ok(SheetBaselineMeta {
        default_row_px,
        default_col_px,
        tables,
        drawings,
        page_setup,
        raw_ext_lst,
        extras,
        data_bar_exts: BTreeMap::new(),
    })
}

pub(crate) fn encode_data_bar_exts(w: &mut VarWriter, exts: &BTreeMap<RuleId, DataBarExt>) {
    w.write_var_u32(exts.len() as u32);
    for (&rule_id, ext) in exts {
        w.write_u64_le(rule_id.0);
        w.write_opt_str(ext.x14_id.as_deref());
        let flags = (if ext.gradient { 0x01 } else { 0 })
            | (if ext.border { 0x02 } else { 0 })
            | (if ext.auto_min { 0x04 } else { 0 })
            | (if ext.auto_max { 0x08 } else { 0 });
        w.write_u8(flags);
        w.write_opt_u32_le(ext.negative_border_argb);
        w.write_opt_u32_le(ext.axis_argb);
        let axis_pos = match ext.axis_position {
            DataBarAxisPosition::Automatic => 0u8,
            DataBarAxisPosition::Midpoint => 1u8,
            DataBarAxisPosition::None => 2u8,
        };
        w.write_u8(axis_pos);
        let dir = match ext.direction {
            DataBarDirection::Context => 0u8,
            DataBarDirection::LeftToRight => 1u8,
            DataBarDirection::RightToLeft => 2u8,
        };
        w.write_u8(dir);
        w.write_u8(ext.min_length.min(100));
        w.write_u8(ext.max_length.min(100));
    }
}

pub(crate) fn decode_data_bar_exts(
    r: &mut VarReader<'_>,
) -> Result<BTreeMap<RuleId, DataBarExt>, CollabError> {
    let count = r.read_var_u32("DataBarExts.count")? as usize;
    if count.saturating_mul(16) > r.remaining() {
        return Err(CollabError::TruncatedBuffer {
            context: "DataBarExts",
        });
    }
    let mut out = BTreeMap::new();
    for _ in 0..count {
        let rule_id = RuleId(r.read_u64_le("DataBarExt.rule_id")?);
        let x14_id = r.read_opt_str("DataBarExt.x14_id")?;
        let flags = r.read_u8("DataBarExt.flags")?;
        if (flags & !0x0F) != 0 {
            return Err(CollabError::CorruptedPayload {
                context: "DataBarExt.flags reserved bit",
            });
        }
        let negative_border_argb = r.read_opt_u32_le("DataBarExt.negative_border_argb")?;
        let axis_argb = r.read_opt_u32_le("DataBarExt.axis_argb")?;
        let axis_position = match r.read_u8("DataBarExt.axis_position")? {
            0 => DataBarAxisPosition::Automatic,
            1 => DataBarAxisPosition::Midpoint,
            2 => DataBarAxisPosition::None,
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "DataBarExt.axis_position",
                });
            }
        };
        let direction = match r.read_u8("DataBarExt.direction")? {
            0 => DataBarDirection::Context,
            1 => DataBarDirection::LeftToRight,
            2 => DataBarDirection::RightToLeft,
            _ => {
                return Err(CollabError::CorruptedPayload {
                    context: "DataBarExt.direction",
                });
            }
        };
        let min_length = r.read_u8("DataBarExt.min_length")?;
        let max_length = r.read_u8("DataBarExt.max_length")?;
        if min_length > 100 || max_length > 100 {
            return Err(CollabError::CorruptedPayload {
                context: "DataBarExt.length_bounds",
            });
        }
        let ext = DataBarExt {
            x14_id,
            gradient: (flags & 0x01) != 0,
            border: (flags & 0x02) != 0,
            negative_border_argb,
            axis_argb,
            axis_position,
            direction,
            min_length,
            max_length,
            auto_min: (flags & 0x04) != 0,
            auto_max: (flags & 0x08) != 0,
        };
        if out.insert(rule_id, ext).is_some() {
            return Err(CollabError::CorruptedPayload {
                context: "duplicate RuleId in DataBarExts",
            });
        }
    }
    Ok(out)
}
