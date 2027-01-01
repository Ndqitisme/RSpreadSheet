//! Flat binary codec (`RSWB\x01`) for hydrated `.xlsx` bundles `(Workbook, Vec<DeferredFormula>, Option<CellStyle>)`.
//!
//! Designed for fast native-to-WASM / worker IPC where the host parses `.xlsx` once in native
//! Rust and transfers the already-hydrated workbook (`DenseNumericRow`, `DenseMixedRow`,
//! `StringInterner`, `StyleTable`, `MediaStore`, `UnknownPartsStore`, features, and
//! `DeferredFormula`s) as a single flat little-endian byte buffer without re-parsing XML or ZIP.

use std::collections::HashSet;
use std::io::Write;
use std::sync::Arc;

use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    AnchorPoint, AutoFilterState, AxisIndex, AxisMetric, BorderEdge, BorderStyle, CellBorders,
    CellComment, CellCoord, CellError, CellExtra, CellProtection, CellStyle, CellValue,
    CfValueObject, ColId, ColumnFilter, ColumnFilterKind, ComparisonOperator,
    ConditionalFormatKind, ConditionalFormatRule, DENSE_MIXED_PACKED_ABSENT,
    DENSE_MIXED_PACKED_BOOL, DENSE_MIXED_PACKED_EMPTY, DENSE_MIXED_PACKED_ERROR,
    DENSE_MIXED_PACKED_FLOAT_POOL, DENSE_MIXED_PACKED_INLINE_INT, DENSE_MIXED_PACKED_SCALED_100,
    DENSE_MIXED_PACKED_TEXT, DENSE_MIXED_TAG_ABSENT, DENSE_MIXED_TAG_BOOL, DENSE_MIXED_TAG_EMPTY,
    DENSE_MIXED_TAG_ERROR, DENSE_MIXED_TAG_NUMBER, DENSE_MIXED_TAG_TEXT,
    DENSE_MIXED_WORD_PAYLOAD_MASK, DENSE_MIXED_WORD_TAG_SHIFT, DataBarAxisPosition,
    DataBarDirection, DataBarExt, DataValidationKind, DataValidationRule, DefinedName,
    DrawingAnchor, DrawingChart, DrawingEditAs, DrawingHAlign, DrawingKind, DrawingVAlign, DxfStyle,
    EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FilterCondition, FilterPeriod, FormulaId, HeaderFooterSetup, HorizontalAlign,
    Hyperlink, IconSetKind, InitialAnchorCoords, MediaAsset, MediaId, MediaMime, MediaPayload,
    MediaStore, MergedRegion, PageMargins, PageOrder, PageOrientation, PageSetup, PaperSize,
    RichTextRun, RowId, RuleId, SheetDrawing, SheetId, SheetStore, SheetVisibility, SortOrder,
    SortSpec, StableAxisId, StableRange, StringId, StringInterner, StyleId, StyleTable,
    TableColumnDef, TableDef, TableStyleInfo, TextOperator, TimePeriod, TotalsRowFunction,
    UnderlineStyle, ValidationErrorStyle, VerticalAlign, VisualRect, Workbook,
};

use crate::{DeferredFormula, IoError};

/// 5-byte magic header identifying the `RSWB v1` flat hydrated workbook bundle format.
pub const RSWB_MAGIC: [u8; 5] = *b"RSWB\x01";

const ROW_KIND_DENSE_NUMERIC: u8 = 1;
const ROW_KIND_DENSE_MIXED: u8 = 2;
const ROW_KIND_SPARSE: u8 = 3;
const ROW_KIND_DENSE_MIXED_PACKED: u8 = 4;

const AXIS_MODE_CONTIGUOUS_PEER0: u8 = 0;
const AXIS_MODE_RAW_IDS: u8 = 1;

/// Maximum byte length allowed for a single framed `RSWB` record (`128 MiB`), preventing OOM on
/// malformed length prefixes during streaming decode.
const MAX_RSWB_RECORD_BYTES: usize = 128 * 1024 * 1024;
const MAX_RSWB_STRINGS: usize = 16 * 1024 * 1024;
const MAX_RSWB_SHEETS: usize = 65_535;
const MAX_RSWB_DEFERRED_FORMULAS: usize = 32 * 1024 * 1024;

#[inline]
fn write_u32_to<W: Write>(out: &mut W, v: u32) -> Result<(), IoError> {
    out.write_all(&v.to_le_bytes())
        .map_err(|e| IoError::InvalidSpreadsheetStructure(format!("RSWB write failed: {e}")))
}

#[inline]
fn write_framed<W: Write>(
    out: &mut W,
    scratch: &mut Writer,
    f: impl FnOnce(&mut Writer),
) -> Result<(), IoError> {
    scratch.clear();
    f(scratch);
    let len = u32::try_from(scratch.as_slice().len())
        .map_err(|_| IoError::InvalidSpreadsheetStructure("RSWB record exceeds u32::MAX".into()))?;
    write_u32_to(out, len)?;
    out.write_all(scratch.as_slice())
        .map_err(|e| IoError::InvalidSpreadsheetStructure(format!("RSWB write failed: {e}")))
}

/// Streams a hydrated `.xlsx` bundle (`Workbook`, `DeferredFormula`s, and optional `xf0` style)
/// directly into `out` in framed little-endian `RSWB\x01` format using a tiny reusable scratch
/// buffer (zero full-workbook intermediate `Vec<u8>` allocation).
pub fn encode_hydrated_xlsx_bundle_into<W: Write>(
    wb: &Workbook,
    deferred_formulas: &[DeferredFormula],
    xf0_style: Option<&CellStyle>,
    out: &mut W,
) -> Result<(), IoError> {
    out.write_all(&RSWB_MAGIC)
        .map_err(|e| IoError::InvalidSpreadsheetStructure(format!("RSWB write failed: {e}")))?;

    let mut scratch = Writer::with_capacity(4096);

    // 1. Workbook header frame
    write_framed(out, &mut scratch, |w| {
        w.write_u16(wb.active_sheet.0);
        w.write_bool(wb.date_system_1904);
        encode_opt_cell_style(w, xf0_style);
    })?;

    // 2. Strings stream: [count: u32] followed by `count` × [len: u32][utf8_bytes]
    write_u32_to(out, wb.strings.len() as u32)?;
    for (_, s) in wb.strings.iter() {
        let bytes = s.as_bytes();
        let len = u32::try_from(bytes.len()).map_err(|_| {
            IoError::InvalidSpreadsheetStructure("RSWB string exceeds u32::MAX".into())
        })?;
        write_u32_to(out, len)?;
        out.write_all(bytes)
            .map_err(|e| IoError::InvalidSpreadsheetStructure(format!("RSWB write failed: {e}")))?;
    }

    // 3. Style table: [count: u32] followed by (count - 1) framed CellStyle records
    write_u32_to(out, wb.styles.len() as u32)?;
    for (idx, (_, st)) in wb.styles.iter().enumerate() {
        if idx == 0 {
            continue;
        }
        write_framed(out, &mut scratch, |w| encode_cell_style(w, st))?;
    }

    // 4. Defined names: [count: u32] followed by `count` framed DefinedName records
    write_u32_to(out, wb.defined_names.len() as u32)?;
    for d in &wb.defined_names {
        write_framed(out, &mut scratch, |w| {
            w.write_str(&d.name);
            w.write_opt_u16(d.scope.map(|s| s.0));
            w.write_str(&d.formula);
            w.write_opt_str(d.comment.as_deref());
            w.write_bool(d.hidden);
        })?;
    }

    // 5. Media store: [count: u32] followed by `count` framed MediaAsset records
    write_u32_to(out, wb.media.len() as u32)?;
    for (_, asset) in wb.media.iter() {
        write_framed(out, &mut scratch, |w| encode_media_asset(w, asset))?;
    }

    // 6. Unknown parts: header frame + [raw_entry_count: u32] + framed (key, bytes) entries
    write_framed(out, &mut scratch, |w| {
        match wb.unknown_parts.workbook_ext_lst.as_deref() {
            None => w.write_u8(0),
            Some(ext) => {
                w.write_u8(1);
                w.write_bytes(ext);
            }
        }
        w.write_bytes(&wb.unknown_parts.preserved_content_types);
        w.write_bytes(&wb.unknown_parts.preserved_workbook_rels);
    })?;
    write_u32_to(out, wb.unknown_parts.raw_zip_entries.len() as u32)?;
    for (k, v) in &wb.unknown_parts.raw_zip_entries {
        write_framed(out, &mut scratch, |w| {
            w.write_str(k);
            w.write_bytes(v);
        })?;
    }

    // 7. Sheets: [sheet_count: u32], then per sheet: header frame + row stream + tail frame
    write_u32_to(out, wb.sheets.len() as u32)?;
    for sheet in &wb.sheets {
        write_framed(out, &mut scratch, |w| encode_sheet_header(w, sheet))?;

        let mut stored_rows: Vec<(u32, RowId)> = Vec::with_capacity(sheet.stored_row_count());
        for rid in sheet.iter_stored_row_ids() {
            if let Some(vr) = sheet.rows.index_of(rid) {
                stored_rows.push((vr, rid));
            }
        }
        stored_rows.compact_sort_by_key(|&(vr, _)| vr);

        let cols_slice = sheet.cols.as_slice();
        write_u32_to(out, stored_rows.len() as u32)?;
        for (_, rid) in stored_rows {
            write_framed(out, &mut scratch, |w| {
                encode_sheet_row(w, sheet, rid, cols_slice);
            })?;
        }

        write_framed(out, &mut scratch, |w| encode_sheet_tail(w, sheet))?;
    }

    // 8. Deferred formulas: [count: u32] followed by `count` framed DeferredFormula records
    write_u32_to(out, deferred_formulas.len() as u32)?;
    for df in deferred_formulas {
        write_framed(out, &mut scratch, |w| encode_deferred_formula(w, df))?;
    }

    Ok(())
}

/// Encodes a hydrated `.xlsx` bundle (`Workbook`, `DeferredFormula`s, and optional `xf0` style)
/// into a compact flat little-endian `RSWB\x01` binary buffer.
pub fn encode_hydrated_xlsx_bundle(
    wb: &Workbook,
    deferred_formulas: &[DeferredFormula],
    xf0_style: Option<&CellStyle>,
) -> Vec<u8> {
    let est_rows: usize = wb.sheets.iter().map(SheetStore::stored_row_count).sum();
    let mut out = Vec::with_capacity(1024 + wb.strings.len() * 24 + est_rows * 48);
    encode_hydrated_xlsx_bundle_into(wb, deferred_formulas, xf0_style, &mut out)
        .expect("writing RSWB into Vec<u8> is infallible");
    out
}

/// Incremental streaming decoder for `RSWB\x01` hydrated workbook bundles.
///
/// Accepts arbitrary byte chunks via [`Self::push_chunk`] (including 1-byte adversarial splits)
/// while buffering only the single incomplete record currently on the wire (typically a few KiB),
/// eliminating full-bundle `Vec<u8>` peaks in WASM32 linear memory.
pub struct RswbStreamDecoder {
    buf: Vec<u8>,
    pos: usize,
    total_received: u64,
    state: DecodeState,
    active_sheet: SheetId,
    xf0_style: Option<CellStyle>,
    wb: Workbook,
    string_count: usize,
    style_count: usize,
    current_sheet: Option<SheetStore>,
    deferred_formulas: Vec<DeferredFormula>,
}

enum DecodeState {
    Magic,
    HeaderFrame,
    StringsCount,
    StringsItem { remaining: usize },
    StylesCount,
    StylesItem { remaining: usize },
    DefinedNamesCount,
    DefinedNamesItem { remaining: usize },
    MediaCount,
    MediaItem { remaining: usize },
    UnknownPartsHeader,
    UnknownPartsCount,
    UnknownPartsItem { remaining: usize },
    SheetsCount,
    SheetHeader { sheets_left: usize },
    SheetRowsCount { sheets_left: usize },
    SheetRowItem { sheets_left: usize, rows_left: usize },
    SheetTail { sheets_left: usize },
    DeferredCount,
    DeferredItem { remaining: usize },
    Done,
}

impl Default for RswbStreamDecoder {
    fn default() -> Self {
        Self::new()
    }
}

impl RswbStreamDecoder {
    /// Creates a fresh streaming decoder positioned at the start of an `RSWB\x01` byte stream.
    pub fn new() -> Self {
        Self {
            buf: Vec::new(),
            pos: 0,
            total_received: 0,
            state: DecodeState::Magic,
            active_sheet: SheetId(0),
            xf0_style: None,
            wb: Workbook::empty(),
            string_count: 0,
            style_count: 0,
            current_sheet: None,
            deferred_formulas: Vec::new(),
        }
    }

    #[inline]
    fn avail_len(&self) -> usize {
        self.buf.len().saturating_sub(self.pos)
    }

    #[inline]
    fn compact_if_needed(&mut self) {
        if self.pos == self.buf.len() {
            self.buf.clear();
            self.pos = 0;
        } else if self.pos >= 64 * 1024 && self.pos * 2 >= self.buf.len() {
            self.buf.drain(..self.pos);
            self.pos = 0;
        }
    }

    #[inline]
    fn try_read_u32(&mut self) -> Option<u32> {
        if self.avail_len() < 4 {
            return None;
        }
        let s = &self.buf[self.pos..self.pos + 4];
        let v = u32::from_le_bytes([s[0], s[1], s[2], s[3]]);
        self.pos += 4;
        Some(v)
    }

    /// Checks whether a complete `[len: u32][payload: len]` frame is available in `self.buf`.
    /// Returns `Ok(Some((start, end)))` (advancing `self.pos` to `end`) if ready, `Ok(None)` if
    /// more bytes are needed, or `Err` if `len` exceeds `MAX_RSWB_RECORD_BYTES`.
    #[inline]
    fn try_take_frame_range(&mut self) -> Result<Option<(usize, usize)>, IoError> {
        if self.avail_len() < 4 {
            return Ok(None);
        }
        let s = &self.buf[self.pos..self.pos + 4];
        let len = u32::from_le_bytes([s[0], s[1], s[2], s[3]]) as usize;
        if len > MAX_RSWB_RECORD_BYTES {
            return Err(IoError::InvalidSpreadsheetStructure(format!(
                "RSWB record length {len} exceeds maximum {MAX_RSWB_RECORD_BYTES}"
            )));
        }
        let need = 4usize.checked_add(len).ok_or_else(|| {
            IoError::InvalidSpreadsheetStructure("RSWB frame length overflow".into())
        })?;
        if self.avail_len() < need {
            return Ok(None);
        }
        let start = self.pos + 4;
        let end = start + len;
        self.pos = end;
        Ok(Some((start, end)))
    }

    /// Feeds the next slice of `RSWB\x01` bytes into the streaming decoder, incrementally
    /// constructing strings, styles, rows, and deferred formulas as complete records arrive.
    pub fn push_chunk(&mut self, chunk: &[u8]) -> Result<(), IoError> {
        if chunk.is_empty() {
            return Ok(());
        }
        self.total_received = self.total_received.saturating_add(chunk.len() as u64);
        if matches!(self.state, DecodeState::Done) {
            return Err(IoError::InvalidSpreadsheetStructure(format!(
                "RSWB trailing bytes: {} unparsed bytes",
                chunk.len()
            )));
        }
        self.buf.extend_from_slice(chunk);

        loop {
            match self.state {
                DecodeState::Magic => {
                    if self.avail_len() < RSWB_MAGIC.len() {
                        break;
                    }
                    let slice = &self.buf[self.pos..self.pos + RSWB_MAGIC.len()];
                    if slice != RSWB_MAGIC {
                        return Err(IoError::InvalidSpreadsheetStructure(
                            "invalid RSWB magic header or unsupported version".into(),
                        ));
                    }
                    self.pos += RSWB_MAGIC.len();
                    self.state = DecodeState::HeaderFrame;
                }
                DecodeState::HeaderFrame => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    self.active_sheet = SheetId(r.read_u16("active_sheet")?);
                    self.wb.date_system_1904 = r.read_bool("date_system_1904")?;
                    self.xf0_style = decode_opt_cell_style(&mut r)?;
                    r.expect_eof()?;
                    self.state = DecodeState::StringsCount;
                }
                DecodeState::StringsCount => {
                    let Some(count_u32) = self.try_read_u32() else {
                        break;
                    };
                    let count = count_u32 as usize;
                    if count > MAX_RSWB_STRINGS {
                        return Err(IoError::InvalidSpreadsheetStructure(format!(
                            "RSWB StringInterner count {count} exceeds limit"
                        )));
                    }
                    if count == 0 {
                        self.wb.strings = StringInterner::new();
                        self.string_count = self.wb.strings.len();
                        self.state = DecodeState::StylesCount;
                    } else {
                        let pre_count = count.min(262_144);
                        let pre_bytes = pre_count.saturating_mul(16).min(32 * 1024 * 1024);
                        self.wb.strings =
                            StringInterner::with_hydration_capacity(pre_count, pre_bytes);
                        self.state = DecodeState::StringsItem { remaining: count };
                    }
                }
                DecodeState::StringsItem { remaining } => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let s = std::str::from_utf8(&self.buf[start..end]).map_err(|_| {
                        IoError::InvalidSpreadsheetStructure(
                            "RSWB invalid UTF-8 in StringInterner".into(),
                        )
                    })?;
                    self.wb.strings.push_hydrated_str(s).map_err(|e| {
                        IoError::Model(format!("RSWB StringInterner decode failed: {e}"))
                    })?;
                    let next = remaining - 1;
                    if next == 0 {
                        self.wb.strings.finish_hydration();
                        self.string_count = self.wb.strings.len();
                        self.state = DecodeState::StylesCount;
                    } else {
                        self.state = DecodeState::StringsItem { remaining: next };
                    }
                }
                DecodeState::StylesCount => {
                    let Some(count_u32) = self.try_read_u32() else {
                        break;
                    };
                    let count = count_u32 as usize;
                    if count == 0 || count > StyleTable::MAX_CAPACITY {
                        return Err(IoError::InvalidSpreadsheetStructure(format!(
                            "RSWB invalid StyleTable count {count}"
                        )));
                    }
                    self.wb.styles = StyleTable::new();
                    self.style_count = count;
                    if count == 1 {
                        self.state = DecodeState::DefinedNamesCount;
                    } else {
                        self.state = DecodeState::StylesItem {
                            remaining: count - 1,
                        };
                    }
                }
                DecodeState::StylesItem { remaining } => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    let st = decode_cell_style(&mut r)?;
                    r.expect_eof()?;
                    self.wb
                        .styles
                        .try_intern(st)
                        .map_err(|e| IoError::Model(format!("RSWB StyleTable decode failed: {e}")))?;
                    let next = remaining - 1;
                    if next == 0 {
                        self.style_count = self.wb.styles.len();
                        self.state = DecodeState::DefinedNamesCount;
                    } else {
                        self.state = DecodeState::StylesItem { remaining: next };
                    }
                }
                DecodeState::DefinedNamesCount => {
                    let Some(count_u32) = self.try_read_u32() else {
                        break;
                    };
                    let count = count_u32 as usize;
                    if count > 1_048_576 {
                        return Err(IoError::InvalidSpreadsheetStructure(format!(
                            "RSWB defined_names count {count} exceeds limit"
                        )));
                    }
                    self.wb.defined_names = Vec::with_capacity(count.min(4096)).into();
                    if count == 0 {
                        self.state = DecodeState::MediaCount;
                    } else {
                        self.state = DecodeState::DefinedNamesItem { remaining: count };
                    }
                }
                DecodeState::DefinedNamesItem { remaining } => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    let def = DefinedName {
                        name: r.read_string("DefinedName.name")?,
                        scope: r.read_opt_u16("DefinedName.scope")?.map(SheetId),
                        formula: r.read_string("DefinedName.formula")?,
                        comment: r.read_opt_string("DefinedName.comment")?,
                        hidden: r.read_bool("DefinedName.hidden")?,
                    };
                    r.expect_eof()?;
                    self.wb.defined_names.push(def);
                    let next = remaining - 1;
                    if next == 0 {
                        self.state = DecodeState::MediaCount;
                    } else {
                        self.state = DecodeState::DefinedNamesItem { remaining: next };
                    }
                }
                DecodeState::MediaCount => {
                    let Some(count_u32) = self.try_read_u32() else {
                        break;
                    };
                    let count = count_u32 as usize;
                    if count > 1_048_576 {
                        return Err(IoError::InvalidSpreadsheetStructure(format!(
                            "RSWB MediaStore count {count} exceeds limit"
                        )));
                    }
                    self.wb.media = MediaStore::new();
                    if count == 0 {
                        self.state = DecodeState::UnknownPartsHeader;
                    } else {
                        self.state = DecodeState::MediaItem { remaining: count };
                    }
                }
                DecodeState::MediaItem { remaining } => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    let asset = decode_media_asset(&mut r)?;
                    r.expect_eof()?;
                    self.wb.media.insert(asset);
                    let next = remaining - 1;
                    if next == 0 {
                        self.state = DecodeState::UnknownPartsHeader;
                    } else {
                        self.state = DecodeState::MediaItem { remaining: next };
                    }
                }
                DecodeState::UnknownPartsHeader => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    self.wb.unknown_parts.workbook_ext_lst =
                        match r.read_u8("UnknownParts.ext_lst_flag")? {
                            0 => None,
                            1 => Some(r.read_bytes_vec("UnknownParts.ext_lst")?),
                            _ => return Err(r.err("RSWB invalid UnknownParts.ext_lst flag")),
                        };
                    self.wb.unknown_parts.preserved_content_types =
                        r.read_bytes_vec("UnknownParts.content_types")?;
                    self.wb.unknown_parts.preserved_workbook_rels =
                        r.read_bytes_vec("UnknownParts.workbook_rels")?;
                    r.expect_eof()?;
                    self.state = DecodeState::UnknownPartsCount;
                }
                DecodeState::UnknownPartsCount => {
                    let Some(count_u32) = self.try_read_u32() else {
                        break;
                    };
                    let count = count_u32 as usize;
                    if count > 1_048_576 {
                        return Err(IoError::InvalidSpreadsheetStructure(format!(
                            "RSWB UnknownParts count {count} exceeds limit"
                        )));
                    }
                    if count == 0 {
                        self.state = DecodeState::SheetsCount;
                    } else {
                        self.state = DecodeState::UnknownPartsItem { remaining: count };
                    }
                }
                DecodeState::UnknownPartsItem { remaining } => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    let key = r.read_string("UnknownParts.key")?;
                    let val: Arc<[u8]> = Arc::from(r.read_bytes_slice("UnknownParts.val")?);
                    r.expect_eof()?;
                    self.wb.unknown_parts.raw_zip_entries.insert(key, val);
                    let next = remaining - 1;
                    if next == 0 {
                        self.state = DecodeState::SheetsCount;
                    } else {
                        self.state = DecodeState::UnknownPartsItem { remaining: next };
                    }
                }
                DecodeState::SheetsCount => {
                    let Some(count_u32) = self.try_read_u32() else {
                        break;
                    };
                    let count = count_u32 as usize;
                    if count > MAX_RSWB_SHEETS {
                        return Err(IoError::InvalidSpreadsheetStructure(format!(
                            "RSWB sheet_count {count} exceeds limit"
                        )));
                    }
                    if count == 0 {
                        self.state = DecodeState::DeferredCount;
                    } else {
                        self.state = DecodeState::SheetHeader { sheets_left: count };
                    }
                }
                DecodeState::SheetHeader { sheets_left } => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    let sheet = decode_sheet_header(&mut r)?;
                    r.expect_eof()?;
                    self.current_sheet = Some(sheet);
                    self.state = DecodeState::SheetRowsCount { sheets_left };
                }
                DecodeState::SheetRowsCount { sheets_left } => {
                    let Some(count_u32) = self.try_read_u32() else {
                        break;
                    };
                    let count = count_u32 as usize;
                    if count > EXCEL_MAX_ROWS as usize {
                        return Err(IoError::InvalidSpreadsheetStructure(format!(
                            "RSWB stored_row_count {count} exceeds EXCEL_MAX_ROWS"
                        )));
                    }
                    if count == 0 {
                        self.state = DecodeState::SheetTail { sheets_left };
                    } else {
                        self.state = DecodeState::SheetRowItem {
                            sheets_left,
                            rows_left: count,
                        };
                    }
                }
                DecodeState::SheetRowItem {
                    sheets_left,
                    rows_left,
                } => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    let sheet = self.current_sheet.as_mut().ok_or_else(|| {
                        IoError::InvalidSpreadsheetStructure("RSWB missing active sheet".into())
                    })?;
                    decode_sheet_row(&mut r, sheet, self.string_count, self.style_count)?;
                    r.expect_eof()?;
                    let next_rows = rows_left - 1;
                    if next_rows == 0 {
                        self.state = DecodeState::SheetTail { sheets_left };
                    } else {
                        self.state = DecodeState::SheetRowItem {
                            sheets_left,
                            rows_left: next_rows,
                        };
                    }
                }
                DecodeState::SheetTail { sheets_left } => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    let mut sheet = self.current_sheet.take().ok_or_else(|| {
                        IoError::InvalidSpreadsheetStructure("RSWB missing active sheet".into())
                    })?;
                    decode_sheet_tail(&mut r, &mut sheet)?;
                    r.expect_eof()?;
                    self.wb
                        .push_sheet(sheet)
                        .map_err(|e| IoError::Model(format!("RSWB push_sheet failed: {e}")))?;
                    let next_sheets = sheets_left - 1;
                    if next_sheets == 0 {
                        if self.wb.sheet(self.active_sheet).is_some() {
                            self.wb.active_sheet = self.active_sheet;
                        }
                        self.state = DecodeState::DeferredCount;
                    } else {
                        self.state = DecodeState::SheetHeader {
                            sheets_left: next_sheets,
                        };
                    }
                }
                DecodeState::DeferredCount => {
                    let Some(count_u32) = self.try_read_u32() else {
                        break;
                    };
                    let count = count_u32 as usize;
                    if count > MAX_RSWB_DEFERRED_FORMULAS {
                        return Err(IoError::InvalidSpreadsheetStructure(format!(
                            "RSWB deferred_formula_count {count} exceeds limit"
                        )));
                    }
                    self.deferred_formulas = Vec::with_capacity(count.min(65_536));
                    if count == 0 {
                        self.state = DecodeState::Done;
                    } else {
                        self.state = DecodeState::DeferredItem { remaining: count };
                    }
                }
                DecodeState::DeferredItem { remaining } => {
                    let Some((start, end)) = self.try_take_frame_range()? else {
                        break;
                    };
                    let mut r = Reader::new(&self.buf[start..end]);
                    let df = decode_deferred_formula(&mut r)?;
                    r.expect_eof()?;
                    self.deferred_formulas.push(df);
                    let next = remaining - 1;
                    if next == 0 {
                        self.state = DecodeState::Done;
                    } else {
                        self.state = DecodeState::DeferredItem { remaining: next };
                    }
                }
                DecodeState::Done => {
                    if self.avail_len() > 0 {
                        return Err(IoError::InvalidSpreadsheetStructure(format!(
                            "RSWB trailing bytes: {} unparsed bytes",
                            self.avail_len()
                        )));
                    }
                    break;
                }
            }
        }

        self.compact_if_needed();
        Ok(())
    }

    /// Finalizes the stream and returns the hydrated `(Workbook, Vec<DeferredFormula>, Option<CellStyle>)`.
    /// Returns [`IoError::EmptyInput`] if zero bytes were pushed, or
    /// [`IoError::InvalidSpreadsheetStructure`] if the stream was truncated or has trailing bytes.
    pub fn finish(self) -> Result<(Workbook, Vec<DeferredFormula>, Option<CellStyle>), IoError> {
        if self.total_received == 0 {
            return Err(IoError::EmptyInput);
        }
        if !matches!(self.state, DecodeState::Done) {
            return Err(IoError::InvalidSpreadsheetStructure(
                "RSWB stream truncated before completion".into(),
            ));
        }
        if self.avail_len() > 0 {
            return Err(IoError::InvalidSpreadsheetStructure(format!(
                "RSWB trailing bytes: {} unparsed bytes",
                self.avail_len()
            )));
        }
        Ok((self.wb, self.deferred_formulas, self.xf0_style))
    }
}

/// Decodes a flat `RSWB\x01` binary buffer back into `(Workbook, Vec<DeferredFormula>, Option<CellStyle>)`.
pub fn decode_hydrated_xlsx_bundle(
    bytes: &[u8],
) -> Result<(Workbook, Vec<DeferredFormula>, Option<CellStyle>), IoError> {
    if bytes.is_empty() {
        return Err(IoError::EmptyInput);
    }
    let mut dec = RswbStreamDecoder::new();
    dec.push_chunk(bytes)?;
    dec.finish()
}

// Low-level flat little-endian Writer / Reader

struct Writer {
    buf: Vec<u8>,
}

impl Writer {
    #[inline]
    fn with_capacity(cap: usize) -> Self {
        Self {
            buf: Vec::with_capacity(cap),
        }
    }

    #[inline]
    fn clear(&mut self) {
        self.buf.clear();
    }

    #[inline]
    fn as_slice(&self) -> &[u8] {
        &self.buf
    }

    #[inline]
    fn write_u8(&mut self, v: u8) {
        self.buf.push(v);
    }

    #[inline]
    fn write_bool(&mut self, v: bool) {
        self.buf.push(u8::from(v));
    }

    #[inline]
    fn write_u16(&mut self, v: u16) {
        self.buf.extend_from_slice(&v.to_le_bytes());
    }

    #[inline]
    fn write_u32(&mut self, v: u32) {
        self.buf.extend_from_slice(&v.to_le_bytes());
    }

    #[inline]
    fn write_i32(&mut self, v: i32) {
        self.buf.extend_from_slice(&v.to_le_bytes());
    }

    #[inline]
    fn write_u64(&mut self, v: u64) {
        self.buf.extend_from_slice(&v.to_le_bytes());
    }

    #[inline]
    fn write_i64(&mut self, v: i64) {
        self.buf.extend_from_slice(&v.to_le_bytes());
    }

    #[inline]
    fn write_f32(&mut self, v: f32) {
        self.buf.extend_from_slice(&v.to_bits().to_le_bytes());
    }

    #[inline]
    fn write_f64(&mut self, v: f64) {
        self.buf.extend_from_slice(&v.to_bits().to_le_bytes());
    }

    #[inline]
    fn write_bytes(&mut self, bytes: &[u8]) {
        self.write_u32(bytes.len() as u32);
        self.buf.extend_from_slice(bytes);
    }

    #[inline]
    fn write_str(&mut self, s: &str) {
        self.write_bytes(s.as_bytes());
    }

    #[inline]
    fn write_opt_str(&mut self, s: Option<&str>) {
        match s {
            None => self.write_u8(0),
            Some(v) => {
                self.write_u8(1);
                self.write_str(v);
            }
        }
    }

    #[inline]
    fn write_opt_u16(&mut self, v: Option<u16>) {
        match v {
            None => self.write_u8(0),
            Some(x) => {
                self.write_u8(1);
                self.write_u16(x);
            }
        }
    }

    #[inline]
    fn write_opt_u32(&mut self, v: Option<u32>) {
        match v {
            None => self.write_u8(0),
            Some(x) => {
                self.write_u8(1);
                self.write_u32(x);
            }
        }
    }

    #[inline]
    fn write_opt_bool(&mut self, v: Option<bool>) {
        match v {
            None => self.write_u8(0),
            Some(false) => self.write_u8(1),
            Some(true) => self.write_u8(2),
        }
    }

    #[inline]
    fn write_opt_f32(&mut self, v: Option<f32>) {
        match v {
            None => self.write_u8(0),
            Some(x) => {
                self.write_u8(1);
                self.write_f32(x);
            }
        }
    }
}

struct Reader<'a> {
    buf: &'a [u8],
    pos: usize,
}

impl<'a> Reader<'a> {
    #[inline]
    fn new(buf: &'a [u8]) -> Self {
        Self { buf, pos: 0 }
    }

    #[inline]
    fn remaining(&self) -> usize {
        self.buf.len().saturating_sub(self.pos)
    }

    #[inline]
    fn err(&self, msg: impl Into<String>) -> IoError {
        IoError::InvalidSpreadsheetStructure(msg.into())
    }

    #[inline]
    fn check_min_remaining(&self, count: usize, min_bytes_each: usize, ctx: &str) -> Result<(), IoError> {
        let need = count.saturating_mul(min_bytes_each);
        if need > self.remaining() {
            return Err(self.err(format!(
                "RSWB truncated while reading {ctx} (count={count}, remaining={})",
                self.remaining()
            )));
        }
        Ok(())
    }

    fn expect_eof(&self) -> Result<(), IoError> {
        if self.pos != self.buf.len() {
            return Err(self.err(format!(
                "RSWB trailing bytes: {} unparsed bytes",
                self.remaining()
            )));
        }
        Ok(())
    }

    #[inline]
    fn read_raw(&mut self, len: usize, ctx: &str) -> Result<&'a [u8], IoError> {
        if len > self.remaining() {
            return Err(self.err(format!("RSWB truncated at {ctx}")));
        }
        let slice = &self.buf[self.pos..self.pos + len];
        self.pos += len;
        Ok(slice)
    }

    #[inline]
    fn read_u8(&mut self, ctx: &str) -> Result<u8, IoError> {
        Ok(self.read_raw(1, ctx)?[0])
    }

    #[inline]
    fn read_bool(&mut self, ctx: &str) -> Result<bool, IoError> {
        match self.read_u8(ctx)? {
            0 => Ok(false),
            1 => Ok(true),
            other => Err(self.err(format!("RSWB invalid bool {other} at {ctx}"))),
        }
    }

    #[inline]
    fn read_u16(&mut self, ctx: &str) -> Result<u16, IoError> {
        let s = self.read_raw(2, ctx)?;
        Ok(u16::from_le_bytes([s[0], s[1]]))
    }

    #[inline]
    fn read_u32(&mut self, ctx: &str) -> Result<u32, IoError> {
        let s = self.read_raw(4, ctx)?;
        Ok(u32::from_le_bytes([s[0], s[1], s[2], s[3]]))
    }

    #[inline]
    fn read_i32(&mut self, ctx: &str) -> Result<i32, IoError> {
        let s = self.read_raw(4, ctx)?;
        Ok(i32::from_le_bytes([s[0], s[1], s[2], s[3]]))
    }

    #[inline]
    fn read_u64(&mut self, ctx: &str) -> Result<u64, IoError> {
        let s = self.read_raw(8, ctx)?;
        Ok(u64::from_le_bytes([
            s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7],
        ]))
    }

    #[inline]
    fn read_i64(&mut self, ctx: &str) -> Result<i64, IoError> {
        let s = self.read_raw(8, ctx)?;
        Ok(i64::from_le_bytes([
            s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7],
        ]))
    }

    #[inline]
    fn read_f32(&mut self, ctx: &str) -> Result<f32, IoError> {
        Ok(f32::from_bits(self.read_u32(ctx)?))
    }

    #[inline]
    fn read_f64(&mut self, ctx: &str) -> Result<f64, IoError> {
        Ok(f64::from_bits(self.read_u64(ctx)?))
    }

    #[inline]
    fn read_bytes_slice(&mut self, ctx: &str) -> Result<&'a [u8], IoError> {
        let len = self.read_u32(ctx)? as usize;
        self.read_raw(len, ctx)
    }

    #[inline]
    fn read_bytes_vec(&mut self, ctx: &str) -> Result<Vec<u8>, IoError> {
        Ok(self.read_bytes_slice(ctx)?.to_vec())
    }

    #[inline]
    fn read_str_slice(&mut self, ctx: &str) -> Result<&'a str, IoError> {
        let raw = self.read_bytes_slice(ctx)?;
        std::str::from_utf8(raw).map_err(|_| self.err(format!("RSWB invalid UTF-8 at {ctx}")))
    }

    #[inline]
    fn read_string(&mut self, ctx: &str) -> Result<String, IoError> {
        Ok(self.read_str_slice(ctx)?.to_owned())
    }

    #[inline]
    fn read_opt_string(&mut self, ctx: &str) -> Result<Option<String>, IoError> {
        match self.read_u8(ctx)? {
            0 => Ok(None),
            1 => Ok(Some(self.read_string(ctx)?)),
            _ => Err(self.err(format!("RSWB invalid option tag at {ctx}"))),
        }
    }

    #[inline]
    fn read_opt_u16(&mut self, ctx: &str) -> Result<Option<u16>, IoError> {
        match self.read_u8(ctx)? {
            0 => Ok(None),
            1 => Ok(Some(self.read_u16(ctx)?)),
            _ => Err(self.err(format!("RSWB invalid option tag at {ctx}"))),
        }
    }

    #[inline]
    fn read_opt_u32(&mut self, ctx: &str) -> Result<Option<u32>, IoError> {
        match self.read_u8(ctx)? {
            0 => Ok(None),
            1 => Ok(Some(self.read_u32(ctx)?)),
            _ => Err(self.err(format!("RSWB invalid option tag at {ctx}"))),
        }
    }

    #[inline]
    fn read_opt_bool(&mut self, ctx: &str) -> Result<Option<bool>, IoError> {
        match self.read_u8(ctx)? {
            0 => Ok(None),
            1 => Ok(Some(false)),
            2 => Ok(Some(true)),
            _ => Err(self.err(format!("RSWB invalid opt_bool tag at {ctx}"))),
        }
    }

    #[inline]
    fn read_opt_f32(&mut self, ctx: &str) -> Result<Option<f32>, IoError> {
        match self.read_u8(ctx)? {
            0 => Ok(None),
            1 => Ok(Some(self.read_f32(ctx)?)),
            _ => Err(self.err(format!("RSWB invalid opt_f32 tag at {ctx}"))),
        }
    }
}

// Workbook-level tables (Styles, Media)

fn encode_opt_cell_style(w: &mut Writer, style: Option<&CellStyle>) {
    match style {
        None => w.write_u8(0),
        Some(st) => {
            w.write_u8(1);
            encode_cell_style(w, st);
        }
    }
}

fn decode_opt_cell_style(r: &mut Reader<'_>) -> Result<Option<CellStyle>, IoError> {
    match r.read_u8("opt_cell_style")? {
        0 => Ok(None),
        1 => Ok(Some(decode_cell_style(r)?)),
        _ => Err(r.err("RSWB invalid opt_cell_style tag")),
    }
}

fn encode_border_edge(w: &mut Writer, edge: BorderEdge) {
    w.write_u8(edge.style as u8);
    w.write_opt_u32(edge.color_argb);
}

fn decode_border_edge(r: &mut Reader<'_>) -> Result<BorderEdge, IoError> {
    let style = match r.read_u8("BorderEdge.style")? {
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
        _ => return Err(r.err("RSWB invalid BorderStyle discriminant")),
    };
    let color_argb = r.read_opt_u32("BorderEdge.color")?;
    Ok(BorderEdge { style, color_argb })
}

fn encode_cell_borders(w: &mut Writer, b: CellBorders) {
    if b.is_empty() {
        w.write_u8(0);
    } else {
        w.write_u8(1);
        encode_border_edge(w, b.top);
        encode_border_edge(w, b.right);
        encode_border_edge(w, b.bottom);
        encode_border_edge(w, b.left);
    }
}

fn decode_cell_borders(r: &mut Reader<'_>) -> Result<CellBorders, IoError> {
    match r.read_u8("CellBorders.flag")? {
        0 => Ok(CellBorders::default()),
        1 => Ok(CellBorders {
            top: decode_border_edge(r)?,
            right: decode_border_edge(r)?,
            bottom: decode_border_edge(r)?,
            left: decode_border_edge(r)?,
        }),
        _ => Err(r.err("RSWB invalid CellBorders flag")),
    }
}

fn encode_underline(w: &mut Writer, u: UnderlineStyle) {
    w.write_u8(u as u8);
}

fn decode_underline(r: &mut Reader<'_>) -> Result<UnderlineStyle, IoError> {
    match r.read_u8("UnderlineStyle")? {
        0 => Ok(UnderlineStyle::None),
        1 => Ok(UnderlineStyle::Single),
        2 => Ok(UnderlineStyle::Double),
        3 => Ok(UnderlineStyle::SingleAccounting),
        4 => Ok(UnderlineStyle::DoubleAccounting),
        _ => Err(r.err("RSWB invalid UnderlineStyle discriminant")),
    }
}

fn encode_cell_style(w: &mut Writer, style: &CellStyle) {
    if *style == CellStyle::default() {
        w.write_u8(0);
        return;
    }
    w.write_u8(1);
    w.write_opt_str(style.font_family.as_deref());
    w.write_f32(style.font_size_pt);
    let prot_flags = match style.protection {
        None => 0u8,
        Some(p) => 0x20 | (if !p.locked { 0x40 } else { 0 }) | (if p.hidden { 0x80 } else { 0 }),
    };
    let bool_flags = (if style.bold { 0x01 } else { 0 })
        | (if style.italic { 0x02 } else { 0 })
        | (if style.strike { 0x04 } else { 0 })
        | (if style.wrap_text { 0x08 } else { 0 })
        | (if style.checkbox { 0x10 } else { 0 })
        | prot_flags;
    w.write_u8(bool_flags);
    encode_underline(w, style.underline);
    w.write_opt_u32(style.fg_argb);
    w.write_opt_u32(style.bg_argb);
    encode_cell_borders(w, style.borders);
    w.write_u8(style.h_align as u8);
    w.write_u8(style.v_align as u8);
    w.write_u8(style.indent);
    w.write_u16(style.num_fmt_id);
    w.write_opt_str(style.num_fmt_code.as_deref());
}

fn decode_cell_style(r: &mut Reader<'_>) -> Result<CellStyle, IoError> {
    match r.read_u8("CellStyle.tag")? {
        0 => Ok(CellStyle::default()),
        1 => {
            let font_family = r.read_opt_string("CellStyle.font_family")?;
            let font_size_pt = r.read_f32("CellStyle.font_size_pt")?;
            let bool_flags = r.read_u8("CellStyle.bool_flags")?;
            let protection = if (bool_flags & 0x20) != 0 {
                Some(CellProtection {
                    locked: (bool_flags & 0x40) == 0,
                    hidden: (bool_flags & 0x80) != 0,
                })
            } else {
                None
            };
            let underline = decode_underline(r)?;
            let fg_argb = r.read_opt_u32("CellStyle.fg_argb")?;
            let bg_argb = r.read_opt_u32("CellStyle.bg_argb")?;
            let borders = decode_cell_borders(r)?;
            let h_align = match r.read_u8("CellStyle.h_align")? {
                0 => HorizontalAlign::General,
                1 => HorizontalAlign::Left,
                2 => HorizontalAlign::Center,
                3 => HorizontalAlign::Right,
                4 => HorizontalAlign::Fill,
                5 => HorizontalAlign::Justify,
                6 => HorizontalAlign::CenterContinuous,
                7 => HorizontalAlign::Distributed,
                _ => return Err(r.err("RSWB invalid HorizontalAlign")),
            };
            let v_align = match r.read_u8("CellStyle.v_align")? {
                0 => VerticalAlign::Top,
                1 => VerticalAlign::Middle,
                2 => VerticalAlign::Bottom,
                3 => VerticalAlign::Justify,
                4 => VerticalAlign::Distributed,
                _ => return Err(r.err("RSWB invalid VerticalAlign")),
            };
            let indent = r.read_u8("CellStyle.indent")?;
            let num_fmt_id = r.read_u16("CellStyle.num_fmt_id")?;
            let num_fmt_code = r.read_opt_string("CellStyle.num_fmt_code")?;
            Ok(CellStyle {
                font_family,
                font_size_pt,
                bold: (bool_flags & 0x01) != 0,
                italic: (bool_flags & 0x02) != 0,
                underline,
                strike: (bool_flags & 0x04) != 0,
                fg_argb,
                bg_argb,
                borders,
                h_align,
                v_align,
                wrap_text: (bool_flags & 0x08) != 0,
                indent,
                num_fmt_id,
                num_fmt_code,
                checkbox: (bool_flags & 0x10) != 0,
                protection,
            })
        }
        _ => Err(r.err("RSWB invalid CellStyle tag")),
    }
}

fn encode_media_mime(w: &mut Writer, mime: MediaMime) {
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

fn decode_media_mime(r: &mut Reader<'_>) -> Result<MediaMime, IoError> {
    match r.read_u8("MediaMime")? {
        0 => Ok(MediaMime::Unknown),
        1 => Ok(MediaMime::Png),
        2 => Ok(MediaMime::Jpeg),
        3 => Ok(MediaMime::Bmp),
        4 => Ok(MediaMime::Gif),
        5 => Ok(MediaMime::Webp),
        6 => Ok(MediaMime::Emf),
        7 => Ok(MediaMime::Wmf),
        _ => Err(r.err("RSWB invalid MediaMime")),
    }
}

fn encode_media_asset(w: &mut Writer, asset: &MediaAsset) {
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
            w.write_u64(*uncompressed_len as u64);
            w.write_u32(*crc32);
            w.write_bytes(compressed);
        }
    }
}

fn decode_media_asset(r: &mut Reader<'_>) -> Result<MediaAsset, IoError> {
    let path = r.read_string("MediaAsset.path")?;
    let mime = decode_media_mime(r)?;
    let payload = match r.read_u8("MediaPayload.tag")? {
        0 => MediaPayload::Raw(Arc::from(r.read_bytes_slice("MediaPayload.raw")?)),
        1 => {
            let uncompressed_len = usize::try_from(r.read_u64("MediaPayload.uncompressed_len")?)
                .map_err(|_| r.err("RSWB MediaPayload.uncompressed_len overflow"))?;
            let crc32 = r.read_u32("MediaPayload.crc32")?;
            let compressed: Arc<[u8]> = Arc::from(r.read_bytes_slice("MediaPayload.compressed")?);
            MediaPayload::Deflated {
                compressed,
                uncompressed_len,
                crc32,
            }
        }
        _ => return Err(r.err("RSWB invalid MediaPayload tag")),
    };
    Ok(MediaAsset {
        path,
        mime,
        payload,
    })
}

// SheetStore encoding / decoding

fn encode_axis_metric(w: &mut Writer, m: AxisMetric) {
    w.write_u16(m.size_px);
    let flags = (if m.explicitly_sized { 0x01 } else { 0 })
        | (if m.hidden { 0x02 } else { 0 })
        | (if m.hidden_by_hand { 0x04 } else { 0 })
        | (if m.hidden_by_filter { 0x08 } else { 0 })
        | (if m.collapsed { 0x10 } else { 0 });
    w.write_u8(flags);
    w.write_u8(m.outline_level);
}

fn decode_axis_metric(r: &mut Reader<'_>) -> Result<AxisMetric, IoError> {
    let size_px = r.read_u16("AxisMetric.size_px")?;
    let flags = r.read_u8("AxisMetric.flags")?;
    let outline_level = r.read_u8("AxisMetric.outline_level")?;
    Ok(AxisMetric {
        size_px,
        explicitly_sized: (flags & 0x01) != 0,
        hidden: (flags & 0x02) != 0,
        hidden_by_hand: (flags & 0x04) != 0,
        hidden_by_filter: (flags & 0x08) != 0,
        collapsed: (flags & 0x10) != 0,
        outline_level,
    })
}

fn encode_axis<Id: StableAxisId>(w: &mut Writer, axis: &AxisIndex<Id>) {
    w.write_u16(axis.default_size_px());
    let slice = axis.as_slice();
    let is_contiguous_peer0 = slice
        .iter()
        .enumerate()
        .all(|(i, &id)| id == Id::from_peer_seq(0, (i as u64) + 1));
    if is_contiguous_peer0 {
        w.write_u8(AXIS_MODE_CONTIGUOUS_PEER0);
        w.write_u32(slice.len() as u32);
    } else {
        w.write_u8(AXIS_MODE_RAW_IDS);
        w.write_u32(slice.len() as u32);
        for &id in slice {
            w.write_u64(id.raw());
        }
    }
    let custom_count = axis.custom_metric_count();
    w.write_u32(custom_count as u32);
    for id in axis.custom_metric_ids() {
        w.write_u64(id.raw());
        encode_axis_metric(w, axis.metric_of(id));
    }
}

fn decode_axis<Id: StableAxisId>(
    r: &mut Reader<'_>,
    max_len: u32,
    ctx: &str,
) -> Result<AxisIndex<Id>, IoError> {
    let default_size_px = r.read_u16(ctx)?;
    let mode = r.read_u8(ctx)?;
    let len = r.read_u32(ctx)?;
    if len > max_len {
        return Err(IoError::Model(format!(
            "RSWB axis {ctx} length {len} exceeds max {max_len}"
        )));
    }
    let mut axis = match mode {
        AXIS_MODE_CONTIGUOUS_PEER0 => AxisIndex::try_with_len(default_size_px, len)
            .map_err(|e| IoError::Model(format!("RSWB axis {ctx} init failed: {e}")))?,
        AXIS_MODE_RAW_IDS => {
            r.check_min_remaining(len as usize, 8, ctx)?;
            let mut order = Vec::with_capacity(len as usize);
            for _ in 0..len {
                order.push(Id::from_raw(r.read_u64(ctx)?));
            }
            AxisIndex::try_from_raw_order(default_size_px, order)
                .map_err(|e| IoError::Model(format!("RSWB axis {ctx} raw order failed: {e}")))?
        }
        _ => return Err(r.err(format!("RSWB invalid axis mode {mode} at {ctx}"))),
    };
    let custom_count = r.read_u32(ctx)? as usize;
    r.check_min_remaining(custom_count, 12, ctx)?;
    for _ in 0..custom_count {
        let id = Id::from_raw(r.read_u64(ctx)?);
        let metric = decode_axis_metric(r)?;
        axis.set_metric(id, metric);
    }
    Ok(axis)
}

fn encode_cell_value(w: &mut Writer, v: &CellValue) {
    match *v {
        CellValue::Empty => w.write_u8(0),
        CellValue::Number(n) => {
            w.write_u8(1);
            w.write_f64(n);
        }
        CellValue::Bool(b) => {
            w.write_u8(2);
            w.write_bool(b);
        }
        CellValue::Text(sid) => {
            w.write_u8(3);
            w.write_u32(sid.0);
        }
        CellValue::Error(err) => {
            w.write_u8(4);
            w.write_u8(err.code());
        }
    }
}

fn decode_cell_value(r: &mut Reader<'_>) -> Result<CellValue, IoError> {
    match r.read_u8("CellValue.tag")? {
        0 => Ok(CellValue::Empty),
        1 => Ok(CellValue::Number(r.read_f64("CellValue.number")?)),
        2 => Ok(CellValue::Bool(r.read_bool("CellValue.bool")?)),
        3 => Ok(CellValue::Text(StringId(r.read_u32("CellValue.text")?))),
        4 => {
            let code = r.read_u8("CellValue.error")?;
            let err = CellError::from_code(code)
                .ok_or_else(|| r.err("RSWB invalid CellError code"))?;
            Ok(CellValue::Error(err))
        }
        _ => Err(r.err("RSWB invalid CellValue tag")),
    }
}

fn encode_sheet_header(w: &mut Writer, sheet: &SheetStore) {
    w.write_u16(sheet.id.0);
    w.write_str(&sheet.name);
    w.write_u8(sheet.visible as u8);
    w.write_opt_u32(sheet.tab_color_argb);
    w.write_u32(sheet.frozen_rows);
    w.write_u32(sheet.frozen_cols);
    w.write_bool(sheet.show_gridlines);
    w.write_bool(sheet.show_formulas);

    encode_axis(w, &sheet.rows);
    encode_axis(w, &sheet.cols);
}

fn encode_sheet_row(w: &mut Writer, sheet: &SheetStore, rid: RowId, cols_slice: &[ColId]) {
    w.write_u64(rid.0);
    if let Some(dense) = sheet.dense_numeric_row(rid) {
        let start = dense.start_visual_col() as usize;
        let len = dense.values().len();
        let aligned = start.checked_add(len).is_some_and(|end| {
            end <= cols_slice.len() && &cols_slice[start..end] == dense.col_ids()
        });
        if aligned {
            w.write_u8(ROW_KIND_DENSE_NUMERIC);
            w.write_u32(dense.start_visual_col());
            w.write_u32(len as u32);
            for &v in dense.values() {
                w.write_f64(v);
            }
            w.write_u32(dense.valid_bits().len() as u32);
            for &word in dense.valid_bits() {
                w.write_u64(word);
            }
            w.write_u16(dense.default_style().0);
            let others = dense.other_styles();
            w.write_u32(others.len() as u32);
            for &(off, st) in others {
                w.write_u32(off);
                w.write_u16(st.0);
            }
        } else {
            w.write_u8(ROW_KIND_SPARSE);
            let mut cells: Vec<(ColId, f64, StyleId)> = Vec::new();
            for (i, &cid) in dense.col_ids().iter().enumerate() {
                if dense.is_valid_at(i) && sheet.cols.contains(cid) {
                    cells.push((cid, dense.values()[i], dense.style_at(i)));
                }
            }
            w.write_u32(cells.len() as u32);
            for (cid, num, st) in cells {
                w.write_u64(cid.0);
                encode_cell_value(w, &CellValue::Number(num));
                w.write_opt_u32(None);
                w.write_u16(st.0);
            }
        }
    } else if let Some(mixed) = sheet.dense_mixed_row(rid) {
        let start = mixed.start_visual_col() as usize;
        let len = mixed.len();
        let aligned = start.checked_add(len).is_some_and(|end| {
            end <= cols_slice.len() && &cols_slice[start..end] == mixed.col_ids()
        });
        if aligned {
            w.write_u8(ROW_KIND_DENSE_MIXED_PACKED);
            w.write_u32(mixed.start_visual_col());
            w.write_u32(len as u32);
            let raw_floats = mixed.floats();
            if raw_floats.len() <= len {
                for &word in mixed.words() {
                    w.write_u32(word);
                }
                w.write_u32(raw_floats.len() as u32);
                for &f in raw_floats {
                    w.write_f64(f);
                }
            } else {
                // Defensive compaction in case a DenseMixedRow carries unreferenced float slots.
                let mut compact_floats = Vec::with_capacity(len);
                for &word in mixed.words() {
                    let tag = word >> DENSE_MIXED_WORD_TAG_SHIFT;
                    if tag == DENSE_MIXED_PACKED_FLOAT_POOL {
                        let old_idx = (word & DENSE_MIXED_WORD_PAYLOAD_MASK) as usize;
                        let new_idx = compact_floats.len() as u32;
                        compact_floats.push(raw_floats[old_idx]);
                        w.write_u32((tag << DENSE_MIXED_WORD_TAG_SHIFT) | new_idx);
                    } else {
                        w.write_u32(word);
                    }
                }
                w.write_u32(compact_floats.len() as u32);
                for &f in &compact_floats {
                    w.write_f64(f);
                }
            }
            w.write_u16(mixed.default_style().0);
            let others = mixed.other_styles();
            w.write_u32(others.len() as u32);
            for &(off, st) in others {
                w.write_u32(off);
                w.write_u16(st.0);
            }
            let formulas = mixed.formulas();
            w.write_u32(formulas.len() as u32);
            for &(off, fid) in formulas {
                w.write_u32(off);
                w.write_u32(fid.0);
            }
        } else {
            w.write_u8(ROW_KIND_SPARSE);
            let mut cells = Vec::new();
            for (i, &cid) in mixed.col_ids().iter().enumerate() {
                if mixed.is_present_at(i) && sheet.cols.contains(cid) {
                    cells.push((
                        cid,
                        mixed.value_at(i),
                        mixed.formula_at(i),
                        mixed.style_at(i),
                    ));
                }
            }
            w.write_u32(cells.len() as u32);
            for (cid, val, form, st) in cells {
                w.write_u64(cid.0);
                encode_cell_value(w, &val);
                w.write_opt_u32(form.map(|f| f.0));
                w.write_u16(st.0);
            }
        }
    } else if let Some(sparse) = sheet.sparse_row_cells(rid) {
        w.write_u8(ROW_KIND_SPARSE);
        let live_count = sparse.iter().filter(|(c, _)| sheet.cols.contains(*c)).count();
        w.write_u32(live_count as u32);
        for (cid, cell) in sparse {
            if !sheet.cols.contains(*cid) {
                continue;
            }
            w.write_u64(cid.0);
            encode_cell_value(w, &cell.value);
            w.write_opt_u32(cell.formula().map(|f| f.0));
            w.write_u16(cell.style.0);
        }
    } else {
        w.write_u8(ROW_KIND_SPARSE);
        w.write_u32(0);
    }
}

fn encode_sheet_tail(w: &mut Writer, sheet: &SheetStore) {
    // Extras
    let live_extras: Vec<(RowId, ColId, &CellExtra)> = sheet
        .iter_extras()
        .filter(|(r, c, _)| sheet.rows.contains(*r) && sheet.cols.contains(*c))
        .collect();
    w.write_u32(live_extras.len() as u32);
    for (rid, cid, extra) in live_extras {
        w.write_u64(rid.0);
        w.write_u64(cid.0);
        encode_cell_extra(w, extra);
    }

    // Merges
    w.write_u32(sheet.merges().len() as u32);
    for m in sheet.merges() {
        w.write_u64(m.top_row.0);
        w.write_u64(m.left_col.0);
        w.write_u64(m.bottom_row.0);
        w.write_u64(m.right_col.0);
    }

    // Conditional formats
    w.write_u32(sheet.conditional_formats.len() as u32);
    for cf in &sheet.conditional_formats {
        encode_conditional_format(w, cf);
    }

    // Data bar exts
    w.write_u32(sheet.data_bar_exts.len() as u32);
    for (&rule_id, ext) in &sheet.data_bar_exts {
        w.write_u64(rule_id.0);
        encode_data_bar_ext(w, ext);
    }

    // Data validations
    w.write_u32(sheet.data_validations.len() as u32);
    for dv in &sheet.data_validations {
        encode_data_validation(w, dv);
    }

    // AutoFilter
    encode_opt_auto_filter(w, sheet.auto_filter.as_ref());

    // Tables
    w.write_u32(sheet.tables.len() as u32);
    for tbl in &sheet.tables {
        encode_table_def(w, tbl);
    }

    // Drawings
    w.write_u32(sheet.drawings.len() as u32);
    for dr in &sheet.drawings {
        encode_sheet_drawing(w, dr);
    }

    // PageSetup
    encode_page_setup(w, &sheet.page_setup);

    // raw_ext_lst
    match sheet.raw_ext_lst.as_deref() {
        None => w.write_u8(0),
        Some(raw) => {
            w.write_u8(1);
            w.write_bytes(raw);
        }
    }
}

fn decode_sheet_header(r: &mut Reader<'_>) -> Result<SheetStore, IoError> {
    let id = SheetId(r.read_u16("Sheet.id")?);
    let name = r.read_string("Sheet.name")?;
    let visible = match r.read_u8("Sheet.visible")? {
        0 => SheetVisibility::Visible,
        1 => SheetVisibility::Hidden,
        2 => SheetVisibility::VeryHidden,
        _ => return Err(r.err("RSWB invalid SheetVisibility")),
    };
    let tab_color_argb = r.read_opt_u32("Sheet.tab_color_argb")?;
    let frozen_rows = r.read_u32("Sheet.frozen_rows")?;
    let frozen_cols = r.read_u32("Sheet.frozen_cols")?;
    let show_gridlines = r.read_bool("Sheet.show_gridlines")?;
    let show_formulas = r.read_bool("Sheet.show_formulas")?;

    let rows = decode_axis::<RowId>(r, EXCEL_MAX_ROWS, "Sheet.rows")?;
    let cols = decode_axis::<ColId>(r, EXCEL_MAX_COLS, "Sheet.cols")?;

    let mut sheet = SheetStore::new(id, name);
    sheet.visible = visible;
    sheet.tab_color_argb = tab_color_argb;
    sheet.frozen_rows = frozen_rows;
    sheet.frozen_cols = frozen_cols;
    sheet.show_gridlines = show_gridlines;
    sheet.show_formulas = show_formulas;
    sheet.rows = rows;
    sheet.cols = cols;
    Ok(sheet)
}

fn decode_sheet_row(
    r: &mut Reader<'_>,
    sheet: &mut SheetStore,
    string_count: usize,
    style_count: usize,
) -> Result<(), IoError> {
    let rid = RowId(r.read_u64("Row.id")?);
    if !sheet.rows.contains(rid) {
        return Err(r.err("RSWB row references unknown RowId"));
    }
    let kind = r.read_u8("Row.kind")?;
    match kind {
        ROW_KIND_DENSE_NUMERIC => {
            let start_visual_col = r.read_u32("DenseNumeric.start_col")?;
            let len = r.read_u32("DenseNumeric.len")? as usize;
            if len > EXCEL_MAX_COLS as usize
                || u64::from(start_visual_col).saturating_add(len as u64) > u64::from(EXCEL_MAX_COLS)
            {
                return Err(r.err("RSWB DenseNumeric column span exceeds EXCEL_MAX_COLS"));
            }
            r.check_min_remaining(len, 8, "DenseNumeric.values")?;
            let mut values = Vec::with_capacity(len);
            for _ in 0..len {
                values.push(r.read_f64("DenseNumeric.val")?);
            }
            let word_count = r.read_u32("DenseNumeric.valid_words")? as usize;
            let expected_words = len.div_ceil(64);
            if word_count != expected_words {
                return Err(r.err("RSWB DenseNumeric valid_words mismatch"));
            }
            r.check_min_remaining(word_count, 8, "DenseNumeric.valid_bits")?;
            let mut valid_bits = Vec::with_capacity(word_count);
            for _ in 0..word_count {
                valid_bits.push(r.read_u64("DenseNumeric.word")?);
            }
            for (i, v) in values.iter_mut().enumerate() {
                if (valid_bits[i / 64] & (1u64 << (i % 64))) != 0 {
                    if !v.is_finite() {
                        return Err(r.err("RSWB DenseNumeric contains non-finite number"));
                    }
                    if *v == 0.0 {
                        *v = 0.0;
                    }
                }
            }
            let default_style = StyleId(r.read_u16("DenseNumeric.default_style")?);
            if (default_style.0 as usize) >= style_count {
                return Err(r.err("RSWB DenseNumeric default_style out of bounds"));
            }
            let other_count = r.read_u32("DenseNumeric.other_styles_count")? as usize;
            if other_count > len {
                return Err(r.err("RSWB DenseNumeric other_styles count exceeds row len"));
            }
            r.check_min_remaining(other_count, 6, "DenseNumeric.other_styles")?;
            let mut other_styles = Vec::with_capacity(other_count);
            let mut prev_off: Option<u32> = None;
            for _ in 0..other_count {
                let off = r.read_u32("DenseNumeric.other_off")?;
                let st = StyleId(r.read_u16("DenseNumeric.other_st")?);
                if (off as usize) >= len {
                    return Err(r.err("RSWB DenseNumeric other_style offset out of bounds"));
                }
                if prev_off.is_some_and(|p| off <= p) {
                    return Err(r.err("RSWB DenseNumeric other_styles not strictly ascending"));
                }
                if (st.0 as usize) >= style_count {
                    return Err(r.err("RSWB DenseNumeric other_style StyleId out of bounds"));
                }
                prev_off = Some(off);
                other_styles.push((off, st));
            }
            sheet
                .try_bulk_load_row_numeric_raw(
                    rid,
                    start_visual_col,
                    values,
                    valid_bits,
                    default_style,
                    other_styles.into_boxed_slice(),
                )
                .map_err(|e| IoError::Model(format!("RSWB DenseNumeric load failed: {e}")))?;
        }
        ROW_KIND_DENSE_MIXED_PACKED => {
            let start_visual_col = r.read_u32("DenseMixedPacked.start_col")?;
            let len = r.read_u32("DenseMixedPacked.len")? as usize;
            if len > EXCEL_MAX_COLS as usize
                || u64::from(start_visual_col).saturating_add(len as u64) > u64::from(EXCEL_MAX_COLS)
            {
                return Err(r.err("RSWB DenseMixedPacked column span exceeds EXCEL_MAX_COLS"));
            }
            r.check_min_remaining(len, 4, "DenseMixedPacked.words")?;
            let mut words = Vec::with_capacity(len);
            for _ in 0..len {
                words.push(r.read_u32("DenseMixedPacked.word")?);
            }
            let floats_len = r.read_u32("DenseMixedPacked.floats_len")? as usize;
            if floats_len > len {
                return Err(r.err("RSWB DenseMixedPacked floats_len exceeds row len"));
            }
            r.check_min_remaining(floats_len, 8, "DenseMixedPacked.floats")?;
            let mut floats = Vec::with_capacity(floats_len);
            for _ in 0..floats_len {
                let n = r.read_f64("DenseMixedPacked.float")?;
                if !n.is_finite() {
                    return Err(r.err("RSWB DenseMixedPacked contains non-finite float"));
                }
                floats.push(if n == 0.0 { 0.0 } else { n });
            }
            for &word in &words {
                let tag = word >> DENSE_MIXED_WORD_TAG_SHIFT;
                let payload = word & DENSE_MIXED_WORD_PAYLOAD_MASK;
                match tag {
                    DENSE_MIXED_PACKED_ABSENT | DENSE_MIXED_PACKED_EMPTY => {
                        if payload != 0 {
                            return Err(
                                r.err("RSWB DenseMixedPacked non-zero payload on empty/absent")
                            );
                        }
                    }
                    DENSE_MIXED_PACKED_BOOL => {
                        if payload > 1 {
                            return Err(r.err("RSWB DenseMixedPacked invalid bool payload"));
                        }
                    }
                    DENSE_MIXED_PACKED_ERROR => {
                        if payload > u32::from(u8::MAX)
                            || CellError::from_code(payload as u8).is_none()
                        {
                            return Err(r.err("RSWB DenseMixedPacked invalid CellError code"));
                        }
                    }
                    DENSE_MIXED_PACKED_TEXT => {
                        if (payload as usize) >= string_count {
                            return Err(r.err("RSWB DenseMixedPacked StringId out of bounds"));
                        }
                    }
                    DENSE_MIXED_PACKED_INLINE_INT | DENSE_MIXED_PACKED_SCALED_100 => {}
                    DENSE_MIXED_PACKED_FLOAT_POOL => {
                        if (payload as usize) >= floats.len() {
                            return Err(r.err("RSWB DenseMixedPacked float pool index out of bounds"));
                        }
                    }
                    other => {
                        return Err(r.err(format!("RSWB DenseMixedPacked invalid tag {other}")));
                    }
                }
            }
            let default_style = StyleId(r.read_u16("DenseMixedPacked.default_style")?);
            if (default_style.0 as usize) >= style_count {
                return Err(r.err("RSWB DenseMixedPacked default_style out of bounds"));
            }
            let other_count = r.read_u32("DenseMixedPacked.other_styles_count")? as usize;
            if other_count > len {
                return Err(r.err("RSWB DenseMixedPacked other_styles count exceeds row len"));
            }
            r.check_min_remaining(other_count, 6, "DenseMixedPacked.other_styles")?;
            let mut other_styles = Vec::with_capacity(other_count);
            let mut prev_style_off: Option<u32> = None;
            for _ in 0..other_count {
                let off = r.read_u32("DenseMixedPacked.other_off")?;
                let st = StyleId(r.read_u16("DenseMixedPacked.other_st")?);
                if (off as usize) >= len
                    || (words[off as usize] >> DENSE_MIXED_WORD_TAG_SHIFT)
                        == DENSE_MIXED_PACKED_ABSENT
                {
                    return Err(r.err("RSWB DenseMixedPacked other_style offset out of bounds"));
                }
                if prev_style_off.is_some_and(|p| off <= p) {
                    return Err(r.err("RSWB DenseMixedPacked other_styles not strictly ascending"));
                }
                if (st.0 as usize) >= style_count {
                    return Err(r.err("RSWB DenseMixedPacked other_style StyleId out of bounds"));
                }
                prev_style_off = Some(off);
                other_styles.push((off, st));
            }
            let formula_count = r.read_u32("DenseMixedPacked.formulas_count")? as usize;
            if formula_count > len {
                return Err(r.err("RSWB DenseMixedPacked formulas count exceeds row len"));
            }
            r.check_min_remaining(formula_count, 8, "DenseMixedPacked.formulas")?;
            let mut formulas = Vec::with_capacity(formula_count);
            let mut prev_form_off: Option<u32> = None;
            for _ in 0..formula_count {
                let off = r.read_u32("DenseMixedPacked.formula_off")?;
                let fid_raw = r.read_u32("DenseMixedPacked.formula_id")?;
                if fid_raw == u32::MAX {
                    return Err(r.err("RSWB DenseMixedPacked reserved FormulaId(u32::MAX)"));
                }
                if (off as usize) >= len
                    || (words[off as usize] >> DENSE_MIXED_WORD_TAG_SHIFT)
                        == DENSE_MIXED_PACKED_ABSENT
                {
                    return Err(r.err("RSWB DenseMixedPacked formula offset out of bounds"));
                }
                if prev_form_off.is_some_and(|p| off <= p) {
                    return Err(r.err("RSWB DenseMixedPacked formulas not strictly ascending"));
                }
                prev_form_off = Some(off);
                formulas.push((off, FormulaId(fid_raw)));
            }
            sheet
                .try_bulk_load_row_mixed_packed(
                    rid,
                    start_visual_col,
                    words.into_boxed_slice(),
                    floats.into_boxed_slice(),
                    default_style,
                    other_styles.into_boxed_slice(),
                    formulas.into_boxed_slice(),
                )
                .map_err(|e| IoError::Model(format!("RSWB DenseMixedPacked load failed: {e}")))?;
        }
        ROW_KIND_DENSE_MIXED => {
            let start_visual_col = r.read_u32("DenseMixed.start_col")?;
            let len = r.read_u32("DenseMixed.len")? as usize;
            if len > EXCEL_MAX_COLS as usize
                || u64::from(start_visual_col).saturating_add(len as u64) > u64::from(EXCEL_MAX_COLS)
            {
                return Err(r.err("RSWB DenseMixed column span exceeds EXCEL_MAX_COLS"));
            }
            let raw_tags = r.read_raw(len, "DenseMixed.tags")?;
            let tags: Box<[u8]> = raw_tags.into();
            let mut payloads = Vec::with_capacity(len);
            for &tag in tags.iter() {
                let payload = match tag {
                    DENSE_MIXED_TAG_ABSENT | DENSE_MIXED_TAG_EMPTY => 0u64,
                    DENSE_MIXED_TAG_NUMBER => {
                        let n = r.read_f64("DenseMixed.number")?;
                        if !n.is_finite() {
                            return Err(r.err("RSWB DenseMixed contains non-finite number"));
                        }
                        if n == 0.0 {
                            0.0f64.to_bits()
                        } else {
                            n.to_bits()
                        }
                    }
                    DENSE_MIXED_TAG_BOOL => u64::from(r.read_bool("DenseMixed.bool")?),
                    DENSE_MIXED_TAG_TEXT => {
                        let sid = r.read_u32("DenseMixed.text")?;
                        if (sid as usize) >= string_count {
                            return Err(r.err("RSWB DenseMixed StringId out of bounds"));
                        }
                        u64::from(sid)
                    }
                    DENSE_MIXED_TAG_ERROR => {
                        let code = r.read_u8("DenseMixed.error")?;
                        if CellError::from_code(code).is_none() {
                            return Err(r.err("RSWB DenseMixed invalid CellError code"));
                        }
                        u64::from(code)
                    }
                    other => {
                        return Err(r.err(format!("RSWB DenseMixed invalid slot tag {other}")));
                    }
                };
                payloads.push(payload);
            }
            let default_style = StyleId(r.read_u16("DenseMixed.default_style")?);
            if (default_style.0 as usize) >= style_count {
                return Err(r.err("RSWB DenseMixed default_style out of bounds"));
            }
            let other_count = r.read_u32("DenseMixed.other_styles_count")? as usize;
            if other_count > len {
                return Err(r.err("RSWB DenseMixed other_styles count exceeds row len"));
            }
            r.check_min_remaining(other_count, 6, "DenseMixed.other_styles")?;
            let mut other_styles = Vec::with_capacity(other_count);
            let mut prev_style_off: Option<u32> = None;
            for _ in 0..other_count {
                let off = r.read_u32("DenseMixed.other_off")?;
                let st = StyleId(r.read_u16("DenseMixed.other_st")?);
                if (off as usize) >= len || tags[off as usize] == DENSE_MIXED_TAG_ABSENT {
                    return Err(r.err("RSWB DenseMixed other_style offset out of bounds"));
                }
                if prev_style_off.is_some_and(|p| off <= p) {
                    return Err(r.err("RSWB DenseMixed other_styles not strictly ascending"));
                }
                if (st.0 as usize) >= style_count {
                    return Err(r.err("RSWB DenseMixed other_style StyleId out of bounds"));
                }
                prev_style_off = Some(off);
                other_styles.push((off, st));
            }
            let formula_count = r.read_u32("DenseMixed.formulas_count")? as usize;
            if formula_count > len {
                return Err(r.err("RSWB DenseMixed formulas count exceeds row len"));
            }
            r.check_min_remaining(formula_count, 8, "DenseMixed.formulas")?;
            let mut formulas = Vec::with_capacity(formula_count);
            let mut prev_form_off: Option<u32> = None;
            for _ in 0..formula_count {
                let off = r.read_u32("DenseMixed.formula_off")?;
                let fid_raw = r.read_u32("DenseMixed.formula_id")?;
                if fid_raw == u32::MAX {
                    return Err(r.err("RSWB DenseMixed reserved FormulaId(u32::MAX)"));
                }
                if (off as usize) >= len || tags[off as usize] == DENSE_MIXED_TAG_ABSENT {
                    return Err(r.err("RSWB DenseMixed formula offset out of bounds"));
                }
                if prev_form_off.is_some_and(|p| off <= p) {
                    return Err(r.err("RSWB DenseMixed formulas not strictly ascending"));
                }
                prev_form_off = Some(off);
                formulas.push((off, FormulaId(fid_raw)));
            }
            sheet
                .try_bulk_load_row_mixed_raw(
                    rid,
                    start_visual_col,
                    tags,
                    payloads.into_boxed_slice(),
                    default_style,
                    other_styles.into_boxed_slice(),
                    formulas.into_boxed_slice(),
                )
                .map_err(|e| IoError::Model(format!("RSWB DenseMixed load failed: {e}")))?;
        }
        ROW_KIND_SPARSE => {
            let cell_count = r.read_u32("SparseRow.count")? as usize;
            r.check_min_remaining(cell_count, 12, "SparseRow.cells")?;
            for _ in 0..cell_count {
                let cid = ColId(r.read_u64("SparseCell.col_id")?);
                let val = decode_cell_value(r)?;
                match val {
                    CellValue::Number(n) if !n.is_finite() => {
                        return Err(r.err("RSWB SparseCell contains non-finite number"));
                    }
                    CellValue::Text(sid) if (sid.0 as usize) >= string_count => {
                        return Err(r.err("RSWB SparseCell StringId out of bounds"));
                    }
                    _ => {}
                }
                let form_raw = r.read_opt_u32("SparseCell.formula")?;
                if form_raw == Some(u32::MAX) {
                    return Err(r.err("RSWB SparseCell reserved FormulaId(u32::MAX)"));
                }
                let form = form_raw.map(FormulaId);
                let st = StyleId(r.read_u16("SparseCell.style")?);
                if (st.0 as usize) >= style_count {
                    return Err(r.err("RSWB SparseCell StyleId out of bounds"));
                }
                sheet.set_cell(rid, cid, val, form, st);
            }
        }
        other => return Err(r.err(format!("RSWB unknown row storage kind {other}"))),
    }
    Ok(())
}

fn decode_sheet_tail(r: &mut Reader<'_>, sheet: &mut SheetStore) -> Result<(), IoError> {
    // Extras
    let extras_count = r.read_u32("Sheet.extras_count")? as usize;
    r.check_min_remaining(extras_count, 16, "Sheet.extras")?;
    for _ in 0..extras_count {
        let rid = RowId(r.read_u64("Extra.row")?);
        let cid = ColId(r.read_u64("Extra.col")?);
        let extra = decode_cell_extra(r)?;
        if let Some(rt) = extra.rich_text {
            sheet.set_rich_text(rid, cid, Some(rt));
        }
        if let Some(cm) = extra.comment {
            sheet.set_comment(rid, cid, Some(cm));
        }
        if let Some(hl) = extra.hyperlink {
            sheet.set_hyperlink(rid, cid, Some(hl));
        }
        if extra.checkbox {
            sheet.set_checkbox(rid, cid, true);
        }
    }

    // Merges
    let merge_count = r.read_u32("Sheet.merges_count")? as usize;
    r.check_min_remaining(merge_count, 32, "Sheet.merges")?;
    let mut merges = Vec::with_capacity(merge_count);
    for _ in 0..merge_count {
        merges.push(MergedRegion {
            top_row: RowId(r.read_u64("Merge.top")?),
            left_col: ColId(r.read_u64("Merge.left")?),
            bottom_row: RowId(r.read_u64("Merge.bottom")?),
            right_col: ColId(r.read_u64("Merge.right")?),
        });
    }
    sheet.set_merges(merges);

    // Conditional formats
    let cf_count = r.read_u32("Sheet.cf_count")? as usize;
    r.check_min_remaining(cf_count, 16, "Sheet.conditional_formats")?;
    sheet.conditional_formats = Vec::with_capacity(cf_count);
    for _ in 0..cf_count {
        sheet
            .conditional_formats
            .push(decode_conditional_format(r)?);
    }

    // Data bar exts
    let db_count = r.read_u32("Sheet.data_bar_exts_count")? as usize;
    r.check_min_remaining(db_count, 16, "Sheet.data_bar_exts")?;
    for _ in 0..db_count {
        let rule_id = RuleId(r.read_u64("DataBarExt.rule_id")?);
        let ext = decode_data_bar_ext(r)?;
        sheet.data_bar_exts.insert(rule_id, ext);
    }

    // Data validations
    let dv_count = r.read_u32("Sheet.dv_count")? as usize;
    r.check_min_remaining(dv_count, 16, "Sheet.data_validations")?;
    sheet.data_validations = Vec::with_capacity(dv_count);
    for _ in 0..dv_count {
        sheet.data_validations.push(decode_data_validation(r)?);
    }

    // AutoFilter
    sheet.auto_filter = decode_opt_auto_filter(r)?;

    // Tables
    let tbl_count = r.read_u32("Sheet.tables_count")? as usize;
    r.check_min_remaining(tbl_count, 24, "Sheet.tables")?;
    sheet.tables = Vec::with_capacity(tbl_count);
    for _ in 0..tbl_count {
        sheet.tables.push(decode_table_def(r)?);
    }

    // Drawings
    let dr_count = r.read_u32("Sheet.drawings_count")? as usize;
    r.check_min_remaining(dr_count, 16, "Sheet.drawings")?;
    sheet.drawings = Vec::with_capacity(dr_count);
    for _ in 0..dr_count {
        sheet.drawings.push(decode_sheet_drawing(r)?);
    }

    // PageSetup
    sheet.page_setup = decode_page_setup(r)?;

    // raw_ext_lst
    sheet.raw_ext_lst = match r.read_u8("Sheet.raw_ext_lst_flag")? {
        0 => None,
        1 => Some(r.read_bytes_vec("Sheet.raw_ext_lst")?),
        _ => return Err(r.err("RSWB invalid raw_ext_lst flag")),
    };

    Ok(())
}

// Extras, Features, Drawings, PageSetup, DeferredFormula

fn encode_cell_extra(w: &mut Writer, extra: &CellExtra) {
    match &extra.rich_text {
        None => w.write_u8(0),
        Some(runs) => {
            w.write_u8(1);
            w.write_u32(runs.len() as u32);
            for run in runs {
                w.write_str(&run.text);
                w.write_opt_str(run.font_family.as_deref());
                w.write_opt_f32(run.font_size_pt);
                w.write_bool(run.bold);
                w.write_bool(run.italic);
                encode_underline(w, run.underline);
                w.write_bool(run.strike);
                w.write_opt_u32(run.fg_argb);
            }
        }
    }
    match &extra.comment {
        None => w.write_u8(0),
        Some(c) => {
            w.write_u8(1);
            w.write_str(&c.author);
            w.write_str(&c.text);
            w.write_bool(c.resolved);
        }
    }
    match &extra.hyperlink {
        None => w.write_u8(0),
        Some(h) => {
            w.write_u8(1);
            w.write_str(&h.target);
            w.write_opt_str(h.location.as_deref());
            w.write_opt_str(h.tooltip.as_deref());
            w.write_opt_str(h.display.as_deref());
        }
    }
    w.write_bool(extra.checkbox);
}

fn decode_cell_extra(r: &mut Reader<'_>) -> Result<CellExtra, IoError> {
    let rich_text = match r.read_u8("CellExtra.rt_flag")? {
        0 => None,
        1 => {
            let count = r.read_u32("CellExtra.rt_count")? as usize;
            r.check_min_remaining(count, 10, "RichTextRuns")?;
            let mut runs = Vec::with_capacity(count);
            for _ in 0..count {
                runs.push(RichTextRun {
                    text: r.read_string("RichTextRun.text")?,
                    font_family: r.read_opt_string("RichTextRun.font_family")?,
                    font_size_pt: r.read_opt_f32("RichTextRun.font_size_pt")?,
                    bold: r.read_bool("RichTextRun.bold")?,
                    italic: r.read_bool("RichTextRun.italic")?,
                    underline: decode_underline(r)?,
                    strike: r.read_bool("RichTextRun.strike")?,
                    fg_argb: r.read_opt_u32("RichTextRun.fg_argb")?,
                });
            }
            Some(runs)
        }
        _ => return Err(r.err("RSWB invalid rich_text flag")),
    };
    let comment = match r.read_u8("CellExtra.comment_flag")? {
        0 => None,
        1 => Some(CellComment {
            author: r.read_string("CellComment.author")?,
            text: r.read_string("CellComment.text")?,
            resolved: r.read_bool("CellComment.resolved")?,
        }),
        _ => return Err(r.err("RSWB invalid comment flag")),
    };
    let hyperlink = match r.read_u8("CellExtra.hyperlink_flag")? {
        0 => None,
        1 => Some(Hyperlink {
            target: r.read_string("Hyperlink.target")?,
            location: r.read_opt_string("Hyperlink.location")?,
            tooltip: r.read_opt_string("Hyperlink.tooltip")?,
            display: r.read_opt_string("Hyperlink.display")?,
        }),
        _ => return Err(r.err("RSWB invalid hyperlink flag")),
    };
    let checkbox = r.read_bool("CellExtra.checkbox")?;
    Ok(CellExtra {
        rich_text,
        comment,
        hyperlink,
        checkbox,
    })
}

fn encode_stable_range(w: &mut Writer, sr: StableRange) {
    w.write_u64(sr.start_row.0);
    w.write_u64(sr.start_col.0);
    w.write_u64(sr.end_row.0);
    w.write_u64(sr.end_col.0);
}

fn decode_stable_range(r: &mut Reader<'_>) -> Result<StableRange, IoError> {
    Ok(StableRange {
        start_row: RowId(r.read_u64("StableRange.start_row")?),
        start_col: ColId(r.read_u64("StableRange.start_col")?),
        end_row: RowId(r.read_u64("StableRange.end_row")?),
        end_col: ColId(r.read_u64("StableRange.end_col")?),
    })
}

fn encode_cmp_op(w: &mut Writer, op: ComparisonOperator) {
    let code = match op {
        ComparisonOperator::Between => 0u8,
        ComparisonOperator::NotBetween => 1,
        ComparisonOperator::Equal => 2,
        ComparisonOperator::NotEqual => 3,
        ComparisonOperator::GreaterThan => 4,
        ComparisonOperator::LessThan => 5,
        ComparisonOperator::GreaterOrEqual => 6,
        ComparisonOperator::LessOrEqual => 7,
    };
    w.write_u8(code);
}

fn decode_cmp_op(r: &mut Reader<'_>) -> Result<ComparisonOperator, IoError> {
    match r.read_u8("ComparisonOperator")? {
        0 => Ok(ComparisonOperator::Between),
        1 => Ok(ComparisonOperator::NotBetween),
        2 => Ok(ComparisonOperator::Equal),
        3 => Ok(ComparisonOperator::NotEqual),
        4 => Ok(ComparisonOperator::GreaterThan),
        5 => Ok(ComparisonOperator::LessThan),
        6 => Ok(ComparisonOperator::GreaterOrEqual),
        7 => Ok(ComparisonOperator::LessOrEqual),
        _ => Err(r.err("RSWB invalid ComparisonOperator")),
    }
}

fn encode_dxf_style(w: &mut Writer, s: &DxfStyle) {
    w.write_opt_bool(s.bold);
    w.write_opt_bool(s.italic);
    match s.underline {
        None => w.write_u8(0),
        Some(u) => {
            w.write_u8(1);
            encode_underline(w, u);
        }
    }
    w.write_opt_bool(s.strike);
    w.write_opt_u32(s.fg_argb);
    w.write_opt_u32(s.bg_argb);
    match s.borders {
        None => w.write_u8(0),
        Some(b) => {
            w.write_u8(1);
            encode_cell_borders(w, b);
        }
    }
    w.write_opt_str(s.num_fmt_code.as_deref());
}

fn decode_dxf_style(r: &mut Reader<'_>) -> Result<DxfStyle, IoError> {
    let bold = r.read_opt_bool("DxfStyle.bold")?;
    let italic = r.read_opt_bool("DxfStyle.italic")?;
    let underline = match r.read_u8("DxfStyle.underline_flag")? {
        0 => None,
        1 => Some(decode_underline(r)?),
        _ => return Err(r.err("RSWB invalid DxfStyle.underline flag")),
    };
    let strike = r.read_opt_bool("DxfStyle.strike")?;
    let fg_argb = r.read_opt_u32("DxfStyle.fg_argb")?;
    let bg_argb = r.read_opt_u32("DxfStyle.bg_argb")?;
    let borders = match r.read_u8("DxfStyle.borders_flag")? {
        0 => None,
        1 => Some(decode_cell_borders(r)?),
        _ => return Err(r.err("RSWB invalid DxfStyle.borders flag")),
    };
    let num_fmt_code = r.read_opt_string("DxfStyle.num_fmt_code")?;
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

fn encode_cfvo(w: &mut Writer, v: &CfValueObject) {
    match v {
        CfValueObject::Min => w.write_u8(0),
        CfValueObject::Max => w.write_u8(1),
        CfValueObject::Number(n) => {
            w.write_u8(2);
            w.write_f64(*n);
        }
        CfValueObject::Percent(p) => {
            w.write_u8(3);
            w.write_f64(*p);
        }
        CfValueObject::Percentile(p) => {
            w.write_u8(4);
            w.write_f64(*p);
        }
        CfValueObject::Formula(f) => {
            w.write_u8(5);
            w.write_str(f);
        }
    }
}

fn decode_cfvo(r: &mut Reader<'_>) -> Result<CfValueObject, IoError> {
    match r.read_u8("CfValueObject.tag")? {
        0 => Ok(CfValueObject::Min),
        1 => Ok(CfValueObject::Max),
        2 => Ok(CfValueObject::Number(r.read_f64("CfValueObject.number")?)),
        3 => Ok(CfValueObject::Percent(r.read_f64("CfValueObject.percent")?)),
        4 => Ok(CfValueObject::Percentile(
            r.read_f64("CfValueObject.percentile")?,
        )),
        5 => Ok(CfValueObject::Formula(r.read_string("CfValueObject.formula")?)),
        _ => Err(r.err("RSWB invalid CfValueObject tag")),
    }
}

fn encode_conditional_format(w: &mut Writer, cf: &ConditionalFormatRule) {
    w.write_u64(cf.id.0);
    w.write_u32(cf.ranges.len() as u32);
    for &sr in &cf.ranges {
        encode_stable_range(w, sr);
    }
    w.write_i32(cf.priority);
    w.write_bool(cf.stop_if_true);
    match &cf.kind {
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
        ConditionalFormatKind::Text {
            operator,
            text,
            style,
        } => {
            w.write_u8(2);
            let op = match operator {
                TextOperator::Contains => 0u8,
                TextOperator::NotContains => 1,
                TextOperator::BeginsWith => 2,
                TextOperator::EndsWith => 3,
            };
            w.write_u8(op);
            w.write_str(text);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Blanks { blank, style } => {
            w.write_u8(3);
            w.write_bool(*blank);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Errors { error, style } => {
            w.write_u8(4);
            w.write_bool(*error);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Duplicates { unique, style } => {
            w.write_u8(5);
            w.write_bool(*unique);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::Top {
            rank,
            percent,
            bottom,
            style,
        } => {
            w.write_u8(6);
            w.write_u32(*rank);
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
            w.write_u8(7);
            w.write_bool(*below);
            w.write_bool(*or_equal);
            w.write_u32(*std_dev);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::TimePeriod { period, style } => {
            w.write_u8(8);
            w.write_u8(*period as u8);
            encode_dxf_style(w, style);
        }
        ConditionalFormatKind::ColorScale { min, mid, max } => {
            w.write_u8(9);
            encode_cfvo(w, &min.0);
            w.write_u32(min.1);
            match mid {
                None => w.write_u8(0),
                Some((vo, c)) => {
                    w.write_u8(1);
                    encode_cfvo(w, vo);
                    w.write_u32(*c);
                }
            }
            encode_cfvo(w, &max.0);
            w.write_u32(max.1);
        }
        ConditionalFormatKind::DataBar {
            min,
            max,
            fill_argb,
            border_argb,
            negative_fill_argb,
            show_value,
        } => {
            w.write_u8(10);
            encode_cfvo(w, min);
            encode_cfvo(w, max);
            w.write_u32(*fill_argb);
            w.write_opt_u32(*border_argb);
            w.write_opt_u32(*negative_fill_argb);
            w.write_bool(*show_value);
        }
        ConditionalFormatKind::IconSet {
            kind,
            thresholds,
            reverse,
            show_value,
        } => {
            w.write_u8(11);
            w.write_u8(*kind as u8);
            w.write_u32(thresholds.len() as u32);
            for (vo, gte) in thresholds {
                encode_cfvo(w, vo);
                w.write_bool(*gte);
            }
            w.write_bool(*reverse);
            w.write_bool(*show_value);
        }
    }
}

fn decode_conditional_format(r: &mut Reader<'_>) -> Result<ConditionalFormatRule, IoError> {
    let id = RuleId(r.read_u64("CF.id")?);
    let range_count = r.read_u32("CF.range_count")? as usize;
    r.check_min_remaining(range_count, 32, "CF.ranges")?;
    let mut ranges = Vec::with_capacity(range_count);
    for _ in 0..range_count {
        ranges.push(decode_stable_range(r)?);
    }
    let priority = r.read_i32("CF.priority")?;
    let stop_if_true = r.read_bool("CF.stop_if_true")?;
    let kind = match r.read_u8("CF.kind")? {
        0 => ConditionalFormatKind::CellValue {
            operator: decode_cmp_op(r)?,
            formula1: r.read_string("CF.CellValue.f1")?,
            formula2: r.read_opt_string("CF.CellValue.f2")?,
            style: decode_dxf_style(r)?,
        },
        1 => ConditionalFormatKind::Formula {
            formula: r.read_string("CF.Formula.f")?,
            style: decode_dxf_style(r)?,
        },
        2 => {
            let operator = match r.read_u8("CF.Text.op")? {
                0 => TextOperator::Contains,
                1 => TextOperator::NotContains,
                2 => TextOperator::BeginsWith,
                3 => TextOperator::EndsWith,
                _ => return Err(r.err("RSWB invalid TextOperator")),
            };
            ConditionalFormatKind::Text {
                operator,
                text: r.read_string("CF.Text.text")?,
                style: decode_dxf_style(r)?,
            }
        }
        3 => ConditionalFormatKind::Blanks {
            blank: r.read_bool("CF.Blanks.blank")?,
            style: decode_dxf_style(r)?,
        },
        4 => ConditionalFormatKind::Errors {
            error: r.read_bool("CF.Errors.error")?,
            style: decode_dxf_style(r)?,
        },
        5 => ConditionalFormatKind::Duplicates {
            unique: r.read_bool("CF.Duplicates.unique")?,
            style: decode_dxf_style(r)?,
        },
        6 => ConditionalFormatKind::Top {
            rank: r.read_u32("CF.Top.rank")?,
            percent: r.read_bool("CF.Top.percent")?,
            bottom: r.read_bool("CF.Top.bottom")?,
            style: decode_dxf_style(r)?,
        },
        7 => ConditionalFormatKind::Average {
            below: r.read_bool("CF.Average.below")?,
            or_equal: r.read_bool("CF.Average.or_equal")?,
            std_dev: r.read_u32("CF.Average.std_dev")?,
            style: decode_dxf_style(r)?,
        },
        8 => {
            let period = match r.read_u8("CF.TimePeriod")? {
                0 => TimePeriod::Yesterday,
                1 => TimePeriod::Today,
                2 => TimePeriod::Tomorrow,
                3 => TimePeriod::Last7Days,
                4 => TimePeriod::LastWeek,
                5 => TimePeriod::ThisWeek,
                6 => TimePeriod::NextWeek,
                7 => TimePeriod::LastMonth,
                8 => TimePeriod::ThisMonth,
                9 => TimePeriod::NextMonth,
                _ => return Err(r.err("RSWB invalid TimePeriod")),
            };
            ConditionalFormatKind::TimePeriod {
                period,
                style: decode_dxf_style(r)?,
            }
        }
        9 => {
            let min = (decode_cfvo(r)?, r.read_u32("CF.ColorScale.min_c")?);
            let mid = match r.read_u8("CF.ColorScale.mid_flag")? {
                0 => None,
                1 => Some((decode_cfvo(r)?, r.read_u32("CF.ColorScale.mid_c")?)),
                _ => return Err(r.err("RSWB invalid ColorScale mid flag")),
            };
            let max = (decode_cfvo(r)?, r.read_u32("CF.ColorScale.max_c")?);
            ConditionalFormatKind::ColorScale { min, mid, max }
        }
        10 => ConditionalFormatKind::DataBar {
            min: decode_cfvo(r)?,
            max: decode_cfvo(r)?,
            fill_argb: r.read_u32("CF.DataBar.fill")?,
            border_argb: r.read_opt_u32("CF.DataBar.border")?,
            negative_fill_argb: r.read_opt_u32("CF.DataBar.neg_fill")?,
            show_value: r.read_bool("CF.DataBar.show_value")?,
        },
        11 => {
            let kind = decode_icon_set(r)?;
            let t_count = r.read_u32("CF.IconSet.t_count")? as usize;
            r.check_min_remaining(t_count, 2, "CF.IconSet.thresholds")?;
            let mut thresholds = Vec::with_capacity(t_count);
            for _ in 0..t_count {
                thresholds.push((decode_cfvo(r)?, r.read_bool("CF.IconSet.gte")?));
            }
            ConditionalFormatKind::IconSet {
                kind,
                thresholds,
                reverse: r.read_bool("CF.IconSet.reverse")?,
                show_value: r.read_bool("CF.IconSet.show_value")?,
            }
        }
        _ => return Err(r.err("RSWB invalid ConditionalFormatKind")),
    };
    Ok(ConditionalFormatRule {
        id,
        ranges,
        priority,
        stop_if_true,
        kind,
    })
}

fn encode_data_bar_ext(w: &mut Writer, ext: &DataBarExt) {
    w.write_opt_str(ext.x14_id.as_deref());
    w.write_bool(ext.gradient);
    w.write_bool(ext.border);
    w.write_opt_u32(ext.negative_border_argb);
    w.write_opt_u32(ext.axis_argb);
    let pos = match ext.axis_position {
        DataBarAxisPosition::Automatic => 0u8,
        DataBarAxisPosition::Midpoint => 1,
        DataBarAxisPosition::None => 2,
    };
    w.write_u8(pos);
    let dir = match ext.direction {
        DataBarDirection::Context => 0u8,
        DataBarDirection::LeftToRight => 1,
        DataBarDirection::RightToLeft => 2,
    };
    w.write_u8(dir);
    w.write_u8(ext.min_length);
    w.write_u8(ext.max_length);
    w.write_bool(ext.auto_min);
    w.write_bool(ext.auto_max);
}

fn decode_data_bar_ext(r: &mut Reader<'_>) -> Result<DataBarExt, IoError> {
    let x14_id = r.read_opt_string("DataBarExt.x14_id")?;
    let gradient = r.read_bool("DataBarExt.gradient")?;
    let border = r.read_bool("DataBarExt.border")?;
    let negative_border_argb = r.read_opt_u32("DataBarExt.neg_border")?;
    let axis_argb = r.read_opt_u32("DataBarExt.axis_argb")?;
    let axis_position = match r.read_u8("DataBarExt.axis_position")? {
        0 => DataBarAxisPosition::Automatic,
        1 => DataBarAxisPosition::Midpoint,
        2 => DataBarAxisPosition::None,
        _ => return Err(r.err("RSWB invalid DataBarAxisPosition")),
    };
    let direction = match r.read_u8("DataBarExt.direction")? {
        0 => DataBarDirection::Context,
        1 => DataBarDirection::LeftToRight,
        2 => DataBarDirection::RightToLeft,
        _ => return Err(r.err("RSWB invalid DataBarDirection")),
    };
    let min_length = r.read_u8("DataBarExt.min_length")?;
    let max_length = r.read_u8("DataBarExt.max_length")?;
    let auto_min = r.read_bool("DataBarExt.auto_min")?;
    let auto_max = r.read_bool("DataBarExt.auto_max")?;
    Ok(DataBarExt {
        x14_id,
        gradient,
        border,
        negative_border_argb,
        axis_argb,
        axis_position,
        direction,
        min_length,
        max_length,
        auto_min,
        auto_max,
    })
}

fn encode_data_validation(w: &mut Writer, dv: &DataValidationRule) {
    w.write_u64(dv.id.0);
    w.write_u32(dv.ranges.len() as u32);
    for &sr in &dv.ranges {
        encode_stable_range(w, sr);
    }
    match &dv.kind {
        DataValidationKind::Any => w.write_u8(0),
        DataValidationKind::List {
            source,
            show_dropdown,
        } => {
            w.write_u8(1);
            w.write_str(source);
            w.write_bool(*show_dropdown);
        }
        DataValidationKind::Whole {
            operator,
            formula1,
            formula2,
        } => {
            w.write_u8(2);
            encode_cmp_op(w, *operator);
            w.write_str(formula1);
            w.write_opt_str(formula2.as_deref());
        }
        DataValidationKind::Decimal {
            operator,
            formula1,
            formula2,
        } => {
            w.write_u8(3);
            encode_cmp_op(w, *operator);
            w.write_str(formula1);
            w.write_opt_str(formula2.as_deref());
        }
        DataValidationKind::Date {
            operator,
            formula1,
            formula2,
        } => {
            w.write_u8(4);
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
        DataValidationKind::Custom { formula } => {
            w.write_u8(7);
            w.write_str(formula);
        }
    }
    w.write_bool(dv.allow_blank);
    w.write_bool(dv.show_input_message);
    w.write_opt_str(dv.prompt_title.as_deref());
    w.write_opt_str(dv.prompt_message.as_deref());
    w.write_bool(dv.show_error_message);
    let err_style = match dv.error_style {
        ValidationErrorStyle::Stop => 0u8,
        ValidationErrorStyle::Warning => 1,
        ValidationErrorStyle::Information => 2,
    };
    w.write_u8(err_style);
    w.write_opt_str(dv.error_title.as_deref());
    w.write_opt_str(dv.error_message.as_deref());
}

fn decode_data_validation(r: &mut Reader<'_>) -> Result<DataValidationRule, IoError> {
    let id = RuleId(r.read_u64("DV.id")?);
    let range_count = r.read_u32("DV.range_count")? as usize;
    r.check_min_remaining(range_count, 32, "DV.ranges")?;
    let mut ranges = Vec::with_capacity(range_count);
    for _ in 0..range_count {
        ranges.push(decode_stable_range(r)?);
    }
    let kind = match r.read_u8("DV.kind")? {
        0 => DataValidationKind::Any,
        1 => DataValidationKind::List {
            source: r.read_string("DV.List.source")?,
            show_dropdown: r.read_bool("DV.List.show_dropdown")?,
        },
        2 => DataValidationKind::Whole {
            operator: decode_cmp_op(r)?,
            formula1: r.read_string("DV.Whole.f1")?,
            formula2: r.read_opt_string("DV.Whole.f2")?,
        },
        3 => DataValidationKind::Decimal {
            operator: decode_cmp_op(r)?,
            formula1: r.read_string("DV.Decimal.f1")?,
            formula2: r.read_opt_string("DV.Decimal.f2")?,
        },
        4 => DataValidationKind::Date {
            operator: decode_cmp_op(r)?,
            formula1: r.read_string("DV.Date.f1")?,
            formula2: r.read_opt_string("DV.Date.f2")?,
        },
        5 => DataValidationKind::Time {
            operator: decode_cmp_op(r)?,
            formula1: r.read_string("DV.Time.f1")?,
            formula2: r.read_opt_string("DV.Time.f2")?,
        },
        6 => DataValidationKind::TextLength {
            operator: decode_cmp_op(r)?,
            formula1: r.read_string("DV.TextLen.f1")?,
            formula2: r.read_opt_string("DV.TextLen.f2")?,
        },
        7 => DataValidationKind::Custom {
            formula: r.read_string("DV.Custom.f")?,
        },
        _ => return Err(r.err("RSWB invalid DataValidationKind")),
    };
    let allow_blank = r.read_bool("DV.allow_blank")?;
    let show_input_message = r.read_bool("DV.show_input")?;
    let prompt_title = r.read_opt_string("DV.prompt_title")?;
    let prompt_message = r.read_opt_string("DV.prompt_msg")?;
    let show_error_message = r.read_bool("DV.show_error")?;
    let error_style = match r.read_u8("DV.error_style")? {
        0 => ValidationErrorStyle::Stop,
        1 => ValidationErrorStyle::Warning,
        2 => ValidationErrorStyle::Information,
        _ => return Err(r.err("RSWB invalid ValidationErrorStyle")),
    };
    let error_title = r.read_opt_string("DV.error_title")?;
    let error_message = r.read_opt_string("DV.error_msg")?;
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

fn decode_icon_set(r: &mut Reader<'_>) -> Result<IconSetKind, IoError> {
    IconSetKind::from_code(r.read_u8("IconSetKind")?).ok_or_else(|| r.err("RSWB invalid IconSetKind"))
}

fn encode_opt_auto_filter(w: &mut Writer, af: Option<&AutoFilterState>) {
    match af {
        None => w.write_u8(0),
        Some(f) => {
            w.write_u8(1);
            encode_stable_range(w, f.range);
            w.write_u32(f.column_filters.len() as u32);
            for cf in &f.column_filters {
                w.write_u64(cf.col.0);
                match &cf.kind {
                    ColumnFilterKind::Values {
                        allowed,
                        include_blanks,
                        dates,
                    } => {
                        w.write_u8(0);
                        w.write_u32(allowed.len() as u32);
                        for s in allowed {
                            w.write_str(s);
                        }
                        w.write_bool(*include_blanks);
                        w.write_u32(dates.len() as u32);
                        for d in dates {
                            w.write_u32(d.len() as u32);
                            for &part in d {
                                w.write_u16(part);
                            }
                        }
                    }
                    ColumnFilterKind::Custom { conditions, any } => {
                        w.write_u8(1);
                        w.write_u32(conditions.len() as u32);
                        for cond in conditions {
                            encode_cmp_op(w, cond.operator);
                            w.write_str(&cond.value);
                        }
                        w.write_bool(*any);
                    }
                    ColumnFilterKind::Top {
                        count,
                        percent,
                        bottom,
                    } => {
                        w.write_u8(2);
                        w.write_f64(*count);
                        w.write_bool(*percent);
                        w.write_bool(*bottom);
                    }
                    ColumnFilterKind::Average { above } => {
                        w.write_u8(3);
                        w.write_bool(*above);
                    }
                    ColumnFilterKind::Color {
                        cell_color,
                        color_argb,
                    } => {
                        w.write_u8(4);
                        w.write_bool(*cell_color);
                        w.write_opt_u32(*color_argb);
                    }
                    ColumnFilterKind::Period { period, window } => {
                        w.write_u8(5);
                        w.write_u8(period.code());
                        w.write_bool(window.is_some());
                        if let Some((first, end)) = *window {
                            w.write_f64(first);
                            w.write_f64(end);
                        }
                    }
                    ColumnFilterKind::Icon { set, icon } => {
                        w.write_u8(6);
                        w.write_u8(*set as u8);
                        w.write_opt_u32(icon.map(u32::from));
                    }
                    ColumnFilterKind::ForeignIcon { set, icon } => {
                        w.write_u8(7);
                        w.write_str(set);
                        w.write_opt_u32(icon.map(u32::from));
                    }
                }
            }
            w.write_u32(f.sort_specs.len() as u32);
            for sp in &f.sort_specs {
                w.write_u64(sp.col.0);
                w.write_u8(match sp.order {
                    SortOrder::Ascending => 0,
                    SortOrder::Descending => 1,
                });
            }
        }
    }
}

fn decode_opt_auto_filter(r: &mut Reader<'_>) -> Result<Option<AutoFilterState>, IoError> {
    match r.read_u8("AutoFilter.flag")? {
        0 => Ok(None),
        1 => {
            let range = decode_stable_range(r)?;
            let cf_count = r.read_u32("AutoFilter.cf_count")? as usize;
            r.check_min_remaining(cf_count, 9, "AutoFilter.column_filters")?;
            let mut column_filters = Vec::with_capacity(cf_count);
            for _ in 0..cf_count {
                let col = ColId(r.read_u64("ColumnFilter.col")?);
                let kind = match r.read_u8("ColumnFilter.kind")? {
                    0 => {
                        let a_count = r.read_u32("ColumnFilter.allowed_count")? as usize;
                        r.check_min_remaining(a_count, 4, "ColumnFilter.allowed")?;
                        let mut allowed = HashSet::with_capacity(a_count);
                        for _ in 0..a_count {
                            allowed.insert(r.read_string("ColumnFilter.allowed_str")?);
                        }
                        let include_blanks = r.read_bool("ColumnFilter.include_blanks")?;
                        let d_count = r.read_u32("ColumnFilter.dates_count")? as usize;
                        r.check_min_remaining(d_count, 4, "ColumnFilter.dates")?;
                        let mut dates = Vec::with_capacity(d_count);
                        for _ in 0..d_count {
                            let p_count = r.read_u32("ColumnFilter.date_parts")? as usize;
                            r.check_min_remaining(p_count, 2, "ColumnFilter.date_parts")?;
                            let mut parts = Vec::with_capacity(p_count);
                            for _ in 0..p_count {
                                parts.push(r.read_u16("ColumnFilter.date_part")?);
                            }
                            dates.push(parts);
                        }
                        ColumnFilterKind::Values {
                            allowed,
                            include_blanks,
                            dates,
                        }
                    }
                    1 => {
                        let c_count = r.read_u32("ColumnFilter.cond_count")? as usize;
                        r.check_min_remaining(c_count, 5, "ColumnFilter.conds")?;
                        let mut conditions = Vec::with_capacity(c_count);
                        for _ in 0..c_count {
                            conditions.push(FilterCondition {
                                operator: decode_cmp_op(r)?,
                                value: r.read_string("FilterCondition.value")?,
                            });
                        }
                        let any = r.read_bool("ColumnFilter.any")?;
                        ColumnFilterKind::Custom { conditions, any }
                    }
                    2 => ColumnFilterKind::Top {
                        count: r.read_f64("ColumnFilter.Top.count")?,
                        percent: r.read_bool("ColumnFilter.Top.percent")?,
                        bottom: r.read_bool("ColumnFilter.Top.bottom")?,
                    },
                    3 => ColumnFilterKind::Average {
                        above: r.read_bool("ColumnFilter.Average.above")?,
                    },
                    4 => ColumnFilterKind::Color {
                        cell_color: r.read_bool("ColumnFilter.Color.cell_color")?,
                        color_argb: r.read_opt_u32("ColumnFilter.Color.argb")?,
                    },
                    5 => ColumnFilterKind::Period {
                        period: FilterPeriod::from_code(r.read_u8("ColumnFilter.Period")?)
                            .ok_or_else(|| r.err("RSWB invalid FilterPeriod"))?,
                        window: match r.read_bool("ColumnFilter.Period.window_flag")? {
                            true => Some((
                                r.read_f64("ColumnFilter.Period.first")?,
                                r.read_f64("ColumnFilter.Period.end")?,
                            )),
                            false => None,
                        },
                    },
                    6 => ColumnFilterKind::Icon {
                        set: decode_icon_set(r)?,
                        icon: r.read_opt_u32("ColumnFilter.Icon.icon")?.map(|i| i as u8),
                    },
                    7 => ColumnFilterKind::ForeignIcon {
                        set: r.read_string("ColumnFilter.Icon.set")?,
                        icon: r.read_opt_u32("ColumnFilter.Icon.icon")?.map(|i| i as u8),
                    },
                    _ => return Err(r.err("RSWB invalid ColumnFilterKind")),
                };
                column_filters.push(ColumnFilter { col, kind });
            }
            let s_count = r.read_u32("AutoFilter.sort_count")? as usize;
            r.check_min_remaining(s_count, 9, "AutoFilter.sorts")?;
            let mut sort_specs = Vec::with_capacity(s_count);
            for _ in 0..s_count {
                let col = ColId(r.read_u64("SortSpec.col")?);
                let order = match r.read_u8("SortSpec.order")? {
                    0 => SortOrder::Ascending,
                    1 => SortOrder::Descending,
                    _ => return Err(r.err("RSWB invalid SortOrder")),
                };
                sort_specs.push(SortSpec { col, order });
            }
            Ok(Some(AutoFilterState {
                range,
                column_filters,
                sort_specs,
            }))
        }
        _ => Err(r.err("RSWB invalid AutoFilter flag")),
    }
}

fn encode_table_def(w: &mut Writer, t: &TableDef) {
    w.write_u32(t.id);
    w.write_str(&t.name);
    w.write_str(&t.display_name);
    encode_stable_range(w, t.range);
    w.write_u32(t.header_row_count);
    w.write_u32(t.totals_row_count);
    w.write_u32(t.columns.len() as u32);
    for col in &t.columns {
        w.write_u32(col.id);
        w.write_u64(col.col.0);
        w.write_str(&col.name);
        w.write_opt_str(col.calculated_column_formula.as_deref());
        w.write_opt_str(col.totals_row_label.as_deref());
        match col.totals_row_function {
            None => w.write_u8(0),
            Some(tf) => {
                w.write_u8(1);
                let code = match tf {
                    TotalsRowFunction::None => 0u8,
                    TotalsRowFunction::Sum => 1,
                    TotalsRowFunction::Average => 2,
                    TotalsRowFunction::Count => 3,
                    TotalsRowFunction::CountNums => 4,
                    TotalsRowFunction::Min => 5,
                    TotalsRowFunction::Max => 6,
                    TotalsRowFunction::StdDev => 7,
                    TotalsRowFunction::Var => 8,
                    TotalsRowFunction::Custom => 9,
                };
                w.write_u8(code);
            }
        }
        w.write_opt_str(col.totals_row_formula.as_deref());
    }
    w.write_opt_str(t.style_info.style_name.as_deref());
    w.write_bool(t.style_info.show_first_column);
    w.write_bool(t.style_info.show_last_column);
    w.write_bool(t.style_info.show_row_stripes);
    w.write_bool(t.style_info.show_column_stripes);
    encode_opt_auto_filter(w, t.auto_filter.as_ref());
}

fn decode_table_def(r: &mut Reader<'_>) -> Result<TableDef, IoError> {
    let id = r.read_u32("TableDef.id")?;
    let name = r.read_string("TableDef.name")?;
    let display_name = r.read_string("TableDef.display_name")?;
    let range = decode_stable_range(r)?;
    let header_row_count = r.read_u32("TableDef.header_row_count")?;
    let totals_row_count = r.read_u32("TableDef.totals_row_count")?;
    let col_count = r.read_u32("TableDef.col_count")? as usize;
    r.check_min_remaining(col_count, 16, "TableDef.columns")?;
    let mut columns = Vec::with_capacity(col_count);
    for _ in 0..col_count {
        let cid = r.read_u32("TableCol.id")?;
        let col = ColId(r.read_u64("TableCol.col")?);
        let cname = r.read_string("TableCol.name")?;
        let calculated_column_formula = r.read_opt_string("TableCol.calc_formula")?;
        let totals_row_label = r.read_opt_string("TableCol.totals_label")?;
        let totals_row_function = match r.read_u8("TableCol.totals_fn_flag")? {
            0 => None,
            1 => Some(match r.read_u8("TableCol.totals_fn")? {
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
                _ => return Err(r.err("RSWB invalid TotalsRowFunction")),
            }),
            _ => return Err(r.err("RSWB invalid totals_fn_flag")),
        };
        let totals_row_formula = r.read_opt_string("TableCol.totals_formula")?;
        columns.push(TableColumnDef {
            id: cid,
            col,
            name: cname,
            calculated_column_formula,
            totals_row_label,
            totals_row_function,
            totals_row_formula,
        });
    }
    let style_info = TableStyleInfo {
        style_name: r.read_opt_string("TableStyleInfo.name")?,
        show_first_column: r.read_bool("TableStyleInfo.first")?,
        show_last_column: r.read_bool("TableStyleInfo.last")?,
        show_row_stripes: r.read_bool("TableStyleInfo.row_stripes")?,
        show_column_stripes: r.read_bool("TableStyleInfo.col_stripes")?,
    };
    let auto_filter = decode_opt_auto_filter(r)?;
    Ok(TableDef {
        id,
        name,
        display_name,
        range,
        header_row_count,
        totals_row_count,
        columns,
        style_info,
        auto_filter,
    })
}

fn encode_anchor_point(w: &mut Writer, p: AnchorPoint) {
    w.write_u64(p.col.0);
    w.write_i64(p.col_off_emu);
    w.write_u64(p.row.0);
    w.write_i64(p.row_off_emu);
}

fn decode_anchor_point(r: &mut Reader<'_>) -> Result<AnchorPoint, IoError> {
    Ok(AnchorPoint {
        col: ColId(r.read_u64("AnchorPoint.col")?),
        col_off_emu: r.read_i64("AnchorPoint.col_off")?,
        row: RowId(r.read_u64("AnchorPoint.row")?),
        row_off_emu: r.read_i64("AnchorPoint.row_off")?,
    })
}

fn encode_opt_rect_f32(w: &mut Writer, rect: Option<[f32; 4]>) {
    match rect {
        None => w.write_u8(0),
        Some(a) => {
            w.write_u8(1);
            for v in a {
                w.write_f32(v);
            }
        }
    }
}

fn decode_opt_rect_f32(r: &mut Reader<'_>) -> Result<Option<[f32; 4]>, IoError> {
    match r.read_u8("opt_rect_f32")? {
        0 => Ok(None),
        1 => Ok(Some([
            r.read_f32("rect.0")?,
            r.read_f32("rect.1")?,
            r.read_f32("rect.2")?,
            r.read_f32("rect.3")?,
        ])),
        _ => Err(r.err("RSWB invalid opt_rect_f32 flag")),
    }
}

fn encode_sheet_drawing(w: &mut Writer, d: &SheetDrawing) {
    w.write_u32(d.id);
    w.write_u32(d.z_order);
    match d.anchor {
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
            w.write_i64(ext_cx_emu);
            w.write_i64(ext_cy_emu);
        }
        DrawingAnchor::Absolute {
            x_emu,
            y_emu,
            cx_emu,
            cy_emu,
        } => {
            w.write_u8(2);
            w.write_i64(x_emu);
            w.write_i64(y_emu);
            w.write_i64(cx_emu);
            w.write_i64(cy_emu);
        }
    }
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
            w.write_u32(media_id.0);
            encode_opt_rect_f32(w, *crop_ltrb);
            w.write_f32(*rot_deg);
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
            w.write_opt_u32(*fill_argb);
            w.write_opt_u32(*stroke_argb);
            w.write_f32(*stroke_width_px);
            w.write_opt_u32(*font_argb);
            w.write_f32(*font_size_pt);
            w.write_bool(*bold);
            w.write_u8(match h_align {
                DrawingHAlign::Left => 0,
                DrawingHAlign::Center => 1,
                DrawingHAlign::Right => 2,
            });
            w.write_u8(match v_align {
                DrawingVAlign::Top => 0,
                DrawingVAlign::Middle => 1,
                DrawingVAlign::Bottom => 2,
            });
            w.write_f32(*rot_deg);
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
            w.write_opt_u32(*stroke_argb);
            w.write_f32(*stroke_width_px);
            w.write_f32(*rot_deg);
            w.write_bool(*flip_h);
            w.write_bool(*flip_v);
        }
        DrawingKind::Placeholder { kind_label, title } => {
            w.write_u8(if d.chart.is_some() { 4 } else { 3 });
            w.write_str(kind_label);
            w.write_opt_str(title.as_deref());
            if let Some(chart) = &d.chart {
                w.write_opt_str(chart.part.as_deref());
                w.write_opt_str(chart.xml.as_deref());
                w.write_u32(chart.formulas.len() as u32);
                for formula in &chart.formulas {
                    w.write_str(formula);
                }
            }
        }
    }
    w.write_u8(d.state_byte());
    encode_opt_rect_f32(w, d.group_sub_rect);
    w.write_opt_str(d.source_part.as_deref());
    w.write_opt_u32(d.source_anchor_index.map(|i| i as u32));
    match d.initial_anchor_coords {
        None => w.write_u8(0),
        Some(c) => {
            w.write_u8(1);
            w.write_u32(c.from_row);
            w.write_u32(c.from_col);
            w.write_opt_u32(c.to_row);
            w.write_opt_u32(c.to_col);
        }
    }
}

fn decode_sheet_drawing(r: &mut Reader<'_>) -> Result<SheetDrawing, IoError> {
    let id = r.read_u32("Drawing.id")?;
    let z_order = r.read_u32("Drawing.z_order")?;
    let anchor = match r.read_u8("Drawing.anchor")? {
        0 => DrawingAnchor::TwoCell {
            from: decode_anchor_point(r)?,
            to: decode_anchor_point(r)?,
            edit_as: match r.read_u8("Drawing.edit_as")? {
                0 => DrawingEditAs::TwoCell,
                1 => DrawingEditAs::OneCell,
                2 => DrawingEditAs::Absolute,
                _ => return Err(r.err("RSWB invalid DrawingEditAs")),
            },
        },
        1 => DrawingAnchor::OneCell {
            from: decode_anchor_point(r)?,
            ext_cx_emu: r.read_i64("Drawing.ext_cx")?,
            ext_cy_emu: r.read_i64("Drawing.ext_cy")?,
        },
        2 => DrawingAnchor::Absolute {
            x_emu: r.read_i64("Drawing.x_emu")?,
            y_emu: r.read_i64("Drawing.y_emu")?,
            cx_emu: r.read_i64("Drawing.cx_emu")?,
            cy_emu: r.read_i64("Drawing.cy_emu")?,
        },
        _ => return Err(r.err("RSWB invalid DrawingAnchor")),
    };
    let kind_tag = r.read_u8("Drawing.kind")?;
    let kind = match kind_tag {
        0 => DrawingKind::Picture {
            media_id: MediaId(r.read_u32("Picture.media_id")?),
            crop_ltrb: decode_opt_rect_f32(r)?,
            rot_deg: r.read_f32("Picture.rot_deg")?,
            flip_h: r.read_bool("Picture.flip_h")?,
            flip_v: r.read_bool("Picture.flip_v")?,
            name: r.read_string("Picture.name")?,
            descr: r.read_string("Picture.descr")?,
        },
        1 => DrawingKind::Shape {
            prst_geom: r.read_string("Shape.prst_geom")?,
            text: r.read_string("Shape.text")?,
            fill_argb: r.read_opt_u32("Shape.fill")?,
            stroke_argb: r.read_opt_u32("Shape.stroke")?,
            stroke_width_px: r.read_f32("Shape.stroke_w")?,
            font_argb: r.read_opt_u32("Shape.font_argb")?,
            font_size_pt: r.read_f32("Shape.font_size")?,
            bold: r.read_bool("Shape.bold")?,
            h_align: match r.read_u8("Shape.h_align")? {
                0 => DrawingHAlign::Left,
                1 => DrawingHAlign::Center,
                2 => DrawingHAlign::Right,
                _ => return Err(r.err("RSWB invalid DrawingHAlign")),
            },
            v_align: match r.read_u8("Shape.v_align")? {
                0 => DrawingVAlign::Top,
                1 => DrawingVAlign::Middle,
                2 => DrawingVAlign::Bottom,
                _ => return Err(r.err("RSWB invalid DrawingVAlign")),
            },
            rot_deg: r.read_f32("Shape.rot_deg")?,
            flip_h: r.read_bool("Shape.flip_h")?,
            flip_v: r.read_bool("Shape.flip_v")?,
        },
        2 => DrawingKind::Connector {
            prst_geom: r.read_string("Connector.prst_geom")?,
            stroke_argb: r.read_opt_u32("Connector.stroke")?,
            stroke_width_px: r.read_f32("Connector.stroke_w")?,
            rot_deg: r.read_f32("Connector.rot_deg")?,
            flip_h: r.read_bool("Connector.flip_h")?,
            flip_v: r.read_bool("Connector.flip_v")?,
        },
        3 | 4 => DrawingKind::Placeholder {
            kind_label: r.read_string("Placeholder.label")?,
            title: r.read_opt_string("Placeholder.title")?,
        },
        _ => return Err(r.err("RSWB invalid DrawingKind")),
    };
    let chart = if kind_tag == 4 {
        let part = r.read_opt_string("Chart.part")?;
        let xml = r.read_opt_string("Chart.xml")?.map(Arc::from);
        let count = r.read_u32("Chart.formulas")? as usize;
        r.check_min_remaining(count, 4, "Chart.formulas")?;
        let formulas = (0..count).map(|_| r.read_string("Chart.formula")).collect::<Result<_, _>>()?;
        Some(Box::new(DrawingChart { part, xml, formulas }))
    } else {
        None
    };
    let (hidden, edit) = SheetDrawing::state_from_byte(r.read_u8("Drawing.state")?)
        .ok_or_else(|| r.err("RSWB invalid drawing state"))?;
    let group_sub_rect = decode_opt_rect_f32(r)?;
    let source_part = r.read_opt_string("Drawing.source_part")?;
    let source_anchor_index = r.read_opt_u32("Drawing.source_anchor_idx")?.map(|i| i as usize);
    let initial_anchor_coords = match r.read_u8("Drawing.init_coords_flag")? {
        0 => None,
        1 => Some(InitialAnchorCoords {
            from_row: r.read_u32("InitAnchor.from_row")?,
            from_col: r.read_u32("InitAnchor.from_col")?,
            to_row: r.read_opt_u32("InitAnchor.to_row")?,
            to_col: r.read_opt_u32("InitAnchor.to_col")?,
        }),
        _ => return Err(r.err("RSWB invalid initial_anchor_coords flag")),
    };
    Ok(SheetDrawing {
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
        chart,
    })
}

fn encode_page_setup(w: &mut Writer, ps: &PageSetup) {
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
            w.write_f32(width_mm);
            w.write_f32(height_mm);
        }
    }
    w.write_u8(match ps.orientation {
        PageOrientation::Portrait => 0,
        PageOrientation::Landscape => 1,
    });
    w.write_u16(ps.scale_percent);
    w.write_bool(ps.use_fit_to_page);
    w.write_opt_u16(ps.fit_to_width);
    w.write_opt_u16(ps.fit_to_height);
    w.write_f64(ps.margins.left_in);
    w.write_f64(ps.margins.right_in);
    w.write_f64(ps.margins.top_in);
    w.write_f64(ps.margins.bottom_in);
    w.write_f64(ps.margins.header_in);
    w.write_f64(ps.margins.footer_in);
    match ps.print_area {
        None => w.write_u8(0),
        Some(sr) => {
            w.write_u8(1);
            encode_stable_range(w, sr);
        }
    }
    match ps.print_title_rows {
        None => w.write_u8(0),
        Some((a, b)) => {
            w.write_u8(1);
            w.write_u64(a.0);
            w.write_u64(b.0);
        }
    }
    match ps.print_title_cols {
        None => w.write_u8(0),
        Some((a, b)) => {
            w.write_u8(1);
            w.write_u64(a.0);
            w.write_u64(b.0);
        }
    }
    w.write_u32(ps.manual_row_breaks.len() as u32);
    for &rid in &ps.manual_row_breaks {
        w.write_u64(rid.0);
    }
    w.write_u32(ps.manual_col_breaks.len() as u32);
    for &cid in &ps.manual_col_breaks {
        w.write_u64(cid.0);
    }
    w.write_bool(ps.print_gridlines);
    w.write_bool(ps.print_headings);
    w.write_bool(ps.black_and_white);
    w.write_bool(ps.center_horizontally);
    w.write_bool(ps.center_vertically);
    w.write_u8(match ps.page_order {
        PageOrder::DownThenOver => 0,
        PageOrder::OverThenDown => 1,
    });
    w.write_bool(ps.header_footer.different_odd_even);
    w.write_bool(ps.header_footer.different_first);
    w.write_opt_str(ps.header_footer.odd_header.as_deref());
    w.write_opt_str(ps.header_footer.odd_footer.as_deref());
    w.write_opt_str(ps.header_footer.even_header.as_deref());
    w.write_opt_str(ps.header_footer.even_footer.as_deref());
    w.write_opt_str(ps.header_footer.first_header.as_deref());
    w.write_opt_str(ps.header_footer.first_footer.as_deref());
}

fn decode_page_setup(r: &mut Reader<'_>) -> Result<PageSetup, IoError> {
    let paper_size = match r.read_u8("PageSetup.paper_size")? {
        0 => PaperSize::Letter,
        1 => PaperSize::Legal,
        2 => PaperSize::A3,
        3 => PaperSize::A4,
        4 => PaperSize::CustomMm {
            width_mm: r.read_f32("PaperSize.width_mm")?,
            height_mm: r.read_f32("PaperSize.height_mm")?,
        },
        _ => return Err(r.err("RSWB invalid PaperSize")),
    };
    let orientation = match r.read_u8("PageSetup.orientation")? {
        0 => PageOrientation::Portrait,
        1 => PageOrientation::Landscape,
        _ => return Err(r.err("RSWB invalid PageOrientation")),
    };
    let scale_percent = r.read_u16("PageSetup.scale")?;
    let use_fit_to_page = r.read_bool("PageSetup.use_fit")?;
    let fit_to_width = r.read_opt_u16("PageSetup.fit_w")?;
    let fit_to_height = r.read_opt_u16("PageSetup.fit_h")?;
    let margins = PageMargins {
        left_in: r.read_f64("Margins.left")?,
        right_in: r.read_f64("Margins.right")?,
        top_in: r.read_f64("Margins.top")?,
        bottom_in: r.read_f64("Margins.bottom")?,
        header_in: r.read_f64("Margins.header")?,
        footer_in: r.read_f64("Margins.footer")?,
    };
    let print_area = match r.read_u8("PageSetup.print_area_flag")? {
        0 => None,
        1 => Some(decode_stable_range(r)?),
        _ => return Err(r.err("RSWB invalid print_area flag")),
    };
    let print_title_rows = match r.read_u8("PageSetup.title_rows_flag")? {
        0 => None,
        1 => Some((
            RowId(r.read_u64("PageSetup.tr0")?),
            RowId(r.read_u64("PageSetup.tr1")?),
        )),
        _ => return Err(r.err("RSWB invalid title_rows flag")),
    };
    let print_title_cols = match r.read_u8("PageSetup.title_cols_flag")? {
        0 => None,
        1 => Some((
            ColId(r.read_u64("PageSetup.tc0")?),
            ColId(r.read_u64("PageSetup.tc1")?),
        )),
        _ => return Err(r.err("RSWB invalid title_cols flag")),
    };
    let rb_count = r.read_u32("PageSetup.rb_count")? as usize;
    r.check_min_remaining(rb_count, 8, "PageSetup.row_breaks")?;
    let mut manual_row_breaks = Vec::with_capacity(rb_count);
    for _ in 0..rb_count {
        manual_row_breaks.push(RowId(r.read_u64("PageSetup.rb")?));
    }
    let cb_count = r.read_u32("PageSetup.cb_count")? as usize;
    r.check_min_remaining(cb_count, 8, "PageSetup.col_breaks")?;
    let mut manual_col_breaks = Vec::with_capacity(cb_count);
    for _ in 0..cb_count {
        manual_col_breaks.push(ColId(r.read_u64("PageSetup.cb")?));
    }
    let print_gridlines = r.read_bool("PageSetup.gridlines")?;
    let print_headings = r.read_bool("PageSetup.headings")?;
    let black_and_white = r.read_bool("PageSetup.bw")?;
    let center_horizontally = r.read_bool("PageSetup.center_h")?;
    let center_vertically = r.read_bool("PageSetup.center_v")?;
    let page_order = match r.read_u8("PageSetup.page_order")? {
        0 => PageOrder::DownThenOver,
        1 => PageOrder::OverThenDown,
        _ => return Err(r.err("RSWB invalid PageOrder")),
    };
    let header_footer = HeaderFooterSetup {
        different_odd_even: r.read_bool("HF.odd_even")?,
        different_first: r.read_bool("HF.first")?,
        odd_header: r.read_opt_string("HF.odd_h")?,
        odd_footer: r.read_opt_string("HF.odd_f")?,
        even_header: r.read_opt_string("HF.even_h")?,
        even_footer: r.read_opt_string("HF.even_f")?,
        first_header: r.read_opt_string("HF.first_h")?,
        first_footer: r.read_opt_string("HF.first_f")?,
    };
    Ok(PageSetup {
        paper_size,
        orientation,
        scale_percent,
        use_fit_to_page,
        fit_to_width,
        fit_to_height,
        margins,
        print_area,
        print_title_rows,
        print_title_cols,
        manual_row_breaks,
        manual_col_breaks,
        print_gridlines,
        print_headings,
        black_and_white,
        center_horizontally,
        center_vertically,
        page_order,
        header_footer,
    })
}

fn encode_deferred_formula(w: &mut Writer, df: &DeferredFormula) {
    w.write_u16(df.coord.sheet.0);
    w.write_u64(df.coord.row.0);
    w.write_u64(df.coord.col.0);
    w.write_u32(df.formula_id.0);
    w.write_str(&df.formula);
    if df.raw_xml_formula == df.formula {
        w.write_u8(0);
    } else {
        w.write_u8(1);
        w.write_str(&df.raw_xml_formula);
    }
    w.write_bool(df.is_dynamic_array);
    match df.array_ref {
        None => w.write_u8(0),
        Some(rect) => {
            w.write_u8(1);
            w.write_u32(rect.top_row);
            w.write_u32(rect.left_col);
            w.write_u32(rect.bottom_row);
            w.write_u32(rect.right_col);
        }
    }
    w.write_opt_u32(df.shared_group_index);
    w.write_bool(df.needs_recalc);
}

fn decode_deferred_formula(r: &mut Reader<'_>) -> Result<DeferredFormula, IoError> {
    let coord = CellCoord {
        sheet: SheetId(r.read_u16("DF.sheet")?),
        row: RowId(r.read_u64("DF.row")?),
        col: ColId(r.read_u64("DF.col")?),
    };
    let fid_raw = r.read_u32("DF.formula_id")?;
    if fid_raw == u32::MAX {
        return Err(r.err("RSWB DeferredFormula reserved FormulaId(u32::MAX)"));
    }
    let formula_id = FormulaId(fid_raw);
    let formula = r.read_string("DF.formula")?;
    let raw_xml_formula = match r.read_u8("DF.raw_xml_flag")? {
        0 => formula.clone(),
        1 => r.read_string("DF.raw_xml_formula")?,
        _ => return Err(r.err("RSWB invalid DF.raw_xml_flag")),
    };
    let is_dynamic_array = r.read_bool("DF.is_dynamic_array")?;
    let array_ref = match r.read_u8("DF.array_ref_flag")? {
        0 => None,
        1 => Some(VisualRect {
            top_row: r.read_u32("DF.ar.top")?,
            left_col: r.read_u32("DF.ar.left")?,
            bottom_row: r.read_u32("DF.ar.bottom")?,
            right_col: r.read_u32("DF.ar.right")?,
        }),
        _ => return Err(r.err("RSWB invalid DF.array_ref_flag")),
    };
    let shared_group_index = r.read_opt_u32("DF.shared_group_index")?;
    let needs_recalc = r.read_bool("DF.needs_recalc")?;
    Ok(DeferredFormula {
        coord,
        formula_id,
        formula,
        raw_xml_formula,
        is_dynamic_array,
        array_ref,
        shared_group_index,
        needs_recalc,
    })
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{
        LoadOptions, MapFormulaSource, extract_xf0_style, read_xlsx_bytes,
        write_xlsx_bytes_with_xf0,
    };

    #[test]
    fn rswb_bundle_roundtrip_preserves_dense_mixed_features_and_xlsx_pipeline() {
        let mut wb = Workbook::empty();
        wb.date_system_1904 = true;

        let bold_style = wb.styles.intern(CellStyle {
            font_family: Some("Inter".to_string()),
            font_size_pt: 12.0,
            bold: true,
            fg_argb: Some(0xFF11_2233),
            bg_argb: Some(0xFFEE_FFEE),
            borders: CellBorders::all(BorderEdge::new(BorderStyle::Thin, Some(0xFF00_0000))),
            num_fmt_id: 164,
            num_fmt_code: Some("#,##0.00".to_string()),
            ..CellStyle::default()
        });
        let s_vn = wb.strings.intern("Khách hàng Việt Nam");
        let s_code = wb.strings.intern("SKU-001");

        let mut sheet = SheetStore::with_dimensions(SheetId(0), "Báo cáo", 10, 12);
        sheet.tab_color_argb = Some(0xFF21_7346);
        sheet.frozen_rows = 1;
        sheet.frozen_cols = 2;
        sheet.show_gridlines = false;
        let r0 = sheet.rows.id_at(0).unwrap();
        let r1 = sheet.rows.id_at(1).unwrap();
        let r2 = sheet.rows.id_at(2).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        let c1 = sheet.cols.id_at(1).unwrap();
        sheet.rows.set_metric(r0, AxisMetric::explicit(42));
        sheet.cols.set_metric(c0, AxisMetric::explicit(180));

        // Row 0: DenseMixedRow (text, number, bool, error, formula, custom style)
        let mut mixed_cells = vec![
            (0, CellValue::Text(s_vn), None, bold_style),
            (1, CellValue::Text(s_code), None, bold_style),
            (2, CellValue::Number(1234.5), None, bold_style),
            (3, CellValue::Bool(true), None, bold_style),
            (4, CellValue::Error(CellError::Div0), None, StyleId::DEFAULT),
            (5, CellValue::Number(42.0), Some(FormulaId(1)), bold_style),
        ];
        sheet.try_bulk_load_row_cells(r0, &mut mixed_cells).unwrap();
        assert!(sheet.is_row_dense_mixed(r0));

        // Row 1: DenseNumericRow with gap and style override
        sheet
            .try_bulk_load_row_optional_numbers_with_styles(
                r1,
                0,
                &[Some(10.0), None, Some(30.5), Some(40.0), Some(50.0)],
                &[bold_style, StyleId::DEFAULT, bold_style, bold_style, StyleId::DEFAULT],
            )
            .unwrap();
        assert!(sheet.is_row_dense_numeric(r1));

        // Row 2: SparseRow
        sheet.set_cell(r2, c1, CellValue::Text(s_code), None, bold_style);

        // Extras
        sheet.set_comment(
            r0,
            c0,
            Some(CellComment {
                author: "An".to_string(),
                text: "Ghi chú kiểm thử".to_string(),
                resolved: false,
            }),
        );
        sheet.set_hyperlink(
            r0,
            c1,
            Some(Hyperlink {
                target: "https://example.com".to_string(),
                location: None,
                tooltip: Some("Open".to_string()),
                display: Some("Link".to_string()),
            }),
        );
        sheet.set_rich_text(
            r2,
            c0,
            Some(vec![RichTextRun {
                text: "Đậm".to_string(),
                bold: true,
                font_size_pt: Some(11.0),
                ..RichTextRun::default()
            }]),
        );

        // Merge + CF + DataBarExt + DV + PageSetup
        let r4 = sheet.rows.id_at(4).unwrap();
        let c3 = sheet.cols.id_at(3).unwrap();
        sheet
            .add_merge(MergedRegion::new(r2, c1, r4, c3))
            .unwrap();
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r1, c0, r1, c3)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Min,
                max: CfValueObject::Max,
                fill_argb: 0xFF63_8EC6,
                border_argb: Some(0xFF63_8EC6),
                negative_fill_argb: Some(0xFFFF_0000),
                show_value: true,
            },
        });
        sheet.set_data_bar_ext(
            RuleId(1),
            DataBarExt {
                x14_id: Some("{ABC-123}".to_string()),
                gradient: true,
                border: true,
                ..DataBarExt::default()
            },
        );
        sheet.data_validations.push(DataValidationRule {
            id: RuleId(2),
            ranges: vec![StableRange::new(r0, c0, r4, c0)],
            kind: DataValidationKind::List {
                source: "\"A,B,C\"".to_string(),
                show_dropdown: true,
            },
            allow_blank: true,
            show_input_message: true,
            prompt_title: Some("Chọn".to_string()),
            prompt_message: Some("Chọn giá trị".to_string()),
            show_error_message: true,
            error_style: ValidationErrorStyle::Stop,
            error_title: None,
            error_message: None,
        });
        sheet.page_setup.orientation = PageOrientation::Landscape;
        sheet.page_setup.print_gridlines = true;

        wb.push_sheet(sheet).unwrap();
        wb.defined_names.push(DefinedName::new(
            "TongThu",
            None,
            "'Báo cáo'!$A$2:$E$2",
        ));
        wb.media
            .insert_raw("xl/media/logo.png", b"\x89PNG\r\n\x1a\nDEMO".as_slice());
        let raw_bmp = b"BM\x36\x00\x00\x00\x00\x00\x00\x00\x36\x00\x00\x00";
        let deflated_bmp = miniz_oxide::deflate::compress_to_vec(raw_bmp, 6);
        let bmp_crc = crc32fast::hash(raw_bmp);
        wb.media.insert_deflated(
            "xl/media/big.bmp",
            MediaMime::Bmp,
            deflated_bmp,
            raw_bmp.len(),
            bmp_crc,
        );
        wb.unknown_parts
            .raw_zip_entries
            .insert("xl/customXml/item1.xml".to_string(), Arc::from(b"<x/>".as_slice()));

        let c5 = wb.sheets[0].cols.id_at(5).unwrap();
        let deferred = vec![DeferredFormula {
            coord: CellCoord::new(SheetId(0), r0, c5),
            formula_id: FormulaId(1),
            formula: "SUM(A2:E2)".to_string(),
            raw_xml_formula: "SUM(A2:E2)".to_string(),
            is_dynamic_array: false,
            array_ref: None,
            shared_group_index: Some(0),
            needs_recalc: false,
        }];
        let xf0 = Some(CellStyle {
            font_family: Some("Calibri".to_string()),
            font_size_pt: 11.0,
            ..CellStyle::default()
        });

        // 1. Direct RSWB encode -> decode exact equality
        let encoded = encode_hydrated_xlsx_bundle(&wb, &deferred, xf0.as_ref());
        assert!(encoded.starts_with(&RSWB_MAGIC));
        let (wb2, df2, xf0_2) = decode_hydrated_xlsx_bundle(&encoded).unwrap();
        assert_eq!(wb2, wb);
        assert_eq!(df2, deferred);
        assert_eq!(xf0_2, xf0);
        assert!(wb2.sheets[0].is_row_dense_mixed(r0));
        assert!(wb2.sheets[0].is_row_dense_numeric(r1));

        // 2. Full XLSX -> RSWB -> Workbook -> XLSX -> read_xlsx_bytes round-trip
        let formula_src = MapFormulaSource::from_deferred(&df2);
        let xlsx_bytes =
            write_xlsx_bytes_with_xf0(&wb2, &formula_src, xf0_2.as_ref()).unwrap();
        let (wb_from_xlsx, df_from_xlsx) =
            read_xlsx_bytes(&xlsx_bytes, &LoadOptions::default()).unwrap();
        let xf0_from_xlsx = extract_xf0_style(&wb_from_xlsx);
        let rswb_from_xlsx =
            encode_hydrated_xlsx_bundle(&wb_from_xlsx, &df_from_xlsx, xf0_from_xlsx.as_ref());
        let (wb_final, df_final, xf0_final) =
            decode_hydrated_xlsx_bundle(&rswb_from_xlsx).unwrap();
        assert_eq!(wb_final, wb_from_xlsx);
        assert_eq!(df_final, df_from_xlsx);
        assert_eq!(xf0_final, xf0_from_xlsx);
        assert_eq!(wb_final.sheets[0].get_value_at(0, 0), CellValue::Text(wb_final.strings.lookup("Khách hàng Việt Nam").unwrap()));
        assert_eq!(wb_final.sheets[0].get_value_at(1, 2), CellValue::Number(30.5));
        assert_eq!(df_final.len(), 1);
        assert_eq!(df_final[0].formula, "SUM(A2:E2)");

        // 3. Streaming decoder across adversarial chunk sizes (1, 3, 7, 17, 64, 4096, full)
        for chunk_size in [1usize, 3, 7, 17, 64, 4096, encoded.len()] {
            let mut dec = RswbStreamDecoder::new();
            for chunk in encoded.chunks(chunk_size) {
                dec.push_chunk(chunk).unwrap();
            }
            let (wb_s, df_s, xf0_s) = dec.finish().unwrap();
            assert_eq!(wb_s, wb, "streaming mismatch at chunk_size={chunk_size}");
            assert_eq!(df_s, deferred, "deferred mismatch at chunk_size={chunk_size}");
            assert_eq!(xf0_s, xf0, "xf0 mismatch at chunk_size={chunk_size}");
        }

        // 4. Streaming encoder into std::io::Write matches encode_hydrated_xlsx_bundle byte-for-byte
        let mut streamed_out = Vec::new();
        encode_hydrated_xlsx_bundle_into(&wb, &deferred, xf0.as_ref(), &mut streamed_out).unwrap();
        assert_eq!(streamed_out, encoded);

        // 5. Error handling on empty / bad magic / truncated / trailing bytes
        assert!(matches!(
            decode_hydrated_xlsx_bundle(&[]),
            Err(IoError::EmptyInput)
        ));
        assert!(matches!(
            RswbStreamDecoder::new().finish(),
            Err(IoError::EmptyInput)
        ));
        assert!(matches!(
            decode_hydrated_xlsx_bundle(b"BAD!\x01"),
            Err(IoError::InvalidSpreadsheetStructure(_))
        ));
        assert!(matches!(
            decode_hydrated_xlsx_bundle(&encoded[..encoded.len() / 2]),
            Err(IoError::InvalidSpreadsheetStructure(_))
        ));
        let mut with_trailing = encoded.clone();
        with_trailing.push(0xAA);
        assert!(matches!(
            decode_hydrated_xlsx_bundle(&with_trailing),
            Err(IoError::InvalidSpreadsheetStructure(_))
        ));
    }

    #[test]
    fn rswb_rejects_corrupt_dense_mixed_tags_nan_reserved_formula_and_unsorted_offsets() {
        let mut wb = Workbook::empty();
        let s_a = wb.strings.intern("Alpha");
        let bold = wb.styles.intern(CellStyle {
            bold: true,
            ..CellStyle::default()
        });
        let mut sheet = SheetStore::with_dimensions(SheetId(0), "Fuzz", 4, 8);
        let r0 = sheet.rows.id_at(0).unwrap();
        let mut row = vec![
            (0, CellValue::Number(std::f64::consts::PI), None, bold), // FloatPool[0]
            (1, CellValue::Text(s_a), None, StyleId::DEFAULT),
            (2, CellValue::Bool(true), None, bold),
            (3, CellValue::Number(99.0), Some(FormulaId(7)), bold),
            (4, CellValue::Error(CellError::Div0), None, bold),
        ];
        sheet.try_bulk_load_row_cells(r0, &mut row).unwrap();
        assert!(sheet.is_row_dense_mixed(r0));
        assert_eq!(sheet.dense_mixed_row(r0).unwrap().floats().len(), 1);
        wb.push_sheet(sheet).unwrap();

        let valid = encode_hydrated_xlsx_bundle(&wb, &[], None);
        // Locate the DenseMixedPacked row payload:
        // [rid: u64=1][kind=4][start_col=0][len=5][words: 5*4=20 B][floats_len=1: 4 B][pi: 8 B]
        let needle: Vec<u8> = [
            1u64.to_le_bytes().as_slice(),
            &[ROW_KIND_DENSE_MIXED_PACKED],
            0u32.to_le_bytes().as_slice(),
            5u32.to_le_bytes().as_slice(),
        ]
        .concat();
        let row_pos = valid
            .windows(needle.len())
            .position(|w| w == needle.as_slice())
            .expect("DenseMixedPacked row needle in RSWB");
        let words_pos = row_pos + 8 + 1 + 4 + 4;
        let floats_pos = words_pos + 5 * 4 + 4;

        // A1.7a: Non-zero payload on ABSENT word (tag=0, payload=1) must return Err
        let mut bad_tag = valid.clone();
        bad_tag[words_pos..words_pos + 4].copy_from_slice(&1u32.to_le_bytes());
        assert!(decode_hydrated_xlsx_bundle(&bad_tag).is_err());

        // A1.7a2: Out-of-bounds FloatPool index (tag=7, payload=99) must return Err
        let mut bad_pool = valid.clone();
        let bad_pool_word = (DENSE_MIXED_PACKED_FLOAT_POOL << DENSE_MIXED_WORD_TAG_SHIFT) | 99u32;
        bad_pool[words_pos..words_pos + 4].copy_from_slice(&bad_pool_word.to_le_bytes());
        assert!(decode_hydrated_xlsx_bundle(&bad_pool).is_err());

        // A1.7b: Raw NaN in float pool must return Err
        let mut bad_nan = valid.clone();
        bad_nan[floats_pos..floats_pos + 8].copy_from_slice(&f64::NAN.to_bits().to_le_bytes());
        assert!(decode_hydrated_xlsx_bundle(&bad_nan).is_err());

        // A1.7b2: +Infinity in float pool must return Err
        let mut bad_inf = valid.clone();
        bad_inf[floats_pos..floats_pos + 8]
            .copy_from_slice(&f64::INFINITY.to_bits().to_le_bytes());
        assert!(decode_hydrated_xlsx_bundle(&bad_inf).is_err());

        // A1.7c: Reserved FormulaId(u32::MAX) must return Err
        // After floats (8 B): default_style (2 B) + other_styles count=1 (4 B) + 1*(4+2=6 B)
        // + formulas count=1 (4 B) + off=3 (4 B) + fid=7 (4 B).
        let fid_pos = floats_pos + 8 + 2 + 4 + 6 + 4 + 4;
        assert_eq!(
            u32::from_le_bytes(valid[fid_pos..fid_pos + 4].try_into().unwrap()),
            7
        );
        let mut bad_fid = valid.clone();
        bad_fid[fid_pos..fid_pos + 4].copy_from_slice(&u32::MAX.to_le_bytes());
        assert!(decode_hydrated_xlsx_bundle(&bad_fid).is_err());

        // Out-of-bounds StringId in TEXT slot 1 must return Err (also tested via 3-byte streaming!)
        let mut bad_sid = valid.clone();
        let bad_text_word = (DENSE_MIXED_PACKED_TEXT << DENSE_MIXED_WORD_TAG_SHIFT) | 9999u32;
        bad_sid[words_pos + 4..words_pos + 8].copy_from_slice(&bad_text_word.to_le_bytes());
        assert!(decode_hydrated_xlsx_bundle(&bad_sid).is_err());
        let mut dec_bad = RswbStreamDecoder::new();
        let mut stream_err = false;
        for chunk in bad_sid.chunks(3) {
            if dec_bad.push_chunk(chunk).is_err() {
                stream_err = true;
                break;
            }
        }
        assert!(stream_err, "streaming decoder must reject out-of-bounds StringId");

        // Out-of-bounds formula offset (>= len) must return Err
        let mut bad_off = valid.clone();
        bad_off[fid_pos - 4..fid_pos].copy_from_slice(&99u32.to_le_bytes());
        assert!(decode_hydrated_xlsx_bundle(&bad_off).is_err());

        // Direct SheetStore::try_bulk_load_row_mixed_raw defensive check: never panics on u32::MAX / NaN / bad tag
        let mut sh2 = SheetStore::with_dimensions(SheetId(0), "Def", 2, 10);
        let r_def = sh2.rows.id_at(0).unwrap();
        sh2.try_bulk_load_row_mixed_raw(
            r_def,
            0,
            vec![DENSE_MIXED_TAG_NUMBER, 0xFF, DENSE_MIXED_TAG_TEXT].into_boxed_slice(),
            vec![f64::NAN.to_bits(), 123, 0].into_boxed_slice(),
            StyleId::DEFAULT,
            vec![(99, StyleId::DEFAULT)].into_boxed_slice(),
            vec![(0, FormulaId(u32::MAX))].into_boxed_slice(),
        )
        .unwrap();
        assert_eq!(sh2.get_value_at(0, 0), CellValue::Error(CellError::Num));
        assert_eq!(sh2.get_value_at(0, 1), CellValue::Empty);
        assert_eq!(sh2.get_formula(r_def, sh2.cols.id_at(0).unwrap()), None);
        // Trigger DenseMixed -> Sparse conversion (must NOT panic!)
        sh2.set_value(r_def, sh2.cols.id_at(8).unwrap(), CellValue::Number(1.0));
        assert_eq!(sh2.get_value_at(0, 8), CellValue::Number(1.0));
    }

    #[test]
    fn dense_mixed_row_repeated_float_text_toggles_compact_pool_and_roundtrip_rswb() {
        let mut wb = Workbook::new();
        let sid = wb.active_sheet;
        let s_abc = wb.strings.intern("abc");
        let s_lbl = wb.strings.intern("label");
        let sh = wb.sheet_mut(sid).unwrap();
        sh.ensure_grid_size(4, 12).unwrap();
        let rid = sh.rows.id_at(0).unwrap();

        // Populate a 8-column DenseMixedRow (mix of non-inline floats + strings)
        let mut row_cells: Vec<(u32, CellValue, Option<FormulaId>, StyleId)> = Vec::new();
        for c in 0..8u32 {
            let val = if c % 2 == 0 {
                CellValue::Number(1.23456789 + f64::from(c))
            } else {
                CellValue::Text(s_lbl)
            };
            row_cells.push((c, val, None, StyleId::DEFAULT));
        }
        sh.try_bulk_load_row_cells(rid, &mut row_cells).unwrap();
        assert!(sh.dense_mixed_row(rid).is_some());

        // Toggle col 0 between non-inline float and text N + 10 times; floats pool must compact
        // and never exceed row width `len`.
        let c0 = sh.cols.id_at(0).unwrap();
        for i in 0..18u32 {
            sh.set_value(rid, c0, CellValue::Text(s_abc));
            sh.set_value(
                rid,
                c0,
                CellValue::Number(1.23456789 + f64::from(i) * 0.00001),
            );
        }
        let mixed = sh.dense_mixed_row(rid).expect("remains DenseMixedRow");
        assert!(
            mixed.floats().len() <= mixed.len(),
            "float pool leaked beyond row len: {} > {}",
            mixed.floats().len(),
            mixed.len()
        );

        // Encode & stream-decode RSWB v1: must never fail with `floats_len exceeds row len`
        let rswb = encode_hydrated_xlsx_bundle(&wb, &[], None);
        let mut dec = RswbStreamDecoder::new();
        for chunk in rswb.chunks(64) {
            dec.push_chunk(chunk).expect("RSWB chunk decode");
        }
        let (wb2, _, _) = dec.finish().expect("RSWB finish");
        let sh2 = wb2.sheet(sid).unwrap();
        assert_eq!(sh2.get_value_at(0, 0), CellValue::Number(1.23456789 + 17.0 * 0.00001));
        assert_eq!(sh2.get_value_at(0, 1), CellValue::Text(s_lbl));
        assert_eq!(sh2.get_value_at(0, 2), CellValue::Number(3.23456789));
    }
}
