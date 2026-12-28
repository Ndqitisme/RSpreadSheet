//! `rspreadsheet-wasm` — Core WebAssembly facade (`WorkbookEngine`) uniting:
//! - `rspreadsheet-model`: `StableId` axes, `64`-row sparse chunks + `DenseNumericRow`, lossless `UnknownPartsStore`
//! - `rspreadsheet-locale`: pinned `vi-VN` / `en-US` `NumberCulture`, 1900/1904 dates, 15-digit IEEE 754 SSF formatting
//! - `rspreadsheet-calc`: incremental dirty-subgraph DAG, dynamic array spill (`#SPILL!`, `A1#`), and 313 Excel 365 functions
//! - `rspreadsheet-layout`: `O(log N)` Fenwick `ViewportSpatialIndex`, WCAG 4.5:1 `CellInkMap`, zero-copy Little-Endian `RSF1` v1 frames
//! - `rspreadsheet-xlsx`: pure-Rust OPC `.xlsx` reader/writer preserving Unknown Parts + `_xlfn.` + `XLDAPR` and SIMD RFC 4180 CSV
//! - `rspreadsheet-collab` (`collab` feature, enabled by default): 2D CRDT `CollabReplica`, per-peer transaction Undo/Redo, and `RSOP v1` delta sync.
//!
//! Legacy `.xls` (OLE2 BIFF8/BIFF5) is intentionally excluded from this core bundle so `calamine`
//! and `encoding_rs` never bloat initial startup; `load_bytes` detects OLE2 magic bytes and returns
//! `[WASM_LEGACY_XLS]` so `WasmBackendAdapter` lazy-loads `@rspreadsheet/wasm-xls` on demand.

#![forbid(unsafe_code)]
#![cfg_attr(target_arch = "wasm32", allow(clippy::incompatible_msrv))]

mod custom_functions;
mod data_tools;
pub mod error;
mod filter;
pub use rspreadsheet_calc::formula_codec;
mod goal_seek;
mod rules;
mod smart_data;
pub mod tsv;
mod ui;

#[cfg(feature = "collab")]
use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::sync::Arc;
#[cfg(feature = "collab")]
use std::sync::atomic::{AtomicU32, Ordering};

use rspreadsheet_calc::{
    CalcGraph, ExprAst, FormulaDialect, SheetReferenceResolver, builtin_function_count,
    format_expr_ast, parse_formula, parse_formula_with_culture, scan_raw_external_workbook_indices,
};
#[cfg(feature = "collab")]
use rspreadsheet_collab::{
    BOOTSTRAP_PEER_ID, CellContent, CollabReplica, CrdtOp, CrdtValue, Hlc, LocalMutation, OpId,
    OpPayload, StateVector,
};
use rspreadsheet_layout::{
    CellInkMap, FrameEncoder, RenderFrameInput, SpillOverlayInput, ThemePalette,
    RuleCache, RuleContext, ViewportSpatialIndex,
};
use rspreadsheet_locale::{
    LocaleId, NumberCulture, builtin_num_fmt_code, format_excel_text, format_excel_value,
    parse_date_input, round_15_significant, try_read_strict,
};
use rspreadsheet_model::{
    CellCoord, CellError, CellStyle, CellValue, ColId, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId,
    RowId, SheetId, SheetStore, SheetVisibility, StringInterner, VisualRect, Workbook,
};
use rspreadsheet_xlsx::{
    DeferredFormula, ExternalLinkCache, FormulaExport, FormulaExportSource, LoadOptions,
    SpreadsheetFileFormat, UnsupportedContentReport, XlsxLoadPhase, XlsxStreamLoader,
    clear_unsupported_content, copy_preserved_sheet_protection, detect_format_magic,
    extract_external_link_count, extract_unsupported_content, extract_xf0_style,
    parse_external_link_cache, read_csv_streaming, read_xlsx_bytes, write_csv_bytes,
    write_xlsx_bytes_with_xf0,
};
use wasm_bindgen::prelude::*;

pub use error::{MAX_WASM_INPUT_BYTES, WasmEngineError};
use formula_codec::{
    collect_pending_tail_grid_expansion, encode_anchored_formula, is_encoded_crdt_formula,
};
#[cfg(not(feature = "collab"))]
use formula_codec::{
    detach_ast_strings, project_anchored_ast, upgrade_anchored_ast_pending_tails,
};
#[cfg(feature = "collab")]
use formula_codec::{
    CollabProjectionCtx, decode_anchored_formula, detach_ast_for_collab,
    find_unregistered_live_axes, sync_wb_axis_watermarks_with_collab,
};
pub use tsv::parse_tsv_rows;

/// Active formula binding tracked by [`WorkbookEngine`]: retains the original un-shrunk
/// `StableId`-anchored [`ExprAst`] alongside its CRDT wire representation and currently installed
/// `CalcGraph` handle so concurrent CRDT structural shifts (`L1`), far-tail/forward-sheet pure CRDT
/// projection (`R3-L1`), and `delete_rows` / `delete_cols` + `undo()` / `redo()` (`L2`) converge
/// and restore 100% of formula references.
struct BoundFormulaRecord {
    fid: FormulaId,
    collab_src: String,
    anchored_ast: ExprAst,
    installed_a1: String,
    /// Preserves legacy single-cell CSE (`<f t="array" ref="C10">` without `XLDAPR`) across export.
    is_cse_array: bool,
    /// Preserves loaded OpenXML `XLDAPR` (`cm="1"`) flag when an array formula retains cached
    /// values without live spilling (e.g. uncached external array formula).
    loaded_is_dynamic_array: bool,
    /// Preserves loaded OpenXML `<f t="array" ref="...">` rectangle when an array formula retains
    /// cached values without live spilling.
    loaded_array_ref: Option<VisualRect>,
}

/// Minimum pre-materialized row count per worksheet so empty/small sheets render a complete
/// initial viewport grid without emitting trailing blank rows in `.xlsx` or `.csv` exports.
const MIN_VIEWPORT_GRID_ROWS: u32 = 100;
/// Minimum pre-materialized column count per worksheet (`A..Z`).
const MIN_VIEWPORT_GRID_COLS: u32 = 26;

#[cfg(feature = "collab")]
static NEXT_REPLICA_PEER_ID: AtomicU32 = AtomicU32::new(1);

#[cfg(feature = "collab")]
fn alloc_distinct_peer_id() -> u32 {
    loop {
        let cur = NEXT_REPLICA_PEER_ID.fetch_add(1, Ordering::Relaxed);
        if cur != BOOTSTRAP_PEER_ID {
            return cur;
        }
    }
}

/// Active UI theme tokens synchronized across [`WorkbookEngine`], [`CellInkMap`], and [`FrameEncoder`].
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct ThemeState {
    pub dark_mode: bool,
    pub cell_back: u32,
    pub cell_text: u32,
    pub grid_line: u32,
}

impl Default for ThemeState {
    fn default() -> Self {
        let p = ThemePalette::LIGHT;
        Self {
            dark_mode: false,
            cell_back: p.cell_back,
            cell_text: p.cell_text,
            grid_line: p.grid_line,
        }
    }
}

impl ThemeState {
    fn to_palette(self) -> ThemePalette {
        let mut p = ThemePalette::for_mode(self.dark_mode);
        p.cell_back = self.cell_back;
        p.cell_text = self.cell_text;
        p.grid_line = self.grid_line;
        p
    }
}

/// High-bit sentinel base for unparseable/verbatim formula handles stored on `SheetStore`,
/// guaranteed disjoint from `CalcGraph`'s sequential `1..` `FormulaId` space so an unparseable
/// formula can NEVER collide with or borrow another cell's `CalcGraph` formula.
pub(crate) const VERBATIM_FORMULA_ID_BASE: u32 = 0x8000_0000;

/// Preserved unparseable formula tracked outside `CalcGraph` (e.g. structured table references
/// `=SUM(Bang1[Gia])`, `=[@Gia]*2`, 3D sheet ranges `=SUM(S1:S3!A1)`): keeps exact verbatim `<f>`
/// text and Excel's cached `<v>` value across formula bar display, CRDT sync, undo/redo, and save.
#[derive(Clone, Debug)]
pub(crate) struct VerbatimFormulaRecord {
    pub fid: FormulaId,
    /// OpenXML `<f>` expression without leading `'='`.
    pub xml_formula: String,
    /// User-visible formula text with leading `'='`.
    pub display_formula: String,
    pub is_dynamic_array: bool,
    pub is_cse_array: bool,
    pub array_ref: Option<VisualRect>,
    /// Set to `true` after a structural edit (row/col insert/delete or sheet rename/delete) or
    /// moved copy/paste where internal references inside this unparseable formula could not be
    /// shifted reliably.
    pub unshifted: bool,
}

/// Read-only `SheetReferenceResolver` backed by parsed `xl/externalLinks/externalLink*.xml` caches.
struct CachedExternalResolver(ExternalLinkCache);

impl SheetReferenceResolver for CachedExternalResolver {
    fn resolve_sheet<'a>(&'a self, name: &str) -> Option<(&'a SheetStore, &'a StringInterner)> {
        self.0.resolve_sheet(name)
    }

    fn has_cached_cell(&self, name: &str, visual_row: u32, visual_col: u32) -> bool {
        self.0.has_cached_cell(name, visual_row, visual_col)
    }

    fn has_cached_range(
        &self,
        name: &str,
        rect: VisualRect,
        whole_cols: bool,
        whole_rows: bool,
    ) -> bool {
        self.0.has_cached_range(name, rect, whole_cols, whole_rows)
    }

    fn resolve_external_defined_name(&self, book_or_sheet: &str, name: &str) -> Option<String> {
        self.0.resolve_external_defined_name(book_or_sheet, name)
    }
}

struct CalcFormulaExportAdapter<'a> {
    wb: &'a Workbook,
    calc: &'a CalcGraph,
    bound_formulas: &'a HashMap<CellCoord, BoundFormulaRecord>,
    verbatim_formulas: &'a HashMap<CellCoord, VerbatimFormulaRecord>,
}

impl FormulaExportSource for CalcFormulaExportAdapter<'_> {
    fn formula_for_cell(&self, coord: CellCoord, formula_id: FormulaId) -> Option<FormulaExport> {
        if formula_id.0 >= VERBATIM_FORMULA_ID_BASE {
            let vrec = self.verbatim_formulas.get(&coord)?;
            if vrec.fid != formula_id {
                return None;
            }
            let spill_ref = if let Some(rect) = vrec.array_ref {
                let a = rspreadsheet_model::format_a1(rect.top_row, rect.left_col, false, false);
                let b =
                    rspreadsheet_model::format_a1(rect.bottom_row, rect.right_col, false, false);
                if a == b { Some(a) } else { Some(format!("{a}:{b}")) }
            } else if vrec.is_cse_array {
                self.wb.sheet(coord.sheet).and_then(|sheet| {
                    let vr = sheet.rows.index_of(coord.row)?;
                    let vc = sheet.cols.index_of(coord.col)?;
                    Some(rspreadsheet_model::format_a1(vr, vc, false, false))
                })
            } else {
                None
            };
            return Some(FormulaExport {
                xml_formula: vrec.xml_formula.clone(),
                is_dynamic_array: vrec.is_dynamic_array,
                spill_ref,
            });
        }

        let mut exp = self.calc.formula_export(self.wb, formula_id)?;
        if let Some(rec) = self.bound_formulas.get(&coord) {
            if rec.loaded_is_dynamic_array {
                exp.is_dynamic_array = true;
            }
            if exp.spill_ref.is_none() {
                if let Some(rect) = rec.loaded_array_ref {
                    let a =
                        rspreadsheet_model::format_a1(rect.top_row, rect.left_col, false, false);
                    let b = rspreadsheet_model::format_a1(
                        rect.bottom_row,
                        rect.right_col,
                        false,
                        false,
                    );
                    exp.spill_ref = Some(if a == b { a } else { format!("{a}:{b}") });
                } else if !exp.is_dynamic_array && rec.is_cse_array {
                    if let Some(sheet) = self.wb.sheet(coord.sheet) {
                        if let (Some(vr), Some(vc)) = (
                            sheet.rows.index_of(coord.row),
                            sheet.cols.index_of(coord.col),
                        ) {
                            exp.spill_ref =
                                Some(rspreadsheet_model::format_a1(vr, vc, false, false));
                        }
                    }
                }
            }
        }
        Some(FormulaExport {
            xml_formula: exp.xml_formula,
            is_dynamic_array: exp.is_dynamic_array,
            spill_ref: exp.spill_ref,
        })
    }
}

/// Lightweight snapshot Undo/Redo fallback used ONLY when compiled with `--no-default-features`
/// (without `rspreadsheet-collab`).
#[cfg(not(feature = "collab"))]
#[derive(Clone)]
struct FallbackSnapshot {
    wb: Workbook,
    formulas: Vec<(CellCoord, String, bool, bool, Option<VisualRect>)>,
    verbatim_formulas: Vec<(CellCoord, String, bool, bool, Option<VisualRect>, bool)>,
}

#[cfg(not(feature = "collab"))]
#[derive(Default)]
struct FallbackUndoStack {
    undo_stack: Vec<FallbackSnapshot>,
    redo_stack: Vec<FallbackSnapshot>,
    group_depth: u32,
    group_recorded: bool,
}

#[cfg(not(feature = "collab"))]
impl FallbackUndoStack {
    const MAX_DEPTH: usize = 128;

    fn begin_group(&mut self) {
        self.group_depth += 1;
    }

    fn end_group(&mut self) {
        self.group_depth = self.group_depth.saturating_sub(1);
        if self.group_depth == 0 {
            self.group_recorded = false;
        }
    }

    fn recorded_in_group(&self) -> bool {
        self.group_depth > 0 && self.group_recorded
    }

    fn record(&mut self, snap: FallbackSnapshot) {
        if self.recorded_in_group() {
            return;
        }
        self.group_recorded = self.group_depth > 0;
        if self.undo_stack.len() >= Self::MAX_DEPTH {
            self.undo_stack.remove(0);
        }
        self.undo_stack.push(snap);
        self.redo_stack.clear();
    }
}

/// Number format that typed input brings with it (`5%`, `25/12/2026`): built-in id and custom code.
type AutoFormat = (u16, Option<&'static str>);

#[derive(Clone, Debug)]
enum ClassifiedCellInput {
    Empty,
    Formula(String),
    Number {
        value: f64,
        auto_format: Option<AutoFormat>,
    },
    Bool(bool),
    Error(CellError),
    Text {
        text: String,
        force_text_format: bool,
    },
}

#[inline]
fn is_vi_locale_id(locale_id: &str) -> bool {
    let trimmed = locale_id.trim();
    trimmed.len() >= 2 && trimmed.as_bytes()[..2].eq_ignore_ascii_case(b"vi")
}

#[inline]
fn is_zh_locale_id(locale_id: &str) -> bool {
    let trimmed = locale_id.trim();
    trimmed.len() >= 2 && trimmed.as_bytes()[..2].eq_ignore_ascii_case(b"zh")
}

#[inline]
fn culture_for_locale_id(locale_id: &str) -> NumberCulture {
    NumberCulture::from_locale_id(locale_id)
}

#[inline]
fn default_first_sheet_name(locale_id: &str) -> &'static str {
    match LocaleId::from_locale_tag_lossy(locale_id) {
        LocaleId::ViVn => "Trang tính 1",
        LocaleId::ZhCn => "工作表1",
        LocaleId::EnUs => "Sheet1",
    }
}

#[inline]
fn sanitize_now_ms(now_ms: f64) -> u64 {
    if now_ms.is_finite() && now_ms >= 0.0 {
        if now_ms >= (u64::MAX as f64) {
            u64::MAX
        } else {
            now_ms as u64
        }
    } else {
        0
    }
}

/// Returns `true` when `s` is a signed/unsigned digit string starting with a significant leading zero
/// (such as `"0518431563"`, `"00123"`, `"00"`), whereas `"0"`, `"0,5"`, and `"0.5"` return `false`.
#[inline]
fn has_significant_leading_zero(s: &str) -> bool {
    let trimmed = s.trim();
    let bytes = trimmed.as_bytes();
    let digits = match bytes.first() {
        Some(b'+' | b'-') => &bytes[1..],
        _ => bytes,
    };
    digits.len() >= 2 && digits[0] == b'0' && digits.iter().all(u8::is_ascii_digit)
}

#[inline]
fn exceeds_15_significant_digits(s: &str) -> bool {
    let trimmed = s.trim();
    let bytes = trimmed.as_bytes();
    let unsigned = match bytes.first() {
        Some(b'+' | b'-') => &bytes[1..],
        _ => bytes,
    };
    if unsigned.iter().any(|&c| matches!(c, b'e' | b'E')) {
        return false;
    }
    let mut seen_nonzero = false;
    let mut sig_digits = 0usize;
    for &b in unsigned {
        if b.is_ascii_digit() {
            if b != b'0' {
                seen_nonzero = true;
            }
            if seen_nonzero {
                sig_digits += 1;
                if sig_digits > 15 {
                    return true;
                }
            }
        }
    }
    false
}

fn try_parse_culture_number(input: &str, culture: &NumberCulture) -> Option<(f64, Option<AutoFormat>)> {
    let trimmed = input.trim();
    if trimmed.is_empty() || trimmed.starts_with('=') || has_significant_leading_zero(trimmed) {
        return None;
    }
    let is_percent = trimmed.len() > 1 && trimmed.ends_with('%');
    let core = if is_percent {
        trimmed[..trimmed.len() - 1].trim_end()
    } else {
        trimmed
    };
    if core.is_empty()
        || has_significant_leading_zero(core)
        || exceeds_15_significant_digits(core)
    {
        return None;
    }

    let raw_val = if culture.decimal_sep == ',' {
        try_read_strict(core, ',', '.').or_else(|| try_read_strict(core, '.', ','))?
    } else {
        try_read_strict(core, '.', ',')?
    };

    let value = if is_percent {
        round_15_significant(raw_val / 100.0)
    } else {
        round_15_significant(raw_val)
    };

    let auto_format = if is_percent {
        let has_decimal = core.contains(culture.decimal_sep) || core.contains('.');
        Some((if has_decimal { 10 } else { 9 }, None))
    } else {
        None
    };

    Some((value, auto_format))
}

/// Parses a typed date: day first (`25/12/2026`) in Vietnamese, month first in English, ISO in both.
fn try_parse_date(
    input: &str,
    culture: &NumberCulture,
    date1904: bool,
) -> Option<(f64, Option<AutoFormat>)> {
    let day_first = culture.decimal_sep == ',';
    let mut parts = input.splitn(3, '/');
    let serial = match (day_first, parts.next(), parts.next(), parts.next()) {
        (false, Some(month), Some(day), Some(rest)) if month.len() <= 2 => {
            parse_date_input(&format!("{day}/{month}/{rest}"), date1904)?
        }
        _ => parse_date_input(input, date1904)?,
    };
    if serial < 0.0 {
        return None;
    }
    let format = match (day_first, serial.fract() != 0.0) {
        (true, false) => (14, None),
        (true, true) => (164, Some("dd/mm/yyyy hh:mm")),
        (false, false) => (164, Some("mm/dd/yyyy")),
        (false, true) => (164, Some("mm/dd/yyyy hh:mm")),
    };
    Some((serial, Some(format)))
}

/// Parses a typed time-of-day (`09:30`, `17:45:30`, `8:30 AM`, `2:15:00 PM`) into an Excel
/// fractional day serial in `[0.0, 1.0)` plus its matching built-in Excel time number format.
pub(crate) fn try_parse_time(input: &str) -> Option<(f64, Option<AutoFormat>)> {
    let trimmed = input.trim();
    if !trimmed.contains(':')
        || trimmed.contains('/')
        || trimmed.contains('-')
        || !trimmed.as_bytes().first().is_some_and(u8::is_ascii_digit)
    {
        return None;
    }

    let bytes = trimmed.as_bytes();
    let (core, am_pm) = if bytes.len() >= 2 {
        let tail = &bytes[bytes.len() - 2..];
        if tail.eq_ignore_ascii_case(b"AM") {
            (trimmed[..bytes.len() - 2].trim_end(), Some(false))
        } else if tail.eq_ignore_ascii_case(b"PM") {
            (trimmed[..bytes.len() - 2].trim_end(), Some(true))
        } else {
            (trimmed, None)
        }
    } else {
        (trimmed, None)
    };

    let mut parts = core.split(':');
    let h_str = parts.next()?;
    let m_str = parts.next()?;
    let s_opt = parts.next();
    if parts.next().is_some() {
        return None;
    }

    // Require 2-digit minutes on bare `H:MM` so ratios like `16:9` or `4:3` stay plain text.
    let valid_m_len = if am_pm.is_none() && s_opt.is_none() {
        m_str.len() == 2
    } else {
        (1..=2).contains(&m_str.len())
    };
    if h_str.is_empty()
        || h_str.len() > 2
        || !valid_m_len
        || !h_str.bytes().all(|b| b.is_ascii_digit())
        || !m_str.bytes().all(|b| b.is_ascii_digit())
    {
        return None;
    }

    let h_raw: u32 = h_str.parse().ok()?;
    let minute: u32 = m_str.parse().ok()?;
    if minute >= 60 {
        return None;
    }

    let hour = match am_pm {
        Some(is_pm) => {
            if !(1..=12).contains(&h_raw) {
                return None;
            }
            match (h_raw, is_pm) {
                (12, false) => 0,
                (12, true) => 12,
                (h, true) => h + 12,
                (h, false) => h,
            }
        }
        None => {
            if h_raw >= 24 {
                return None;
            }
            h_raw
        }
    };

    let has_seconds = s_opt.is_some();
    let seconds_f64 = match s_opt {
        None => 0.0,
        Some(sec_part) => {
            if sec_part.is_empty() {
                return None;
            }
            let (whole_s, frac_s) = match sec_part.split_once('.') {
                Some((w, f)) => {
                    if w.is_empty()
                        || w.len() > 2
                        || f.is_empty()
                        || !w.bytes().all(|b| b.is_ascii_digit())
                        || !f.bytes().all(|b| b.is_ascii_digit())
                    {
                        return None;
                    }
                    (w, Some(f))
                }
                None => {
                    if sec_part.len() > 2 || !sec_part.bytes().all(|b| b.is_ascii_digit()) {
                        return None;
                    }
                    (sec_part, None)
                }
            };
            let sec_int: u32 = whole_s.parse().ok()?;
            if sec_int >= 60 {
                return None;
            }
            let frac = match frac_s {
                None => 0.0,
                Some(f) => format!("0.{f}").parse::<f64>().ok()?,
            };
            f64::from(sec_int) + frac
        }
    };

    let raw = (f64::from(hour) * 3600.0 + f64::from(minute) * 60.0 + seconds_f64) / 86_400.0;
    let rounded = round_15_significant(raw);
    let serial = if !rounded.is_finite() || rounded < 0.0 {
        return None;
    } else if rounded >= 1.0 {
        // Keep sub-midnight fractional seconds strictly inside `[0.0, 1.0)` even if 15-digit
        // rounding would otherwise reach `1.0` (which `date_edit_text` would format as 01/01/1900).
        0.999_999_999_999_999
    } else {
        rounded
    };
    let fmt_id = match (am_pm.is_some(), has_seconds) {
        (true, false) => 18,  // h:mm AM/PM
        (true, true) => 19,   // h:mm:ss AM/PM
        (false, false) => 20, // h:mm
        (false, true) => 21,  // h:mm:ss
    };
    Some((serial, Some((fmt_id, None))))
}

fn is_explicit_text_style(style: &CellStyle) -> bool {
    style.num_fmt_id == 49
        || style
            .num_fmt_code
            .as_deref()
            .is_some_and(|code| code.trim() == "@")
}

fn classify_user_input(
    input: &str,
    culture: &NumberCulture,
    date1904: bool,
    cell_is_text_formatted: bool,
    allow_invalid_formula_as_text: bool,
) -> ClassifiedCellInput {
    if input.is_empty() {
        return ClassifiedCellInput::Empty;
    }

    // Leading apostrophe forces literal text (`'0518431563`, `'=SUM(A1)`).
    if let Some(literal) = input.strip_prefix('\'') {
        return ClassifiedCellInput::Text {
            text: literal.to_string(),
            force_text_format: true,
        };
    }

    if input.starts_with('=') {
        if allow_invalid_formula_as_text && input.trim() == "=" {
            return ClassifiedCellInput::Text {
                text: input.to_string(),
                force_text_format: false,
            };
        }
        return ClassifiedCellInput::Formula(input.to_string());
    }

    if cell_is_text_formatted || has_significant_leading_zero(input) {
        return ClassifiedCellInput::Text {
            text: input.to_string(),
            force_text_format: false,
        };
    }

    let trimmed = input.trim();
    if trimmed.eq_ignore_ascii_case("TRUE") {
        return ClassifiedCellInput::Bool(true);
    }
    if trimmed.eq_ignore_ascii_case("FALSE") {
        return ClassifiedCellInput::Bool(false);
    }
    if trimmed.starts_with('#') {
        if let Some(err) = CellError::parse(trimmed) {
            return ClassifiedCellInput::Error(err);
        }
    }

    if let Some((value, auto_format)) = try_parse_culture_number(input, culture)
        .or_else(|| try_parse_date(trimmed, culture, date1904))
        .or_else(|| try_parse_time(trimmed))
    {
        return ClassifiedCellInput::Number { value, auto_format };
    }

    ClassifiedCellInput::Text {
        text: input.to_string(),
        force_text_format: false,
    }
}

/// Core WebAssembly spreadsheet engine.
#[wasm_bindgen]
pub struct WorkbookEngine {
    wb: Workbook,
    calc: CalcGraph,
    encoder: FrameEncoder,
    spatials: Vec<ViewportSpatialIndex>,
    /// Per-sheet `(sheet_id, rows_metric_epoch, cols_metric_epoch, frozen_rows, frozen_cols)`
    /// stamps so `ensure_spatials_synced()` skips rebuilding untouched Fenwick trees on cell edits.
    spatial_stamps: Vec<(SheetId, u64, u64, u32, u32)>,
    /// Per-sheet `(sheet_id, rows_layout_epoch, cols_layout_epoch, rows_len, cols_len)` stamps so
    /// `resync_formulas_and_recalc()` skips `O(ALL_FORMULAS)` scans when no axis/sheet changed
    /// while still noticing pure tail grid expansions (needed for `PendingTail` upgrades under
    /// `--no-default-features`).
    formula_axis_stamps: Vec<(SheetId, u64, u64, u32, u32)>,
    ink_map: CellInkMap,
    theme: ThemeState,
    /// Conditional formatting results, dropped by every change to the workbook.
    rule_cache: RuleCache,
    culture: NumberCulture,
    locale_id: String,
    view: ui::ViewState,
    /// Strictly local per-viewer filter views (never emitted as CRDT ops).
    filter_views: smart_data::LocalFilterViewsState,
    /// Last non-zero physical clock timestamp seen by the engine (used for clockless batch ops).
    last_now_ms: f64,
    /// Cells copied last, see `copy_range`.
    clip: Option<ui::Clip>,
    js_callbacks: custom_functions::CallbackHandles,
    /// Tracks active `StableId`-anchored formula bindings per live formula cell so
    /// ASTs survive row/column insertions & deletions across CRDT peers and `undo`/`redo`.
    bound_formulas: HashMap<CellCoord, BoundFormulaRecord>,
    /// Unparseable formulas preserved verbatim outside `CalcGraph` under high-bit `FormulaId`s.
    verbatim_formulas: HashMap<CellCoord, VerbatimFormulaRecord>,
    /// Reverse map from high-bit verbatim `FormulaId` -> `CellCoord` (for `showFormulas` display).
    verbatim_fid_to_coord: HashMap<FormulaId, CellCoord>,
    next_verbatim_fid: u32,
    unshifted_warning_dismissed: bool,
    /// Number of `<externalReference>` links registered in this workbook (`1..=N` valid).
    external_link_count: u32,
    /// Read-only cached external link resolver parsed from `xl/externalLinks/externalLink*.xml`.
    external_link_resolver: Option<Arc<dyn SheetReferenceResolver>>,
    /// One-shot user-visible notice from the latest `paste_cells_with_values` operation.
    last_paste_notice: Option<(&'static str, u32)>,
    /// Remembers shifted live formula strings right before an external non-`StableId` formula cell
    /// is overwritten by a constant so undoing the overwrite restores the post-shift formula.
    retired_formula_remap: HashMap<(CellCoord, String), String>,
    /// Cached non-anchor dynamic-array spill cells loaded from OpenXML `<f t="array" ref="...">`
    /// when `recalculate == false`; cleared automatically right before the first recalculation pass
    /// so Excel's own cached spill values never false-trigger `#SPILL!`.
    pending_loaded_spill_ghosts: HashSet<CellCoord>,
    /// Owning dynamic-array formula anchor for each coordinate in [`Self::pending_loaded_spill_ghosts`].
    pending_loaded_spill_owners: HashMap<CellCoord, CellCoord>,
    /// Authoritative `cellXfs[0]` (`Normal`) style captured right after `.xlsx` import before CRDT
    /// rematerialization can re-index `wb.styles`.
    xf0_style: Option<CellStyle>,
    /// `true` if any loaded formula cell lacked a cached `<v>` value on load and was not evaluated.
    has_uncached_formulas: bool,
    /// File-cached volatile formula cells (`TODAY()`, `NOW()`, `RAND()`, ...) loaded with
    /// `recalculate == false` whose saved `<v>` results remain untouched during initial
    /// timezone/clock seeding until the first workbook edit or explicit `recalculate()`.
    preserved_cached_volatiles: HashSet<CellCoord>,
    #[cfg(feature = "collab")]
    collab: CollabReplica,
    /// `false` right after `.xlsx`/`.csv` import so large workbooks defer the `O(cells)` CRDT
    /// replica bootstrap until the first local edit, undo/redo, or collaboration sync call.
    #[cfg(feature = "collab")]
    collab_bootstrapped: bool,
    /// Ordered formula cell coordinates captured at import time for deterministic lazy CRDT
    /// formula seeding when [`Self::ensure_collab_bootstrapped`] runs.
    #[cfg(feature = "collab")]
    pending_bootstrap_formula_coords: Vec<CellCoord>,
    /// Lazy cache populated only when a `&self` CRDT reader (`collab_state_vector`,
    /// `collab_export_delta`) executes before any `&mut self` mutation; moved directly into
    /// `self.collab` on the first mutation with zero duplicate work.
    #[cfg(feature = "collab")]
    lazy_collab_cache: RefCell<Option<CollabReplica>>,
    /// [`CollabReplica::projection_epoch`] that `bound_formulas` was last attached to.
    #[cfg(feature = "collab")]
    attached_epoch: u64,
    /// [`CollabReplica::incremental_rule_epoch`] that `rule_cache` was last synchronized with.
    #[cfg(feature = "collab")]
    attached_rule_epoch: u64,
    #[cfg(not(feature = "collab"))]
    fallback_undo: FallbackUndoStack,
}

#[wasm_bindgen]
impl WorkbookEngine {
    /// Creates a new blank `WorkbookEngine` configured for `locale_id` (`"vi-VN"` or `"en-US"`).
    #[wasm_bindgen(constructor)]
    #[must_use]
    pub fn new(locale_id: &str) -> WorkbookEngine {
        let normalized_locale = if locale_id.trim().is_empty() {
            "vi-VN".to_string()
        } else {
            locale_id.trim().to_string()
        };
        let culture = culture_for_locale_id(&normalized_locale);

        let mut wb = Workbook::empty();
        let sheet = SheetStore::with_dimensions(
            SheetId(0),
            default_first_sheet_name(&normalized_locale),
            MIN_VIEWPORT_GRID_ROWS,
            MIN_VIEWPORT_GRID_COLS,
        );
        let _ = wb.push_sheet(sheet);

        let calc = CalcGraph::with_culture(culture);
        let theme = ThemeState::default();
        let palette = theme.to_palette();
        let ink_map = CellInkMap::from_palette(&palette);
        let encoder = FrameEncoder::with_palette(palette);
        let spatials = wb.sheets.iter().map(ViewportSpatialIndex::from_sheet).collect();
        let spatial_stamps = Self::capture_spatial_stamps(&wb);
        let formula_axis_stamps = Self::capture_formula_axis_stamps(&wb);

        #[cfg(feature = "collab")]
        let mut collab = CollabReplica::new(alloc_distinct_peer_id());
        #[cfg(feature = "collab")]
        collab.bootstrap_from_workbook(&wb, 0);
        #[cfg(feature = "collab")]
        let attached_epoch = collab.projection_epoch();
        #[cfg(feature = "collab")]
        let attached_rule_epoch = collab.incremental_rule_epoch();

        Self {
            wb,
            calc,
            encoder,
            spatials,
            spatial_stamps,
            formula_axis_stamps,
            ink_map,
            rule_cache: RuleCache::default(),
            theme,
            culture,
            locale_id: normalized_locale,
            view: ui::ViewState::default(),
            filter_views: smart_data::LocalFilterViewsState::default(),
            last_now_ms: 0.0,
            clip: None,
            js_callbacks: custom_functions::CallbackHandles::default(),
            bound_formulas: HashMap::new(),
            verbatim_formulas: HashMap::new(),
            verbatim_fid_to_coord: HashMap::new(),
            next_verbatim_fid: VERBATIM_FORMULA_ID_BASE,
            unshifted_warning_dismissed: false,
            external_link_count: 0,
            external_link_resolver: None,
            last_paste_notice: None,
            retired_formula_remap: HashMap::new(),
            pending_loaded_spill_ghosts: HashSet::new(),
            pending_loaded_spill_owners: HashMap::new(),
            xf0_style: None,
            has_uncached_formulas: false,
            preserved_cached_volatiles: HashSet::new(),
            #[cfg(feature = "collab")]
            collab,
            #[cfg(feature = "collab")]
            collab_bootstrapped: true,
            #[cfg(feature = "collab")]
            pending_bootstrap_formula_coords: Vec::new(),
            #[cfg(feature = "collab")]
            lazy_collab_cache: RefCell::new(None),
            #[cfg(feature = "collab")]
            attached_epoch,
            #[cfg(feature = "collab")]
            attached_rule_epoch,
            #[cfg(not(feature = "collab"))]
            fallback_undo: FallbackUndoStack::default(),
        }
    }

    /// Loads an `.xlsx` (OPC ZIP `PK\x03\x04`) or `.csv`/`.tsv` byte buffer into a new `WorkbookEngine`.
    ///
    /// - Rejects payloads exceeding `128 MiB` (`[WASM_INPUT_TOO_LARGE]`) to prevent WASM OOM.
    /// - Rejects legacy `.xls` (`OLE2` `D0 CF 11 E0 A1 B1 1A E1`) with `[WASM_LEGACY_XLS]` so
    ///   `WasmBackendAdapter` routes legacy files to `@rspreadsheet/wasm-xls`.
    pub fn load_bytes(bytes: &[u8], recalculate: bool) -> Result<WorkbookEngine, JsValue> {
        Self::load_bytes_native(bytes, recalculate)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Serializes the workbook to OpenXML `.xlsx`, preserving 100% Unknown Parts,
    /// `_xlfn.`/`_xlws.`/`_xlpm.` prefixes, and `xl/metadata.xml` (`XLDAPR`) dynamic arrays.
    pub fn save_xlsx(&self) -> Result<Vec<u8>, JsValue> {
        self.save_xlsx_native()
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Returns a JSON summary of unsupported `.xlsx` content detected when this workbook was
    /// opened (`<controls>`, `<oleObjects>`) plus any unparseable formulas whose references could
    /// not be shifted after structural edits (`unshiftedFormulaCount`, `unshiftedFormulaSheets`).
    #[must_use]
    pub fn unsupported_content_json(&self) -> String {
        let rep = self.unsupported_content_native();
        format_unsupported_content_json(&rep)
    }

    /// Clears the recorded unsupported-content warning after the user confirms overwriting
    /// the original `.xlsx` file so subsequent saves do not warn repeatedly.
    pub fn clear_unsupported_content(&mut self) {
        clear_unsupported_content(&mut self.wb);
        #[cfg(feature = "collab")]
        if self.collab_bootstrapped {
            self.collab
                .sync_baseline_unknown_parts(self.wb.unknown_parts.clone());
        }
        self.unshifted_warning_dismissed = true;
    }

    /// Configures the local timezone offset in minutes relative to UTC (positive east of UTC,
    /// matching JS `-new Date().getTimezoneOffset()`, e.g. `+420` for UTC+7, `-300` for EST,
    /// `-240` for EDT; clamped to `-720..=840`).
    ///
    /// Invalidates volatile conditional formatting caches (`TimePeriod`), and if any live
    /// (non-file-cached) volatile formulas (`NOW()`, `TODAY()`) exist, recalculates them
    /// immediately so displayed results reflect the new timezone.
    pub fn set_timezone_offset_minutes(&mut self, offset_minutes: i32) {
        let clamped = offset_minutes.clamp(-720, 840);
        let changed = self.calc.timezone_offset_minutes() != clamped;
        self.calc.set_timezone_offset_minutes(clamped);
        self.rule_cache.invalidate_volatile();
        if changed
            && self
                .calc
                .has_volatile_formulas_excluding(&self.preserved_cached_volatiles)
        {
            self.flush_pending_loaded_spill_ghosts_for_volatiles();
            let report = self.calc.recalculate_dirty_excluding_volatiles(
                &mut self.wb,
                &[],
                &self.preserved_cached_volatiles,
            );
            self.invalidate_rules_for_recalc(&[], &report.changed_cells);
            self.sync_spatials_if_dimensions_grew();
        }
    }

    /// Returns the active local timezone offset in minutes relative to UTC.
    #[must_use]
    pub fn get_timezone_offset_minutes(&self) -> i32 {
        self.calc.timezone_offset_minutes()
    }

    /// Seeds the physical Unix epoch clock (in milliseconds) used by `NOW()`, `TODAY()`, and
    /// `TimePeriod` conditional formatting rules, recalculating any live/uncached volatile
    /// formulas while preserving file-cached `<v>` values loaded with `recalculate == false`.
    pub fn set_clock_unix_ms(&mut self, now_ms: f64) {
        self.rule_cache.invalidate_volatile();
        if now_ms.is_finite() && now_ms > 0.0 {
            let changed = self.calc.clock_unix_ms() != Some(now_ms);
            self.last_now_ms = now_ms;
            self.calc.set_clock_unix_ms(now_ms);
            if changed
                && self
                    .calc
                    .has_volatile_formulas_excluding(&self.preserved_cached_volatiles)
            {
                self.flush_pending_loaded_spill_ghosts_for_volatiles();
                let report = self.calc.recalculate_dirty_excluding_volatiles(
                    &mut self.wb,
                    &[],
                    &self.preserved_cached_volatiles,
                );
                self.invalidate_rules_for_recalc(&[], &report.changed_cells);
                self.sync_spatials_if_dimensions_grew();
            }
        }
    }

    /// Returns the number of `<externalReference>` workbook links (`1..=N` valid `[n]` indices).
    #[must_use]
    pub fn external_link_count(&self) -> u32 {
        self.external_link_count
    }

    /// Returns the number of formula cells currently flagged as showing outdated/stale cached values
    /// (missing external workbook cache entries, unparseable/verbatim formulas, or downstream formulas
    /// depending on them).
    #[must_use]
    pub fn stale_external_formula_count(&self) -> u32 {
        self.calc
            .stale_cached_cell_count()
            .min(u32::MAX as usize) as u32
    }

    /// Returns and clears the latest cross-workbook paste notice JSON (`""` if none, or
    /// `{"code":"EXTERNAL_FORMULA_PASTED_AS_VALUES","count":N}`).
    pub fn take_last_paste_notice_json(&mut self) -> String {
        let Some((code, count)) = self.last_paste_notice.take() else {
            return String::new();
        };
        format!("{{\"code\":\"{code}\",\"count\":{count}}}")
    }

    /// Serializes worksheet `sheet_idx` to RFC 4180 CSV/TSV bytes (`delimiter`, optional `utf8_bom`).
    #[must_use]
    pub fn save_csv(&self, sheet_idx: u16, delimiter: u8, utf8_bom: bool) -> Vec<u8> {
        let sep = if delimiter == 0 { b',' } else { delimiter };
        let Some(sheet) = self.wb.sheets.get(sheet_idx as usize) else {
            return if utf8_bom {
                vec![0xEF, 0xBB, 0xBF]
            } else {
                Vec::new()
            };
        };
        write_csv_bytes(&self.wb, sheet.id, sep, utf8_bom)
    }

    /// Parses and commits user input (`=...` formula, `NumberCulture` number/percent, boolean,
    /// error literal, or leading-zero-preserving text) into `(sheet, row, col)`, records CRDT/Undo,
    /// and incrementally recalculates the dirty DAG subgraph.
    pub fn set_cell_input(
        &mut self,
        sheet: u16,
        row: u32,
        col: u32,
        input: &str,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_cell_input_native(sheet, row, col, input, now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Applies an RFC-quoted TSV grid starting at `(sheet, start_row, start_col)` inside a
    /// **single Undo transaction** followed by a **single DAG recalculation pass**.
    pub fn apply_batch_tsv(
        &mut self,
        sheet: u16,
        start_row: u32,
        start_col: u32,
        tsv: &str,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.apply_batch_tsv_native(sheet, start_row, start_col, tsv, now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Inserts `count` rows before visual index `at_row` on `sheet`, shifting `StableId` formula
    /// references, recording CRDT/Undo ops, recalculating affected formulas, and updating spatial indices.
    pub fn insert_rows(&mut self, sheet: u16, at_row: u32, count: u32, now_ms: f64) {
        if count == 0 || at_row > EXCEL_MAX_ROWS {
            return;
        }
        let Some(sheet_id) = self.sheet_id_at(sheet) else {
            return;
        };
        let Some((cur_rows, cur_cols)) = self
            .wb
            .sheet(sheet_id)
            .map(|s| (s.rows.len(), s.cols.len()))
        else {
            return;
        };
        let effective_rows = cur_rows.max(at_row);
        if (effective_rows as u64).saturating_add(count as u64) > EXCEL_MAX_ROWS as u64 {
            return;
        }
        let now_u64 = sanitize_now_ms(now_ms);
        self.update_calc_clock(now_ms);

        if at_row > cur_rows {
            let col_len = cur_cols.max(MIN_VIEWPORT_GRID_COLS);
            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                if store.ensure_grid_size(at_row, col_len).is_err() {
                    return;
                }
            }
        }

        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            self.collab.begin_transaction();
            if at_row > 0 {
                if let Some((prev_rid, prev_metric)) = self.wb.sheet(sheet_id).and_then(|s| {
                    let rid = s.rows.id_at(at_row - 1)?;
                    Some((rid, s.rows.metric_of(rid)))
                }) {
                    if self.collab.row_frackey(sheet_id, prev_rid).is_none() {
                        let _ = self.collab.try_apply_local_mutation(
                            &mut self.wb,
                            LocalMutation::SetRowMetric {
                                sheet: sheet_id,
                                row: prev_rid,
                                metric: prev_metric,
                            },
                            now_u64,
                        );
                    }
                }
            }
            let res = self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::InsertRows {
                    sheet: sheet_id,
                    at_visual_idx: at_row,
                    count,
                },
                now_u64,
            );
            self.collab.commit_transaction();
            self.collab.project_if_stale(&mut self.wb);
            if res.is_err() {
                self.reconcile_formulas_if_rematerialized();
                return;
            }
        }

        #[cfg(not(feature = "collab"))]
        {
            let _ = now_u64;
            let snap = self.capture_fallback_snapshot();
            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                if store.insert_rows_at(at_row, count, 0).is_err() {
                    return;
                }
            }
            self.fallback_undo.record(snap);
        }

        #[cfg(feature = "collab")]
        self.reconcile_formulas_from_collab(&[]);
        #[cfg(not(feature = "collab"))]
        self.resync_formulas_and_recalc(&[]);
        self.mark_verbatim_formulas_unshifted_for_axis_edit(sheet_id);
        self.rebuild_sheet_spatial(sheet as usize);
    }

    /// Deletes `count` rows starting at visual index `at_row` on `sheet`, shrinking formula ranges
    /// (or producing `#REF!` when entire referenced spans are deleted) and updating CRDT/Undo & spatials.
    pub fn delete_rows(&mut self, sheet: u16, at_row: u32, count: u32, now_ms: f64) {
        if count == 0 {
            return;
        }
        let Some(sheet_id) = self.sheet_id_at(sheet) else {
            return;
        };
        let rows_to_delete: Vec<RowId> = match self.wb.sheet(sheet_id) {
            Some(store) => {
                if at_row >= store.rows.len() {
                    return;
                }
                let end = at_row.saturating_add(count).min(store.rows.len());
                store.rows.as_slice()[at_row as usize..end as usize].to_vec()
            }
            None => return,
        };
        if rows_to_delete.is_empty() {
            return;
        }

        let now_u64 = sanitize_now_ms(now_ms);
        self.update_calc_clock(now_ms);

        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            self.collab.begin_transaction();
            if let Some(last_unreg_rid) = rows_to_delete
                .iter()
                .rev()
                .copied()
                .find(|&rid| self.collab.row_frackey(sheet_id, rid).is_none())
            {
                if let Some(metric) = self
                    .wb
                    .sheet(sheet_id)
                    .map(|s| s.rows.metric_of(last_unreg_rid))
                {
                    let _ = self.collab.try_apply_local_mutation(
                        &mut self.wb,
                        LocalMutation::SetRowMetric {
                            sheet: sheet_id,
                            row: last_unreg_rid,
                            metric,
                        },
                        now_u64,
                    );
                }
            }
            let res = self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::DeleteRows {
                    sheet: sheet_id,
                    rows: rows_to_delete,
                },
                now_u64,
            );
            if res.is_ok() {
                let cur_rows = self.wb.sheet(sheet_id).map_or(0, |s| s.rows.len());
                if cur_rows < MIN_VIEWPORT_GRID_ROWS {
                    let _ = self.collab.try_apply_local_mutation(
                        &mut self.wb,
                        LocalMutation::InsertRows {
                            sheet: sheet_id,
                            at_visual_idx: cur_rows,
                            count: MIN_VIEWPORT_GRID_ROWS - cur_rows,
                        },
                        now_u64,
                    );
                }
            }
            self.collab.commit_transaction();
            self.collab.project_if_stale(&mut self.wb);
            if res.is_err() {
                self.reconcile_formulas_if_rematerialized();
                return;
            }
            self.reconcile_formulas_from_collab(&[]);
        }

        #[cfg(not(feature = "collab"))]
        {
            let _ = now_u64;
            let _ = self.upgrade_bound_formulas_pending_tails();
            let snap = self.capture_fallback_snapshot();
            self.calc.on_before_remove_rows(
                &self.wb,
                sheet_id,
                at_row,
                rows_to_delete.len() as u32,
            );
            self.remove_formulas_on_deleted_rows(sheet_id, &rows_to_delete);
            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                for rid in rows_to_delete {
                    let _ = store.remove_row(rid);
                }
            }
            self.ensure_min_grid();
            self.fallback_undo.record(snap);
            self.resync_formulas_and_recalc(&[]);
        }

        self.mark_verbatim_formulas_unshifted_for_axis_edit(sheet_id);
        self.rebuild_sheet_spatial(sheet as usize);
    }

    /// Inserts `count` columns before visual index `at_col` on `sheet`.
    pub fn insert_cols(&mut self, sheet: u16, at_col: u32, count: u32, now_ms: f64) {
        if count == 0 || at_col > EXCEL_MAX_COLS {
            return;
        }
        let Some(sheet_id) = self.sheet_id_at(sheet) else {
            return;
        };
        let Some((cur_rows, cur_cols)) = self
            .wb
            .sheet(sheet_id)
            .map(|s| (s.rows.len(), s.cols.len()))
        else {
            return;
        };
        let effective_cols = cur_cols.max(at_col);
        if (effective_cols as u64).saturating_add(count as u64) > EXCEL_MAX_COLS as u64 {
            return;
        }
        let now_u64 = sanitize_now_ms(now_ms);
        self.update_calc_clock(now_ms);

        if at_col > cur_cols {
            let row_len = cur_rows.max(MIN_VIEWPORT_GRID_ROWS);
            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                if store.ensure_grid_size(row_len, at_col).is_err() {
                    return;
                }
            }
        }

        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            self.collab.begin_transaction();
            if at_col > 0 {
                if let Some((prev_cid, prev_metric)) = self.wb.sheet(sheet_id).and_then(|s| {
                    let cid = s.cols.id_at(at_col - 1)?;
                    Some((cid, s.cols.metric_of(cid)))
                }) {
                    if self.collab.col_frackey(sheet_id, prev_cid).is_none() {
                        let _ = self.collab.try_apply_local_mutation(
                            &mut self.wb,
                            LocalMutation::SetColMetric {
                                sheet: sheet_id,
                                col: prev_cid,
                                metric: prev_metric,
                            },
                            now_u64,
                        );
                    }
                }
            }
            let res = self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::InsertCols {
                    sheet: sheet_id,
                    at_visual_idx: at_col,
                    count,
                },
                now_u64,
            );
            self.collab.commit_transaction();
            self.collab.project_if_stale(&mut self.wb);
            if res.is_err() {
                self.reconcile_formulas_if_rematerialized();
                return;
            }
        }

        #[cfg(not(feature = "collab"))]
        {
            let _ = now_u64;
            let snap = self.capture_fallback_snapshot();
            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                if store.insert_cols_at(at_col, count, 0).is_err() {
                    return;
                }
            }
            self.fallback_undo.record(snap);
        }

        #[cfg(feature = "collab")]
        self.reconcile_formulas_from_collab(&[]);
        #[cfg(not(feature = "collab"))]
        self.resync_formulas_and_recalc(&[]);
        self.mark_verbatim_formulas_unshifted_for_axis_edit(sheet_id);
        self.rebuild_sheet_spatial(sheet as usize);
    }

    /// Deletes `count` columns starting at visual index `at_col` on `sheet`.
    pub fn delete_cols(&mut self, sheet: u16, at_col: u32, count: u32, now_ms: f64) {
        if count == 0 {
            return;
        }
        let Some(sheet_id) = self.sheet_id_at(sheet) else {
            return;
        };
        let cols_to_delete: Vec<ColId> = match self.wb.sheet(sheet_id) {
            Some(store) => {
                if at_col >= store.cols.len() {
                    return;
                }
                let end = at_col.saturating_add(count).min(store.cols.len());
                store.cols.as_slice()[at_col as usize..end as usize].to_vec()
            }
            None => return,
        };
        if cols_to_delete.is_empty() {
            return;
        }

        let now_u64 = sanitize_now_ms(now_ms);
        self.update_calc_clock(now_ms);

        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            self.collab.begin_transaction();
            if let Some(last_unreg_cid) = cols_to_delete
                .iter()
                .rev()
                .copied()
                .find(|&cid| self.collab.col_frackey(sheet_id, cid).is_none())
            {
                if let Some(metric) = self
                    .wb
                    .sheet(sheet_id)
                    .map(|s| s.cols.metric_of(last_unreg_cid))
                {
                    let _ = self.collab.try_apply_local_mutation(
                        &mut self.wb,
                        LocalMutation::SetColMetric {
                            sheet: sheet_id,
                            col: last_unreg_cid,
                            metric,
                        },
                        now_u64,
                    );
                }
            }
            let res = self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::DeleteCols {
                    sheet: sheet_id,
                    cols: cols_to_delete,
                },
                now_u64,
            );
            if res.is_ok() {
                let cur_cols = self.wb.sheet(sheet_id).map_or(0, |s| s.cols.len());
                if cur_cols < MIN_VIEWPORT_GRID_COLS {
                    let _ = self.collab.try_apply_local_mutation(
                        &mut self.wb,
                        LocalMutation::InsertCols {
                            sheet: sheet_id,
                            at_visual_idx: cur_cols,
                            count: MIN_VIEWPORT_GRID_COLS - cur_cols,
                        },
                        now_u64,
                    );
                }
            }
            self.collab.commit_transaction();
            self.collab.project_if_stale(&mut self.wb);
            if res.is_err() {
                self.reconcile_formulas_if_rematerialized();
                return;
            }
            self.reconcile_formulas_from_collab(&[]);
        }

        #[cfg(not(feature = "collab"))]
        {
            let _ = now_u64;
            let _ = self.upgrade_bound_formulas_pending_tails();
            let snap = self.capture_fallback_snapshot();
            self.calc.on_before_remove_cols(
                &self.wb,
                sheet_id,
                at_col,
                cols_to_delete.len() as u32,
            );
            self.remove_formulas_on_deleted_cols(sheet_id, &cols_to_delete);
            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                for cid in cols_to_delete {
                    let _ = store.remove_col(cid);
                }
            }
            self.ensure_min_grid();
            self.fallback_undo.record(snap);
            self.resync_formulas_and_recalc(&[]);
        }

        self.mark_verbatim_formulas_unshifted_for_axis_edit(sheet_id);
        self.rebuild_sheet_spatial(sheet as usize);
    }

    /// Updates active Light/Dark theme colors (`0xAARRGGBB`) and rebuilds the WCAG 4.5:1 `CellInkMap`.
    pub fn set_theme_tokens(
        &mut self,
        dark_mode: bool,
        cell_back: u32,
        cell_text: u32,
        grid_line: u32,
    ) {
        let next_theme = ThemeState {
            dark_mode,
            cell_back,
            cell_text,
            grid_line,
        };
        if self.theme != next_theme {
            self.theme = next_theme;
            let palette = next_theme.to_palette();
            self.ink_map = CellInkMap::from_palette(&palette);
            self.encoder.set_theme_palette(palette);
        }
    }

    /// Encodes a zero-copy Little-Endian `RSF1` v1 viewport render command buffer for `sheet`
    /// and returns the encoded byte length (read via `render_buffer_ptr()` in WASM linear memory).
    pub fn render_viewport(
        &mut self,
        sheet: u16,
        scroll_x: f64,
        scroll_y: f64,
        vw: f32,
        vh: f32,
        dpr: f32,
    ) -> usize {
        self.ensure_spatials_synced();

        let idx = sheet as usize;
        let Some(sheet_store) = self.wb.sheets.get(idx) else {
            let fallback_spatial = ViewportSpatialIndex::new();
            let mut input = RenderFrameInput::new(
                &self.wb,
                SheetId(u16::MAX),
                &fallback_spatial,
                scroll_x,
                scroll_y,
                vw,
                vh,
            );
            input.culture = &self.culture;
            input.dpr = if dpr.is_finite() && dpr > 0.0 { dpr } else { 1.0 };
            input.dark_mode_override = Some(self.theme.dark_mode);
            return self.encoder.encode_viewport_frame(&input).len();
        };

        let sheet_id = sheet_store.id;
        let spill_overlays = self.collect_sheet_spill_overlays(sheet_id);
        let peers = self.view.peer_overlays(sheet_id);
        let spatial = &self.spatials[idx];

        let mut input =
            RenderFrameInput::new(&self.wb, sheet_id, spatial, scroll_x, scroll_y, vw, vh);
        input.culture = &self.culture;
        input.dpr = if dpr.is_finite() && dpr > 0.0 { dpr } else { 1.0 };
        input.dark_mode_override = Some(self.theme.dark_mode);
        input.hide_gridlines = !sheet_store.show_gridlines;
        input.spills = &spill_overlays;
        self.view.fill_overlays(&mut input, &peers);
        let formulas = rules::CalcRuleFormulas {
            wb: &self.wb,
            calc: &self.calc,
            verbatim_formulas: &self.verbatim_formulas,
            verbatim_fid_to_coord: &self.verbatim_fid_to_coord,
        };
        input.rules = Some(RuleContext {
            formulas: &formulas,
            cache: &self.rule_cache,
            clock_unix_ms: self.calc.clock_unix_ms(),
            tz_offset_minutes: self.calc.timezone_offset_minutes(),
        });

        self.encoder.encode_viewport_frame(&input).len()
    }

    /// Returns the raw WASM linear-memory pointer to the most recently encoded `RSF1` frame buffer.
    #[must_use]
    pub fn render_buffer_ptr(&self) -> *const u8 {
        self.encoder.buffer_ptr()
    }

    /// Reverts the latest local transaction (preserving newer collaborator edits in CRDT mode),
    /// restoring cell values & formulas and recalculating the DAG.
    pub fn undo(&mut self, now_ms: f64) -> bool {
        self.update_calc_clock(now_ms);

        #[cfg(feature = "collab")]
        {
            if !self.collab_bootstrapped {
                return false;
            }
            if !self.collab.undo_manager().can_undo() {
                return false;
            }
            let now_u64 = sanitize_now_ms(now_ms);
            let oplog_before = self.collab.oplog_len();
            let dirty = self.collab.undo(&mut self.wb, now_u64);
            let changed = self.collab.oplog_len() > oplog_before || !dirty.is_empty();
            if changed {
                self.reconcile_formulas_from_collab(&dirty);
            }
            changed
        }

        #[cfg(not(feature = "collab"))]
        {
            let Some(prev) = self.fallback_undo.undo_stack.pop() else {
                return false;
            };
            let cur = self.capture_fallback_snapshot();
            self.fallback_undo.redo_stack.push(cur);
            self.restore_fallback_snapshot(prev);
            true
        }
    }

    /// Re-applies the latest undone local transaction, restoring values & formulas and recalculating the DAG.
    pub fn redo(&mut self, now_ms: f64) -> bool {
        self.update_calc_clock(now_ms);

        #[cfg(feature = "collab")]
        {
            if !self.collab_bootstrapped {
                return false;
            }
            if !self.collab.undo_manager().can_redo() {
                return false;
            }
            let now_u64 = sanitize_now_ms(now_ms);
            let oplog_before = self.collab.oplog_len();
            let dirty = self.collab.redo(&mut self.wb, now_u64);
            let changed = self.collab.oplog_len() > oplog_before || !dirty.is_empty();
            if changed {
                self.reconcile_formulas_from_collab(&dirty);
            }
            changed
        }

        #[cfg(not(feature = "collab"))]
        {
            let Some(next) = self.fallback_undo.redo_stack.pop() else {
                return false;
            };
            let cur = self.capture_fallback_snapshot();
            self.fallback_undo.undo_stack.push(cur);
            self.restore_fallback_snapshot(next);
            true
        }
    }

    /// Ordered list of worksheet names currently in the workbook.
    #[must_use]
    pub fn sheet_names(&self) -> Vec<String> {
        self.wb.sheets.iter().map(|s| s.name.clone()).collect()
    }

    /// Number of worksheets currently in the workbook.
    #[must_use]
    pub fn sheet_count(&self) -> u16 {
        self.wb.sheets.len().min(u16::MAX as usize) as u16
    }

    /// Name of worksheet at 0-based `sheet` index (`None` if out of range).
    #[must_use]
    pub fn sheet_name(&self, sheet: u16) -> Option<String> {
        self.wb.sheets.get(sheet as usize).map(|s| s.name.clone())
    }

    /// Appends a new worksheet (auto-generating a unique localized name when `name` is `None` or empty)
    /// and returns its 0-based sheet index.
    pub fn add_sheet(&mut self, name: Option<String>) -> u16 {
        let resolved_name = match name
            .as_deref()
            .map(str::trim)
            .filter(|s| !s.is_empty() && rspreadsheet_model::validate_sheet_name(s).is_ok())
        {
            Some(candidate) if self.wb.sheet_by_name(candidate).is_none() => candidate.to_string(),
            _ => self.generate_unique_sheet_name(),
        };

        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            self.collab.begin_transaction();
            let added = self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::AddSheet {
                    name: resolved_name.clone(),
                },
                0,
            );
            // Within an edit group `wb` would not show the new sheet yet.
            self.collab.project_if_stale(&mut self.wb);
            if added.is_ok() {
                if let Some(new_sheet_id) = self.wb.sheet_id_by_name(&resolved_name) {
                    let _ = self.collab.try_apply_local_mutation(
                        &mut self.wb,
                        LocalMutation::InsertRows {
                            sheet: new_sheet_id,
                            at_visual_idx: 0,
                            count: MIN_VIEWPORT_GRID_ROWS,
                        },
                        0,
                    );
                    let _ = self.collab.try_apply_local_mutation(
                        &mut self.wb,
                        LocalMutation::InsertCols {
                            sheet: new_sheet_id,
                            at_visual_idx: 0,
                            count: MIN_VIEWPORT_GRID_COLS,
                        },
                        0,
                    );
                }
            }
            self.collab.commit_transaction();
            self.collab.project_if_stale(&mut self.wb);
        }

        #[cfg(not(feature = "collab"))]
        {
            let snap = self.capture_fallback_snapshot();
            if let Ok(sid) = self.wb.add_sheet(resolved_name.clone()) {
                if let Some(store) = self.wb.sheet_mut(sid) {
                    let _ = store.ensure_grid_size(MIN_VIEWPORT_GRID_ROWS, MIN_VIEWPORT_GRID_COLS);
                }
                self.fallback_undo.record(snap);
            }
        }

        #[cfg(feature = "collab")]
        self.reconcile_formulas_from_collab(&[]);
        #[cfg(not(feature = "collab"))]
        self.resync_formulas_and_recalc(&[]);
        self.rebuild_all_spatials();

        self.wb
            .sheets
            .iter()
            .position(|s| rspreadsheet_model::excel_names_eq_ignore_case(&s.name, &resolved_name))
            .unwrap_or_else(|| self.wb.sheets.len().saturating_sub(1))
            .min(u16::MAX as usize) as u16
    }

    /// Renames worksheet at 0-based `sheet` index after validating Excel's 31-char & uniqueness rules.
    pub fn rename_sheet(&mut self, sheet: u16, new_name: &str) -> Result<(), JsValue> {
        self.rename_sheet_native(sheet, new_name)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Deletes worksheet at 0-based `sheet` index (refusing to delete the last visible worksheet).
    pub fn delete_sheet(&mut self, sheet: u16) -> bool {
        let Some(sheet_id) = self.sheet_id_at(sheet) else {
            return false;
        };
        let old_sheet_name = self
            .wb
            .sheet(sheet_id)
            .map(|s| s.name.clone())
            .unwrap_or_default();
        let visible_others = self
            .wb
            .sheets
            .iter()
            .filter(|s| s.id != sheet_id && s.visible == SheetVisibility::Visible)
            .count();
        if visible_others == 0 {
            return false;
        }

        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            if self
                .collab
                .try_apply_local_mutation(&mut self.wb, LocalMutation::RemoveSheet { sheet: sheet_id }, 0)
                .is_err()
            {
                return false;
            }
            self.reconcile_formulas_from_collab(&[]);
        }

        #[cfg(not(feature = "collab"))]
        {
            let snap = self.capture_fallback_snapshot();
            if self.wb.remove_sheet(sheet_id).is_err() {
                return false;
            }
            self.fallback_undo.record(snap);
            self.remove_formulas_on_deleted_sheet(sheet_id);
            self.resync_formulas_and_recalc(&[]);
        }

        self.mark_verbatim_formulas_unshifted_for_sheet_change(&old_sheet_name, sheet_id);
        self.filter_views.remove_sheet(sheet_id);
        self.view.sheet_view_flags.remove(&sheet_id);
        self.rebuild_all_spatials();
        true
    }

    /// Opens the workbook shared in a collaboration room. `delta` is everything the room holds (its
    /// answer to an empty state vector) and `peer_id` is the id the server gave this user.
    #[cfg(feature = "collab")]
    pub fn join_room(
        locale_id: &str,
        peer_id: u32,
        delta: &[u8],
        now_ms: f64,
    ) -> Result<WorkbookEngine, JsValue> {
        Self::join_room_native(locale_id, peer_id, delta, now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Encodes this replica's causal `StateVector` (`RSSV v1` compact binary format).
    #[cfg(feature = "collab")]
    #[must_use]
    pub fn collab_state_vector(&self) -> Vec<u8> {
        self.with_collab_readonly(CollabReplica::encode_state_vector)
    }

    /// Exports all CRDT operations unseen by `remote_sv` as an `RSOP v1` binary delta.
    #[cfg(feature = "collab")]
    pub fn collab_export_delta(&self, remote_sv: &[u8]) -> Result<Vec<u8>, JsValue> {
        self.collab_export_delta_native(remote_sv)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Exports what [`Self::collab_export_delta`] does in several deltas of up to `max_bytes`, to be
    /// sent in this order.
    #[cfg(feature = "collab")]
    pub fn collab_export_deltas(
        &self,
        remote_sv: &[u8],
        max_bytes: u32,
    ) -> Result<Vec<js_sys::Uint8Array>, JsValue> {
        let deltas = self
            .with_collab_readonly(|c| c.export_deltas_since(remote_sv, max_bytes as usize))
            .map_err(|err| JsValue::from_str(&err.to_string()))?;
        Ok(deltas.iter().map(|d| js_sys::Uint8Array::from(d.as_slice())).collect())
    }

    /// Atomically imports an `RSOP v1` binary delta, re-binds any incoming formulas, recalculates
    /// the DAG, rebuilds spatial indices, and returns the count of applied/dirty items.
    #[cfg(feature = "collab")]
    pub fn collab_import_delta(&mut self, delta: &[u8], now_ms: f64) -> Result<u32, JsValue> {
        self.collab_import_delta_native(delta, now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Active CRDT replica `peer_id` (`>= 1`).
    #[cfg(feature = "collab")]
    #[must_use]
    pub fn collab_peer_id(&self) -> u32 {
        self.collab.peer_id()
    }

    /// Reassigns this engine's CRDT `peer_id` (e.g. upon receiving `SERVER_WELCOME` from `rspreadsheet-server`)
    /// while preserving all current workbook & CRDT state.
    #[cfg(feature = "collab")]
    pub fn set_collab_peer_id(&mut self, peer_id: u32) {
        let safe_id = if peer_id == BOOTSTRAP_PEER_ID {
            alloc_distinct_peer_id()
        } else {
            peer_id
        };
        self.collab.disable_drift_limit();
        if let Some(cached) = self.lazy_collab_cache.get_mut().as_mut() {
            cached.disable_drift_limit();
        }
        if safe_id == self.collab.peer_id() {
            return;
        }
        if !self.collab_bootstrapped && self.lazy_collab_cache.get_mut().is_none() {
            self.collab = CollabReplica::new(safe_id).without_drift_limit();
            self.attached_epoch = self.collab.projection_epoch();
            self.attached_rule_epoch = self.collab.incremental_rule_epoch();
            return;
        }
        self.ensure_collab_bootstrapped();
        let saved_media = self.wb.media.clone();
        let saved_drawings: Vec<(SheetId, Vec<rspreadsheet_model::SheetDrawing>)> = self
            .wb
            .sheets
            .iter()
            .filter(|s| !s.drawings.is_empty())
            .map(|s| (s.id, s.drawings.clone()))
            .collect();
        let snap = self.collab.export_compacted_snapshot(&self.wb);
        let mut next_replica = CollabReplica::new(safe_id).without_drift_limit();
        if next_replica
            .import_compacted_snapshot(&mut self.wb, &snap)
            .is_ok()
        {
            if !saved_media.is_empty() || !saved_drawings.is_empty() {
                next_replica.restore_local_media_and_drawings(
                    &mut self.wb,
                    saved_media,
                    &saved_drawings,
                );
            }
            self.collab = next_replica;
            // Force full formula re-attachment & recalc because `import_compacted_snapshot`
            // rebuilt `self.wb` from scratch and initialized `next_replica.projection_epoch`
            // fresh (which could otherwise numerically collide with `self.attached_epoch`).
            self.attached_epoch = self.collab.projection_epoch().wrapping_sub(1);
            self.reconcile_formulas_from_collab(&[]);
        }
    }

    /// Returns the formatted display string of cell `(sheet, row, col)` according to its Excel SSF
    /// format and the active `NumberCulture` (`"vi-VN"` or `"en-US"`).
    #[must_use]
    pub fn get_cell_display(&self, sheet: u16, row: u32, col: u32) -> String {
        let Some(sheet_store) = self.wb.sheets.get(sheet as usize) else {
            return String::new();
        };
        let Some((rid, cid)) = sheet_store.cell_ids_at(row, col) else {
            return String::new();
        };
        self.display_text(&sheet_store.get_cell(rid, cid), sheet_store.get_extra(rid, cid))
    }

    /// Returns the localized formula string (with leading `'='`) bound to `(sheet, row, col)`,
    /// or `None` if the cell is not a formula anchor.
    #[must_use]
    pub fn get_cell_formula(&self, sheet: u16, row: u32, col: u32) -> Option<String> {
        let sheet_store = self.wb.sheets.get(sheet as usize)?;
        let (rid, cid) = sheet_store.cell_ids_at(row, col)?;
        let coord = CellCoord::new(sheet_store.id, rid, cid);
        if let Some(vrec) = self.verbatim_formulas.get(&coord) {
            return Some(vrec.display_formula.clone());
        }
        let fid = sheet_store.get_formula(rid, cid)?;
        if fid.0 >= VERBATIM_FORMULA_ID_BASE {
            return None;
        }
        let formatted = self
            .calc
            .format_formula(&self.wb, fid, FormulaDialect::DisplayLocale);
        if formatted.is_empty() {
            None
        } else {
            Some(formatted)
        }
    }

    /// Switches the active `NumberCulture` (`"vi-VN"` or `"en-US"`) for number input, SSF display,
    /// and formula formatting.
    pub fn set_locale(&mut self, locale_id: &str) {
        let trimmed = locale_id.trim();
        if !trimmed.is_empty() {
            self.locale_id = trimmed.to_string();
        }
        self.culture = culture_for_locale_id(&self.locale_id);
        self.calc.set_culture(self.culture);
    }

    /// Returns the active locale identifier (`"vi-VN"`, `"en-US"`, etc.).
    #[must_use]
    pub fn get_locale(&self) -> String {
        self.locale_id.clone()
    }

    /// Forces a full recalculation of all registered formulas in the workbook and returns the
    /// number of evaluated formula cells.
    pub fn recalculate(&mut self) -> u32 {
        self.preserved_cached_volatiles.clear();
        self.rule_cache = RuleCache::default();
        self.flush_pending_loaded_spill_ghosts(None);
        let report = self.calc.recalculate_all(&mut self.wb);
        self.has_uncached_formulas = false;
        #[cfg(not(feature = "collab"))]
        let _ = self.upgrade_bound_formulas_pending_tails();
        self.sync_spatials_if_dimensions_grew();
        report.evaluated_count.min(u32::MAX as usize) as u32
    }

    /// Total number of built-in Excel & Excel 365 functions supported by `rspreadsheet-calc` (`313`).
    #[must_use]
    pub fn supported_function_count() -> u32 {
        builtin_function_count() as u32
    }
}

/* ============================================================================
 * Pure-Rust Native API & Synchronization Internals (0 JsValue panics on native targets)
 * ============================================================================ */

impl WorkbookEngine {
    /// Pure-Rust native equivalent of [`Self::load_bytes`].
    pub fn load_bytes_native(
        bytes: &[u8],
        recalculate: bool,
    ) -> Result<WorkbookEngine, WasmEngineError> {
        if bytes.is_empty() {
            return Err(WasmEngineError::EmptyInput);
        }
        if bytes.len() > MAX_WASM_INPUT_BYTES {
            return Err(WasmEngineError::InputTooLarge {
                size: bytes.len(),
                max: MAX_WASM_INPUT_BYTES,
            });
        }

        match detect_format_magic(bytes) {
            SpreadsheetFileFormat::Xls => Err(WasmEngineError::LegacyXlsDetected),
            SpreadsheetFileFormat::Xlsx => Self::load_xlsx_internal(bytes, recalculate),
            SpreadsheetFileFormat::Csv => Self::load_csv_internal(bytes),
        }
    }

    fn load_xlsx_internal(
        bytes: &[u8],
        recalculate: bool,
    ) -> Result<WorkbookEngine, WasmEngineError> {
        let opts = LoadOptions {
            recalculate_on_load: recalculate,
            ..LoadOptions::default()
        };
        let (wb, deferred_formulas) = read_xlsx_bytes(bytes, &opts)?;
        Self::finalize_loaded_xlsx(wb, deferred_formulas, recalculate)
    }

    fn finalize_loaded_xlsx(
        mut wb: Workbook,
        deferred_formulas: Vec<DeferredFormula>,
        recalculate: bool,
    ) -> Result<WorkbookEngine, WasmEngineError> {
        // Capture per-sheet view flags (`showGridLines`, `showFormulas`) before CRDT bootstrap
        // rematerialization so they survive edits, undo, and `.xlsx` export.
        let mut loaded_view_flags: HashMap<SheetId, (bool, bool)> = HashMap::new();
        for sh in &wb.sheets {
            if !sh.show_gridlines || sh.show_formulas {
                loaded_view_flags.insert(sh.id, (sh.show_gridlines, sh.show_formulas));
            }
        }
        // Capture `cellXfs[0]` (`Normal`) style BEFORE CRDT bootstrap/rematerialization can
        // re-index `wb.styles` and invalidate `xf0StyleId`.
        let xf0_style = extract_xf0_style(&wb);
        ui::fit_rows_to_fonts(&mut wb);
        for sheet in &mut wb.sheets {
            let r = sheet.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
            let c = sheet.cols.len().max(MIN_VIEWPORT_GRID_COLS);
            let _ = sheet.ensure_grid_size(r, c);
        }

        let locale_id = "vi-VN".to_string();
        let culture = NumberCulture::VI_VN_PINNED;
        let external_link_count = extract_external_link_count(&wb);
        let ext_cache = parse_external_link_cache(&wb);
        let external_link_resolver: Option<Arc<dyn SheetReferenceResolver>> =
            if ext_cache.is_empty() {
                None
            } else {
                Some(Arc::new(CachedExternalResolver(ext_cache)))
            };
        let mut calc = CalcGraph::with_culture(culture);
        calc.set_sheet_resolver(external_link_resolver.clone());
        let mut bound_formulas = HashMap::with_capacity(deferred_formulas.len());
        let mut verbatim_formulas: HashMap<CellCoord, VerbatimFormulaRecord> = HashMap::new();
        let mut verbatim_fid_to_coord: HashMap<FormulaId, CellCoord> = HashMap::new();
        let mut next_verbatim_fid: u32 = VERBATIM_FORMULA_ID_BASE;
        let mut formula_seeds = Vec::with_capacity(deferred_formulas.len());
        let formula_coord_set: HashSet<CellCoord> =
            deferred_formulas.iter().map(|df| df.coord).collect();

        // Clear every temporary reader `FormulaId(0..N)` from `SheetStore`
        // BEFORE binding into `CalcGraph` so an unparseable formula can NEVER retain a temporary
        // reader `FormulaId` that collides with a real `CalcGraph` `FormulaId(1..)`!
        for df in &deferred_formulas {
            if let Some(sheet) = wb.sheet_mut(df.coord.sheet) {
                sheet.set_formula(df.coord.row, df.coord.col, None);
            }
        }

        // Collect non-anchor cells inside OpenXML `<f t="array" ref="...">` spill rectangles ONLY
        // for formulas that bind into `CalcGraph` AND whose dependencies are fully recalculable
        // locally/from cache. Unparseable verbatim array formulas and uncached-external array
        // formulas retain their non-anchor cached `<v>` results untouched!
        let mut loaded_spill_ghosts: HashSet<CellCoord> = HashSet::new();
        let mut loaded_spill_owners: HashMap<CellCoord, CellCoord> = HashMap::new();

        for df in &deferred_formulas {
            let cell_tuple = (df.coord.sheet, df.coord.row, df.coord.col);
            if let Ok(mut fid) = calc.parse_and_bind(&wb, cell_tuple, &df.formula) {
                let expansions = calc
                    .ast_of(fid)
                    .map(|ast| collect_pending_tail_grid_expansion(&wb, df.coord.sheet, ast))
                    .unwrap_or_default();
                if !expansions.is_empty() {
                    for (sid, need_r, need_c) in expansions {
                        if let Some(st) = wb.sheet_mut(sid) {
                            let r = st.rows.len().max(need_r);
                            let c = st.cols.len().max(need_c);
                            let _ = st.ensure_grid_size(r, c);
                        }
                    }
                    if let Ok(rebound_fid) = calc.parse_and_bind(&wb, cell_tuple, &df.formula) {
                        fid = rebound_fid;
                    }
                }
                let can_recompute_spill = calc.ast_of(fid).is_some_and(|ast| {
                    !calc.ast_has_uncached_or_unparseable_dep(&wb, df.coord.sheet, ast)
                });
                if can_recompute_spill {
                    if let Some(rect) = df.array_ref {
                        if !rect.is_single_cell() {
                            if let Some(sheet) = wb.sheet(df.coord.sheet) {
                                for vr in rect.top_row..=rect.bottom_row {
                                    for vc in rect.left_col..=rect.right_col {
                                        if let Some((rid, cid)) = sheet.cell_ids_at(vr, vc) {
                                            let c = CellCoord::new(df.coord.sheet, rid, cid);
                                            if c != df.coord && !formula_coord_set.contains(&c) {
                                                loaded_spill_ghosts.insert(c);
                                                loaded_spill_owners.insert(c, df.coord);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                if let Some(sheet) = wb.sheet_mut(df.coord.sheet) {
                    sheet.set_formula(df.coord.row, df.coord.col, Some(fid));
                }
                #[cfg(feature = "collab")]
                let anchored_ast = calc
                    .ast_of(fid)
                    .map(|ast| detach_ast_for_collab(&wb, ast))
                    .unwrap_or(ExprAst::OmittedArg);
                #[cfg(not(feature = "collab"))]
                let anchored_ast = calc
                    .ast_of(fid)
                    .map(|ast| detach_ast_strings(&wb, ast))
                    .unwrap_or(ExprAst::OmittedArg);
                let collab_src = encode_anchored_formula(&wb, &anchored_ast);
                let installed_a1 =
                    Self::canonical_formula_from_calc(&calc, &wb, df.coord.sheet, fid)
                        .unwrap_or_else(|| format!("={}", df.formula));
                bound_formulas.insert(
                    df.coord,
                    BoundFormulaRecord {
                        fid,
                        collab_src,
                        anchored_ast,
                        installed_a1,
                        is_cse_array: !df.is_dynamic_array && df.array_ref.is_some(),
                        loaded_is_dynamic_array: df.is_dynamic_array,
                        loaded_array_ref: df.array_ref,
                    },
                );
                formula_seeds.push(cell_tuple);
            } else {
                // Preserve unparseable formula verbatim under a disjoint high-bit `FormulaId`,
                // keeping its cached `<v>` (`Number`/`Text`/`Bool`/`Error`) completely untouched.
                let trimmed = df.formula.trim();
                let xml_formula = trimmed.strip_prefix('=').unwrap_or(trimmed).to_string();
                if !xml_formula.is_empty() {
                    let vfid = FormulaId(next_verbatim_fid);
                    next_verbatim_fid = next_verbatim_fid.saturating_add(1);
                    let display_formula = format!("={xml_formula}");
                    let is_cse_array = !df.is_dynamic_array && df.array_ref.is_some();
                    if let Some(sheet) = wb.sheet_mut(df.coord.sheet) {
                        sheet.set_formula(df.coord.row, df.coord.col, Some(vfid));
                    }
                    verbatim_fid_to_coord.insert(vfid, df.coord);
                    verbatim_formulas.insert(
                        df.coord,
                        VerbatimFormulaRecord {
                            fid: vfid,
                            xml_formula,
                            display_formula,
                            is_dynamic_array: df.is_dynamic_array,
                            is_cse_array,
                            array_ref: df.array_ref,
                            unshifted: false,
                        },
                    );
                }
            }
        }

        ui::mark_rows_hidden_by_hand(&mut wb, &culture);

        // Defer the `O(cells)` CRDT replica bootstrap whenever there are no cached dynamic-array
        // spill ghosts that require stripping before CRDT seeding — saving >700 MiB WASM linear
        // memory and >2 minutes on 20M-cell workbooks while staying 100% transparent on first edit!
        #[cfg(feature = "collab")]
        let deferred_formula_coords: Vec<CellCoord> =
            deferred_formulas.iter().map(|df| df.coord).collect();
        #[cfg(feature = "collab")]
        let eager_collab = !loaded_spill_ghosts.is_empty();

        let mut saved_ghost_values: Vec<(CellCoord, CellValue)> =
            Vec::with_capacity(loaded_spill_ghosts.len());
        #[cfg(feature = "collab")]
        let (collab, collab_bootstrapped, pending_bootstrap_formula_coords) = if eager_collab {
            for &g in &loaded_spill_ghosts {
                if let Some(sheet) = wb.sheet_mut(g.sheet) {
                    let prev = sheet.get_value(g.row, g.col);
                    if !prev.is_empty() {
                        saved_ghost_values.push((g, prev));
                        sheet.set_value(g.row, g.col, CellValue::Empty);
                    }
                }
            }
            let c = Self::build_collab_replica_from_wb(
                &wb,
                alloc_distinct_peer_id(),
                &deferred_formula_coords,
                &bound_formulas,
                &verbatim_formulas,
                xf0_style.as_ref(),
            )?;
            (c, true, Vec::new())
        } else {
            (
                CollabReplica::new(alloc_distinct_peer_id()),
                false,
                deferred_formula_coords,
            )
        };
        #[cfg(not(feature = "collab"))]
        for &g in &loaded_spill_ghosts {
            if let Some(sheet) = wb.sheet_mut(g.sheet) {
                let prev = sheet.get_value(g.row, g.col);
                if !prev.is_empty() {
                    saved_ghost_values.push((g, prev));
                    sheet.set_value(g.row, g.col, CellValue::Empty);
                }
            }
        }

        // Re-attach `FormulaId`s (both `CalcGraph` and high-bit verbatim handles) and either
        // recalculate immediately or restore cached `<v>` spill ghosts.
        for (&coord, rec) in &bound_formulas {
            if let Some(sheet) = wb.sheet_mut(coord.sheet) {
                sheet.set_formula(coord.row, coord.col, Some(rec.fid));
            }
        }
        for (&coord, vrec) in &verbatim_formulas {
            if let Some(sheet) = wb.sheet_mut(coord.sheet) {
                sheet.set_formula(coord.row, coord.col, Some(vrec.fid));
            }
            calc.set_opaque_cached_cell(coord, true);
        }
        for sheet in &mut wb.sheets {
            let r = sheet.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
            let c = sheet.cols.len().max(MIN_VIEWPORT_GRID_COLS);
            let _ = sheet.ensure_grid_size(r, c);
            if let Some(&(show_gridlines, show_formulas)) = loaded_view_flags.get(&sheet.id) {
                sheet.show_gridlines = show_gridlines;
                sheet.show_formulas = show_formulas;
            }
        }

        // Files written by libraries often carry formulas without results; showing them blank would
        // look like data loss, so compute them even when the caller asked for the saved values.
        let recalculate_requested = recalculate;
        let preserved_cached_volatiles: HashSet<CellCoord> = if recalculate_requested {
            HashSet::new()
        } else {
            deferred_formulas
                .iter()
                .filter(|df| !df.needs_recalc && calc.is_volatile_coord(df.coord))
                .map(|df| df.coord)
                .collect()
        };
        let any_uncached_on_load = deferred_formulas.iter().any(|f| f.needs_recalc);
        let should_eval_on_load = recalculate_requested || any_uncached_on_load;
        let (
            pending_loaded_spill_ghosts,
            pending_loaded_spill_owners,
            has_uncached_formulas,
        ) = if should_eval_on_load && !formula_seeds.is_empty() {
            let (pending_ghosts, pending_owners) = if recalculate_requested {
                let _ = calc.recalculate_dirty(&mut wb, &formula_seeds);
                (HashSet::new(), HashMap::new())
            } else {
                let mut uncached_seeds = Vec::new();
                for df in &deferred_formulas {
                    if df.needs_recalc {
                        if bound_formulas.contains_key(&df.coord) {
                            uncached_seeds.push((df.coord.sheet, df.coord.row, df.coord.col));
                        }
                    } else if bound_formulas.contains_key(&df.coord) {
                        calc.mark_loaded_formula_cached(df.coord);
                    }
                }
                let _ = calc.recalculate_dirty_excluding_volatiles(
                    &mut wb,
                    &uncached_seeds,
                    &preserved_cached_volatiles,
                );
                let mut kept_ghosts = HashSet::new();
                let mut kept_owners = HashMap::new();
                for (g, val) in saved_ghost_values {
                    if calc.is_spill_ghost((g.sheet, g.row, g.col)).is_none() {
                        if let Some(sheet) = wb.sheet_mut(g.sheet) {
                            if sheet.get_value(g.row, g.col).is_empty() {
                                sheet.set_value(g.row, g.col, val);
                                kept_ghosts.insert(g);
                                if let Some(&owner) = loaded_spill_owners.get(&g) {
                                    kept_owners.insert(g, owner);
                                }
                            }
                        }
                    }
                }
                (kept_ghosts, kept_owners)
            };
            // Any formula with `needs_recalc` that failed to bind wasn't evaluated.
            let still_uncached = deferred_formulas
                .iter()
                .any(|f| f.needs_recalc && !bound_formulas.contains_key(&f.coord));
            (pending_ghosts, pending_owners, still_uncached)
        } else {
            for (g, val) in saved_ghost_values {
                if let Some(sheet) = wb.sheet_mut(g.sheet) {
                    sheet.set_value(g.row, g.col, val);
                }
            }
            (loaded_spill_ghosts, loaded_spill_owners, any_uncached_on_load)
        };

        let theme = ThemeState::default();
        let palette = theme.to_palette();
        let ink_map = CellInkMap::from_palette(&palette);
        let encoder = FrameEncoder::with_palette(palette);
        // Saved results stay until a row is hidden or shown.
        let _ = calc.take_hidden_row_readers(&wb);
        calc.refresh_stale_downstream_cells(&wb);
        let spatials = wb.sheets.iter().map(ViewportSpatialIndex::from_sheet).collect();
        let spatial_stamps = Self::capture_spatial_stamps(&wb);
        let formula_axis_stamps = Self::capture_formula_axis_stamps(&wb);
        #[cfg(feature = "collab")]
        let attached_epoch = collab.projection_epoch();
        #[cfg(feature = "collab")]
        let attached_rule_epoch = collab.incremental_rule_epoch();

        let mut view = ui::ViewState::default();
        view.sheet_view_flags = loaded_view_flags;

        Ok(Self {
            wb,
            calc,
            encoder,
            spatials,
            spatial_stamps,
            formula_axis_stamps,
            ink_map,
            rule_cache: RuleCache::default(),
            theme,
            culture,
            locale_id,
            view,
            filter_views: smart_data::LocalFilterViewsState::default(),
            last_now_ms: 0.0,
            clip: None,
            js_callbacks: custom_functions::CallbackHandles::default(),
            bound_formulas,
            verbatim_formulas,
            verbatim_fid_to_coord,
            next_verbatim_fid,
            unshifted_warning_dismissed: false,
            external_link_count,
            external_link_resolver,
            last_paste_notice: None,
            retired_formula_remap: HashMap::new(),
            pending_loaded_spill_ghosts,
            pending_loaded_spill_owners,
            xf0_style,
            has_uncached_formulas,
            preserved_cached_volatiles,
            #[cfg(feature = "collab")]
            collab,
            #[cfg(feature = "collab")]
            collab_bootstrapped,
            #[cfg(feature = "collab")]
            pending_bootstrap_formula_coords,
            #[cfg(feature = "collab")]
            lazy_collab_cache: RefCell::new(None),
            #[cfg(feature = "collab")]
            attached_epoch,
            #[cfg(feature = "collab")]
            attached_rule_epoch,
            #[cfg(not(feature = "collab"))]
            fallback_undo: FallbackUndoStack::default(),
        })
    }

    fn load_csv_internal(bytes: &[u8]) -> Result<WorkbookEngine, WasmEngineError> {
        let opts = LoadOptions::default();
        let mut wb = read_csv_streaming(bytes, &opts)?;
        for sheet in &mut wb.sheets {
            let r = sheet.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
            let c = sheet.cols.len().max(MIN_VIEWPORT_GRID_COLS);
            let _ = sheet.ensure_grid_size(r, c);
        }

        let locale_id = "vi-VN".to_string();
        let culture = NumberCulture::VI_VN_PINNED;
        let calc = CalcGraph::with_culture(culture);

        #[cfg(feature = "collab")]
        let collab = CollabReplica::new(alloc_distinct_peer_id());
        #[cfg(feature = "collab")]
        let attached_epoch = collab.projection_epoch();
        #[cfg(feature = "collab")]
        let attached_rule_epoch = collab.incremental_rule_epoch();

        let theme = ThemeState::default();
        let palette = theme.to_palette();
        let ink_map = CellInkMap::from_palette(&palette);
        let encoder = FrameEncoder::with_palette(palette);
        let spatials = wb.sheets.iter().map(ViewportSpatialIndex::from_sheet).collect();
        let spatial_stamps = Self::capture_spatial_stamps(&wb);
        let formula_axis_stamps = Self::capture_formula_axis_stamps(&wb);

        Ok(Self {
            wb,
            calc,
            encoder,
            spatials,
            spatial_stamps,
            formula_axis_stamps,
            ink_map,
            rule_cache: RuleCache::default(),
            theme,
            culture,
            locale_id,
            view: ui::ViewState::default(),
            filter_views: smart_data::LocalFilterViewsState::default(),
            last_now_ms: 0.0,
            clip: None,
            js_callbacks: custom_functions::CallbackHandles::default(),
            bound_formulas: HashMap::new(),
            verbatim_formulas: HashMap::new(),
            verbatim_fid_to_coord: HashMap::new(),
            next_verbatim_fid: VERBATIM_FORMULA_ID_BASE,
            unshifted_warning_dismissed: false,
            external_link_count: 0,
            external_link_resolver: None,
            last_paste_notice: None,
            retired_formula_remap: HashMap::new(),
            pending_loaded_spill_ghosts: HashSet::new(),
            pending_loaded_spill_owners: HashMap::new(),
            xf0_style: None,
            has_uncached_formulas: false,
            preserved_cached_volatiles: HashSet::new(),
            #[cfg(feature = "collab")]
            collab,
            #[cfg(feature = "collab")]
            collab_bootstrapped: false,
            #[cfg(feature = "collab")]
            pending_bootstrap_formula_coords: Vec::new(),
            #[cfg(feature = "collab")]
            lazy_collab_cache: RefCell::new(None),
            #[cfg(feature = "collab")]
            attached_epoch,
            #[cfg(feature = "collab")]
            attached_rule_epoch,
            #[cfg(not(feature = "collab"))]
            fallback_undo: FallbackUndoStack::default(),
        })
    }

    #[cfg(feature = "collab")]
    fn build_collab_replica_from_wb(
        wb: &Workbook,
        peer_id: u32,
        formula_coords: &[CellCoord],
        bound_formulas: &HashMap<CellCoord, BoundFormulaRecord>,
        verbatim_formulas: &HashMap<CellCoord, VerbatimFormulaRecord>,
        xf0_style: Option<&CellStyle>,
    ) -> Result<CollabReplica, WasmEngineError> {
        let mut collab = CollabReplica::new(peer_id);
        collab.bootstrap_from_workbook(wb, 0);

        let custom_xf0 = xf0_style.filter(|st| **st != CellStyle::default());
        if !formula_coords.is_empty() || custom_xf0.is_some() {
            // Deterministically seed formula strings (both StableId-bound and verbatim unparseable
            // formulas along with their cached `<v>`) and custom workbook default style (`xf[0]`)
            // in O(N) under `BOOTSTRAP_PEER_ID = 0` at `Hlc::new(1, 1, BOOTSTRAP_PEER_ID)`
            // (> `Hlc::BOOTSTRAP`) with 0 `Workbook::clone()` and 0 local `PeerUndoManager` entries!
            let sv = StateVector::decode(&collab.encode_state_vector())?;
            let mut boot_seq = sv.max_seq_for_peer(BOOTSTRAP_PEER_ID);
            let seed_hlc = Hlc::new(1, 1, BOOTSTRAP_PEER_ID);
            let mut seed_ops =
                Vec::with_capacity(formula_coords.len() + usize::from(custom_xf0.is_some()));

            if let Some(st) = custom_xf0 {
                boot_seq = boot_seq.saturating_add(1);
                seed_ops.push(CrdtOp {
                    id: OpId::new(BOOTSTRAP_PEER_ID, boot_seq),
                    hlc: seed_hlc,
                    payload: OpPayload::SetDefaultStyle {
                        style: Some(st.clone()),
                    },
                });
            }

            for &coord in formula_coords {
                let (formula_src, is_cse_array) = if let Some(rec) = bound_formulas.get(&coord) {
                    (rec.collab_src.clone(), rec.is_cse_array)
                } else if let Some(vrec) = verbatim_formulas.get(&coord) {
                    (
                        rspreadsheet_model::formula_refs::encode_crdt_array_formula_meta(
                            &vrec.display_formula,
                            vrec.is_dynamic_array,
                            vrec.array_ref,
                        ),
                        vrec.is_cse_array,
                    )
                } else {
                    continue;
                };
                let cached_val = wb
                    .sheet(coord.sheet)
                    .map(|s| s.get_value(coord.row, coord.col))
                    .unwrap_or(CellValue::Empty);
                let crdt_val = CrdtValue::from_model(&cached_val, wb);
                boot_seq = boot_seq.saturating_add(1);
                seed_ops.push(CrdtOp {
                    id: OpId::new(BOOTSTRAP_PEER_ID, boot_seq),
                    hlc: seed_hlc,
                    payload: OpPayload::SetCellContent {
                        coord,
                        content: CellContent {
                            value: crdt_val,
                            formula: Some(formula_src),
                            is_cse_array,
                        },
                    },
                });
            }

            if !seed_ops.is_empty() {
                collab.seed_bootstrap_formula_ops(seed_ops, 1)?;
            }
        }

        Ok(collab)
    }

    #[cfg(feature = "collab")]
    pub(crate) fn ensure_collab_bootstrapped(&mut self) {
        if self.collab_bootstrapped {
            return;
        }
        let cached = self.lazy_collab_cache.get_mut().take();
        let peer_id = self.collab.peer_id();
        let unbounded_drift = self.collab.max_drift_ms() == u64::MAX;
        let mut built = match cached {
            Some(c) => c,
            None => Self::build_collab_replica_from_wb(
                &self.wb,
                peer_id,
                &self.pending_bootstrap_formula_coords,
                &self.bound_formulas,
                &self.verbatim_formulas,
                self.xf0_style.as_ref(),
            )
            .unwrap_or_else(|_| {
                let mut fallback = CollabReplica::new(peer_id);
                fallback.bootstrap_from_workbook(&self.wb, 0);
                fallback
            }),
        };
        if unbounded_drift {
            built = built.without_drift_limit();
        }
        self.collab = built;
        self.pending_bootstrap_formula_coords.clear();
        self.attached_epoch = self.collab.projection_epoch();
        self.attached_rule_epoch = self.collab.incremental_rule_epoch();
        self.collab_bootstrapped = true;
    }

    #[cfg(feature = "collab")]
    pub(crate) fn with_collab_readonly<R>(&self, f: impl FnOnce(&CollabReplica) -> R) -> R {
        if self.collab_bootstrapped {
            return f(&self.collab);
        }
        let mut slot = self.lazy_collab_cache.borrow_mut();
        if slot.is_none() {
            let peer_id = self.collab.peer_id();
            let unbounded_drift = self.collab.max_drift_ms() == u64::MAX;
            let mut built = Self::build_collab_replica_from_wb(
                &self.wb,
                peer_id,
                &self.pending_bootstrap_formula_coords,
                &self.bound_formulas,
                &self.verbatim_formulas,
                self.xf0_style.as_ref(),
            )
            .unwrap_or_else(|_| {
                let mut fallback = CollabReplica::new(peer_id);
                fallback.bootstrap_from_workbook(&self.wb, 0);
                fallback
            });
            if unbounded_drift {
                built = built.without_drift_limit();
            }
            *slot = Some(built);
        }
        match slot.as_ref() {
            Some(replica) => f(replica),
            None => f(&self.collab),
        }
    }

    /// Pure-Rust native equivalent of [`Self::unsupported_content_json`].
    #[must_use]
    pub fn unsupported_content_native(&self) -> UnsupportedContentReport {
        let mut rep = extract_unsupported_content(&self.wb);
        if !self.unshifted_warning_dismissed {
            let mut per_sheet: HashMap<SheetId, u32> = HashMap::new();
            for (coord, vrec) in &self.verbatim_formulas {
                if vrec.unshifted {
                    *per_sheet.entry(coord.sheet).or_insert(0) += 1;
                }
            }
            for sh in &self.wb.sheets {
                if let Some(&cnt) = per_sheet.get(&sh.id) {
                    rep.record_unshifted_formulas(&sh.name, cnt);
                }
            }
        }
        rep
    }

    /// Pure-Rust native equivalent of [`Self::save_xlsx`].
    pub fn save_xlsx_native(&self) -> Result<Vec<u8>, WasmEngineError> {
        let adapter = CalcFormulaExportAdapter {
            wb: &self.wb,
            calc: &self.calc,
            bound_formulas: &self.bound_formulas,
            verbatim_formulas: &self.verbatim_formulas,
        };
        let bytes = write_xlsx_bytes_with_xf0(&self.wb, &adapter, self.xf0_style.as_ref())?;
        Ok(bytes)
    }

    /// Pure-Rust native equivalent of [`Self::set_cell_input`].
    pub fn set_cell_input_native(
        &mut self,
        sheet: u16,
        row: u32,
        col: u32,
        input: &str,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
            return Err(WasmEngineError::CellOutOfBounds { row, col });
        }

        self.update_calc_clock(now_ms);
        let now_u64 = sanitize_now_ms(now_ms);


        #[cfg(not(feature = "collab"))]
        let pre_snap = self.capture_fallback_snapshot();

        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            self.collab.begin_transaction();
        }

        let result = self.apply_single_cell_edit(sheet_id, row, col, input, now_u64, false);

        #[cfg(feature = "collab")]
        self.collab.commit_transaction();

        let coord = match result {
            Ok(c) => c,
            Err(err) => {
                #[cfg(feature = "collab")]
                self.reconcile_formulas_if_rematerialized();
                self.sync_spatials_if_dimensions_grew();
                return Err(err);
            }
        };

        #[cfg(not(feature = "collab"))]
        self.fallback_undo.record(pre_snap);

        self.resync_formulas_and_recalc(&[(coord.sheet, coord.row, coord.col)]);
        self.sync_spatials_if_dimensions_grew();
        Ok(())
    }

    /// Pure-Rust native equivalent of [`Self::apply_batch_tsv`].
    pub fn apply_batch_tsv_native(
        &mut self,
        sheet: u16,
        start_row: u32,
        start_col: u32,
        tsv: &str,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        if start_row >= EXCEL_MAX_ROWS || start_col >= EXCEL_MAX_COLS {
            return Err(WasmEngineError::CellOutOfBounds {
                row: start_row,
                col: start_col,
            });
        }

        let rows = parse_tsv_rows(tsv);
        if rows.is_empty() {
            return Ok(());
        }

        // Pre-validate external workbook links across the entire batch BEFORE mutating grid
        // dimensions, `Workbook`, or `CollabReplica` so rejected batches are 100% atomic.
        for (r_off, cols) in rows.iter().enumerate() {
            let Some(target_row) = (r_off as u32).checked_add(start_row) else {
                break;
            };
            if target_row >= EXCEL_MAX_ROWS {
                break;
            }
            for (c_off, cell_str) in cols.iter().enumerate() {
                let Some(target_col) = (c_off as u32).checked_add(start_col) else {
                    break;
                };
                if target_col >= EXCEL_MAX_COLS {
                    break;
                }
                let is_text_cell = self
                    .wb
                    .sheet(sheet_id)
                    .and_then(|s| s.cell_ids_at(target_row, target_col).map(|(r, c)| s.get_style(r, c)))
                    .is_some_and(|sid| is_explicit_text_style(self.wb.styles.get(sid)));
                if let ClassifiedCellInput::Formula(ref raw_formula) = classify_user_input(
                    cell_str,
                    &self.culture,
                    self.wb.date_system_1904,
                    is_text_cell,
                    true,
                ) {
                    self.validate_external_links_in_formula(sheet_id, raw_formula)?;
                }
            }
        }

        self.update_calc_clock(now_ms);
        let now_u64 = sanitize_now_ms(now_ms);

        let mut dirty_seeds: Vec<(SheetId, RowId, ColId)> = Vec::new();
        let width = rows.iter().map(Vec::len).max().unwrap_or(1).max(1) as u32;
        let area = VisualRect::normalized(
            start_row,
            start_col,
            (start_row + rows.len() as u32 - 1).min(EXCEL_MAX_ROWS - 1),
            (start_col + width - 1).min(EXCEL_MAX_COLS - 1),
        );
        self.make_room(sheet, area, now_ms)?;

        self.begin_edit_group();
        #[cfg(not(feature = "collab"))]
        self.record_fallback_step();

        let batch_res = (|| -> Result<(), WasmEngineError> {
            for (r_off, cols) in rows.iter().enumerate() {
                let Some(target_row) = (r_off as u32).checked_add(start_row) else {
                    break;
                };
                if target_row >= EXCEL_MAX_ROWS {
                    break;
                }
                for (c_off, cell_str) in cols.iter().enumerate() {
                    let Some(target_col) = (c_off as u32).checked_add(start_col) else {
                        break;
                    };
                    if target_col >= EXCEL_MAX_COLS {
                        break;
                    }
                    let coord = self.apply_single_cell_edit(
                        sheet_id,
                        target_row,
                        target_col,
                        cell_str,
                        now_u64,
                        true,
                    )?;
                    dirty_seeds.push((coord.sheet, coord.row, coord.col));
                }
            }
            Ok(())
        })();

        self.close_edit_group();

        if let Err(err) = batch_res {
            #[cfg(feature = "collab")]
            self.reconcile_formulas_if_rematerialized();
            self.sync_spatials_if_dimensions_grew();
            return Err(err);
        }

        self.resync_formulas_and_recalc(&dirty_seeds);
        self.sync_spatials_if_dimensions_grew();
        Ok(())
    }

    /// Pure-Rust native equivalent of [`Self::rename_sheet`].
    pub fn rename_sheet_native(
        &mut self,
        sheet: u16,
        new_name: &str,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let old_name = self
            .wb
            .sheet(sheet_id)
            .map(|s| s.name.clone())
            .unwrap_or_default();

        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::RenameSheet {
                    sheet: sheet_id,
                    new_name: new_name.to_string(),
                },
                0,
            )?;
        }

        #[cfg(not(feature = "collab"))]
        {
            let snap = self.capture_fallback_snapshot();
            self.wb.rename_sheet(sheet_id, new_name)?;
            self.fallback_undo.record(snap);
        }

        #[cfg(feature = "collab")]
        self.reconcile_formulas_from_collab(&[]);
        #[cfg(not(feature = "collab"))]
        self.resync_formulas_and_recalc(&[]);
        if !old_name.eq_ignore_ascii_case(new_name.trim()) {
            self.mark_verbatim_formulas_unshifted_for_sheet_change(&old_name, sheet_id);
        }
        Ok(())
    }

    /// Pure-Rust native equivalent of [`Self::join_room`].
    #[cfg(feature = "collab")]
    pub fn join_room_native(
        locale_id: &str,
        peer_id: u32,
        delta: &[u8],
        now_ms: f64,
    ) -> Result<Self, WasmEngineError> {
        let mut engine = Self::new(locale_id);
        engine.wb = Workbook::empty();
        // The server checks every change against its own clock; this machine's may be wrong.
        engine.collab = CollabReplica::new(peer_id).without_drift_limit();
        engine.collab_import_delta_native(delta, now_ms)?;
        if engine.wb.sheets.is_empty() {
            return Err(WasmEngineError::Collab("the room sent no worksheet".to_owned()));
        }
        engine.refresh_external_link_state();
        Ok(engine)
    }

    /// Pure-Rust native equivalent of [`Self::collab_export_delta`].
    #[cfg(feature = "collab")]
    pub fn collab_export_delta_native(
        &self,
        remote_sv: &[u8],
    ) -> Result<Vec<u8>, WasmEngineError> {
        if remote_sv.len() > MAX_WASM_INPUT_BYTES {
            return Err(WasmEngineError::InputTooLarge {
                size: remote_sv.len(),
                max: MAX_WASM_INPUT_BYTES,
            });
        }
        let delta = self.with_collab_readonly(|c| c.export_delta_since(remote_sv))?;
        Ok(delta)
    }

    /// Pure-Rust native equivalent of [`Self::collab_import_delta`].
    #[cfg(feature = "collab")]
    pub fn collab_import_delta_native(
        &mut self,
        delta: &[u8],
        now_ms: f64,
    ) -> Result<u32, WasmEngineError> {
        if delta.len() > MAX_WASM_INPUT_BYTES {
            return Err(WasmEngineError::InputTooLarge {
                size: delta.len(),
                max: MAX_WASM_INPUT_BYTES,
            });
        }
        self.ensure_collab_bootstrapped();
        self.update_calc_clock(now_ms);
        let now_u64 = sanitize_now_ms(now_ms);
        let pre_sheet_names: HashMap<SheetId, String> = self
            .wb
            .sheets
            .iter()
            .map(|s| (s.id, s.name.clone()))
            .collect();
        let oplog_before = self.collab.oplog_len();
        let epoch_before = self.collab.projection_epoch();
        let dirty = self
            .collab
            .import_remote_delta(&mut self.wb, delta, now_u64)?;
        let applied_ops = self.collab.oplog_len().saturating_sub(oplog_before);
        let epoch_changed = self.collab.projection_epoch() != epoch_before;
        if let Some(default_st) = self.collab.default_style() {
            self.xf0_style = Some(default_st.clone());
        }
        if epoch_changed {
            self.refresh_external_link_state();
        }
        if applied_ops > 0 || !dirty.is_empty() || epoch_changed {
            self.reconcile_formulas_from_collab(&dirty);
        }
        if applied_ops > 0 && !self.verbatim_formulas.is_empty() {
            self.detect_remote_structural_verbatim_shifts(oplog_before, pre_sheet_names);
        }
        Ok(dirty.len().max(applied_ops).min(u32::MAX as usize) as u32)
    }

    #[cfg(feature = "collab")]
    fn detect_remote_structural_verbatim_shifts(
        &mut self,
        oplog_before: usize,
        mut running_sheet_names: HashMap<SheetId, String>,
    ) {
        let mut newly_added_user_sheets: HashSet<SheetId> = HashSet::new();
        let mut axis_edited_sheets: Vec<SheetId> = Vec::new();
        let mut sheet_changes: Vec<(String, SheetId)> = Vec::new();

        for op in &self.collab.oplog()[oplog_before..] {
            let is_bootstrap = op.id.peer_id == BOOTSTRAP_PEER_ID;
            match &op.payload {
                OpPayload::UpsertSheet { sheet, name, .. } => {
                    if !is_bootstrap && !running_sheet_names.contains_key(sheet) {
                        newly_added_user_sheets.insert(*sheet);
                    }
                    running_sheet_names
                        .entry(*sheet)
                        .or_insert_with(|| name.clone());
                }
                OpPayload::UpsertRow { sheet, row, .. } if !is_bootstrap => {
                    // `row.peer_id() != BOOTSTRAP_PEER_ID` distinguishes explicit `InsertRows`
                    // (`mint_axis_id()`) from non-structural tail grid registration (`peer_id == 0`).
                    if !newly_added_user_sheets.contains(sheet)
                        && row.peer_id() != BOOTSTRAP_PEER_ID
                        && !axis_edited_sheets.contains(sheet)
                    {
                        axis_edited_sheets.push(*sheet);
                    }
                }
                OpPayload::UpsertCol { sheet, col, .. } if !is_bootstrap => {
                    if !newly_added_user_sheets.contains(sheet)
                        && col.peer_id() != BOOTSTRAP_PEER_ID
                        && !axis_edited_sheets.contains(sheet)
                    {
                        axis_edited_sheets.push(*sheet);
                    }
                }
                OpPayload::SetRowAlive { sheet, .. }
                | OpPayload::SetRowPos { sheet, .. }
                | OpPayload::SetColAlive { sheet, .. }
                | OpPayload::SetColPos { sheet, .. }
                    if !is_bootstrap =>
                {
                    if !newly_added_user_sheets.contains(sheet)
                        && !axis_edited_sheets.contains(sheet)
                    {
                        axis_edited_sheets.push(*sheet);
                    }
                }
                OpPayload::SetSheetName { sheet, name } if !is_bootstrap => {
                    let prev_name = running_sheet_names
                        .insert(*sheet, name.clone())
                        .unwrap_or_default();
                    if !prev_name.eq_ignore_ascii_case(name.trim()) {
                        sheet_changes.push((prev_name, *sheet));
                    }
                }
                OpPayload::SetSheetAlive { sheet, .. } if !is_bootstrap => {
                    let prev_name = running_sheet_names
                        .get(sheet)
                        .cloned()
                        .unwrap_or_default();
                    sheet_changes.push((prev_name, *sheet));
                }
                _ => {}
            }
        }

        for sid in axis_edited_sheets {
            self.mark_verbatim_formulas_unshifted_for_axis_edit(sid);
        }
        for (old_name, sid) in sheet_changes {
            self.mark_verbatim_formulas_unshifted_for_sheet_change(&old_name, sid);
        }
    }

    /// Immutable reference to the active [`CellInkMap`] (for native inspection/testing).
    #[must_use]
    pub fn ink_map(&self) -> &CellInkMap {
        &self.ink_map
    }

    /// Immutable reference to the active [`ThemeState`].
    #[must_use]
    pub fn theme_state(&self) -> ThemeState {
        self.theme
    }

    /// Immutable reference to the most recently encoded `RSF1` frame slice.
    #[must_use]
    pub fn render_buffer_slice(&self) -> &[u8] {
        self.encoder.buffer()
    }

    fn apply_single_cell_edit(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
        input: &str,
        now_u64: u64,
        fallback_bad_formula_to_text: bool,
    ) -> Result<CellCoord, WasmEngineError> {
        #[cfg(feature = "collab")]
        self.ensure_collab_bootstrapped();
        self.apply_single_cell_edit_inner(
            sheet_id,
            row,
            col,
            input,
            now_u64,
            fallback_bad_formula_to_text,
            false,
        )
    }

    #[allow(clippy::too_many_arguments)]
    fn apply_single_cell_edit_inner(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
        input: &str,
        now_u64: u64,
        fallback_bad_formula_to_text: bool,
        is_cse_array: bool,
    ) -> Result<CellCoord, WasmEngineError> {
        let sheet_count = self.wb.sheets.len();
        let (rid, cid, cur_style_id) = {
            let store = self
                .wb
                .sheet_mut(sheet_id)
                .ok_or(WasmEngineError::SheetOutOfRange {
                    sheet: sheet_id.0,
                    count: sheet_count,
                })?;
            let (rid, cid) = store.ensure_cell_ids(row, col)?;
            let style_id = store.get_style(rid, cid);
            (rid, cid, style_id)
        };
        let coord = CellCoord::new(sheet_id, rid, cid);
        let cur_style = self.effective_cell_style(cur_style_id).clone();
        let is_text_cell = is_explicit_text_style(&cur_style);

        let classified = classify_user_input(
            input,
            &self.culture,
            self.wb.date_system_1904,
            is_text_cell,
            fallback_bad_formula_to_text,
        );

        match classified {
            ClassifiedCellInput::Formula(raw_formula) => {
                // Validate every external workbook `[n]` index BEFORE mutating `CalcGraph`
                // or `Workbook` so entering `=[9]Sheet1!Q7` when only `1..=external_link_count`
                // exist is rejected cleanly with `[WASM_INVALID_EXTERNAL_LINK]` (and never
                // downgraded to text or corrupting an existing formula on `coord`).
                self.validate_external_links_in_formula(sheet_id, &raw_formula)?;

                match self.bind_formula_with_locale_fallback(coord, &raw_formula, true) {
                    Ok(mut rec) => {
                        self.remove_verbatim_formula_entry(coord);
                        rec.is_cse_array = is_cse_array;
                        let fid = rec.fid;
                        #[cfg(feature = "collab")]
                        let collab_src = rec.collab_src.clone();
                        #[cfg(feature = "collab")]
                        let unreg_axes = find_unregistered_live_axes(
                            &self.wb,
                            &self.collab,
                            sheet_id,
                            &rec.anchored_ast,
                        );
                        self.bound_formulas.insert(coord, rec);
                        if let Some(store) = self.wb.sheet_mut(sheet_id) {
                            store.set_formula(rid, cid, Some(fid));
                            #[cfg(not(feature = "collab"))]
                            store.set_value(rid, cid, CellValue::Empty);
                        }
                        #[cfg(feature = "collab")]
                        {
                            for (ref_sid, miss_r, miss_c) in unreg_axes {
                                if let Some(r_unreg) = miss_r {
                                    if let Some(metric) = self
                                        .wb
                                        .sheet(ref_sid)
                                        .map(|s| s.rows.metric_of(r_unreg))
                                    {
                                        let _ = self.collab.try_apply_local_mutation(
                                            &mut self.wb,
                                            LocalMutation::SetRowMetric {
                                                sheet: ref_sid,
                                                row: r_unreg,
                                                metric,
                                            },
                                            now_u64,
                                        );
                                    }
                                }
                                if let Some(c_unreg) = miss_c {
                                    if let Some(metric) = self
                                        .wb
                                        .sheet(ref_sid)
                                        .map(|s| s.cols.metric_of(c_unreg))
                                    {
                                        let _ = self.collab.try_apply_local_mutation(
                                            &mut self.wb,
                                            LocalMutation::SetColMetric {
                                                sheet: ref_sid,
                                                col: c_unreg,
                                                metric,
                                            },
                                            now_u64,
                                        );
                                    }
                                }
                            }
                            let mutation = if is_cse_array {
                                LocalMutation::SetCellContent {
                                    sheet: sheet_id,
                                    row: rid,
                                    col: cid,
                                    content: CellContent {
                                        value: CrdtValue::Empty,
                                        formula: Some(collab_src),
                                        is_cse_array: true,
                                    },
                                }
                            } else {
                                LocalMutation::SetCell {
                                    sheet: sheet_id,
                                    row: rid,
                                    col: cid,
                                    value: CrdtValue::Empty,
                                    formula: Some(collab_src),
                                }
                            };
                            self.collab.try_apply_local_mutation(
                                &mut self.wb,
                                mutation,
                                now_u64,
                            )?;
                        }
                    }
                    Err(_) if fallback_bad_formula_to_text => {
                        self.retire_formula_if_present(coord);
                        let sid = self.wb.strings.intern(&raw_formula);
                        self.write_plain_cell_value(
                            coord,
                            CellValue::Text(sid),
                            None,
                            now_u64,
                        )?;
                    }
                    Err(parse_err) => return Err(WasmEngineError::FormulaParse(parse_err)),
                }
            }
            ClassifiedCellInput::Empty => {
                self.retire_formula_if_present(coord);
                self.write_plain_cell_value(coord, CellValue::Empty, None, now_u64)?;
            }
            ClassifiedCellInput::Number {
                value,
                auto_format,
            } => {
                self.retire_formula_if_present(coord);
                let style_override = if let Some((fmt_id, code)) = auto_format {
                    if cur_style.num_fmt_id == 0 && cur_style.num_fmt_code.is_none() {
                        let mut next = cur_style;
                        next.num_fmt_id = fmt_id;
                        next.num_fmt_code = code.map(str::to_string);
                        Some(next)
                    } else {
                        None
                    }
                } else {
                    None
                };
                self.write_plain_cell_value(
                    coord,
                    CellValue::from_f64(value),
                    style_override,
                    now_u64,
                )?;
            }
            ClassifiedCellInput::Bool(b) => {
                self.retire_formula_if_present(coord);
                self.write_plain_cell_value(coord, CellValue::Bool(b), None, now_u64)?;
            }
            ClassifiedCellInput::Error(err) => {
                self.retire_formula_if_present(coord);
                self.write_plain_cell_value(coord, CellValue::Error(err), None, now_u64)?;
            }
            ClassifiedCellInput::Text {
                text,
                force_text_format,
            } => {
                self.retire_formula_if_present(coord);
                let style_override = if force_text_format && !is_text_cell {
                    let mut next = cur_style;
                    next.num_fmt_id = 49;
                    next.num_fmt_code = Some("@".to_string());
                    Some(next)
                } else {
                    None
                };
                let sid = self.wb.strings.intern(&text);
                self.write_plain_cell_value(coord, CellValue::Text(sid), style_override, now_u64)?;
            }
        }

        Ok(coord)
    }

    fn write_plain_cell_value(
        &mut self,
        coord: CellCoord,
        value: CellValue,
        style_override: Option<CellStyle>,
        now_u64: u64,
    ) -> Result<(), WasmEngineError> {
        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            let crdt_val = CrdtValue::from_model(&value, &self.wb);
            self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::SetCell {
                    sheet: coord.sheet,
                    row: coord.row,
                    col: coord.col,
                    value: crdt_val,
                    formula: None,
                },
                now_u64,
            )?;
            if let Some(style) = style_override {
                self.collab.try_apply_local_mutation(
                    &mut self.wb,
                    LocalMutation::SetStyle {
                        sheet: coord.sheet,
                        row: coord.row,
                        col: coord.col,
                        style,
                    },
                    now_u64,
                )?;
            }
        }

        #[cfg(not(feature = "collab"))]
        {
            let _ = now_u64;
            let new_style_id = style_override.map(|st| self.wb.styles.intern(st));
            if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                let st_id = new_style_id.unwrap_or_else(|| store.get_style(coord.row, coord.col));
                store.set_cell(coord.row, coord.col, value, None, st_id);
            }
        }

        Ok(())
    }

    fn bind_formula_with_locale_fallback(
        &mut self,
        coord: CellCoord,
        formula_src: &str,
        allow_expand_wb: bool,
    ) -> Result<BoundFormulaRecord, rspreadsheet_calc::ParseError> {
        let cell_tuple = (coord.sheet, coord.row, coord.col);
        let mut fid = self.parse_and_bind_raw_with_fallback(cell_tuple, formula_src)?;
        if allow_expand_wb {
            let expansions = self
                .calc
                .ast_of(fid)
                .map(|ast| collect_pending_tail_grid_expansion(&self.wb, coord.sheet, ast))
                .unwrap_or_default();
            if !expansions.is_empty() {
                for (sid, need_r, need_c) in expansions {
                    if let Some(st) = self.wb.sheet_mut(sid) {
                        let r = st.rows.len().max(need_r);
                        let c = st.cols.len().max(need_c);
                        let _ = st.ensure_grid_size(r, c);
                    }
                }
                if let Ok(rebound_fid) =
                    self.parse_and_bind_raw_with_fallback(cell_tuple, formula_src)
                {
                    fid = rebound_fid;
                }
            }
        }
        #[cfg(feature = "collab")]
        let anchored_ast = self
            .calc
            .ast_of(fid)
            .map(|ast| detach_ast_for_collab(&self.wb, ast))
            .unwrap_or(ExprAst::OmittedArg);
        #[cfg(not(feature = "collab"))]
        let mut anchored_ast = self
            .calc
            .ast_of(fid)
            .map(|ast| detach_ast_strings(&self.wb, ast))
            .unwrap_or(ExprAst::OmittedArg);
        #[cfg(not(feature = "collab"))]
        let _ = upgrade_anchored_ast_pending_tails(&self.wb, coord.sheet, &mut anchored_ast);
        let collab_src = encode_anchored_formula(&self.wb, &anchored_ast);
        let installed_a1 = Self::canonical_formula_from_calc(&self.calc, &self.wb, coord.sheet, fid)
            .unwrap_or_else(|| formula_src.to_string());
        Ok(BoundFormulaRecord {
            fid,
            collab_src,
            anchored_ast,
            installed_a1,
            is_cse_array: false,
            loaded_is_dynamic_array: false,
            loaded_array_ref: None,
        })
    }

    fn parse_and_bind_raw_with_fallback(
        &mut self,
        cell_tuple: (SheetId, RowId, ColId),
        formula_src: &str,
    ) -> Result<FormulaId, rspreadsheet_calc::ParseError> {
        match self
            .calc
            .parse_and_bind_localized(&self.wb, cell_tuple, formula_src, &self.culture)
        {
            Ok(id) => Ok(id),
            Err(primary_err) => {
                if self.culture.decimal_sep == ',' {
                    self.calc
                        .parse_and_bind(&self.wb, cell_tuple, formula_src)
                        .map_err(|_| primary_err)
                } else {
                    Err(primary_err)
                }
            }
        }
    }

    fn canonical_formula_from_calc(
        calc: &CalcGraph,
        wb: &Workbook,
        owner_sheet: SheetId,
        fid: FormulaId,
    ) -> Option<String> {
        let ast = calc.ast_of(fid)?;
        Some(format_expr_ast(
            wb,
            owner_sheet,
            ast,
            FormulaDialect::DisplayWithCulture(NumberCulture::EN_US),
            &NumberCulture::EN_US,
        ))
    }

    #[cfg(not(feature = "collab"))]
    fn canonical_formula_for_sheet(
        &self,
        sheet_id: SheetId,
        fid: FormulaId,
    ) -> Option<String> {
        let ast = self.calc.ast_of(fid)?;
        Some(format_expr_ast(
            &self.wb,
            sheet_id,
            ast,
            FormulaDialect::DisplayWithCulture(NumberCulture::EN_US),
            &NumberCulture::EN_US,
        ))
    }

    fn validate_external_links_in_formula(
        &self,
        sheet_id: SheetId,
        formula_src: &str,
    ) -> Result<(), WasmEngineError> {
        let max_links = self.external_link_count;
        if let Ok(ast) = parse_formula_with_culture(&self.wb, sheet_id, formula_src, &self.culture)
            .or_else(|_| parse_formula(&self.wb, sheet_id, formula_src))
        {
            if let Some(bad_idx) = ast.invalid_external_workbook_index(max_links) {
                return Err(WasmEngineError::InvalidExternalLink {
                    index: bad_idx,
                    max_links,
                });
            }
            return Ok(());
        }
        for idx in scan_raw_external_workbook_indices(formula_src) {
            if idx == 0 || idx > max_links {
                return Err(WasmEngineError::InvalidExternalLink {
                    index: idx,
                    max_links,
                });
            }
        }
        Ok(())
    }

    pub(crate) fn register_verbatim_formula(
        &mut self,
        coord: CellCoord,
        raw_formula: String,
        is_dynamic_array: bool,
        is_cse_array: bool,
        array_ref: Option<VisualRect>,
        unshifted: bool,
    ) -> Option<FormulaId> {
        let trimmed = raw_formula.trim();
        let xml_formula = trimmed.strip_prefix('=').unwrap_or(trimmed).to_string();
        if xml_formula.is_empty() {
            return None;
        }
        self.remove_verbatim_formula_entry(coord);
        let fid = FormulaId(self.next_verbatim_fid);
        self.next_verbatim_fid = self.next_verbatim_fid.saturating_add(1);
        let display_formula = format!("={xml_formula}");
        if let Some(store) = self.wb.sheet_mut(coord.sheet) {
            store.set_formula(coord.row, coord.col, Some(fid));
        }
        self.verbatim_fid_to_coord.insert(fid, coord);
        self.verbatim_formulas.insert(
            coord,
            VerbatimFormulaRecord {
                fid,
                xml_formula,
                display_formula,
                is_dynamic_array,
                is_cse_array,
                array_ref,
                unshifted,
            },
        );
        self.calc.set_opaque_cached_cell(coord, true);
        self.calc.refresh_stale_downstream_cells(&self.wb);
        if unshifted {
            self.unshifted_warning_dismissed = false;
        }
        Some(fid)
    }

    fn remove_verbatim_formula_entry(&mut self, coord: CellCoord) -> bool {
        if let Some(vrec) = self.verbatim_formulas.remove(&coord) {
            self.verbatim_fid_to_coord.remove(&vrec.fid);
            self.calc.set_opaque_cached_cell(coord, false);
            self.calc.refresh_stale_downstream_cells(&self.wb);
            if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                if store.get_formula(coord.row, coord.col) == Some(vrec.fid) {
                    store.set_formula(coord.row, coord.col, None);
                }
            }
            true
        } else {
            false
        }
    }

    #[inline]
    pub(crate) fn effective_cell_style(&self, sid: rspreadsheet_model::StyleId) -> &CellStyle {
        if sid == rspreadsheet_model::StyleId::DEFAULT {
            if let Some(ref xf0) = self.xf0_style {
                return xf0;
            }
        }
        self.wb.styles.get(sid)
    }

    #[allow(clippy::too_many_arguments)]
    pub(crate) fn write_internal_formula_cell(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
        formula_src: &str,
        preserved_cached: CellValue,
        is_cse_array: bool,
        loaded_is_dynamic_array: bool,
        loaded_array_ref: Option<VisualRect>,
        now_u64: u64,
    ) -> Result<CellCoord, WasmEngineError> {
        let sheet_count = self.wb.sheets.len();
        let (rid, cid) = {
            let store = self.wb.sheet_mut(sheet_id).ok_or(WasmEngineError::SheetOutOfRange {
                sheet: sheet_id.0,
                count: sheet_count,
            })?;
            store.ensure_cell_ids(row, col)?
        };
        let coord = CellCoord::new(sheet_id, rid, cid);
        match self.bind_formula_with_locale_fallback(coord, formula_src, true) {
            Ok(mut rec) => {
                self.remove_verbatim_formula_entry(coord);
                rec.is_cse_array = is_cse_array;
                rec.loaded_is_dynamic_array = loaded_is_dynamic_array;
                rec.loaded_array_ref = loaded_array_ref;
                let fid = rec.fid;
                let keep_cached = !preserved_cached.is_empty()
                    && self.calc.ast_of(fid).is_some_and(|ast| {
                        self.calc
                            .ast_has_uncached_or_unparseable_dep(&self.wb, sheet_id, ast)
                    });
                let seed_val = if keep_cached {
                    preserved_cached
                } else {
                    CellValue::Empty
                };
                #[cfg(feature = "collab")]
                let collab_src = rec.collab_src.clone();
                #[cfg(feature = "collab")]
                let unreg_axes =
                    find_unregistered_live_axes(&self.wb, &self.collab, sheet_id, &rec.anchored_ast);
                self.bound_formulas.insert(coord, rec);
                if let Some(store) = self.wb.sheet_mut(sheet_id) {
                    store.set_formula(rid, cid, Some(fid));
                    #[cfg(not(feature = "collab"))]
                    store.set_value(rid, cid, seed_val.clone());
                }
                #[cfg(feature = "collab")]
                {
                    self.ensure_collab_bootstrapped();
                    for (ref_sid, miss_r, miss_c) in unreg_axes {
                        if let Some(r_unreg) = miss_r {
                            if let Some(metric) =
                                self.wb.sheet(ref_sid).map(|s| s.rows.metric_of(r_unreg))
                            {
                                let _ = self.collab.try_apply_local_mutation(
                                    &mut self.wb,
                                    LocalMutation::SetRowMetric {
                                        sheet: ref_sid,
                                        row: r_unreg,
                                        metric,
                                    },
                                    now_u64,
                                );
                            }
                        }
                        if let Some(c_unreg) = miss_c {
                            if let Some(metric) =
                                self.wb.sheet(ref_sid).map(|s| s.cols.metric_of(c_unreg))
                            {
                                let _ = self.collab.try_apply_local_mutation(
                                    &mut self.wb,
                                    LocalMutation::SetColMetric {
                                        sheet: ref_sid,
                                        col: c_unreg,
                                        metric,
                                    },
                                    now_u64,
                                );
                            }
                        }
                    }
                    let crdt_val = CrdtValue::from_model(&seed_val, &self.wb);
                    let mutation = if is_cse_array {
                        LocalMutation::SetCellContent {
                            sheet: sheet_id,
                            row: rid,
                            col: cid,
                            content: CellContent {
                                value: crdt_val,
                                formula: Some(collab_src),
                                is_cse_array: true,
                            },
                        }
                    } else {
                        LocalMutation::SetCell {
                            sheet: sheet_id,
                            row: rid,
                            col: cid,
                            value: crdt_val,
                            formula: Some(collab_src),
                        }
                    };
                    self.collab
                        .try_apply_local_mutation(&mut self.wb, mutation, now_u64)?;
                    if let Some(store) = self.wb.sheet_mut(sheet_id) {
                        store.set_formula(rid, cid, Some(fid));
                    }
                }
            }
            Err(_) => {
                self.write_verbatim_formula_cell_with_meta(
                    coord,
                    formula_src,
                    preserved_cached,
                    loaded_is_dynamic_array,
                    is_cse_array,
                    loaded_array_ref,
                    true,
                    now_u64,
                )?;
            }
        }
        Ok(coord)
    }

    #[allow(clippy::too_many_arguments)]
    pub(crate) fn write_verbatim_formula_cell_with_meta(
        &mut self,
        coord: CellCoord,
        display_formula: &str,
        cached_value: CellValue,
        is_dynamic_array: bool,
        is_cse_array: bool,
        array_ref: Option<VisualRect>,
        unshifted: bool,
        now_u64: u64,
    ) -> Result<(), WasmEngineError> {
        self.retire_formula_if_present(coord);
        let fid = self.register_verbatim_formula(
            coord,
            display_formula.to_string(),
            is_dynamic_array,
            is_cse_array,
            array_ref,
            unshifted,
        );
        #[cfg(feature = "collab")]
        {
            self.ensure_collab_bootstrapped();
            let crdt_val = CrdtValue::from_model(&cached_value, &self.wb);
            let stored_formula = self.verbatim_formulas.get(&coord).map(|v| {
                rspreadsheet_model::formula_refs::encode_crdt_array_formula_meta(
                    &v.display_formula,
                    v.is_dynamic_array,
                    v.array_ref,
                )
            });
            let mutation = if is_cse_array {
                LocalMutation::SetCellContent {
                    sheet: coord.sheet,
                    row: coord.row,
                    col: coord.col,
                    content: CellContent {
                        value: crdt_val,
                        formula: stored_formula,
                        is_cse_array: true,
                    },
                }
            } else {
                LocalMutation::SetCell {
                    sheet: coord.sheet,
                    row: coord.row,
                    col: coord.col,
                    value: crdt_val,
                    formula: stored_formula,
                }
            };
            self.collab
                .try_apply_local_mutation(&mut self.wb, mutation, now_u64)?;
            if let (Some(vfid), Some(store)) = (fid, self.wb.sheet_mut(coord.sheet)) {
                store.set_formula(coord.row, coord.col, Some(vfid));
            }
        }
        #[cfg(not(feature = "collab"))]
        {
            let _ = now_u64;
            if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                let st_id = store.get_style(coord.row, coord.col);
                store.set_cell(coord.row, coord.col, cached_value, fid, st_id);
            }
        }
        Ok(())
    }

    fn mark_verbatim_formulas_unshifted_for_axis_edit(&mut self, edited_sheet: SheetId) {
        if self.verbatim_formulas.is_empty() {
            return;
        }
        let edited_name = self
            .wb
            .sheet(edited_sheet)
            .map(|s| s.name.clone())
            .unwrap_or_default();
        let mut any_marked = false;
        for (coord, vrec) in &mut self.verbatim_formulas {
            let affected = coord.sheet == edited_sheet
                || (!edited_name.is_empty()
                    && verbatim_formula_references_local_sheet(&vrec.xml_formula, &edited_name));
            if affected {
                vrec.unshifted = true;
                any_marked = true;
            }
        }
        if any_marked {
            self.unshifted_warning_dismissed = false;
        }
    }

    fn mark_verbatim_formulas_unshifted_for_sheet_change(
        &mut self,
        old_sheet_name: &str,
        affected_sheet: SheetId,
    ) {
        if self.verbatim_formulas.is_empty() {
            return;
        }
        let mut any_marked = false;
        for (coord, vrec) in &mut self.verbatim_formulas {
            let affected = coord.sheet == affected_sheet
                || (!old_sheet_name.is_empty()
                    && verbatim_formula_references_local_sheet(&vrec.xml_formula, old_sheet_name))
                || verbatim_formula_has_3d_local_sheet_range(&vrec.xml_formula);
            if affected {
                vrec.unshifted = true;
                any_marked = true;
            }
        }
        if any_marked {
            self.unshifted_warning_dismissed = false;
        }
    }

    #[cfg(feature = "collab")]
    fn refresh_external_link_state(&mut self) {
        self.external_link_count = extract_external_link_count(&self.wb);
        let ext_cache = parse_external_link_cache(&self.wb);
        self.external_link_resolver = if ext_cache.is_empty() {
            None
        } else {
            Some(Arc::new(CachedExternalResolver(ext_cache)))
        };
        self.calc
            .set_sheet_resolver(self.external_link_resolver.clone());
    }

    fn retire_formula_if_present(&mut self, coord: CellCoord) {
        self.remove_verbatim_formula_entry(coord);
        if let Some(rec) = self.bound_formulas.remove(&coord) {
            let (unwrapped_src, _, _) =
                rspreadsheet_model::formula_refs::decode_crdt_array_formula_meta(&rec.collab_src);
            if !is_encoded_crdt_formula(unwrapped_src) {
                if let Some(live_canonical) =
                    Self::canonical_formula_from_calc(&self.calc, &self.wb, coord.sheet, rec.fid)
                {
                    if live_canonical != unwrapped_src {
                        self.retired_formula_remap
                            .insert((coord, unwrapped_src.to_string()), live_canonical);
                    }
                }
            }
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }
    }

    /// Upgrades any `BoundAxis::PendingTail` coordinates in [`Self::bound_formulas`] in non-CRDT
    /// (`--no-default-features`) mode once their target sheets expand to cover those indices.
    #[cfg(not(feature = "collab"))]
    fn upgrade_bound_formulas_pending_tails(&mut self) -> bool {
        let mut any_changed = false;
        for (&coord, rec) in &mut self.bound_formulas {
            if upgrade_anchored_ast_pending_tails(&self.wb, coord.sheet, &mut rec.anchored_ast) {
                any_changed = true;
            }
        }
        any_changed
    }

    /// Re-projects every live formula's un-shrunk `StableId`-anchored [`ExprAst`] onto the current
    /// `self.wb` (and purely from converged `self.collab` CRDT state when `collab` is enabled) and
    /// re-binds into `self.calc` so row/col insertions, range shrinking on deletions, and range
    /// restorations on `undo()`/`redo()` remain 100% deterministic across all peers.
    fn reproject_all_live_formulas(&mut self) {
        let coords: Vec<CellCoord> = self.bound_formulas.keys().copied().collect();
        #[cfg(feature = "collab")]
        let mut proj_ctx = CollabProjectionCtx::new(&self.wb, Some(&self.collab));
        for coord in coords {
            let Some(anchored_ast) = self
                .bound_formulas
                .get(&coord)
                .map(|r| r.anchored_ast.clone())
            else {
                continue;
            };
            #[cfg(feature = "collab")]
            let projected_a1 = proj_ctx.project(coord.sheet, &anchored_ast);
            #[cfg(not(feature = "collab"))]
            let projected_a1 = project_anchored_ast(&self.wb, coord.sheet, &anchored_ast);
            let tuple = (coord.sheet, coord.row, coord.col);
            if let Ok(new_fid) = self.calc.parse_and_bind(&self.wb, tuple, &projected_a1) {
                if let Some(rec) = self.bound_formulas.get_mut(&coord) {
                    rec.fid = new_fid;
                    rec.installed_a1 = projected_a1;
                }
            }
        }
    }

    /// Re-attaches `FormulaId`s whenever `CollabReplica::materialize_workbook` rebuilt `self.wb`
    /// and runs either `recalculate_all` (after full rematerialization) or incremental
    /// `recalculate_dirty` (after in-place fast patches).
    fn resync_formulas_and_recalc(&mut self, dirty_seeds: &[(SheetId, RowId, ColId)]) {
        self.preserved_cached_volatiles.clear();
        // Clear any un-evaluated cached `.xlsx` spill ghosts except cells explicitly edited just now.
        let edited: HashSet<CellCoord> = if self.pending_loaded_spill_ghosts.is_empty()
            && self.bound_formulas.is_empty()
        {
            HashSet::new()
        } else {
            dirty_seeds
                .iter()
                .map(|&(s, r, c)| CellCoord::new(s, r, c))
                .collect()
        };
        if !self.pending_loaded_spill_ghosts.is_empty() {
            self.flush_pending_loaded_spill_ghosts(Some(&edited));
        }

        if self.bound_formulas.is_empty() && self.verbatim_formulas.is_empty() {
            #[cfg(feature = "collab")]
            {
                if self.attached_epoch != self.collab.projection_epoch()
                    || !self.formula_axes_unchanged()
                {
                    sync_wb_axis_watermarks_with_collab(&mut self.wb, &self.collab);
                    self.attached_epoch = self.collab.projection_epoch();
                    self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                }
            }
            let report = self.calc.recalculate_dirty(&mut self.wb, dirty_seeds);
            self.invalidate_rules_for_recalc(dirty_seeds, &report.changed_cells);
            self.reapply_all_active_local_filter_views();
            return;
        }

        #[cfg(feature = "collab")]
        let mut rematerialized = self.attached_epoch != self.collab.projection_epoch();
        #[cfg(not(feature = "collab"))]
        let mut rematerialized = false;
        // Writing a formula cell detaches its handle even when the workbook was patched in place.
        for coord in &edited {
            if let (Some(rec), Some(store)) = (
                self.bound_formulas.get(coord),
                self.wb.sheet_mut(coord.sheet),
            ) {
                store.set_formula(coord.row, coord.col, Some(rec.fid));
            } else if let (Some(vrec), Some(store)) = (
                self.verbatim_formulas.get(coord),
                self.wb.sheet_mut(coord.sheet),
            ) {
                store.set_formula(coord.row, coord.col, Some(vrec.fid));
            }
        }

        let axes_unchanged = self.formula_axes_unchanged();

        // Fast-path: no rematerialization and no sheet/row/col structural change -> skip scanning
        // all `self.bound_formulas` (`O(1)` overhead per 1-cell edit!).
        if !rematerialized && axes_unchanged {
            let report = self.calc.recalculate_dirty(&mut self.wb, dirty_seeds);
            self.invalidate_rules_for_recalc(dirty_seeds, &report.changed_cells);
            self.reapply_all_active_local_filter_views();
            return;
        }

        let mut orphaned = Vec::new();
        for (&coord, rec) in &self.bound_formulas {
            match self.wb.sheet(coord.sheet) {
                Some(store)
                    if store.rows.contains(coord.row) && store.cols.contains(coord.col) =>
                {
                    if store.get_formula(coord.row, coord.col) != Some(rec.fid) {
                        rematerialized = true;
                    }
                }
                _ => orphaned.push(coord),
            }
        }
        let mut orphaned_verbatim = Vec::new();
        for (&coord, vrec) in &self.verbatim_formulas {
            match self.wb.sheet(coord.sheet) {
                Some(store)
                    if store.rows.contains(coord.row) && store.cols.contains(coord.col) =>
                {
                    if store.get_formula(coord.row, coord.col) != Some(vrec.fid) {
                        rematerialized = true;
                    }
                }
                _ => orphaned_verbatim.push(coord),
            }
        }

        for coord in orphaned {
            self.bound_formulas.remove(&coord);
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }
        for coord in orphaned_verbatim {
            self.remove_verbatim_formula_entry(coord);
        }

        if rematerialized {
            #[cfg(feature = "collab")]
            sync_wb_axis_watermarks_with_collab(&mut self.wb, &self.collab);
            self.ensure_min_grid();
            #[cfg(not(feature = "collab"))]
            let _ = self.upgrade_bound_formulas_pending_tails();
            self.reproject_all_live_formulas();
            for (&coord, rec) in &self.bound_formulas {
                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                    store.set_formula(coord.row, coord.col, Some(rec.fid));
                }
            }
            for (&coord, vrec) in &self.verbatim_formulas {
                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                    store.set_formula(coord.row, coord.col, Some(vrec.fid));
                }
            }
            let _ = self.calc.recalculate_all(&mut self.wb);
            self.rule_cache.clear();
            #[cfg(feature = "collab")]
            {
                self.attached_epoch = self.collab.projection_epoch();
                self.attached_rule_epoch = self.collab.incremental_rule_epoch();
            }
            #[cfg(not(feature = "collab"))]
            let _ = self.upgrade_bound_formulas_pending_tails();
        } else {
            #[cfg(not(feature = "collab"))]
            let _ = self.upgrade_bound_formulas_pending_tails();
            let report = self.calc.recalculate_dirty(&mut self.wb, dirty_seeds);
            self.invalidate_rules_for_recalc(dirty_seeds, &report.changed_cells);
            #[cfg(not(feature = "collab"))]
            let _ = self.upgrade_bound_formulas_pending_tails();
        }
        self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
        self.reapply_all_active_local_filter_views();
    }

    #[inline]
    fn invalidate_rules_for_recalc(
        &self,
        dirty_seeds: &[(SheetId, RowId, ColId)],
        changed_cells: &[CellCoord],
    ) {
        if dirty_seeds.is_empty() && changed_cells.is_empty() {
            return;
        }
        self.rule_cache.invalidate_sheets(
            dirty_seeds
                .iter()
                .map(|&(s, _, _)| s)
                .chain(changed_cells.iter().map(|c| c.sheet)),
        );
    }

    fn capture_spatial_stamps(wb: &Workbook) -> Vec<(SheetId, u64, u64, u32, u32)> {
        wb.sheets
            .iter()
            .map(|s| {
                (
                    s.id,
                    s.rows.metric_epoch(),
                    s.cols.metric_epoch(),
                    s.frozen_rows,
                    s.frozen_cols,
                )
            })
            .collect()
    }

    fn capture_formula_axis_stamps(wb: &Workbook) -> Vec<(SheetId, u64, u64, u32, u32)> {
        wb.sheets
            .iter()
            .map(|s| {
                (
                    s.id,
                    s.rows.layout_epoch(),
                    s.cols.layout_epoch(),
                    s.rows.len(),
                    s.cols.len(),
                )
            })
            .collect()
    }

    #[inline]
    fn formula_axes_unchanged(&self) -> bool {
        self.wb.sheets.len() == self.formula_axis_stamps.len()
            && self
                .wb
                .sheets
                .iter()
                .zip(self.formula_axis_stamps.iter())
                .all(|(s, &(id, re, ce, rl, cl))| {
                    s.id == id
                        && s.rows.layout_epoch() == re
                        && s.cols.layout_epoch() == ce
                        && s.rows.len() == rl
                        && s.cols.len() == cl
                })
    }

    /// Synchronizes `CalcGraph` after `CollabReplica::undo`, `redo`, `import_remote_delta`, or
    /// structural sheet/row/column mutations.
    #[cfg(feature = "collab")]
    fn reconcile_formulas_from_collab(&mut self, dirty: &[CellCoord]) {
        self.preserved_cached_volatiles.clear();
        let incremental = self.attached_epoch == self.collab.projection_epoch()
            && self.formula_axes_unchanged();

        if incremental {
            // Fast path for non-structural undo / redo / import_remote_delta:
            // - Avoids scanning all `bound_formulas`, `reproject_all_live_formulas()`,
            //   `calc.recalculate_all()`, and `rebuild_all_spatials()`.
            // - Reconciles ONLY touched `dirty` formula bindings, re-attaches their `FormulaId`s,
            //   runs incremental `calc.recalculate_dirty()`, and syncs touched spatials.
            if !self.pending_loaded_spill_ghosts.is_empty() {
                let preserve: HashSet<CellCoord> = self
                    .pending_loaded_spill_ghosts
                    .iter()
                    .copied()
                    .filter(|&g| self.collab.cell_has_content(g))
                    .collect();
                self.flush_pending_loaded_spill_ghosts(Some(&preserve));
            }
            self.reconcile_dirty_formula_bindings(dirty);
            for &coord in dirty {
                if let Some(rec) = self.bound_formulas.get(&coord) {
                    if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                        store.set_formula(coord.row, coord.col, Some(rec.fid));
                    }
                } else if let Some(vrec) = self.verbatim_formulas.get(&coord) {
                    if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                        store.set_formula(coord.row, coord.col, Some(vrec.fid));
                    }
                }
            }
            let dirty_seeds: Vec<(SheetId, RowId, ColId)> = dirty
                .iter()
                .filter(|&&c| {
                    // Style-only CRDT ops add `coord` to `dirty` without changing cell content;
                    // feeding an unedited live spill ghost into `recalculate_dirty` would make
                    // `CalcGraph::reconcile_spill_edits` mistake the ghost value for user input.
                    self.collab.cell_has_content(c)
                        || self.calc.is_spill_ghost((c.sheet, c.row, c.col)).is_none()
                })
                .map(|c| (c.sheet, c.row, c.col))
                .collect();
            let report = self.calc.recalculate_dirty(&mut self.wb, &dirty_seeds);
            let rules_changed = self.attached_rule_epoch != self.collab.incremental_rule_epoch();
            self.attached_rule_epoch = self.collab.incremental_rule_epoch();
            if rules_changed || dirty.is_empty() {
                // Non-cell ops (e.g. AutoFilter, CF/DV rules) may have no dirty cell coords, or
                // may arrive in the same incremental batch as cell edits on another sheet.
                self.rule_cache.clear();
            } else {
                let rule_sheets: Vec<(SheetId, RowId, ColId)> = dirty
                    .iter()
                    .map(|c| (c.sheet, c.row, c.col))
                    .collect();
                self.invalidate_rules_for_recalc(&rule_sheets, &report.changed_cells);
            }
            self.ensure_spatials_synced();
            self.reapply_all_active_local_filter_views();
            return;
        }

        // 1. Prune formulas on any sheet/row/col tombstoned by this transition.
        self.pending_loaded_spill_ghosts.clear();
        self.pending_loaded_spill_owners.clear();
        let mut dead_coords = Vec::new();
        for &coord in self.bound_formulas.keys() {
            let alive = self.wb.sheet(coord.sheet).is_some_and(|s| {
                s.rows.contains(coord.row) && s.cols.contains(coord.col)
            });
            if !alive {
                dead_coords.push(coord);
            }
        }
        for coord in dead_coords {
            self.bound_formulas.remove(&coord);
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }
        let mut dead_verbatim = Vec::new();
        for &coord in self.verbatim_formulas.keys() {
            let alive = self.wb.sheet(coord.sheet).is_some_and(|s| {
                s.rows.contains(coord.row) && s.cols.contains(coord.col)
            });
            if !alive {
                dead_verbatim.push(coord);
            }
        }
        for coord in dead_verbatim {
            self.remove_verbatim_formula_entry(coord);
        }

        // 2. Advance `peer_id == 0` sequence watermarks past any tombstoned CRDT axes, then ensure
        //    minimum viewport grid dimensions on every live sheet prior to binding/projecting.
        sync_wb_axis_watermarks_with_collab(&mut self.wb, &self.collab);
        self.ensure_min_grid();

        // 3. Reconcile formula bindings on dirty cells purely from CRDT `collab_src`.
        self.reconcile_dirty_formula_bindings(dirty);

        // 4. Pure CRDT projection of all live formulas against `(self.wb, self.collab)` (restoring
        //    shrunk/deleted ranges on `undo()` and shifting/shrinking identically across all peers),
        //    re-attaching `FormulaId`s (both `CalcGraph` and verbatim), and running DAG recalc.
        self.reproject_all_live_formulas();
        for (&coord, rec) in &self.bound_formulas {
            if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                store.set_formula(coord.row, coord.col, Some(rec.fid));
            }
        }
        for (&coord, vrec) in &self.verbatim_formulas {
            if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                store.set_formula(coord.row, coord.col, Some(vrec.fid));
            }
        }
        let _ = self.calc.recalculate_all(&mut self.wb);
        self.rule_cache.clear();
        self.attached_epoch = self.collab.projection_epoch();
        self.attached_rule_epoch = self.collab.incremental_rule_epoch();
        self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
        self.rebuild_all_spatials();
    }

    #[cfg(feature = "collab")]
    fn reconcile_dirty_formula_bindings(&mut self, dirty: &[CellCoord]) {
        if dirty.is_empty() {
            return;
        }
        let mut restored = HashMap::new();
        let mut proj_ctx = CollabProjectionCtx::new(&self.wb, Some(&self.collab));
        for &coord in dirty {
            let Some(source) = self.collab.cell_formula(coord) else {
                continue;
            };
            let (unwrapped_src, _, _) =
                rspreadsheet_model::formula_refs::decode_crdt_array_formula_meta(source);
            let is_cse_array = self.collab.cell_is_cse_array(coord);
            let known = self
                .bound_formulas
                .get(&coord)
                .is_some_and(|rec| rec.collab_src == source && rec.is_cse_array == is_cse_array);
            if known || !is_encoded_crdt_formula(unwrapped_src) {
                continue;
            }
            if let Some(anchored_ast) = decode_anchored_formula(unwrapped_src) {
                let projected_a1 = proj_ctx.project(coord.sheet, &anchored_ast);
                restored.insert(coord, (anchored_ast, projected_a1));
            }
        }
        for &coord in dirty {
            let is_live = self.wb.sheet(coord.sheet).is_some_and(|s| {
                s.rows.contains(coord.row) && s.cols.contains(coord.col)
            });
            if !is_live {
                continue;
            }

            let collab_formula = self.collab.cell_formula(coord).map(str::to_string);
            let collab_is_cse = self.collab.cell_is_cse_array(coord);
            match collab_formula {
                None => {
                    self.retire_formula_if_present(coord);
                }
                Some(collab_owned) => {
                    let (decoded_src, meta_is_da, meta_array_ref) =
                        rspreadsheet_model::formula_refs::decode_crdt_array_formula_meta(
                            &collab_owned,
                        );
                    let unchanged_bound = self.bound_formulas.get(&coord).is_some_and(|rec| {
                        rec.collab_src == collab_owned && rec.is_cse_array == collab_is_cse
                    });
                    let unchanged_verbatim =
                        self.verbatim_formulas.get(&coord).is_some_and(|vrec| {
                            vrec.display_formula == decoded_src
                                && vrec.is_dynamic_array == meta_is_da
                                && vrec.is_cse_array == collab_is_cse
                                && vrec.array_ref == meta_array_ref
                        });
                    if !unchanged_bound && !unchanged_verbatim {
                        self.retire_formula_if_present(coord);
                        if is_encoded_crdt_formula(decoded_src) {
                            if let Some((anchored_ast, projected_a1)) = restored.remove(&coord) {
                                let tuple = (coord.sheet, coord.row, coord.col);
                                if let Ok(fid) =
                                    self.calc.parse_and_bind(&self.wb, tuple, &projected_a1)
                                {
                                    self.bound_formulas.insert(
                                        coord,
                                        BoundFormulaRecord {
                                            fid,
                                            collab_src: collab_owned,
                                            anchored_ast,
                                            installed_a1: projected_a1,
                                            is_cse_array: collab_is_cse,
                                            loaded_is_dynamic_array: meta_is_da,
                                            loaded_array_ref: meta_array_ref,
                                        },
                                    );
                                }
                            }
                        } else {
                            let effective_src = self
                                .retired_formula_remap
                                .remove(&(coord, decoded_src.to_string()))
                                .unwrap_or_else(|| decoded_src.to_string());
                            if let Ok(mut rec) = self.bind_formula_with_locale_fallback(
                                coord,
                                &effective_src,
                                false,
                            ) {
                                rec.collab_src = collab_owned;
                                rec.is_cse_array = collab_is_cse;
                                rec.loaded_is_dynamic_array = meta_is_da;
                                rec.loaded_array_ref = meta_array_ref;
                                self.bound_formulas.insert(coord, rec);
                            } else if effective_src.trim_start().starts_with('=') {
                                // Unparseable formula arriving from bootstrap, remote peer delta,
                                // duplicate sheet, or Undo/Redo -> preserve verbatim + cached `<v>`
                                // and any multi-cell array / dynamic-array metadata.
                                self.register_verbatim_formula(
                                    coord,
                                    effective_src,
                                    meta_is_da,
                                    collab_is_cse,
                                    meta_array_ref,
                                    false,
                                );
                            }
                        }
                    }
                }
            }
        }
    }

    fn flush_pending_loaded_spill_ghosts(&mut self, preserve_edited: Option<&HashSet<CellCoord>>) {
        if self.pending_loaded_spill_ghosts.is_empty() {
            self.pending_loaded_spill_owners.clear();
            return;
        }
        let ghosts: Vec<CellCoord> = self.pending_loaded_spill_ghosts.drain().collect();
        let mut owners_to_eval: HashSet<CellCoord> = HashSet::new();
        for g in ghosts {
            if let Some(owner) = self.pending_loaded_spill_owners.remove(&g) {
                if self.bound_formulas.contains_key(&owner) {
                    owners_to_eval.insert(owner);
                }
            }
            if preserve_edited.is_some_and(|set| set.contains(&g)) {
                continue;
            }
            if let Some(sheet) = self.wb.sheet_mut(g.sheet) {
                if sheet.get_formula(g.row, g.col).is_none() {
                    sheet.set_value(g.row, g.col, CellValue::Empty);
                }
            }
        }
        self.pending_loaded_spill_owners.clear();
        for owner in owners_to_eval {
            self.calc.mark_loaded_formula_needs_eval(owner);
        }
    }

    fn flush_pending_loaded_spill_ghosts_for_volatiles(&mut self) {
        if self.pending_loaded_spill_ghosts.is_empty() {
            return;
        }
        let reachable = self.calc.cells_reachable_from_non_excluded_volatiles(
            &self.wb,
            &self.preserved_cached_volatiles,
        );
        if reachable.is_empty() {
            return;
        }
        let affected: Vec<(CellCoord, CellCoord)> = self
            .pending_loaded_spill_ghosts
            .iter()
            .filter_map(|&g| {
                let owner = *self.pending_loaded_spill_owners.get(&g)?;
                reachable.contains(&owner).then_some((g, owner))
            })
            .collect();
        for (g, owner) in affected {
            self.pending_loaded_spill_ghosts.remove(&g);
            self.pending_loaded_spill_owners.remove(&g);
            if let Some(sheet) = self.wb.sheet_mut(g.sheet) {
                if sheet.get_formula(g.row, g.col).is_none() {
                    sheet.set_value(g.row, g.col, CellValue::Empty);
                }
            }
            if self.bound_formulas.contains_key(&owner) {
                self.calc.mark_loaded_formula_needs_eval(owner);
            }
        }
    }

    #[cfg(not(feature = "collab"))]
    fn remove_formulas_on_deleted_rows(&mut self, sheet_id: SheetId, rows: &[RowId]) {
        let doomed: Vec<CellCoord> = self
            .bound_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id && rows.contains(&c.row))
            .collect();
        for coord in doomed {
            self.bound_formulas.remove(&coord);
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }
        let doomed_v: Vec<CellCoord> = self
            .verbatim_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id && rows.contains(&c.row))
            .collect();
        for coord in doomed_v {
            self.remove_verbatim_formula_entry(coord);
        }
    }

    #[cfg(not(feature = "collab"))]
    fn remove_formulas_on_deleted_cols(&mut self, sheet_id: SheetId, cols: &[ColId]) {
        let doomed: Vec<CellCoord> = self
            .bound_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id && cols.contains(&c.col))
            .collect();
        for coord in doomed {
            self.bound_formulas.remove(&coord);
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }
        let doomed_v: Vec<CellCoord> = self
            .verbatim_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id && cols.contains(&c.col))
            .collect();
        for coord in doomed_v {
            self.remove_verbatim_formula_entry(coord);
        }
    }

    #[cfg(not(feature = "collab"))]
    fn remove_formulas_on_deleted_sheet(&mut self, sheet_id: SheetId) {
        let doomed: Vec<CellCoord> = self
            .bound_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id)
            .collect();
        for coord in doomed {
            self.bound_formulas.remove(&coord);
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }
        let doomed_v: Vec<CellCoord> = self
            .verbatim_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id)
            .collect();
        for coord in doomed_v {
            self.remove_verbatim_formula_entry(coord);
        }
    }

    fn collect_sheet_spill_overlays(&self, sheet_id: SheetId) -> Vec<SpillOverlayInput> {
        let mut out = Vec::new();
        let Some(store) = self.wb.sheet(sheet_id) else {
            return out;
        };

        // Iterate ONLY active/blocked spill anchors on `sheet_id` (`O(S)` instead of `O(ALL_FORMULAS)`!).
        for coord in self.calc.spill_anchors_on_sheet(sheet_id) {
            let tuple = (coord.sheet, coord.row, coord.col);
            if let Some(rect) = self.calc.spill_rect_of(&self.wb, tuple) {
                if !rect.is_single_cell() {
                    out.push(SpillOverlayInput {
                        range: rect,
                        blocked: false,
                    });
                }
            } else if let Some(blockers) = self.calc.spill_blockers_of(tuple) {
                if let (Some(ar), Some(ac)) =
                    (store.rows.index_of(coord.row), store.cols.index_of(coord.col))
                {
                    let mut min_r = ar;
                    let mut max_r = ar;
                    let mut min_c = ac;
                    let mut max_c = ac;
                    for b in blockers {
                        if b.sheet == sheet_id {
                            if let (Some(br), Some(bc)) =
                                (store.rows.index_of(b.row), store.cols.index_of(b.col))
                            {
                                min_r = min_r.min(br);
                                max_r = max_r.max(br);
                                min_c = min_c.min(bc);
                                max_c = max_c.max(bc);
                            }
                        }
                    }
                    out.push(SpillOverlayInput {
                        range: VisualRect {
                            top_row: min_r,
                            left_col: min_c,
                            bottom_row: max_r,
                            right_col: max_c,
                        },
                        blocked: true,
                    });
                }
            }
        }
        out
    }

    #[inline]
    fn sheet_id_at(&self, sheet_idx: u16) -> Option<SheetId> {
        self.wb.sheets.get(sheet_idx as usize).map(|s| s.id)
    }

    #[inline]
    fn require_sheet_id(&self, sheet_idx: u16) -> Result<SheetId, WasmEngineError> {
        self.sheet_id_at(sheet_idx)
            .ok_or(WasmEngineError::SheetOutOfRange {
                sheet: sheet_idx,
                count: self.wb.sheets.len(),
            })
    }

    #[inline]
    fn update_calc_clock(&mut self, now_ms: f64) {
        self.rule_cache.invalidate_volatile();
        if now_ms.is_finite() && now_ms > 0.0 {
            self.last_now_ms = self.last_now_ms.max(now_ms);
            self.calc.set_clock_unix_ms(now_ms);
        }
    }

    fn generate_unique_sheet_name(&self) -> String {
        let vi = is_vi_locale_id(&self.locale_id);
        let zh = is_zh_locale_id(&self.locale_id);
        let mut idx = (self.wb.sheets.len() as u32).saturating_add(1);
        loop {
            let candidate = if vi {
                format!("Trang tính {idx}")
            } else if zh {
                format!("工作表{idx}")
            } else {
                format!("Sheet{idx}")
            };
            if self.wb.sheet_by_name(&candidate).is_none() {
                return candidate;
            }
            idx = idx.saturating_add(1);
        }
    }

    fn rebuild_sheet_spatial(&mut self, sheet_idx: usize) {
        if self.spatials.len() != self.wb.sheets.len()
            || self.spatial_stamps.len() != self.wb.sheets.len()
        {
            self.rebuild_all_spatials();
            return;
        }
        if let (Some(spatial), Some(sheet)) = (
            self.spatials.get_mut(sheet_idx),
            self.wb.sheets.get(sheet_idx),
        ) {
            spatial.rebuild_from_sheet(sheet);
            self.spatial_stamps[sheet_idx] = (
                sheet.id,
                sheet.rows.metric_epoch(),
                sheet.cols.metric_epoch(),
                sheet.frozen_rows,
                sheet.frozen_cols,
            );
            self.rule_cache.invalidate_sheet(sheet.id);
        }
        self.apply_active_local_filter_view_to_spatial(sheet_idx);
    }

    fn rebuild_all_spatials(&mut self) {
        let subtotals = self.calc.take_hidden_row_readers(&self.wb);
        if !subtotals.is_empty() {
            self.resync_formulas_and_recalc(&subtotals);
        }
        self.rule_cache.clear();
        self.spatials.clear();
        self.spatials.reserve(self.wb.sheets.len());
        self.spatial_stamps.clear();
        self.spatial_stamps.reserve(self.wb.sheets.len());
        for sheet in &self.wb.sheets {
            self.spatials.push(ViewportSpatialIndex::from_sheet(sheet));
            self.spatial_stamps.push((
                sheet.id,
                sheet.rows.metric_epoch(),
                sheet.cols.metric_epoch(),
                sheet.frozen_rows,
                sheet.frozen_cols,
            ));
        }
        self.reapply_all_active_local_filter_views();
    }

    fn ensure_spatials_synced(&mut self) {
        if self.spatials.len() != self.wb.sheets.len()
            || self.spatial_stamps.len() != self.wb.sheets.len()
        {
            self.rebuild_all_spatials();
            return;
        }
        let mut any_row_metric_changed = false;
        let mut dirty_sheets: Vec<SheetId> = Vec::new();
        for idx in 0..self.wb.sheets.len() {
            let sheet = &self.wb.sheets[idx];
            let stamp = (
                sheet.id,
                sheet.rows.metric_epoch(),
                sheet.cols.metric_epoch(),
                sheet.frozen_rows,
                sheet.frozen_cols,
            );
            let prev = self.spatial_stamps[idx];
            if prev.0 != stamp.0 {
                self.rebuild_all_spatials();
                return;
            }
            if prev != stamp {
                if prev.1 != stamp.1 {
                    any_row_metric_changed = true;
                }
                self.spatials[idx].rebuild_from_sheet(sheet);
                self.spatial_stamps[idx] = stamp;
                dirty_sheets.push(sheet.id);
            }
        }
        if any_row_metric_changed {
            let subtotals = self.calc.take_hidden_row_readers(&self.wb);
            if !subtotals.is_empty() {
                self.resync_formulas_and_recalc(&subtotals);
            }
        }
        if !dirty_sheets.is_empty() {
            self.rule_cache.invalidate_sheets(dirty_sheets);
            self.reapply_all_active_local_filter_views();
        }
    }

    fn sync_spatials_if_dimensions_grew(&mut self) {
        self.ensure_spatials_synced();
    }

    #[cfg(feature = "collab")]
    fn reconcile_formulas_if_rematerialized(&mut self) {
        if self.attached_epoch == self.collab.projection_epoch() {
            return;
        }
        self.reconcile_formulas_from_collab(&[]);
    }

    #[cfg(not(feature = "collab"))]
    fn capture_fallback_snapshot(&self) -> FallbackSnapshot {
        let mut formulas = Vec::with_capacity(self.bound_formulas.len());
        for (&coord, rec) in &self.bound_formulas {
            let live = self
                .canonical_formula_for_sheet(coord.sheet, rec.fid)
                .unwrap_or_else(|| rec.installed_a1.clone());
            formulas.push((
                coord,
                live,
                rec.is_cse_array,
                rec.loaded_is_dynamic_array,
                rec.loaded_array_ref,
            ));
        }
        let verbatim_formulas: Vec<_> = self
            .verbatim_formulas
            .iter()
            .map(|(&coord, vrec)| {
                (
                    coord,
                    vrec.xml_formula.clone(),
                    vrec.is_dynamic_array,
                    vrec.is_cse_array,
                    vrec.array_ref,
                    vrec.unshifted,
                )
            })
            .collect();

        // Strip transient dynamic-array spill ghosts and formula handles from the snapshot
        // `Workbook` while preserving cell styles/extras, so restoring into a fresh `CalcGraph`
        // never mistakes prior spill ghost values for user-entered constants (`#SPILL!`).
        let mut wb_clean = self.wb.clone();
        for sheet in &mut wb_clean.sheets {
            let sid = sheet.id;
            let mut to_clear_val = Vec::new();
            let mut to_clear_formula = Vec::new();
            for (_, _, rid, cid, view) in sheet.iter_populated_cells() {
                let coord = CellCoord::new(sid, rid, cid);
                let is_ghost = self.calc.is_spill_ghost((sid, rid, cid)).is_some()
                    || self.pending_loaded_spill_ghosts.contains(&coord);
                let is_verbatim = self.verbatim_formulas.contains_key(&coord);
                let has_formula =
                    view.formula.is_some() || self.bound_formulas.contains_key(&coord);
                let preserve_cached_formula = self
                    .bound_formulas
                    .get(&coord)
                    .and_then(|rec| self.calc.ast_of(rec.fid))
                    .is_some_and(|ast| {
                        self.calc
                            .ast_references_external_workbook(&self.wb, coord.sheet, ast)
                            || self
                                .calc
                                .ast_has_uncached_or_unparseable_dep(&self.wb, coord.sheet, ast)
                    });
                if is_ghost || (has_formula && !preserve_cached_formula && !is_verbatim) {
                    to_clear_val.push((rid, cid));
                }
                if view.formula.is_some() {
                    to_clear_formula.push((rid, cid));
                }
            }
            for (rid, cid) in to_clear_formula {
                sheet.set_formula(rid, cid, None);
            }
            for (rid, cid) in to_clear_val {
                sheet.set_value(rid, cid, CellValue::Empty);
            }
        }

        FallbackSnapshot {
            wb: wb_clean,
            formulas,
            verbatim_formulas,
        }
    }

    #[cfg(not(feature = "collab"))]
    fn restore_fallback_snapshot(&mut self, snap: FallbackSnapshot) {
        self.preserved_cached_volatiles.clear();
        let prev_tz = self.calc.timezone_offset_minutes();
        self.wb = snap.wb;
        self.pending_loaded_spill_ghosts.clear();
        self.pending_loaded_spill_owners.clear();
        self.calc = CalcGraph::with_culture(self.culture);
        self.calc.set_timezone_offset_minutes(prev_tz);
        if self.last_now_ms > 0.0 {
            self.calc.set_clock_unix_ms(self.last_now_ms);
        }
        self.calc
            .set_sheet_resolver(self.external_link_resolver.clone());
        self.bound_formulas.clear();
        self.verbatim_formulas.clear();
        self.verbatim_fid_to_coord.clear();
        for (coord, src, is_cse_array, loaded_is_dynamic_array, loaded_array_ref) in snap.formulas {
            let tuple = (coord.sheet, coord.row, coord.col);
            if let Ok(fid) = self.calc.parse_and_bind(&self.wb, tuple, &src) {
                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                    store.set_formula(coord.row, coord.col, Some(fid));
                }
                let anchored_ast = self
                    .calc
                    .ast_of(fid)
                    .map(|ast| detach_ast_strings(&self.wb, ast))
                    .unwrap_or(ExprAst::OmittedArg);
                let collab_src = encode_anchored_formula(&self.wb, &anchored_ast);
                self.bound_formulas.insert(
                    coord,
                    BoundFormulaRecord {
                        fid,
                        collab_src,
                        anchored_ast,
                        installed_a1: src,
                        is_cse_array,
                        loaded_is_dynamic_array,
                        loaded_array_ref,
                    },
                );
            }
        }
        for (coord, xml_formula, is_dynamic_array, is_cse_array, array_ref, unshifted) in
            snap.verbatim_formulas
        {
            self.register_verbatim_formula(
                coord,
                xml_formula,
                is_dynamic_array,
                is_cse_array,
                array_ref,
                unshifted,
            );
        }
        let _ = self.calc.recalculate_all(&mut self.wb);
        self.ensure_min_grid();
        self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
        self.rebuild_all_spatials();
    }
}

enum LoadSessionKind {
    Xlsx {
        loader: Option<Box<XlsxStreamLoader>>,
        recalculate: bool,
    },
    Csv {
        bytes: Option<Vec<u8>>,
        total_bytes: u64,
    },
    Ready {
        engine: Option<Box<WorkbookEngine>>,
        total_bytes: u64,
    },
}

/// Incremental, resumable `.xlsx`/`.csv` load session exported to WebAssembly so browser and
/// Desktop UI threads can step parsing in ~16–24 ms slices, report exact byte progress, and
/// remain 100% interactive without freezing or duplicating WASM linear memory.
#[wasm_bindgen]
pub struct WorkbookLoadSession {
    kind: LoadSessionKind,
}

#[wasm_bindgen]
impl WorkbookLoadSession {
    /// Validates headers and initializes an incremental load session for `bytes`.
    pub fn start(bytes: &[u8], recalculate: bool) -> Result<WorkbookLoadSession, JsValue> {
        Self::start_native(bytes, recalculate).map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Processes up to `max_items` shared strings or worksheet rows, returning `true` when ready
    /// for [`Self::finish`].
    pub fn step(&mut self, max_items: u32) -> Result<bool, JsValue> {
        self.step_native(max_items as usize)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Streamed uncompressed bytes processed so far.
    #[must_use]
    pub fn processed_bytes(&self) -> f64 {
        self.progress_parts().0 as f64
    }

    /// Total streamed uncompressed bytes declared in the archive.
    #[must_use]
    pub fn total_bytes(&self) -> f64 {
        self.progress_parts().1 as f64
    }

    /// Normalized progress ratio in `[0.0, 1.0]`.
    #[must_use]
    pub fn progress(&self) -> f64 {
        let (done, total, _) = self.progress_parts();
        if total == 0 {
            1.0
        } else {
            (done as f64 / total as f64).clamp(0.0, 1.0)
        }
    }

    /// Current loading phase (`"sharedStrings"`, `"worksheets"`, `"finalizing"`, or `"done"`).
    #[must_use]
    pub fn phase(&self) -> String {
        self.progress_parts().2.as_str().to_string()
    }

    /// Consumes the completed session and returns the ready [`WorkbookEngine`].
    pub fn finish(self) -> Result<WorkbookEngine, JsValue> {
        self.finish_native()
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }
}

impl WorkbookLoadSession {
    /// Pure-Rust native equivalent of [`Self::start`].
    pub fn start_native(bytes: &[u8], recalculate: bool) -> Result<Self, WasmEngineError> {
        if bytes.is_empty() {
            return Err(WasmEngineError::EmptyInput);
        }
        if bytes.len() > MAX_WASM_INPUT_BYTES {
            return Err(WasmEngineError::InputTooLarge {
                size: bytes.len(),
                max: MAX_WASM_INPUT_BYTES,
            });
        }
        match detect_format_magic(bytes) {
            SpreadsheetFileFormat::Xls => Err(WasmEngineError::LegacyXlsDetected),
            SpreadsheetFileFormat::Xlsx => {
                let opts = LoadOptions {
                    recalculate_on_load: recalculate,
                    ..LoadOptions::default()
                };
                let loader = XlsxStreamLoader::start(bytes.to_vec(), opts)?;
                Ok(Self {
                    kind: LoadSessionKind::Xlsx {
                        loader: Some(Box::new(loader)),
                        recalculate,
                    },
                })
            }
            SpreadsheetFileFormat::Csv => Ok(Self {
                kind: LoadSessionKind::Csv {
                    total_bytes: (bytes.len() as u64).max(1),
                    bytes: Some(bytes.to_vec()),
                },
            }),
        }
    }

    /// Pure-Rust native equivalent of [`Self::step`].
    pub fn step_native(&mut self, max_items: usize) -> Result<bool, WasmEngineError> {
        match &mut self.kind {
            LoadSessionKind::Ready { .. } => Ok(true),
            LoadSessionKind::Csv { bytes, total_bytes } => {
                let raw = bytes.take().unwrap_or_default();
                let engine = WorkbookEngine::load_csv_internal(&raw)?;
                let total = *total_bytes;
                self.kind = LoadSessionKind::Ready {
                    engine: Some(Box::new(engine)),
                    total_bytes: total,
                };
                Ok(true)
            }
            LoadSessionKind::Xlsx {
                loader,
                recalculate,
            } => {
                let Some(l) = loader.as_mut() else {
                    return Ok(true);
                };
                let done = l.step(max_items)?;
                if done {
                    let (_, total, _) = l.progress();
                    let recalc = *recalculate;
                    if let Some(owned_loader) = loader.take() {
                        let (wb, deferred) = owned_loader.finish()?;
                        let engine = WorkbookEngine::finalize_loaded_xlsx(wb, deferred, recalc)?;
                        self.kind = LoadSessionKind::Ready {
                            engine: Some(Box::new(engine)),
                            total_bytes: total,
                        };
                    }
                    Ok(true)
                } else {
                    Ok(false)
                }
            }
        }
    }

    /// Pure-Rust native equivalent of [`Self::finish`].
    pub fn finish_native(mut self) -> Result<WorkbookEngine, WasmEngineError> {
        while !matches!(self.kind, LoadSessionKind::Ready { .. }) {
            self.step_native(8_192)?;
        }
        match self.kind {
            LoadSessionKind::Ready { mut engine, .. } => engine
                .take()
                .map(|b| *b)
                .ok_or_else(|| WasmEngineError::Io("load session already consumed".to_string())),
            _ => Err(WasmEngineError::Io(
                "load session did not complete".to_string(),
            )),
        }
    }

    fn progress_parts(&self) -> (u64, u64, XlsxLoadPhase) {
        match &self.kind {
            LoadSessionKind::Xlsx { loader, .. } => match loader {
                Some(l) => l.progress(),
                None => (1, 1, XlsxLoadPhase::Done),
            },
            LoadSessionKind::Csv { total_bytes, .. } => (0, *total_bytes, XlsxLoadPhase::Worksheets),
            LoadSessionKind::Ready { total_bytes, .. } => {
                (*total_bytes, *total_bytes, XlsxLoadPhase::Done)
            }
        }
    }
}

fn push_json_str_array(out: &mut String, items: &[String]) {
    out.push('[');
    for (i, item) in items.iter().enumerate() {
        if i > 0 {
            out.push(',');
        }
        ui::push_json_str(out, item);
    }
    out.push(']');
}

fn verbatim_formula_references_local_sheet(formula: &str, sheet_name: &str) -> bool {
    use rspreadsheet_model::formula_refs::{
        FormulaPiece, is_external_sheet_piece, split_formula_refs,
    };
    let mut ext_ref_active = false;
    let mut prev_was_ext_colon = false;
    for piece in split_formula_refs(formula) {
        match piece {
            FormulaPiece::Sheet(s) => {
                if is_external_sheet_piece(s) || prev_was_ext_colon {
                    ext_ref_active = true;
                    prev_was_ext_colon = false;
                    continue;
                }
                ext_ref_active = false;
                prev_was_ext_colon = false;
                let Some(body) = s.strip_suffix('!') else {
                    continue;
                };
                let unquoted = rspreadsheet_model::unquote_sheet_name(body)
                    .unwrap_or_else(|| body.to_string());
                if rspreadsheet_model::excel_names_eq_ignore_case(&unquoted, sheet_name) {
                    return true;
                }
                if let Some((a, b)) = unquoted.split_once(':') {
                    if rspreadsheet_model::excel_names_eq_ignore_case(a, sheet_name)
                        || rspreadsheet_model::excel_names_eq_ignore_case(b, sheet_name)
                    {
                        return true;
                    }
                }
            }
            FormulaPiece::Cell { .. } | FormulaPiece::Rows { .. } | FormulaPiece::Cols { .. } => {
                prev_was_ext_colon = false;
            }
            FormulaPiece::Text(":") if ext_ref_active => {
                prev_was_ext_colon = true;
                ext_ref_active = false;
            }
            _ => {
                ext_ref_active = false;
                prev_was_ext_colon = false;
            }
        }
    }
    false
}

fn verbatim_formula_has_3d_local_sheet_range(formula: &str) -> bool {
    use rspreadsheet_model::formula_refs::{FormulaPiece, split_formula_refs};
    for piece in split_formula_refs(formula) {
        if let FormulaPiece::Sheet(s) = piece {
            let Some(body) = s.strip_suffix('!') else {
                continue;
            };
            let unquoted = rspreadsheet_model::unquote_sheet_name(body)
                .unwrap_or_else(|| body.to_string());
            if !unquoted.starts_with('[') && unquoted.contains(':') {
                return true;
            }
        }
    }
    false
}

fn format_unsupported_content_json(rep: &UnsupportedContentReport) -> String {
    let mut out = String::with_capacity(192);
    out.push_str("{\"hasUnsupported\":");
    out.push_str(if rep.has_unsupported() { "true" } else { "false" });
    out.push_str(",\"protectedSheets\":");
    push_json_str_array(&mut out, &rep.protected_sheets);
    out.push_str(",\"externalFormulaCount\":");
    out.push_str(&rep.external_formula_count.to_string());
    out.push_str(",\"externalFormulaSheets\":");
    push_json_str_array(&mut out, &rep.external_formula_sheets);
    out.push_str(",\"controlCount\":");
    out.push_str(&rep.control_count.to_string());
    out.push_str(",\"controlSheets\":");
    push_json_str_array(&mut out, &rep.control_sheets);
    out.push_str(",\"oleObjectCount\":");
    out.push_str(&rep.ole_object_count.to_string());
    out.push_str(",\"oleObjectSheets\":");
    push_json_str_array(&mut out, &rep.ole_object_sheets);
    out.push_str(",\"unshiftedFormulaCount\":");
    out.push_str(&rep.unshifted_formula_count.to_string());
    out.push_str(",\"unshiftedFormulaSheets\":");
    push_json_str_array(&mut out, &rep.unshifted_formula_sheets);
    out.push('}');
    out
}
