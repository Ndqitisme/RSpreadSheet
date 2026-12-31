//! `rspreadsheet-wasm` — Core WebAssembly facade (`WorkbookEngine`) uniting:
//! - `rspreadsheet-model`: `StableId` axes, `64`-row sparse chunks + `DenseNumericRow`, lossless `UnknownPartsStore`
//! - `rspreadsheet-locale`: pinned `vi-VN` / `en-US` `NumberCulture`, 1900/1904 dates, 15-digit IEEE 754 SSF formatting
//! - `rspreadsheet-calc`: incremental dirty-subgraph DAG, dynamic array spill (`#SPILL!`, `A1#`), and 506 Excel 365 functions
//! - `rspreadsheet-layout`: `O(log N)` Fenwick `ViewportSpatialIndex`, WCAG 4.5:1 `CellInkMap`, zero-copy Little-Endian `RSF1` v1 frames
//! - `rspreadsheet-xlsx`: pure-Rust OPC `.xlsx` reader/writer preserving Unknown Parts + `_xlfn.` + `XLDAPR` and SIMD RFC 4180 CSV
//! - `rspreadsheet-collab` (`collab` feature, enabled by default): 2D CRDT `CollabReplica`, per-peer transaction Undo/Redo, and `RSOP v1` delta sync.
//!
//! Legacy `.xls` (OLE2 BIFF8/BIFF5) is intentionally excluded from this core bundle so `calamine`
//! and `encoding_rs` never bloat initial startup; `load_bytes` detects OLE2 magic bytes and returns
//! `[WASM_LEGACY_XLS]` so `WasmBackendAdapter` lazy-loads `@rspreadsheet/wasm-xls` on demand.

#![forbid(unsafe_code)]
#![cfg_attr(not(test), deny(clippy::unwrap_used, clippy::expect_used))]
#![cfg_attr(target_arch = "wasm32", allow(clippy::incompatible_msrv))]

mod ask;
mod charts;
mod custom_functions;
mod data_tools;
pub mod error;
mod filter;
mod flash_fill;
pub use rspreadsheet_calc::formula_codec;
mod goal_seek;
mod heap;
#[cfg(feature = "collab")]
mod local_undo;
mod print_wasm;
mod rules;
mod smart_data;
pub mod tsv;
mod ui;

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::sync::Arc;
#[cfg(feature = "collab")]
use std::sync::atomic::{AtomicU32, Ordering};

#[cfg(feature = "collab")]
use rspreadsheet_calc::{BoundAxis, BoundSheet, BuiltinOrLambda};
use rspreadsheet_calc::{
    CalcGraph, ExprAst, FormulaDialect, SheetReferenceResolver, builtin_function_count,
    format_expr_ast, parse_formula, parse_formula_with_culture, scan_raw_external_workbook_indices,
    typed_date_format, typed_formula_format,
};
#[cfg(feature = "collab")]
use rspreadsheet_collab::{
    BOOTSTRAP_PEER_ID, CellContent, CollabReplica, CrdtOp, CrdtValue, FreezePanes, Hlc,
    LocalMutation, OpId, OpPayload, Record, RecordKey, StateVector,
};
use rspreadsheet_layout::{
    CellInkMap, FrameEncoder, RenderFrameInput, SpillOverlayInput, ThemePalette,
    RuleCache, RuleContext, ViewportSpatialIndex,
};
use rspreadsheet_locale::{
    LocaleId, NumberCulture, builtin_num_fmt_code, format_excel_text, format_excel_value,
    parse_date_input, round_15_significant, try_read_strict,
};
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    CellCoord, CellError, CellStyle, CellValue, ColId, CoordHashMap, CoordHashSet, EXCEL_MAX_COLS,
    EXCEL_MAX_ROWS, FormulaId, RowId, SheetId, SheetStore, SheetVisibility, VisualRect, Workbook,
};
#[cfg(feature = "collab")]
use rspreadsheet_model::{DrawingEdit, StableRange, StyleId, resolve_stable_range};
use rspreadsheet_xlsx::{
    DeferredFormula, FormulaExport, FormulaExportSource, LoadOptions, RSWB_MAGIC,
    RswbStreamDecoder, SpreadsheetFileFormat, UnsupportedContentReport, XlsxLoadPhase,
    XlsxStreamLoader, clear_unsupported_content, copy_preserved_sheet_protection,
    decode_hydrated_xlsx_bundle, detect_format_magic, encode_hydrated_xlsx_bundle,
    extract_external_link_count, extract_unsupported_content, extract_xf0_style,
    parse_external_link_cache, read_csv_streaming, read_xlsx_bytes, write_csv_bytes,
    write_xlsx_bytes_with_xf0,
};
use wasm_bindgen::prelude::*;

pub use error::{MAX_RSWB_INPUT_BYTES, MAX_WASM_INPUT_BYTES, WasmEngineError};
use formula_codec::{
    collect_pending_tail_grid_expansion, is_encoded_crdt_formula, project_anchored_ast,
    upgrade_anchored_ast_pending_tails,
};
#[cfg(not(feature = "collab"))]
use formula_codec::detach_ast_strings;
#[cfg(feature = "collab")]
use formula_codec::{
    CollabProjectionCtx, decode_anchored_formula, detach_ast_for_collab, encode_anchored_formula,
    find_unregistered_live_axes, is_bound_as_anchored, sync_wb_axis_watermarks_with_collab,
};
use heap::HeapAhead;
#[cfg(feature = "collab")]
use local_undo::{
    swap_rule_texts, DeletedCellSnapshot, DeletedColsSnapshot, DeletedRowsSnapshot,
    DeletedSheetSnapshot, LocalDeltaUndo, LocalUndoEntry, LocalUndoTx, RuleOwner, RuleTexts,
    SavedCellContent,
};
pub use tsv::parse_tsv_rows;

/// Active formula binding tracked by [`WorkbookEngine`]: retains the original un-shrunk
/// `StableId`-anchored [`ExprAst`] alongside its CRDT wire representation and currently installed
/// `CalcGraph` handle so concurrent CRDT structural shifts, far-tail/forward-sheet pure CRDT
/// projection, and `delete_rows` / `delete_cols` + `undo()` / `redo()` converge
/// and restore 100% of formula references.
struct BoundFormulaRecord {
    fid: FormulaId,
    /// Lazily formatted CRDT `StableId`-anchored wire string (`None` on initial file load so opening
    /// a 118,930-formula workbook skips 118,930 AST formatting passes and `String` allocations).
    collab_src: Option<String>,
    /// Lazily detached `StableId`-anchored AST (`None` on initial file load so `CalcGraph`'s own
    /// AST is not duplicated 118,930 times in WASM32 linear memory until structural/CRDT ops need it).
    anchored_ast: Option<ExprAst>,
    /// Lazily formatted canonical A1 fallback string (`None` on initial file load).
    installed_a1: Option<String>,
    /// Preserves legacy single-cell CSE (`<f t="array" ref="C10">` without `XLDAPR`) across export.
    is_cse_array: bool,
    /// Preserves legacy pre-`XLDAPR` Excel scalar implicit-intersection semantics across recalc/undo.
    is_legacy_implicit: bool,
    /// Preserves loaded OpenXML `XLDAPR` (`cm="1"`) flag when an array formula retains cached
    /// values without live spilling (e.g. uncached external array formula).
    loaded_is_dynamic_array: bool,
    /// Preserves loaded OpenXML `<f t="array" ref="...">` rectangle when an array formula retains
    /// cached values without live spilling.
    loaded_array_ref: Option<VisualRect>,
}

/// Wire-compatible CRDT formula prefix explicitly marking a loaded pre-`XLDAPR` legacy Excel
/// formula (`is_legacy_implicit = true`) without altering `RSOP v1` / `RSSN v2` / `RSF1` tags.
/// Its absence always implies modern Excel 365 dynamic-array semantics (`is_legacy_implicit = false`),
/// keeping existing `RSF1` / `RSV1` CRDT payloads 100% backwards-compatible.
#[cfg(feature = "collab")]
const CRDT_LEGACY_IMPLICIT_PREFIX: &str = "\x1fRSL1:";

#[cfg(feature = "collab")]
#[inline]
pub(crate) fn encode_crdt_formula_envelope(
    inner: &str,
    is_dynamic_array: bool,
    array_ref: Option<VisualRect>,
    is_legacy_implicit: bool,
) -> String {
    let with_array = rspreadsheet_model::formula_refs::encode_crdt_array_formula_meta(
        inner,
        is_dynamic_array,
        array_ref,
    );
    if is_legacy_implicit {
        format!("{CRDT_LEGACY_IMPLICIT_PREFIX}{with_array}")
    } else {
        with_array
    }
}

#[cfg(feature = "collab")]
#[inline]
pub(crate) fn decode_crdt_formula_envelope(stored: &str) -> (&str, bool, Option<VisualRect>, bool) {
    let (rest, is_legacy_implicit) = match stored.strip_prefix(CRDT_LEGACY_IMPLICIT_PREFIX) {
        Some(inner) => (inner, true),
        None => (stored, false),
    };
    let (decoded_src, is_da, array_ref) =
        rspreadsheet_model::formula_refs::decode_crdt_array_formula_meta(rest);
    (decoded_src, is_da, array_ref, is_legacy_implicit)
}

impl BoundFormulaRecord {
    #[inline]
    fn ensure_anchored_ast(&mut self, wb: &Workbook, calc: &CalcGraph) -> &mut ExprAst {
        let fid = self.fid;
        self.anchored_ast.get_or_insert_with(|| {
            #[cfg(feature = "collab")]
            {
                calc.ast_of(fid)
                    .map(|ast| detach_ast_for_collab(wb, ast))
                    .unwrap_or(ExprAst::OmittedArg)
            }
            #[cfg(not(feature = "collab"))]
            {
                calc.ast_of(fid)
                    .map(|ast| detach_ast_strings(wb, ast))
                    .unwrap_or(ExprAst::OmittedArg)
            }
        })
    }

    #[cfg(feature = "collab")]
    #[inline]
    fn resolved_collab_src(&self, wb: &Workbook, calc: &CalcGraph) -> String {
        if let Some(s) = &self.collab_src {
            return s.clone();
        }
        let raw = if let Some(ast) = &self.anchored_ast {
            encode_anchored_formula(wb, ast)
        } else {
            let detached = calc
                .ast_of(self.fid)
                .map(|ast| detach_ast_for_collab(wb, ast))
                .unwrap_or(ExprAst::OmittedArg);
            encode_anchored_formula(wb, &detached)
        };
        encode_crdt_formula_envelope(
            &raw,
            self.loaded_is_dynamic_array,
            self.loaded_array_ref,
            self.is_legacy_implicit,
        )
    }

    #[cfg(feature = "collab")]
    #[inline]
    fn ensure_collab_src(&mut self, wb: &Workbook, calc: &CalcGraph) -> &str {
        if self.collab_src.is_none() {
            let _ = self.ensure_anchored_ast(wb, calc);
            if let Some(ast) = &self.anchored_ast {
                let raw = encode_anchored_formula(wb, ast);
                self.collab_src = Some(encode_crdt_formula_envelope(
                    &raw,
                    self.loaded_is_dynamic_array,
                    self.loaded_array_ref,
                    self.is_legacy_implicit,
                ));
            }
        }
        self.collab_src.as_deref().unwrap_or("")
    }
}

/// Initial pre-materialized CRDT/engine row floor per worksheet (`100` rows; `WasmBackendAdapter`
/// calls `ensure_grid(sheet, 1_000, 26)` on top for the Google Sheets `1,000 × 26` viewport floor
/// without emitting trailing blank rows in `.xlsx` or `.csv` exports).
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

struct CalcFormulaExportAdapter<'a> {
    wb: &'a Workbook,
    calc: &'a CalcGraph,
    bound_formulas: &'a CoordHashMap<CellCoord, BoundFormulaRecord>,
    verbatim_formulas: &'a CoordHashMap<CellCoord, VerbatimFormulaRecord>,
    pending_loaded_spill_owners: &'a HashMap<CellCoord, CellCoord>,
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
            if rec.is_cse_array && !rec.loaded_is_dynamic_array {
                exp.is_dynamic_array = false;
            } else if rec.loaded_is_dynamic_array {
                exp.is_dynamic_array = true;
            }
            let has_live_spill = self
                .calc
                .spill_rect_of(self.wb, (coord.sheet, coord.row, coord.col))
                .is_some();
            if !has_live_spill {
                if let Some(rect) = rec.loaded_array_ref {
                    let preserve_loaded_rect = exp.spill_ref.is_none()
                        || rec.is_cse_array
                        || (!self.pending_loaded_spill_owners.is_empty()
                            && self
                                .pending_loaded_spill_owners
                                .values()
                                .any(|&owner| owner == coord))
                        || self.calc.ast_of(formula_id).is_some_and(|ast| {
                            self.calc
                                .ast_has_uncached_or_unparseable_dep(self.wb, coord.sheet, ast)
                        });
                    if preserve_loaded_rect {
                        let a = rspreadsheet_model::format_a1(
                            rect.top_row,
                            rect.left_col,
                            false,
                            false,
                        );
                        let b = rspreadsheet_model::format_a1(
                            rect.bottom_row,
                            rect.right_col,
                            false,
                            false,
                        );
                        exp.spill_ref = Some(if a == b { a } else { format!("{a}:{b}") });
                    }
                } else if exp.spill_ref.is_none() && !exp.is_dynamic_array && rec.is_cse_array {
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
    formulas: Vec<(CellCoord, String, bool, bool, bool, Option<VisualRect>)>,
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
    let format = typed_date_format(culture, serial.fract() != 0.0);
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
    /// Tracks cells recently typed manually per `(SheetId, ColId)` so Flash Fill (`Ctrl+E`)
    /// knows which rows are user examples even when overwriting an already-populated column.
    recent_flash_seeds: smart_data::RecentFlashSeeds,
    geometry_epochs: RefCell<HashMap<SheetId, (print_wasm::LayoutGeometryStamp, u32)>>,
    /// Last non-zero physical clock timestamp seen by the engine (used for clockless batch ops).
    last_now_ms: f64,
    /// Cells copied last, see `copy_range`.
    clip: Option<ui::Clip>,
    js_callbacks: custom_functions::CallbackHandles,
    /// Tracks active `StableId`-anchored formula bindings per live formula cell so
    /// ASTs survive row/column insertions & deletions across CRDT peers and `undo`/`redo`.
    bound_formulas: CoordHashMap<CellCoord, BoundFormulaRecord>,
    /// Unparseable formulas preserved verbatim outside `CalcGraph` under high-bit `FormulaId`s.
    verbatim_formulas: CoordHashMap<CellCoord, VerbatimFormulaRecord>,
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
    /// `false` right after `.xlsx`/`.csv`/`RSWB` import so large workbooks defer the `O(cells)` CRDT
    /// replica bootstrap until collaboration sync or a complex structural operation runs.
    #[cfg(feature = "collab")]
    collab_bootstrapped: bool,
    /// Lightweight delta-based Undo/Redo stack active while `!collab_bootstrapped`.
    #[cfg(feature = "collab")]
    local_undo: LocalDeltaUndo,
    /// Lazy cache populated only when a `&self` CRDT reader (`collab_state_vector`,
    /// `collab_export_delta`) executes before any `&mut self` mutation; moved directly into
    /// `self.collab` on the first CRDT mutation with zero duplicate work.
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
            recent_flash_seeds: smart_data::RecentFlashSeeds::default(),
            geometry_epochs: RefCell::new(HashMap::new()),
            last_now_ms: 0.0,
            clip: None,
            js_callbacks: custom_functions::CallbackHandles::default(),
            bound_formulas: CoordHashMap::default(),
            verbatim_formulas: CoordHashMap::default(),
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
            local_undo: LocalDeltaUndo::default(),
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

    /// Loads an `.xlsx` (OPC ZIP `PK\x03\x04`), flat hydrated `RSWB\x01`, or `.csv`/`.tsv` byte buffer into a new `WorkbookEngine`.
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

    /// Exports the live workbook, formulas, and `xf0` default style as a flat little-endian
    /// `RSWB\x01` binary bundle (`0` XML formatting and `0` DEFLATE compression in WASM32) so
    /// native hosts can serialize `.xlsx` on a background thread.
    #[must_use]
    pub fn export_rswb(&self) -> Vec<u8> {
        self.export_rswb_native()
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
        self.insert_within_outline(sheet, false, at_row, count, now_ms, Self::insert_rows_plain);
    }

    fn insert_rows_plain(&mut self, sheet: u16, at_row: u32, count: u32, now_ms: f64) {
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
        let overflow = cur_rows
            .max(at_row)
            .saturating_add(count)
            .saturating_sub(EXCEL_MAX_ROWS);
        if overflow > 0 {
            if let Ok(true) = self.end_can_give_way(sheet, false, at_row, count) {
                self.begin_edit_group();
                self.drop_blank_end(sheet, false, cur_rows - overflow, overflow, now_ms);
                self.insert_rows_plain(sheet, at_row, count, now_ms);
                self.end_edit_group();
            }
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
        if self.use_collab_for_mutation() {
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
            self.reconcile_formulas_from_collab(&[]);
        } else {
            let peer_id = self.collab.peer_id();
            let bases = self.rule_bases(sheet_id);
            let Some(inserted) = self.wb.sheet_mut(sheet_id).and_then(|store| {
                store.insert_rows_at(at_row, count, peer_id).ok()?;
                let end = (at_row + count).min(store.rows.len()) as usize;
                Some(store.rows.as_slice()[at_row as usize..end].to_vec())
            }) else {
                return;
            };
            let seq = self.local_undo.alloc_structural_seq();
            self.local_undo.begin_group();
            self.local_undo
                .record_entry(LocalUndoEntry::RemoveInsertedRows {
                    seq,
                    sheet: sheet_id,
                    at_row,
                    rows: inserted,
                });
            let place = |i| (if i < at_row { i } else { i + count }, true);
            self.shift_rule_formulas(sheet_id, true, &bases, &place);
            self.local_undo.end_group();
            self.flush_pending_loaded_spill_ghosts(None);
            let _ = self.calc.recalculate_after_shift(&mut self.wb, sheet_id);
            self.rule_cache.clear();
            self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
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
            self.resync_formulas_and_recalc(&[]);
        }

        self.mark_verbatim_formulas_unshifted_for_axis_edit(sheet_id);
        self.rebuild_sheet_spatial(sheet as usize);
    }

    /// Deletes `count` rows starting at visual index `at_row` on `sheet`, shrinking formula ranges
    /// (or producing `#REF!` when entire referenced spans are deleted) and updating CRDT/Undo & spatials.
    pub fn delete_rows(&mut self, sheet: u16, at_row: u32, count: u32, now_ms: f64) {
        if count > 0 {
            self.delete_row_spans(sheet, &[at_row, at_row.saturating_add(count - 1)], now_ms);
        }
    }

    /// Deletes several separate stretches of rows as one edit. `spans` holds the first and last visual
    /// index of each, from top to bottom.
    pub fn delete_row_spans(&mut self, sheet: u16, spans: &[u32], now_ms: f64) {
        let Some(sheet_id) = self.sheet_id_at(sheet) else {
            return;
        };
        let rows_to_delete: Vec<RowId> = self.wb.sheet(sheet_id).map_or_else(Vec::new, |store| {
            let rows = store.rows.as_slice();
            spans
                .as_chunks::<2>()
                .0
                .iter()
                .flat_map(|span| {
                    let end = (span[1] as usize).saturating_add(1).min(rows.len());
                    rows.get(span[0] as usize..end).unwrap_or_default()
                })
                .copied()
                .collect()
        });
        if rows_to_delete.is_empty() {
            return;
        }
        let without_filters = self.filter_state_if(sheet, |state, header| {
            if rows_to_delete.contains(&header) {
                state.column_filters.clear();
            }
        });
        if let Some(state) = without_filters {
            self.begin_edit_group();
            if self.apply_filter_state(sheet, state, now_ms).is_ok() {
                self.delete_row_spans(sheet, spans, now_ms);
            }
            self.end_edit_group();
            return;
        }
        #[cfg(feature = "collab")]
        let mut moved_rules = RuleTexts::new();

        let now_u64 = sanitize_now_ms(now_ms);
        self.update_calc_clock(now_ms);

        #[cfg(feature = "collab")]
        if self.use_collab_for_mutation() {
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
        } else if let Some(snapshot) =
            self.execute_offline_delete_rows(sheet_id, &rows_to_delete, Some(&mut moved_rules))
        {
            let seq = self.local_undo.alloc_structural_seq();
            self.local_undo.begin_group();
            self.local_undo
                .record_entry(LocalUndoEntry::RestoreDeletedRows {
                    seq,
                    snapshot: Box::new(snapshot),
                });
            self.record_rule_texts(moved_rules);
            self.local_undo.end_group();
        } else {
            return;
        }

        #[cfg(not(feature = "collab"))]
        {
            let _ = now_u64;
            let _ = self.upgrade_bound_formulas_pending_tails();
            let snap = self.capture_fallback_snapshot();
            for span in spans.chunks_exact(2).rev() {
                let count = span[1].saturating_sub(span[0]).saturating_add(1);
                self.calc
                    .on_before_remove_rows(&self.wb, sheet_id, span[0], count);
            }
            self.remove_formulas_on_deleted_rows(sheet_id, &rows_to_delete);
            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                store.remove_rows(&rows_to_delete);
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
        self.insert_within_outline(sheet, true, at_col, count, now_ms, Self::insert_cols_plain);
    }

    fn insert_cols_plain(&mut self, sheet: u16, at_col: u32, count: u32, now_ms: f64) {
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
        let overflow = cur_cols
            .max(at_col)
            .saturating_add(count)
            .saturating_sub(EXCEL_MAX_COLS);
        if overflow > 0 {
            if let Ok(true) = self.end_can_give_way(sheet, true, at_col, count) {
                self.begin_edit_group();
                self.drop_blank_end(sheet, true, cur_cols - overflow, overflow, now_ms);
                self.insert_cols_plain(sheet, at_col, count, now_ms);
                self.end_edit_group();
            }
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
        if self.use_collab_for_mutation() {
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
            self.reconcile_formulas_from_collab(&[]);
        } else {
            let peer_id = self.collab.peer_id();
            let bases = self.rule_bases(sheet_id);
            let Some(inserted) = self.wb.sheet_mut(sheet_id).and_then(|store| {
                store.insert_cols_at(at_col, count, peer_id).ok()?;
                let end = (at_col + count).min(store.cols.len()) as usize;
                Some(store.cols.as_slice()[at_col as usize..end].to_vec())
            }) else {
                return;
            };
            let seq = self.local_undo.alloc_structural_seq();
            self.local_undo.begin_group();
            self.local_undo
                .record_entry(LocalUndoEntry::RemoveInsertedCols {
                    seq,
                    sheet: sheet_id,
                    at_col,
                    cols: inserted,
                });
            let place = |i| (if i < at_col { i } else { i + count }, true);
            self.shift_rule_formulas(sheet_id, false, &bases, &place);
            self.local_undo.end_group();
            self.flush_pending_loaded_spill_ghosts(None);
            let _ = self.calc.recalculate_after_shift(&mut self.wb, sheet_id);
            self.rule_cache.clear();
            self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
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
            self.resync_formulas_and_recalc(&[]);
        }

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
        let without_filters = self.filter_state_if(sheet, |state, _| {
            state
                .column_filters
                .retain(|f| !cols_to_delete.contains(&f.col));
        });
        if let Some(state) = without_filters {
            self.begin_edit_group();
            if self.apply_filter_state(sheet, state, now_ms).is_ok() {
                self.delete_cols(sheet, at_col, count, now_ms);
            }
            self.end_edit_group();
            return;
        }

        #[cfg(feature = "collab")]
        let mut moved_rules = RuleTexts::new();

        let now_u64 = sanitize_now_ms(now_ms);
        self.update_calc_clock(now_ms);

        #[cfg(feature = "collab")]
        if self.use_collab_for_mutation() {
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
        } else if let Some(snapshot) =
            self.execute_offline_delete_cols(sheet_id, &cols_to_delete, Some(&mut moved_rules))
        {
            let seq = self.local_undo.alloc_structural_seq();
            self.local_undo.begin_group();
            self.local_undo
                .record_entry(LocalUndoEntry::RestoreDeletedCols {
                    seq,
                    snapshot: Box::new(snapshot),
                });
            self.record_rule_texts(moved_rules);
            self.local_undo.end_group();
        } else {
            return;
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
                store.remove_cols(&cols_to_delete);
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

    /// Position in the undo history: an edit that can be undone moves it up, an undo down.
    #[cfg(feature = "collab")]
    pub fn undo_depth(&self) -> u32 {
        if self.collab_bootstrapped {
            self.collab.undo_manager().undo_depth() as u32
        } else {
            self.local_undo.depth()
        }
    }

    /// Reverts the latest local transaction (preserving newer collaborator edits in CRDT mode),
    /// restoring cell values & formulas and recalculating the DAG.
    pub fn undo(&mut self, now_ms: f64) -> bool {
        self.update_calc_clock(now_ms);

        #[cfg(feature = "collab")]
        {
            if !self.use_collab_for_mutation() {
                let Some(tx) = self.local_undo.pop_undo() else {
                    return false;
                };
                let inverse = self.apply_local_undo_tx(tx);
                self.local_undo.push_redo(inverse);
                return true;
            }
            if !self.collab.undo_manager().can_undo() {
                return false;
            }
            let now_u64 = sanitize_now_ms(now_ms);
            let oplog_before = self.collab.oplog_len();
            let dirty = self.collab.undo(&mut self.wb, now_u64);
            let restyled = self.cells_only_restyled(oplog_before);
            let changed = self.collab.oplog_len() > oplog_before || !dirty.is_empty();
            if changed {
                for &coord in &dirty {
                    self.recent_flash_seeds.remove(coord);
                }
                self.reconcile_formulas_after_undo(&dirty, &restyled);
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
            self.recent_flash_seeds.clear_all();
            true
        }
    }

    /// Re-applies the latest undone local transaction, restoring values & formulas and recalculating the DAG.
    pub fn redo(&mut self, now_ms: f64) -> bool {
        self.update_calc_clock(now_ms);

        #[cfg(feature = "collab")]
        {
            if !self.use_collab_for_mutation() {
                let Some(tx) = self.local_undo.pop_redo() else {
                    return false;
                };
                let inverse = self.apply_local_undo_tx(tx);
                self.local_undo.push_undo_from_redo(inverse);
                return true;
            }
            if !self.collab.undo_manager().can_redo() {
                return false;
            }
            let now_u64 = sanitize_now_ms(now_ms);
            let oplog_before = self.collab.oplog_len();
            let dirty = self.collab.redo(&mut self.wb, now_u64);
            let restyled = self.cells_only_restyled(oplog_before);
            let changed = self.collab.oplog_len() > oplog_before || !dirty.is_empty();
            if changed {
                self.reconcile_formulas_after_undo(&dirty, &restyled);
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
        if self.use_collab_for_mutation() {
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
            self.reconcile_formulas_from_collab(&[]);
        } else {
            let prev_active = self.wb.active_sheet;
            if let Ok(sid) = self.wb.add_sheet(resolved_name.clone()) {
                if let Some(store) = self.wb.sheet_mut(sid) {
                    let _ = store.ensure_grid_size(MIN_VIEWPORT_GRID_ROWS, MIN_VIEWPORT_GRID_COLS);
                }
                let seq = self.local_undo.alloc_structural_seq();
                self.local_undo.record_entry(LocalUndoEntry::RemoveAddedSheet {
                    seq,
                    sheet: sid,
                    prev_active_sheet: prev_active,
                });
                self.reproject_all_live_formulas();
                let _ = self.calc.recalculate_all(&mut self.wb);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
            }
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
            self.resync_formulas_and_recalc(&[]);
        }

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
        if self.use_collab_for_mutation() {
            if self
                .collab
                .try_apply_local_mutation(
                    &mut self.wb,
                    LocalMutation::RemoveSheet { sheet: sheet_id },
                    0,
                )
                .is_err()
            {
                return false;
            }
            self.reconcile_formulas_from_collab(&[]);
        } else {
            let texts = self.break_rule_formulas(sheet_id);
            let Some(snapshot) = self.execute_offline_remove_sheet(sheet_id) else {
                return false;
            };
            let seq = self.local_undo.alloc_structural_seq();
            self.local_undo.begin_group();
            self.local_undo
                .record_entry(LocalUndoEntry::RestoreDeletedSheet {
                    seq,
                    snapshot: Box::new(snapshot),
                });
            self.record_rule_texts(texts);
            self.local_undo.end_group();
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
        self.recent_flash_seeds.clear_sheet(sheet_id);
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
        let snap = self.collab.export_compacted_snapshot(&self.wb);
        let mut next_replica = CollabReplica::new(safe_id).without_drift_limit();
        if next_replica
            .import_compacted_snapshot(&mut self.wb, &snap)
            .is_ok()
        {
            if !saved_media.is_empty() {
                next_replica.restore_local_media(&mut self.wb, saved_media);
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

    /// Total number of built-in Excel & Excel 365 functions supported by `rspreadsheet-calc` (`506`).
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
        let is_rswb = bytes.starts_with(&RSWB_MAGIC);
        let max_allowed = if is_rswb {
            MAX_RSWB_INPUT_BYTES
        } else {
            MAX_WASM_INPUT_BYTES
        };
        if bytes.len() > max_allowed {
            return Err(WasmEngineError::InputTooLarge {
                size: bytes.len(),
                max: max_allowed,
            });
        }

        if is_rswb {
            let (wb, deferred, xf0_style) = decode_hydrated_xlsx_bundle(bytes)?;
            return Self::finalize_loaded_xlsx_with_xf0(wb, deferred, recalculate, xf0_style);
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
        wb: Workbook,
        deferred_formulas: Vec<DeferredFormula>,
        recalculate: bool,
    ) -> Result<WorkbookEngine, WasmEngineError> {
        Self::finalize_loaded_xlsx_with_xf0(wb, deferred_formulas, recalculate, None)
    }

    fn finalize_loaded_xlsx_with_xf0(
        mut wb: Workbook,
        deferred_formulas: Vec<DeferredFormula>,
        recalculate: bool,
        xf0_override: Option<CellStyle>,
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
        let xf0_style = xf0_override.or_else(|| extract_xf0_style(&wb));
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
                Some(Arc::new(ext_cache))
            };
        let mut calc = CalcGraph::with_culture(culture);
        calc.set_sheet_resolver(external_link_resolver.clone());
        calc.reserve_formulas(deferred_formulas.len());
        let mut bound_formulas =
            CoordHashMap::with_capacity_and_hasher(deferred_formulas.len(), Default::default());
        let mut verbatim_formulas: CoordHashMap<CellCoord, VerbatimFormulaRecord> =
            CoordHashMap::default();
        let mut verbatim_fid_to_coord: HashMap<FormulaId, CellCoord> = HashMap::new();
        let mut next_verbatim_fid: u32 = VERBATIM_FORMULA_ID_BASE;
        let recalculate_requested = recalculate;
        let mut formula_seeds = if recalculate_requested {
            Vec::with_capacity(deferred_formulas.len())
        } else {
            Vec::new()
        };
        let has_multi_cell_array = deferred_formulas
            .iter()
            .any(|df| df.array_ref.is_some_and(|r| !r.is_single_cell()));
        let formula_coord_set: HashSet<CellCoord> = if has_multi_cell_array {
            deferred_formulas.iter().map(|df| df.coord).collect()
        } else {
            HashSet::new()
        };

        // Collect non-anchor cells inside OpenXML `<f t="array" ref="...">` spill rectangles ONLY
        // for formulas that bind into `CalcGraph` AND whose dependencies are fully recalculable
        // locally/from cache. Unparseable verbatim array formulas and uncached-external array
        // formulas retain their non-anchor cached `<v>` results untouched!
        let mut loaded_spill_ghosts: HashSet<CellCoord> = HashSet::new();
        let mut loaded_spill_owners: HashMap<CellCoord, CellCoord> = HashMap::new();
        let mut uncached_coords: CoordHashSet<CellCoord> = CoordHashSet::default();

        // Consume `deferred_formulas` by value so every `DeferredFormula` string pair is freed
        // incrementally as `CalcGraph` and `bound_formulas` populate (`0` duplicate formula buffer peak!).
        for df in deferred_formulas {
            if df.needs_recalc {
                uncached_coords.insert(df.coord);
            } else if !uncached_coords.is_empty() {
                uncached_coords.remove(&df.coord);
            }
            let cell_tuple = (df.coord.sheet, df.coord.row, df.coord.col);
            let is_legacy_implicit = !df.is_dynamic_array && df.array_ref.is_none();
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
                calc.set_legacy_implicit_intersection(fid, is_legacy_implicit);
                if let (false, Some(rect)) = (df.is_dynamic_array, df.array_ref) {
                    calc.set_array_area(df.coord, rect.row_span(), rect.col_span());
                }
                if let Some(rect) = df.array_ref.filter(|rect| !rect.is_single_cell()) {
                    let can_recompute_spill = calc.ast_of(fid).is_some_and(|ast| {
                        !calc.ast_has_uncached_or_unparseable_dep(&wb, df.coord.sheet, ast)
                    });
                    if let Some(sheet) = wb.sheet(df.coord.sheet).filter(|_| can_recompute_spill) {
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
                if let Some(sheet) = wb.sheet_mut(df.coord.sheet) {
                    sheet.set_formula(df.coord.row, df.coord.col, Some(fid));
                }
                bound_formulas.insert(
                    df.coord,
                    BoundFormulaRecord {
                        fid,
                        collab_src: None,
                        anchored_ast: None,
                        installed_a1: None,
                        is_cse_array: !df.is_dynamic_array && df.array_ref.is_some(),
                        is_legacy_implicit,
                        loaded_is_dynamic_array: df.is_dynamic_array,
                        loaded_array_ref: df.array_ref,
                    },
                );
                if recalculate_requested {
                    formula_seeds.push(cell_tuple);
                }
            } else {
                // Preserve unparseable formula verbatim under a disjoint high-bit `FormulaId`,
                // keeping its cached `<v>` (`Number`/`Text`/`Bool`/`Error`) completely untouched.
                let trimmed = df.formula.trim();
                let xml_formula = trimmed.strip_prefix('=').unwrap_or(trimmed).to_string();
                // The reader numbered its formulas from 0, which clashes with the graph's ids: a
                // cell that gets no formula here must not keep that number.
                if let Some(sheet) = wb.sheet_mut(df.coord.sheet) {
                    sheet.set_formula(df.coord.row, df.coord.col, None);
                }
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
        drop(formula_coord_set);

        ui::mark_rows_hidden_by_hand(&mut wb, &culture);

        // Always keep `CollabReplica` unbootstrapped (`collab_bootstrapped = false`) on load:
        // single-user edits and Undo/Redo run directly through `LocalDeltaUndo` in `< 1 ms` and
        // `~64-128 B/cell`, deferring `O(cells)` CRDT bootstrap until LAN collaboration or a
        // complex structural operation explicitly needs it.
        let mut saved_ghost_values: Vec<(CellCoord, CellValue)> =
            Vec::with_capacity(loaded_spill_ghosts.len());
        for &g in &loaded_spill_ghosts {
            if let Some(sheet) = wb.sheet_mut(g.sheet) {
                let prev = sheet.get_value(g.row, g.col);
                if !prev.is_empty() {
                    saved_ghost_values.push((g, prev));
                    sheet.set_value(g.row, g.col, CellValue::Empty);
                }
            }
        }
        #[cfg(feature = "collab")]
        let collab = CollabReplica::new(alloc_distinct_peer_id());
        #[cfg(feature = "collab")]
        let collab_bootstrapped = false;

        // A formula kept as text wins its cell over one that was read, when a file has both.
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
        let preserved_cached_volatiles: HashSet<CellCoord> = if recalculate_requested {
            HashSet::new()
        } else {
            bound_formulas
                .keys()
                .copied()
                .filter(|&coord| !uncached_coords.contains(&coord) && calc.is_volatile_coord(coord))
                .collect()
        };
        let any_uncached_on_load = !uncached_coords.is_empty();
        let should_eval_on_load = recalculate_requested || any_uncached_on_load;
        let (
            pending_loaded_spill_ghosts,
            pending_loaded_spill_owners,
            has_uncached_formulas,
        ) = if should_eval_on_load && !bound_formulas.is_empty() {
            let (pending_ghosts, pending_owners) = if recalculate_requested {
                let _ = calc.recalculate_dirty(&mut wb, &formula_seeds);
                (HashSet::new(), HashMap::new())
            } else {
                let mut uncached_seeds = Vec::with_capacity(uncached_coords.len());
                for &coord in bound_formulas.keys() {
                    if uncached_coords.contains(&coord) {
                        uncached_seeds.push((coord.sheet, coord.row, coord.col));
                    } else {
                        calc.mark_loaded_formula_cached(coord);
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
            let still_uncached = uncached_coords
                .iter()
                .any(|c| !bound_formulas.contains_key(c));
            drop(uncached_coords);
            (pending_ghosts, pending_owners, still_uncached)
        } else {
            drop(uncached_coords);
            calc.mark_all_loaded_formulas_cached(&wb);
            for (g, val) in saved_ghost_values {
                if let Some(sheet) = wb.sheet_mut(g.sheet) {
                    sheet.set_value(g.row, g.col, val);
                }
            }
            (loaded_spill_ghosts, loaded_spill_owners, any_uncached_on_load)
        };
        drop(formula_seeds);

        #[cfg(feature = "collab")]
        let init_formula_values = {
            let mut vals = if recalculate_requested {
                CoordHashMap::default()
            } else {
                CoordHashMap::with_capacity_and_hasher(bound_formulas.len(), Default::default())
            };
            for (&coord, rec) in &mut bound_formulas {
                if !recalculate_requested {
                    let v0 = wb
                        .sheet(coord.sheet)
                        .map_or(CellValue::Empty, |s| s.get_value(coord.row, coord.col));
                    vals.insert(coord, v0);
                }
                if calc
                    .ast_of(rec.fid)
                    .is_some_and(ast_has_pending_tail_or_named_sheet)
                {
                    rec.anchored_ast = calc
                        .ast_of(rec.fid)
                        .map(|ast| detach_ast_for_collab(&wb, ast));
                }
            }
            vals
        };
        #[cfg(feature = "collab")]
        let local_undo = LocalDeltaUndo::from_loaded_workbook(&wb, init_formula_values);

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
            recent_flash_seeds: smart_data::RecentFlashSeeds::default(),
            geometry_epochs: RefCell::new(HashMap::new()),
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
            local_undo,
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
        #[cfg(feature = "collab")]
        let local_undo = LocalDeltaUndo::from_loaded_workbook(&wb, CoordHashMap::default());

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
            recent_flash_seeds: smart_data::RecentFlashSeeds::default(),
            geometry_epochs: RefCell::new(HashMap::new()),
            last_now_ms: 0.0,
            clip: None,
            js_callbacks: custom_functions::CallbackHandles::default(),
            bound_formulas: CoordHashMap::default(),
            verbatim_formulas: CoordHashMap::default(),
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
            local_undo,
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
        calc: &CalcGraph,
        peer_id: u32,
        formula_coords: &[CellCoord],
        bound_formulas: &CoordHashMap<CellCoord, BoundFormulaRecord>,
        verbatim_formulas: &CoordHashMap<CellCoord, VerbatimFormulaRecord>,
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
                    (rec.resolved_collab_src(wb, calc), rec.is_cse_array)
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

    /// Returns `true` when the internal CRDT [`CollabReplica`] has been bootstrapped.
    #[must_use]
    pub fn is_collab_bootstrapped(&self) -> bool {
        #[cfg(feature = "collab")]
        {
            self.collab_bootstrapped
        }
        #[cfg(not(feature = "collab"))]
        {
            false
        }
    }

    #[cfg(feature = "collab")]
    fn sorted_live_formula_coords(&self) -> Vec<CellCoord> {
        let mut sheet_order: HashMap<SheetId, usize> = HashMap::with_capacity(self.wb.sheets.len());
        for (idx, sh) in self.wb.sheets.iter().enumerate() {
            sheet_order.insert(sh.id, idx);
        }
        let mut coords: Vec<CellCoord> = Vec::with_capacity(
            self.bound_formulas.len() + self.verbatim_formulas.len(),
        );
        coords.extend(self.bound_formulas.keys().copied());
        for &c in self.verbatim_formulas.keys() {
            if !self.bound_formulas.contains_key(&c) {
                coords.push(c);
            }
        }
        coords.compact_sort_by_key(|c| {
            let s_pos = sheet_order.get(&c.sheet).copied().unwrap_or(usize::MAX);
            let (r_pos, c_pos) = self
                .wb
                .sheet(c.sheet)
                .map(|sh| {
                    (
                        sh.rows.index_of(c.row).unwrap_or(u32::MAX),
                        sh.cols.index_of(c.col).unwrap_or(u32::MAX),
                    )
                })
                .unwrap_or((u32::MAX, u32::MAX));
            (s_pos, r_pos, c_pos, c.sheet.0, c.row.0, c.col.0)
        });
        coords
    }

    #[cfg(feature = "collab")]
    fn collect_live_spill_ghost_coords(&self) -> Vec<CellCoord> {
        let mut ghosts: HashSet<CellCoord> = self.pending_loaded_spill_ghosts.clone();
        for sh in &self.wb.sheets {
            for anchor in self.calc.spill_anchors_on_sheet(sh.id) {
                let tuple = (anchor.sheet, anchor.row, anchor.col);
                if let Some(rect) = self.calc.spill_rect_of(&self.wb, tuple) {
                    if !rect.is_single_cell() {
                        for vr in rect.top_row..=rect.bottom_row {
                            for vc in rect.left_col..=rect.right_col {
                                if let Some((rid, cid)) = sh.cell_ids_at(vr, vc) {
                                    let c = CellCoord::new(sh.id, rid, cid);
                                    if c != anchor
                                        && !self.bound_formulas.contains_key(&c)
                                        && !self.verbatim_formulas.contains_key(&c)
                                    {
                                        ghosts.insert(c);
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }
        ghosts.into_iter().collect()
    }

    /// Returns `true` when mutations should route through [`CollabReplica`], promoting an already
    /// populated `lazy_collab_cache` (created by an earlier `collab_export_delta` or
    /// `collab_state_vector` call) in `O(1)` without re-bootstrapping.
    #[cfg(feature = "collab")]
    #[inline]
    pub(crate) fn use_collab_for_mutation(&mut self) -> bool {
        if !self.collab_bootstrapped
            && (self.lazy_collab_cache.get_mut().is_some()
                || self.local_undo.should_promote_to_collab())
        {
            self.ensure_collab_bootstrapped();
        }
        self.collab_bootstrapped
    }

    #[cfg(feature = "collab")]
    fn capture_forward_op_from_cursor(
        &self,
        entry: &LocalUndoEntry,
        wb_cursor: &Workbook,
        cur_bound: &CoordHashMap<CellCoord, BoundFormulaRecord>,
        cur_verbatim: &CoordHashMap<CellCoord, VerbatimFormulaRecord>,
    ) -> LocalUndoEntry {
        match entry {
            LocalUndoEntry::CellContent { coord, .. } => {
                let next_content = if let Some(rec) = cur_bound.get(coord) {
                    let cached_value = wb_cursor
                        .sheet(coord.sheet)
                        .map_or(CellValue::Empty, |s| s.get_value(coord.row, coord.col));
                    let formula_a1 = match &rec.installed_a1 {
                        Some(s) => s.clone(),
                        None => Self::canonical_formula_from_calc(
                            &self.calc,
                            wb_cursor,
                            coord.sheet,
                            rec.fid,
                        )
                        .unwrap_or_default(),
                    };
                    SavedCellContent::BoundFormula {
                        formula_a1,
                        cached_value,
                        is_cse_array: rec.is_cse_array,
                        is_legacy_implicit: rec.is_legacy_implicit,
                        loaded_is_dynamic_array: rec.loaded_is_dynamic_array,
                        loaded_array_ref: rec.loaded_array_ref,
                    }
                } else if let Some(vrec) = cur_verbatim.get(coord) {
                    let cached_value = wb_cursor
                        .sheet(coord.sheet)
                        .map_or(CellValue::Empty, |s| s.get_value(coord.row, coord.col));
                    SavedCellContent::VerbatimFormula {
                        display_formula: vrec.display_formula.clone(),
                        cached_value,
                        is_dynamic_array: vrec.is_dynamic_array,
                        is_cse_array: vrec.is_cse_array,
                        array_ref: vrec.array_ref,
                        unshifted: vrec.unshifted,
                    }
                } else {
                    let val = wb_cursor
                        .sheet(coord.sheet)
                        .map_or(CellValue::Empty, |s| s.get_value(coord.row, coord.col));
                    SavedCellContent::Plain(val)
                };
                LocalUndoEntry::CellContent {
                    coord: *coord,
                    prev: next_content,
                }
            }
            LocalUndoEntry::CellStyle { coord, .. } => {
                let st = wb_cursor
                    .sheet(coord.sheet)
                    .map_or(StyleId::DEFAULT, |s| s.get_style(coord.row, coord.col));
                LocalUndoEntry::CellStyle {
                    coord: *coord,
                    prev_style: st,
                }
            }
            LocalUndoEntry::CellComment { coord, .. } => {
                let c = wb_cursor
                    .sheet(coord.sheet)
                    .and_then(|s| s.get_comment(coord.row, coord.col).cloned());
                LocalUndoEntry::CellComment {
                    coord: *coord,
                    prev_comment: c,
                }
            }
            LocalUndoEntry::CellHyperlink { coord, .. } => {
                let h = wb_cursor
                    .sheet(coord.sheet)
                    .and_then(|s| s.get_hyperlink(coord.row, coord.col).cloned());
                LocalUndoEntry::CellHyperlink {
                    coord: *coord,
                    prev_link: h,
                }
            }
            LocalUndoEntry::RowMetric { sheet, row, .. } => {
                let m = wb_cursor
                    .sheet(*sheet)
                    .map_or_else(Default::default, |s| s.rows.metric_of(*row));
                LocalUndoEntry::RowMetric {
                    sheet: *sheet,
                    row: *row,
                    prev_metric: m,
                }
            }
            LocalUndoEntry::ColMetric { sheet, col, .. } => {
                let m = wb_cursor
                    .sheet(*sheet)
                    .map_or_else(Default::default, |s| s.cols.metric_of(*col));
                LocalUndoEntry::ColMetric {
                    sheet: *sheet,
                    col: *col,
                    prev_metric: m,
                }
            }
            LocalUndoEntry::BulkRowVisibility { sheet, .. } => {
                let (row_count, prev_packed) = wb_cursor.sheet(*sheet).map_or_else(
                    || (0, Vec::new()),
                    |s| (s.rows.len(), ui::capture_sheet_row_visibility_packed(s)),
                );
                LocalUndoEntry::BulkRowVisibility {
                    sheet: *sheet,
                    row_count,
                    prev_packed,
                }
            }
            LocalUndoEntry::AutoFilter { sheet, .. } => {
                let f = wb_cursor.sheet(*sheet).and_then(|s| s.auto_filter.clone());
                LocalUndoEntry::AutoFilter {
                    sheet: *sheet,
                    prev_filter: f,
                }
            }
            LocalUndoEntry::SheetMerges { sheet, .. } => {
                let m = wb_cursor
                    .sheet(*sheet)
                    .map_or_else(Vec::new, |s| s.merges.clone());
                LocalUndoEntry::SheetMerges {
                    sheet: *sheet,
                    prev_merges: m,
                }
            }
            LocalUndoEntry::ConditionalFormat { sheet, id, .. } => {
                let r = wb_cursor.sheet(*sheet).and_then(|s| {
                    s.conditional_formats
                        .iter()
                        .enumerate()
                        .find(|(_, rule)| rule.id == *id)
                        .map(|(idx, rule)| (idx, rule.clone()))
                });
                LocalUndoEntry::ConditionalFormat {
                    sheet: *sheet,
                    id: *id,
                    prev_rule: r,
                }
            }
            LocalUndoEntry::DataValidation { sheet, id, .. } => {
                let r = wb_cursor.sheet(*sheet).and_then(|s| {
                    s.data_validations
                        .iter()
                        .enumerate()
                        .find(|(_, rule)| rule.id == *id)
                        .map(|(idx, rule)| (idx, rule.clone()))
                });
                LocalUndoEntry::DataValidation {
                    sheet: *sheet,
                    id: *id,
                    prev_rule: r,
                }
            }
            LocalUndoEntry::DefinedName {
                scope, lower_name, ..
            } => {
                let d = wb_cursor
                    .defined_names
                    .iter()
                    .enumerate()
                    .find(|(_, n)| n.scope == *scope && n.name.to_lowercase() == *lower_name)
                    .map(|(idx, n)| (idx, n.clone()));
                LocalUndoEntry::DefinedName {
                    scope: *scope,
                    lower_name: lower_name.clone(),
                    prev_defined: d,
                }
            }
            LocalUndoEntry::PageSetup { sheet, .. } => {
                let ps = wb_cursor
                    .sheet(*sheet)
                    .map_or_else(Default::default, |s| s.page_setup.clone());
                LocalUndoEntry::PageSetup {
                    sheet: *sheet,
                    prev_setup: Box::new(ps),
                }
            }
            LocalUndoEntry::Drawing { sheet, id, .. } => LocalUndoEntry::Drawing {
                sheet: *sheet,
                id: *id,
                prev: wb_cursor
                    .sheet(*sheet)
                    .and_then(|s| s.drawings.iter().find(|d| d.id == *id))
                    .map(|d| Box::new(d.clone())),
            },
            LocalUndoEntry::SheetRename { seq, sheet, .. } => {
                let cur_name = wb_cursor
                    .sheet(*sheet)
                    .map_or_else(String::new, |s| s.name.clone());
                LocalUndoEntry::SheetRename {
                    seq: *seq,
                    sheet: *sheet,
                    prev_name: cur_name,
                }
            }
            LocalUndoEntry::SheetOrder { seq, .. } => LocalUndoEntry::SheetOrder {
                seq: *seq,
                prev_order: wb_cursor.sheets.iter().map(|s| s.id).collect(),
            },
            LocalUndoEntry::SheetProps { seq, sheet, .. } => {
                let (vis, col) = wb_cursor
                    .sheet(*sheet)
                    .map_or((SheetVisibility::Visible, None), |s| {
                        (s.visible, s.tab_color_argb)
                    });
                LocalUndoEntry::SheetProps {
                    seq: *seq,
                    sheet: *sheet,
                    prev_visible: vis,
                    prev_tab_color: col,
                }
            }
            LocalUndoEntry::RemoveInsertedRows {
                seq,
                sheet,
                at_row,
                rows,
            } => LocalUndoEntry::ReinsertRows {
                seq: *seq,
                sheet: *sheet,
                at_row: *at_row,
                rows: rows.clone(),
            },
            LocalUndoEntry::RestoreDeletedRows { seq, snapshot } => {
                let rids: Vec<RowId> = snapshot.rows.iter().map(|&(r, _)| r).collect();
                LocalUndoEntry::ReapplyDeleteRows {
                    seq: *seq,
                    sheet: snapshot.sheet,
                    padding_count: snapshot.appended_padding_rows.len() as u32,
                    rows: rids,
                }
            }
            LocalUndoEntry::RemoveInsertedCols {
                seq,
                sheet,
                at_col,
                cols,
            } => LocalUndoEntry::ReinsertCols {
                seq: *seq,
                sheet: *sheet,
                at_col: *at_col,
                cols: cols.clone(),
            },
            LocalUndoEntry::RestoreDeletedCols { seq, snapshot } => {
                let cids: Vec<ColId> = snapshot.cols.iter().map(|&(c, _)| c).collect();
                LocalUndoEntry::ReapplyDeleteCols {
                    seq: *seq,
                    sheet: snapshot.sheet,
                    padding_count: snapshot.appended_padding_cols.len() as u32,
                    cols: cids,
                }
            }
            other => other.clone(),
        }
    }

    #[cfg(feature = "collab")]
    fn rollback_entry_on_cursor(
        &self,
        entry: &LocalUndoEntry,
        wb_cursor: &mut Workbook,
        cur_bound: &mut CoordHashMap<CellCoord, BoundFormulaRecord>,
        cur_verbatim: &mut CoordHashMap<CellCoord, VerbatimFormulaRecord>,
        next_vfid: &mut u32,
    ) {
        match entry {
            LocalUndoEntry::CellContent { coord, prev } => {
                cur_bound.remove(coord);
                cur_verbatim.remove(coord);
                match prev {
                    SavedCellContent::Plain(val) => {
                        if let Some(store) = wb_cursor.sheet_mut(coord.sheet) {
                            let st = store.get_style(coord.row, coord.col);
                            store.set_cell(coord.row, coord.col, val.clone(), None, st);
                        }
                    }
                    SavedCellContent::BoundFormula {
                        formula_a1,
                        cached_value,
                        is_cse_array,
                        is_legacy_implicit,
                        loaded_is_dynamic_array,
                        loaded_array_ref,
                    } => {
                        if let Ok(ast) = parse_formula(wb_cursor, coord.sheet, formula_a1) {
                            let anchored_ast = detach_ast_for_collab(wb_cursor, &ast);
                            cur_bound.insert(
                                *coord,
                                BoundFormulaRecord {
                                    fid: FormulaId(1),
                                    collab_src: None,
                                    anchored_ast: Some(anchored_ast),
                                    installed_a1: Some(formula_a1.clone()),
                                    is_cse_array: *is_cse_array,
                                    is_legacy_implicit: *is_legacy_implicit,
                                    loaded_is_dynamic_array: *loaded_is_dynamic_array,
                                    loaded_array_ref: *loaded_array_ref,
                                },
                            );
                            if let Some(store) = wb_cursor.sheet_mut(coord.sheet) {
                                let st = store.get_style(coord.row, coord.col);
                                store.set_cell(
                                    coord.row,
                                    coord.col,
                                    cached_value.clone(),
                                    Some(FormulaId(1)),
                                    st,
                                );
                            }
                        }
                    }
                    SavedCellContent::VerbatimFormula {
                        display_formula,
                        cached_value,
                        is_dynamic_array,
                        is_cse_array,
                        array_ref,
                        unshifted,
                    } => {
                        let vfid = FormulaId(*next_vfid);
                        *next_vfid = next_vfid.saturating_add(1);
                        let trimmed = display_formula.trim();
                        let xml_formula = trimmed.strip_prefix('=').unwrap_or(trimmed).to_string();
                        cur_verbatim.insert(
                            *coord,
                            VerbatimFormulaRecord {
                                fid: vfid,
                                xml_formula,
                                display_formula: display_formula.clone(),
                                is_dynamic_array: *is_dynamic_array,
                                is_cse_array: *is_cse_array,
                                array_ref: *array_ref,
                                unshifted: *unshifted,
                            },
                        );
                        if let Some(store) = wb_cursor.sheet_mut(coord.sheet) {
                            let st = store.get_style(coord.row, coord.col);
                            store.set_cell(
                                coord.row,
                                coord.col,
                                cached_value.clone(),
                                Some(vfid),
                                st,
                            );
                        }
                    }
                }
            }
            LocalUndoEntry::CellStyle { coord, prev_style } => {
                if let Some(store) = wb_cursor.sheet_mut(coord.sheet) {
                    store.set_style(coord.row, coord.col, *prev_style);
                }
            }
            LocalUndoEntry::CellComment {
                coord,
                prev_comment,
            } => {
                if let Some(store) = wb_cursor.sheet_mut(coord.sheet) {
                    store.set_comment(coord.row, coord.col, prev_comment.clone());
                }
            }
            LocalUndoEntry::CellHyperlink { coord, prev_link } => {
                if let Some(store) = wb_cursor.sheet_mut(coord.sheet) {
                    store.set_hyperlink(coord.row, coord.col, prev_link.clone());
                }
            }
            LocalUndoEntry::RowMetric {
                sheet,
                row,
                prev_metric,
            } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.rows.set_metric(*row, *prev_metric);
                }
            }
            LocalUndoEntry::ColMetric {
                sheet,
                col,
                prev_metric,
            } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.cols.set_metric(*col, *prev_metric);
                }
            }
            LocalUndoEntry::BulkRowVisibility {
                sheet,
                row_count,
                prev_packed,
            } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    ui::apply_packed_row_visibility(store, 0, *row_count, prev_packed);
                }
            }
            LocalUndoEntry::AutoFilter { sheet, prev_filter } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.auto_filter = prev_filter.clone();
                }
            }
            LocalUndoEntry::SheetMerges { sheet, prev_merges } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.merges = prev_merges.clone();
                }
            }
            LocalUndoEntry::ConditionalFormat {
                sheet,
                id,
                prev_rule,
            } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.conditional_formats.retain(|r| r.id != *id);
                    if let Some((idx, rule)) = prev_rule {
                        let pos = (*idx).min(store.conditional_formats.len());
                        store.conditional_formats.insert(pos, rule.clone());
                    }
                }
            }
            LocalUndoEntry::DataValidation {
                sheet,
                id,
                prev_rule,
            } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.data_validations.retain(|r| r.id != *id);
                    if let Some((idx, rule)) = prev_rule {
                        let pos = (*idx).min(store.data_validations.len());
                        store.data_validations.insert(pos, rule.clone());
                    }
                }
            }
            LocalUndoEntry::DefinedName {
                scope,
                lower_name,
                prev_defined,
            } => {
                wb_cursor
                    .defined_names
                    .retain(|n| n.scope != *scope || n.name.to_lowercase() != *lower_name);
                if let Some((idx, dn)) = prev_defined {
                    let pos = (*idx).min(wb_cursor.defined_names.len());
                    wb_cursor.defined_names.insert(pos, dn.clone());
                }
            }
            LocalUndoEntry::PageSetup { sheet, prev_setup } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.page_setup = (**prev_setup).clone();
                }
            }
            LocalUndoEntry::Drawing { sheet, id, prev } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.swap_drawing(*id, prev.clone());
                }
            }
            LocalUndoEntry::SheetRename {
                sheet, prev_name, ..
            } => {
                let _ = wb_cursor.rename_sheet(*sheet, prev_name);
            }
            LocalUndoEntry::SheetOrder { prev_order, .. } => {
                let mut reordered = Vec::with_capacity(wb_cursor.sheets.len());
                for &id in prev_order {
                    if let Some(pos) = wb_cursor.sheets.iter().position(|s| s.id == id) {
                        reordered.push(wb_cursor.sheets.remove(pos));
                    }
                }
                reordered.append(&mut wb_cursor.sheets);
                wb_cursor.sheets = reordered;
            }
            LocalUndoEntry::RuleTexts { texts, .. } => {
                swap_rule_texts(wb_cursor, &mut texts.clone());
            }
            LocalUndoEntry::SheetProps {
                sheet,
                prev_visible,
                prev_tab_color,
                ..
            } => {
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.visible = *prev_visible;
                    store.tab_color_argb = *prev_tab_color;
                }
            }
            LocalUndoEntry::RemoveInsertedRows { sheet, rows, .. } => {
                let row_set: HashSet<RowId> = rows.iter().copied().collect();
                cur_bound.retain(|c, _| !(c.sheet == *sheet && row_set.contains(&c.row)));
                cur_verbatim.retain(|c, _| !(c.sheet == *sheet && row_set.contains(&c.row)));
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.remove_rows(rows);
                }
            }
            LocalUndoEntry::RestoreDeletedRows { snapshot, .. } => {
                let sheet_id = snapshot.sheet;
                let rids: Vec<RowId> = snapshot.rows.iter().map(|&(r, _)| r).collect();
                if let Some(store) = wb_cursor.sheet_mut(sheet_id) {
                    store.remove_rows(&snapshot.appended_padding_rows);
                    store.rows.insert_runs(&snapshot.runs, &rids);
                    for &(rid, metric) in &snapshot.rows {
                        store.rows.set_metric(rid, metric);
                    }
                    store.page_setup = snapshot.page_setup.clone();
                    store.merges.clear();
                    for &m in &snapshot.merges {
                        let _ = store.add_merge(m);
                    }
                    store.auto_filter = snapshot.auto_filter.clone();
                    store.conditional_formats = snapshot.conditional_formats.clone();
                    store.data_validations = snapshot.data_validations.clone();
                    store.tables = snapshot.tables.clone();
                    store.drawings = snapshot.drawings.clone();
                }
                for cell in &snapshot.cells {
                    let coord = CellCoord::new(sheet_id, cell.row, cell.col);
                    self.rollback_entry_on_cursor(
                        &LocalUndoEntry::CellContent {
                            coord,
                            prev: cell.content.clone(),
                        },
                        wb_cursor,
                        cur_bound,
                        cur_verbatim,
                        next_vfid,
                    );
                    if let Some(store) = wb_cursor.sheet_mut(sheet_id) {
                        store.set_style(cell.row, cell.col, cell.style);
                        if let Some(extra) = cell.extra.clone() {
                            store.set_rich_text(cell.row, cell.col, extra.rich_text);
                            store.set_comment(cell.row, cell.col, extra.comment);
                            store.set_hyperlink(cell.row, cell.col, extra.hyperlink);
                            store.set_checkbox(cell.row, cell.col, extra.checkbox);
                        }
                    }
                }
                for (idx, (coord, pre_ast)) in snapshot.pre_shrink_asts.iter().enumerate() {
                    if let Some(rec) = cur_bound.get_mut(coord) {
                        let prev_anch = snapshot
                            .prev_anchored_asts
                            .get(idx)
                            .and_then(|(c, a)| (*c == *coord).then_some(a.clone()))
                            .flatten();
                        let anchored =
                            prev_anch.unwrap_or_else(|| detach_ast_for_collab(wb_cursor, pre_ast));
                        let a1 = project_anchored_ast(wb_cursor, None, coord.sheet, &anchored);
                        rec.anchored_ast = Some(anchored);
                        rec.installed_a1 = Some(a1);
                        rec.collab_src = None;
                    }
                }
            }
            LocalUndoEntry::RemoveInsertedCols { sheet, cols, .. } => {
                let col_set: HashSet<ColId> = cols.iter().copied().collect();
                cur_bound.retain(|c, _| !(c.sheet == *sheet && col_set.contains(&c.col)));
                cur_verbatim.retain(|c, _| !(c.sheet == *sheet && col_set.contains(&c.col)));
                if let Some(store) = wb_cursor.sheet_mut(*sheet) {
                    store.remove_cols(cols);
                }
            }
            LocalUndoEntry::RestoreDeletedCols { snapshot, .. } => {
                let sheet_id = snapshot.sheet;
                let cids: Vec<ColId> = snapshot.cols.iter().map(|&(c, _)| c).collect();
                if let Some(store) = wb_cursor.sheet_mut(sheet_id) {
                    store.remove_cols(&snapshot.appended_padding_cols);
                    store.cols.insert_runs(&snapshot.runs, &cids);
                    for &(cid, metric) in &snapshot.cols {
                        store.cols.set_metric(cid, metric);
                    }
                    store.page_setup = snapshot.page_setup.clone();
                    store.merges.clear();
                    for &m in &snapshot.merges {
                        let _ = store.add_merge(m);
                    }
                    store.auto_filter = snapshot.auto_filter.clone();
                    store.conditional_formats = snapshot.conditional_formats.clone();
                    store.data_validations = snapshot.data_validations.clone();
                    store.tables = snapshot.tables.clone();
                    store.drawings = snapshot.drawings.clone();
                }
                for cell in &snapshot.cells {
                    let coord = CellCoord::new(sheet_id, cell.row, cell.col);
                    self.rollback_entry_on_cursor(
                        &LocalUndoEntry::CellContent {
                            coord,
                            prev: cell.content.clone(),
                        },
                        wb_cursor,
                        cur_bound,
                        cur_verbatim,
                        next_vfid,
                    );
                    if let Some(store) = wb_cursor.sheet_mut(sheet_id) {
                        store.set_style(cell.row, cell.col, cell.style);
                        if let Some(extra) = cell.extra.clone() {
                            store.set_rich_text(cell.row, cell.col, extra.rich_text);
                            store.set_comment(cell.row, cell.col, extra.comment);
                            store.set_hyperlink(cell.row, cell.col, extra.hyperlink);
                            store.set_checkbox(cell.row, cell.col, extra.checkbox);
                        }
                    }
                }
                for (idx, (coord, pre_ast)) in snapshot.pre_shrink_asts.iter().enumerate() {
                    if let Some(rec) = cur_bound.get_mut(coord) {
                        let prev_anch = snapshot
                            .prev_anchored_asts
                            .get(idx)
                            .and_then(|(c, a)| (*c == *coord).then_some(a.clone()))
                            .flatten();
                        let anchored =
                            prev_anch.unwrap_or_else(|| detach_ast_for_collab(wb_cursor, pre_ast));
                        let a1 = project_anchored_ast(wb_cursor, None, coord.sheet, &anchored);
                        rec.anchored_ast = Some(anchored);
                        rec.installed_a1 = Some(a1);
                        rec.collab_src = None;
                    }
                }
            }
            _ => {}
        }
    }

    #[cfg(feature = "collab")]
    fn apply_forward_op_to_replica(
        &self,
        replica: &mut CollabReplica,
        wb_base: &mut Workbook,
        target_state: &LocalUndoEntry,
        before_merges_opt: Option<&[rspreadsheet_model::MergedRegion]>,
        now_u64: u64,
    ) {
        match target_state {
            LocalUndoEntry::CellContent { coord, prev } => {
                let _ = replica.register_axes(&self.wb, *coord, now_u64);
                match prev {
                    SavedCellContent::Plain(val) => {
                        let crdt_val = CrdtValue::from_model(val, &self.wb);
                        let _ = replica.try_apply_local_mutation(
                            wb_base,
                            LocalMutation::SetCell {
                                sheet: coord.sheet,
                                row: coord.row,
                                col: coord.col,
                                value: crdt_val,
                                formula: None,
                            },
                            now_u64,
                        );
                    }
                    SavedCellContent::BoundFormula {
                        formula_a1,
                        is_cse_array,
                        is_legacy_implicit,
                        loaded_is_dynamic_array,
                        loaded_array_ref,
                        ..
                    } => {
                        let parsed_opt = parse_formula(&self.wb, coord.sheet, formula_a1).ok();
                        if let Some(ast) = parsed_opt {
                            let mut anchored_ast = detach_ast_for_collab(&self.wb, &ast);
                            let _ = upgrade_anchored_ast_pending_tails(
                                &self.wb,
                                Some(replica),
                                coord.sheet,
                                &mut anchored_ast,
                            );
                            let unreg = find_unregistered_live_axes(
                                &self.wb,
                                replica,
                                coord.sheet,
                                &anchored_ast,
                            );
                            for (ref_sid, miss_r, miss_c) in unreg {
                                if let Some(r_u) = miss_r {
                                    if let Some(m) =
                                        self.wb.sheet(ref_sid).map(|s| s.rows.metric_of(r_u))
                                    {
                                        let _ = replica.try_apply_local_mutation(
                                            wb_base,
                                            LocalMutation::SetRowMetric {
                                                sheet: ref_sid,
                                                row: r_u,
                                                metric: m,
                                            },
                                            now_u64,
                                        );
                                    }
                                }
                                if let Some(c_u) = miss_c {
                                    if let Some(m) =
                                        self.wb.sheet(ref_sid).map(|s| s.cols.metric_of(c_u))
                                    {
                                        let _ = replica.try_apply_local_mutation(
                                            wb_base,
                                            LocalMutation::SetColMetric {
                                                sheet: ref_sid,
                                                col: c_u,
                                                metric: m,
                                            },
                                            now_u64,
                                        );
                                    }
                                }
                            }
                            let raw_collab_src = encode_anchored_formula(&self.wb, &anchored_ast);
                            let collab_src = encode_crdt_formula_envelope(
                                &raw_collab_src,
                                *loaded_is_dynamic_array,
                                *loaded_array_ref,
                                *is_legacy_implicit,
                            );
                            let mutation = if *is_cse_array {
                                LocalMutation::SetCellContent {
                                    sheet: coord.sheet,
                                    row: coord.row,
                                    col: coord.col,
                                    content: CellContent {
                                        value: CrdtValue::Empty,
                                        formula: Some(collab_src),
                                        is_cse_array: true,
                                    },
                                }
                            } else {
                                LocalMutation::SetCell {
                                    sheet: coord.sheet,
                                    row: coord.row,
                                    col: coord.col,
                                    value: CrdtValue::Empty,
                                    formula: Some(collab_src),
                                }
                            };
                            let _ = replica.try_apply_local_mutation(wb_base, mutation, now_u64);
                        }
                    }
                    SavedCellContent::VerbatimFormula {
                        display_formula,
                        cached_value,
                        is_dynamic_array,
                        is_cse_array,
                        array_ref,
                        ..
                    } => {
                        let crdt_val = CrdtValue::from_model(cached_value, &self.wb);
                        let encoded =
                            rspreadsheet_model::formula_refs::encode_crdt_array_formula_meta(
                                display_formula,
                                *is_dynamic_array,
                                *array_ref,
                            );
                        let mutation = if *is_cse_array {
                            LocalMutation::SetCellContent {
                                sheet: coord.sheet,
                                row: coord.row,
                                col: coord.col,
                                content: CellContent {
                                    value: crdt_val,
                                    formula: Some(encoded),
                                    is_cse_array: true,
                                },
                            }
                        } else {
                            LocalMutation::SetCell {
                                sheet: coord.sheet,
                                row: coord.row,
                                col: coord.col,
                                value: crdt_val,
                                formula: Some(encoded),
                            }
                        };
                        let _ = replica.try_apply_local_mutation(wb_base, mutation, now_u64);
                    }
                }
            }
            LocalUndoEntry::CellStyle { coord, prev_style } => {
                let _ = replica.register_axes(&self.wb, *coord, now_u64);
                let st = self.wb.styles.get(*prev_style).clone();
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetStyle {
                        sheet: coord.sheet,
                        row: coord.row,
                        col: coord.col,
                        style: st,
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::CellComment {
                coord,
                prev_comment,
            } => {
                let _ = replica.register_axes(&self.wb, *coord, now_u64);
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetComment {
                        sheet: coord.sheet,
                        row: coord.row,
                        col: coord.col,
                        comment: prev_comment.clone(),
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::CellHyperlink { coord, prev_link } => {
                let _ = replica.register_axes(&self.wb, *coord, now_u64);
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetRecord {
                        key: RecordKey::Hyperlink(*coord),
                        record: prev_link.clone().map(Record::Hyperlink),
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::RowMetric {
                sheet,
                row,
                prev_metric,
            } => {
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetRowMetric {
                        sheet: *sheet,
                        row: *row,
                        metric: *prev_metric,
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::ColMetric {
                sheet,
                col,
                prev_metric,
            } => {
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetColMetric {
                        sheet: *sheet,
                        col: *col,
                        metric: *prev_metric,
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::BulkRowVisibility {
                sheet,
                row_count,
                prev_packed,
            } => {
                let mut updates = Vec::new();
                if let Some(store) = wb_base.sheet(*sheet) {
                    for off in 0..*row_count {
                        let Some(rid) = store.rows.id_at(off) else {
                            break;
                        };
                        let cur = store.rows.metric_of(rid);
                        let next = ui::with_row_vis_nibble(cur, prev_packed, off);
                        if next != cur {
                            updates.push((rid, next));
                        }
                    }
                }
                for (rid, metric) in updates {
                    let _ = replica.try_apply_local_mutation(
                        wb_base,
                        LocalMutation::SetRowMetric {
                            sheet: *sheet,
                            row: rid,
                            metric,
                        },
                        now_u64,
                    );
                }
            }
            LocalUndoEntry::AutoFilter { sheet, prev_filter } => {
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetAutoFilter {
                        sheet: *sheet,
                        filter: prev_filter.clone(),
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::SheetMerges {
                sheet,
                prev_merges: after_merges,
            } => {
                let cur_in_base: Vec<rspreadsheet_model::MergedRegion> = match before_merges_opt {
                    Some(b) => b.to_vec(),
                    None => wb_base
                        .sheet(*sheet)
                        .map_or_else(Vec::new, |s| s.merges.clone()),
                };
                for old_m in &cur_in_base {
                    if !after_merges.contains(old_m) {
                        let _ = replica.try_apply_local_mutation(
                            wb_base,
                            LocalMutation::RemoveMerge {
                                sheet: *sheet,
                                region: *old_m,
                            },
                            now_u64,
                        );
                    }
                }
                for new_m in after_merges {
                    if !cur_in_base.contains(new_m) {
                        let _ = replica.try_apply_local_mutation(
                            wb_base,
                            LocalMutation::AddMerge {
                                sheet: *sheet,
                                region: *new_m,
                            },
                            now_u64,
                        );
                    }
                }
            }
            LocalUndoEntry::ConditionalFormat {
                sheet,
                id,
                prev_rule,
            } => {
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetRecord {
                        key: RecordKey::ConditionalFormat(*sheet, *id),
                        record: prev_rule
                            .as_ref()
                            .map(|(_, rule)| Record::ConditionalFormat(rule.clone())),
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::DataValidation {
                sheet,
                id,
                prev_rule,
            } => {
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetRecord {
                        key: RecordKey::DataValidation(*sheet, *id),
                        record: prev_rule
                            .as_ref()
                            .map(|(_, rule)| Record::DataValidation(rule.clone())),
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::PageSetup { sheet, prev_setup } => {
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetRecord {
                        key: RecordKey::PageSetup(*sheet),
                        record: Some(Record::PageSetup(prev_setup.clone())),
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::Drawing { sheet, id, prev } => {
                let chart = prev.as_ref().and_then(|d| ui::chart_record(d));
                let is_chart = chart.is_some() || prev.is_none();
                let placed = prev.as_ref().and_then(|prev| match prev.edit {
                    DrawingEdit::None => None,
                    DrawingEdit::Placed => Some(Record::Drawing(Some(prev.placement()))),
                    DrawingEdit::Deleted => Some(Record::Drawing(None)),
                });
                let chart = is_chart.then_some((RecordKey::Chart(*sheet, *id), chart));
                for (key, record) in chart.into_iter().chain([(RecordKey::Drawing(*sheet, *id), placed)]) {
                    let _ = replica.try_apply_local_mutation(
                        wb_base,
                        LocalMutation::SetRecord { key, record },
                        now_u64,
                    );
                }
            }
            LocalUndoEntry::DefinedName {
                scope,
                lower_name,
                prev_defined,
            } => {
                let name_str = prev_defined
                    .as_ref()
                    .map_or_else(|| lower_name.clone(), |(_, dn)| dn.name.clone());
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetRecord {
                        key: RecordKey::defined_name(*scope, &name_str),
                        record: prev_defined
                            .as_ref()
                            .map(|(_, dn)| Record::DefinedName(dn.clone())),
                    },
                    now_u64,
                );
            }
            LocalUndoEntry::SheetRename {
                sheet, prev_name, ..
            } => {
                replica.flush_projection(wb_base);
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::RenameSheet {
                        sheet: *sheet,
                        new_name: prev_name.clone(),
                    },
                    now_u64,
                );
                replica.flush_projection(wb_base);
                replica.defer_projection();
            }
            LocalUndoEntry::SheetOrder { prev_order, .. } => {
                replica.flush_projection(wb_base);
                for (target_idx, &sid) in prev_order.iter().enumerate() {
                    let _ = replica.try_apply_local_mutation(
                        wb_base,
                        LocalMutation::MoveSheet {
                            sheet: sid,
                            target_idx,
                        },
                        now_u64,
                    );
                    replica.project_if_stale(wb_base);
                }
                replica.defer_projection();
            }
            LocalUndoEntry::SheetProps {
                sheet,
                prev_visible,
                prev_tab_color,
                ..
            } => {
                replica.flush_projection(wb_base);
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetSheetVisible {
                        sheet: *sheet,
                        visible: *prev_visible,
                    },
                    now_u64,
                );
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::SetSheetTabColor {
                        sheet: *sheet,
                        argb: *prev_tab_color,
                    },
                    now_u64,
                );
                replica.flush_projection(wb_base);
                replica.defer_projection();
            }
            LocalUndoEntry::ReinsertRows {
                sheet,
                at_row,
                rows,
                ..
            } => {
                replica.flush_projection(wb_base);
                if *at_row > 0 {
                    if let Some((prev_rid, prev_m)) = wb_base.sheet(*sheet).and_then(|s| {
                        let rid = s.rows.id_at(*at_row - 1)?;
                        Some((rid, s.rows.metric_of(rid)))
                    }) {
                        if replica.row_frackey(*sheet, prev_rid).is_none() {
                            let _ = replica.try_apply_local_mutation(
                                wb_base,
                                LocalMutation::SetRowMetric {
                                    sheet: *sheet,
                                    row: prev_rid,
                                    metric: prev_m,
                                },
                                now_u64,
                            );
                        }
                    }
                }
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::InsertRows {
                        sheet: *sheet,
                        at_visual_idx: *at_row,
                        count: rows.len() as u32,
                    },
                    now_u64,
                );
                replica.flush_projection(wb_base);
                replica.defer_projection();
            }
            LocalUndoEntry::ReapplyDeleteRows {
                sheet,
                padding_count,
                rows,
                ..
            } => {
                replica.flush_projection(wb_base);
                if let Some(last_unreg) = rows
                    .iter()
                    .rev()
                    .copied()
                    .find(|&rid| replica.row_frackey(*sheet, rid).is_none())
                {
                    if let Some(metric) = wb_base.sheet(*sheet).map(|s| s.rows.metric_of(last_unreg))
                    {
                        let _ = replica.try_apply_local_mutation(
                            wb_base,
                            LocalMutation::SetRowMetric {
                                sheet: *sheet,
                                row: last_unreg,
                                metric,
                            },
                            now_u64,
                        );
                    }
                }
                if replica
                    .try_apply_local_mutation(
                        wb_base,
                        LocalMutation::DeleteRows {
                            sheet: *sheet,
                            rows: rows.clone(),
                        },
                        now_u64,
                    )
                    .is_ok()
                {
                    replica.project_if_stale(wb_base);
                    if *padding_count > 0 {
                        let cur_rows = wb_base.sheet(*sheet).map_or(0, |s| s.rows.len());
                        let _ = replica.try_apply_local_mutation(
                            wb_base,
                            LocalMutation::InsertRows {
                                sheet: *sheet,
                                at_visual_idx: cur_rows,
                                count: *padding_count,
                            },
                            now_u64,
                        );
                        replica.project_if_stale(wb_base);
                    }
                }
                replica.defer_projection();
            }
            LocalUndoEntry::ReinsertCols {
                sheet,
                at_col,
                cols,
                ..
            } => {
                replica.flush_projection(wb_base);
                if *at_col > 0 {
                    if let Some((prev_cid, prev_m)) = wb_base.sheet(*sheet).and_then(|s| {
                        let cid = s.cols.id_at(*at_col - 1)?;
                        Some((cid, s.cols.metric_of(cid)))
                    }) {
                        if replica.col_frackey(*sheet, prev_cid).is_none() {
                            let _ = replica.try_apply_local_mutation(
                                wb_base,
                                LocalMutation::SetColMetric {
                                    sheet: *sheet,
                                    col: prev_cid,
                                    metric: prev_m,
                                },
                                now_u64,
                            );
                        }
                    }
                }
                let _ = replica.try_apply_local_mutation(
                    wb_base,
                    LocalMutation::InsertCols {
                        sheet: *sheet,
                        at_visual_idx: *at_col,
                        count: cols.len() as u32,
                    },
                    now_u64,
                );
                replica.flush_projection(wb_base);
                replica.defer_projection();
            }
            LocalUndoEntry::ReapplyDeleteCols {
                sheet,
                padding_count,
                cols,
                ..
            } => {
                replica.flush_projection(wb_base);
                if let Some(last_unreg) = cols
                    .iter()
                    .rev()
                    .copied()
                    .find(|&cid| replica.col_frackey(*sheet, cid).is_none())
                {
                    if let Some(metric) = wb_base.sheet(*sheet).map(|s| s.cols.metric_of(last_unreg))
                    {
                        let _ = replica.try_apply_local_mutation(
                            wb_base,
                            LocalMutation::SetColMetric {
                                sheet: *sheet,
                                col: last_unreg,
                                metric,
                            },
                            now_u64,
                        );
                    }
                }
                if replica
                    .try_apply_local_mutation(
                        wb_base,
                        LocalMutation::DeleteCols {
                            sheet: *sheet,
                            cols: cols.clone(),
                        },
                        now_u64,
                    )
                    .is_ok()
                {
                    replica.project_if_stale(wb_base);
                    if *padding_count > 0 {
                        let cur_cols = wb_base.sheet(*sheet).map_or(0, |s| s.cols.len());
                        let _ = replica.try_apply_local_mutation(
                            wb_base,
                            LocalMutation::InsertCols {
                                sheet: *sheet,
                                at_visual_idx: cur_cols,
                                count: *padding_count,
                            },
                            now_u64,
                        );
                        replica.project_if_stale(wb_base);
                    }
                }
                replica.defer_projection();
            }
            _ => {}
        }
    }

    #[cfg(feature = "collab")]
    fn build_replica_from_baseline_and_local_edits(&self) -> CollabReplica {
        let peer_id = self.collab.peer_id();
        let unbounded_drift = self.collab.max_drift_ms() == u64::MAX;
        let has_changes = self.local_undo.has_local_changes();
        let ghost_coords = self.collect_live_spill_ghost_coords();

        let direct_from_current = !has_changes || self.local_undo.is_baseline_dropped();

        let mut built = if direct_from_current && ghost_coords.is_empty() {
            let formula_coords = self.sorted_live_formula_coords();
            Self::build_collab_replica_from_wb(
                &self.wb,
                &self.calc,
                peer_id,
                &formula_coords,
                &self.bound_formulas,
                &self.verbatim_formulas,
                self.xf0_style.as_ref(),
            )
            .unwrap_or_else(|_| {
                let mut fallback = CollabReplica::new(peer_id);
                fallback.bootstrap_from_workbook(&self.wb, 0);
                fallback
            })
        } else if direct_from_current {
            let mut wb_clean = self.wb.clone();
            for g in ghost_coords {
                if let Some(sheet) = wb_clean.sheet_mut(g.sheet) {
                    sheet.set_value(g.row, g.col, CellValue::Empty);
                }
            }
            let formula_coords = self.sorted_live_formula_coords();
            Self::build_collab_replica_from_wb(
                &wb_clean,
                &self.calc,
                peer_id,
                &formula_coords,
                &self.bound_formulas,
                &self.verbatim_formulas,
                self.xf0_style.as_ref(),
            )
            .unwrap_or_else(|_| {
                let mut fallback = CollabReplica::new(peer_id);
                fallback.bootstrap_from_workbook(&wb_clean, 0);
                fallback
            })
        } else {
            // Walk backwards from live state through `active_tx` + `undo_stack` to capture exact
            // per-step forward mutations (preserving 1:1 Undo granularity after LAN activation!),
            // then roll back any remaining baseline entries & baseline freeze panes to reconstruct
            // exact load-time `BOOTSTRAP_PEER_ID = 0` parity.
            let mut wb_base = self.wb.clone();
            for g in &ghost_coords {
                if let Some(sheet) = wb_base.sheet_mut(g.sheet) {
                    sheet.set_value(g.row, g.col, CellValue::Empty);
                }
            }
            let mut base_bound: CoordHashMap<CellCoord, BoundFormulaRecord> = self
                .bound_formulas
                .iter()
                .map(|(&c, r)| {
                    (
                        c,
                        BoundFormulaRecord {
                            fid: r.fid,
                            collab_src: r.collab_src.clone(),
                            anchored_ast: r.anchored_ast.clone(),
                            installed_a1: r.installed_a1.clone(),
                            is_cse_array: r.is_cse_array,
                            is_legacy_implicit: r.is_legacy_implicit,
                            loaded_is_dynamic_array: r.loaded_is_dynamic_array,
                            loaded_array_ref: r.loaded_array_ref,
                        },
                    )
                })
                .collect();
            let mut base_verbatim = self.verbatim_formulas.clone();
            let mut next_vfid = self.next_verbatim_fid;

            type ForwardItem = (LocalUndoEntry, Option<Vec<rspreadsheet_model::MergedRegion>>);
            let mut active_forward_step: Vec<ForwardItem> = Vec::new();
            if !self.local_undo.active_tx().is_empty() {
                for entry in self.local_undo.active_tx().entries.iter().rev() {
                    let after = self.capture_forward_op_from_cursor(
                        entry,
                        &wb_base,
                        &base_bound,
                        &base_verbatim,
                    );
                    let before_merges = match entry {
                        LocalUndoEntry::SheetMerges { prev_merges, .. } => {
                            Some(prev_merges.clone())
                        }
                        _ => None,
                    };
                    self.rollback_entry_on_cursor(
                        entry,
                        &mut wb_base,
                        &mut base_bound,
                        &mut base_verbatim,
                        &mut next_vfid,
                    );
                    active_forward_step.push((after, before_merges));
                }
                active_forward_step.reverse();
            }

            let undo_txs = self.local_undo.undo_stack();
            let mut forward_steps: Vec<Vec<ForwardItem>> = Vec::with_capacity(undo_txs.len());
            for tx in undo_txs.iter().rev() {
                let mut step_ops: Vec<ForwardItem> = Vec::with_capacity(tx.entries.len());
                for entry in tx.entries.iter().rev() {
                    let after = self.capture_forward_op_from_cursor(
                        entry,
                        &wb_base,
                        &base_bound,
                        &base_verbatim,
                    );
                    let before_merges = match entry {
                        LocalUndoEntry::SheetMerges { prev_merges, .. } => {
                            Some(prev_merges.clone())
                        }
                        _ => None,
                    };
                    self.rollback_entry_on_cursor(
                        entry,
                        &mut wb_base,
                        &mut base_bound,
                        &mut base_verbatim,
                        &mut next_vfid,
                    );
                    step_ops.push((after, before_merges));
                }
                step_ops.reverse();
                forward_steps.push(step_ops);
            }
            forward_steps.reverse();

            // Roll back any baseline entries that were evicted past `MAX_DEPTH` (`128` steps)
            // or undone after intermediate edits so `wb_base` matches load state `S_0` 100%,
            // emitting an `evicted_base_ops` entry whenever the post-undo-rollback cursor `after`
            // still differs from `S_0` (`before`).
            let mut evicted_base_ops: Vec<ForwardItem> = Vec::new();
            for entry in self.local_undo.baseline_entries().iter().rev() {
                let after = self.capture_forward_op_from_cursor(
                    entry,
                    &wb_base,
                    &base_bound,
                    &base_verbatim,
                );
                let before_merges = match entry {
                    LocalUndoEntry::SheetMerges { prev_merges, .. } => Some(prev_merges.clone()),
                    _ => None,
                };
                self.rollback_entry_on_cursor(
                    entry,
                    &mut wb_base,
                    &mut base_bound,
                    &mut base_verbatim,
                    &mut next_vfid,
                );
                let before = self.capture_forward_op_from_cursor(
                    entry,
                    &wb_base,
                    &base_bound,
                    &base_verbatim,
                );
                if after != before {
                    evicted_base_ops.push((after, before_merges));
                }
            }
            evicted_base_ops.reverse();

            // Restore load-time freeze panes, `peer_id == 0` grid watermarks, cached formula `<v>`
            // values, and `S_0` `PendingTail`/`Live` formula bindings on `wb_base` before bootstrap.
            for (&sheet_id, &(prev_rows, prev_cols)) in self.local_undo.baseline_freezes() {
                if let Some(store) = wb_base.sheet_mut(sheet_id) {
                    store.frozen_rows = prev_rows;
                    store.frozen_cols = prev_cols;
                }
            }
            for store in &mut wb_base.sheets {
                if let Some(&(max_r_seq, max_c_seq)) =
                    self.local_undo.init_p0_axes().get(&store.id)
                {
                    let extra_rows: Vec<RowId> = store
                        .rows
                        .as_slice()
                        .iter()
                        .copied()
                        .filter(|r| r.peer_id() == BOOTSTRAP_PEER_ID && r.seq() > max_r_seq)
                        .collect();
                    store.remove_rows(&extra_rows);
                    let extra_cols: Vec<ColId> = store
                        .cols
                        .as_slice()
                        .iter()
                        .copied()
                        .filter(|c| c.peer_id() == BOOTSTRAP_PEER_ID && c.seq() > max_c_seq)
                        .collect();
                    store.remove_cols(&extra_cols);
                }
            }
            for (&coord, v0) in self.local_undo.init_formula_values() {
                if base_bound.contains_key(&coord) {
                    if let Some(store) = wb_base.sheet_mut(coord.sheet) {
                        store.set_value(coord.row, coord.col, v0.clone());
                    }
                }
            }
            let init_p0 = self.local_undo.init_p0_axes();
            for (&coord, rec) in &mut base_bound {
                let anchored = rec.ensure_anchored_ast(&wb_base, &self.calc);
                normalize_ast_post_s0_p0_axes(&wb_base, init_p0, coord.sheet, anchored);
                let _ = upgrade_anchored_ast_pending_tails(&wb_base, None, coord.sheet, anchored);
                rec.collab_src = None;
            }

            let mut sheet_order: HashMap<SheetId, usize> =
                HashMap::with_capacity(wb_base.sheets.len());
            for (idx, sh) in wb_base.sheets.iter().enumerate() {
                sheet_order.insert(sh.id, idx);
            }
            let mut base_formula_coords: Vec<CellCoord> = base_bound.keys().copied().collect();
            for &c in base_verbatim.keys() {
                if !base_bound.contains_key(&c) {
                    base_formula_coords.push(c);
                }
            }
            base_formula_coords.compact_sort_by_key(|c| {
                let s_pos = sheet_order.get(&c.sheet).copied().unwrap_or(usize::MAX);
                let (r_pos, c_pos) = wb_base
                    .sheet(c.sheet)
                    .map(|sh| {
                        (
                            sh.rows.index_of(c.row).unwrap_or(u32::MAX),
                            sh.cols.index_of(c.col).unwrap_or(u32::MAX),
                        )
                    })
                    .unwrap_or((u32::MAX, u32::MAX));
                (s_pos, r_pos, c_pos, c.sheet.0, c.row.0, c.col.0)
            });

            let mut replica = Self::build_collab_replica_from_wb(
                &wb_base,
                &self.calc,
                peer_id,
                &base_formula_coords,
                &base_bound,
                &base_verbatim,
                self.xf0_style.as_ref(),
            )
            .unwrap_or_else(|_| {
                let mut fallback = CollabReplica::new(peer_id);
                fallback.bootstrap_from_workbook(&wb_base, 0);
                fallback
            });
            if unbounded_drift {
                replica = replica.without_drift_limit();
            }

            let base_ts = sanitize_now_ms(self.last_now_ms).max(2);
            let mut ts_cursor = base_ts;

            // Defer projection once across all replayed transactions so `defer_projection_depth`
            // returns cleanly to `0` after the single `replica.flush_projection(&mut wb_base)` below!
            replica.defer_projection();

            if !evicted_base_ops.is_empty() {
                replica.begin_transaction();
                for (op, before_m) in &evicted_base_ops {
                    self.apply_forward_op_to_replica(
                        &mut replica,
                        &mut wb_base,
                        op,
                        before_m.as_deref(),
                        ts_cursor,
                    );
                }
                replica.commit_transaction();
                ts_cursor = ts_cursor.saturating_add(1);
            }

            // Replay each committed local Undo transaction as its own atomic CRDT transaction.
            for step_ops in &forward_steps {
                if step_ops.is_empty() {
                    continue;
                }
                replica.begin_transaction();
                for (op, before_m) in step_ops {
                    self.apply_forward_op_to_replica(
                        &mut replica,
                        &mut wb_base,
                        op,
                        before_m.as_deref(),
                        ts_cursor,
                    );
                }
                replica.commit_transaction();
                ts_cursor = ts_cursor.saturating_add(1);
            }

            if !active_forward_step.is_empty() {
                replica.begin_transaction();
                for (op, before_m) in &active_forward_step {
                    self.apply_forward_op_to_replica(
                        &mut replica,
                        &mut wb_base,
                        op,
                        before_m.as_deref(),
                        ts_cursor,
                    );
                }
                replica.commit_transaction();
                ts_cursor = ts_cursor.saturating_add(1);
            }

            // Emit `SetFreeze` if freeze panes changed since load (`SetFreeze` does not push to Undo stack).
            for sh in &self.wb.sheets {
                if let Some(base_sh) = wb_base.sheet(sh.id) {
                    if sh.frozen_rows != base_sh.frozen_rows || sh.frozen_cols != base_sh.frozen_cols
                    {
                        let _ = replica.try_apply_local_mutation(
                            &mut wb_base,
                            LocalMutation::SetFreeze {
                                sheet: sh.id,
                                freeze: FreezePanes {
                                    rows: sh.frozen_rows,
                                    cols: sh.frozen_cols,
                                },
                            },
                            ts_cursor,
                        );
                    }
                }
            }
            replica.flush_projection(&mut wb_base);
            replica
        };

        if unbounded_drift {
            built = built.without_drift_limit();
        }
        built
    }

    #[cfg(feature = "collab")]
    pub(crate) fn ensure_collab_bootstrapped(&mut self) {
        if self.collab_bootstrapped {
            return;
        }
        let _ = self.upgrade_bound_formulas_pending_tails_any_mode();
        let cached = self.lazy_collab_cache.get_mut().take();
        let mut built = match cached {
            Some(c) => {
                if self.collab.max_drift_ms() == u64::MAX {
                    c.without_drift_limit()
                } else {
                    c
                }
            }
            None => {
                if !self.local_undo.has_local_changes() {
                    let peer_id = self.collab.peer_id();
                    let unbounded_drift = self.collab.max_drift_ms() == u64::MAX;
                    let ghost_coords = self.collect_live_spill_ghost_coords();
                    let mut saved_ghosts: Vec<(CellCoord, CellValue)> =
                        Vec::with_capacity(ghost_coords.len());
                    for g in ghost_coords {
                        if let Some(sheet) = self.wb.sheet_mut(g.sheet) {
                            let prev = sheet.get_value(g.row, g.col);
                            if !prev.is_empty() {
                                saved_ghosts.push((g, prev));
                                sheet.set_value(g.row, g.col, CellValue::Empty);
                            }
                        }
                    }
                    let formula_coords = self.sorted_live_formula_coords();
                    let mut replica = Self::build_collab_replica_from_wb(
                        &self.wb,
                        &self.calc,
                        peer_id,
                        &formula_coords,
                        &self.bound_formulas,
                        &self.verbatim_formulas,
                        self.xf0_style.as_ref(),
                    )
                    .unwrap_or_else(|_| {
                        let mut fallback = CollabReplica::new(peer_id);
                        fallback.bootstrap_from_workbook(&self.wb, 0);
                        fallback
                    });
                    for (g, val) in saved_ghosts {
                        if let Some(sheet) = self.wb.sheet_mut(g.sheet) {
                            sheet.set_value(g.row, g.col, val);
                        }
                    }
                    if unbounded_drift {
                        replica = replica.without_drift_limit();
                    }
                    replica
                } else {
                    self.build_replica_from_baseline_and_local_edits()
                }
            }
        };
        let open_group_depth = self.local_undo.clear_and_take_group_depth();
        for _ in 0..open_group_depth {
            built.begin_transaction();
            built.defer_projection();
        }
        self.collab = built;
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
            *slot = Some(self.build_replica_from_baseline_and_local_edits());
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
            pending_loaded_spill_owners: &self.pending_loaded_spill_owners,
        };
        let bytes = write_xlsx_bytes_with_xf0(&self.wb, &adapter, self.xf0_style.as_ref())?;
        Ok(bytes)
    }

    /// Pure-Rust native equivalent of [`Self::export_rswb`]: serializes `(Workbook, Vec<DeferredFormula>, xf0_style)`
    /// into a flat `RSWB\x01` buffer so native hosts can write `.xlsx` off-thread with 100% round-trip fidelity.
    #[must_use]
    pub fn export_rswb_native(&self) -> Vec<u8> {
        let adapter = CalcFormulaExportAdapter {
            wb: &self.wb,
            calc: &self.calc,
            bound_formulas: &self.bound_formulas,
            verbatim_formulas: &self.verbatim_formulas,
            pending_loaded_spill_owners: &self.pending_loaded_spill_owners,
        };
        let mut coords: Vec<(CellCoord, FormulaId)> = Vec::with_capacity(
            self.bound_formulas.len() + self.verbatim_formulas.len(),
        );
        for (&coord, rec) in &self.bound_formulas {
            coords.push((coord, rec.fid));
        }
        for (&coord, vrec) in &self.verbatim_formulas {
            if !self.bound_formulas.contains_key(&coord) {
                coords.push((coord, vrec.fid));
            }
        }
        coords.compact_sort_by_key(|&(c, _)| (c.sheet.0, c.row.0, c.col.0));

        let mut deferred = Vec::with_capacity(coords.len());
        for (coord, fid) in coords {
            let live_matches = self
                .wb
                .sheet(coord.sheet)
                .is_some_and(|sh| sh.get_formula(coord.row, coord.col) == Some(fid));
            if !live_matches {
                continue;
            }
            if let Some(exp) = adapter.formula_for_cell(coord, fid) {
                let array_ref = exp
                    .spill_ref
                    .as_deref()
                    .and_then(parse_a1_spill_ref_to_visual_rect);
                deferred.push(DeferredFormula {
                    coord,
                    formula_id: fid,
                    formula: exp.xml_formula.clone(),
                    raw_xml_formula: exp.xml_formula,
                    is_dynamic_array: exp.is_dynamic_array,
                    array_ref,
                    shared_group_index: None,
                    needs_recalc: false,
                });
            }
        }
        encode_hydrated_xlsx_bundle(&self.wb, &deferred, self.xf0_style.as_ref())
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
        let started_bootstrapped = self.use_collab_for_mutation();
        #[cfg(feature = "collab")]
        if started_bootstrapped {
            self.collab.begin_transaction();
        } else {
            self.local_undo.begin_group();
        }

        let result = self.apply_single_cell_edit(sheet_id, row, col, input, now_u64, false);

        #[cfg(feature = "collab")]
        if self.collab_bootstrapped {
            if started_bootstrapped {
                self.collab.commit_transaction();
            }
        } else {
            self.local_undo.end_group();
        }

        let coord = match result {
            Ok(c) => c,
            Err(err) => {
                #[cfg(feature = "collab")]
                if self.collab_bootstrapped {
                    self.reconcile_formulas_if_rematerialized();
                }
                self.sync_spatials_if_dimensions_grew();
                return Err(err);
            }
        };

        #[cfg(not(feature = "collab"))]
        self.fallback_undo.record(pre_snap);

        let trimmed = input.trim();
        if !trimmed.is_empty() && !trimmed.starts_with('=') {
            self.recent_flash_seeds.record(coord);
        } else {
            self.recent_flash_seeds.remove(coord);
        }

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
                if !(cell_str.starts_with('=') && cell_str.contains('[')) {
                    continue;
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

        let formulas = rows.iter().flatten().filter(|cell| cell.starts_with('=')).count();
        self.reserve_cell_edits(rows.iter().map(Vec::len).sum(), formulas);

        let mut heap = HeapAhead::default();
        let batch_res = (|| -> Result<(), WasmEngineError> {
            for (r_off, cols) in rows.iter().enumerate() {
                heap.before(cols.len());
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
            if self.collab_bootstrapped {
                self.reconcile_formulas_if_rematerialized();
            }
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
        if self.use_collab_for_mutation() {
            self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::RenameSheet {
                    sheet: sheet_id,
                    new_name: new_name.to_string(),
                },
                0,
            )?;
            self.reconcile_formulas_from_collab(&[]);
        } else {
            self.wb.rename_sheet(sheet_id, new_name)?;
            let seq = self.local_undo.alloc_structural_seq();
            self.local_undo.begin_group();
            self.local_undo.record_entry(LocalUndoEntry::SheetRename {
                seq,
                sheet: sheet_id,
                prev_name: old_name.clone(),
            });
            let texts = self.rewrite_rule_formulas(|_, _, formula| {
                ui::structure::rewrite_sheet_refs_in_formula(formula, &old_name, new_name)
            });
            self.record_rule_texts(texts);
            self.local_undo.end_group();
            self.reproject_all_live_formulas();
            let _ = self.calc.recalculate_all(&mut self.wb);
            self.rule_cache.clear();
            self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
        }

        #[cfg(not(feature = "collab"))]
        {
            let snap = self.capture_fallback_snapshot();
            self.wb.rename_sheet(sheet_id, new_name)?;
            self.fallback_undo.record(snap);
            self.resync_formulas_and_recalc(&[]);
        }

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
        engine.ensure_min_grid();
        engine.ensure_spatials_synced();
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

    /// Makes room for a bulk edit of `cells` cells, `formulas` of which hold a formula.
    pub(crate) fn reserve_cell_edits(&mut self, cells: usize, formulas: usize) {
        self.calc.reserve_formulas(formulas);
        self.bound_formulas.reserve(formulas);
        #[cfg(feature = "collab")]
        if self.use_collab_for_mutation() {
            self.collab.reserve_cell_edits(cells);
        }
        #[cfg(not(feature = "collab"))]
        let _ = cells;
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
        self.apply_single_cell_edit_inner(
            sheet_id,
            row,
            col,
            input,
            now_u64,
            fallback_bad_formula_to_text,
            false,
            true,
        )
    }

    #[allow(clippy::too_many_arguments)]
    pub(crate) fn apply_single_cell_edit_inner(
        &mut self,
        sheet_id: SheetId,
        row: u32,
        col: u32,
        input: &str,
        now_u64: u64,
        fallback_bad_formula_to_text: bool,
        is_cse_array: bool,
        brings_format: bool,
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
        let cur_style = self.effective_cell_style(cur_style_id);
        let is_text_cell = is_explicit_text_style(cur_style);
        let is_general = cur_style.num_fmt_id == 0 && cur_style.num_fmt_code.is_none();

        let classified = classify_user_input(
            input,
            &self.culture,
            self.wb.date_system_1904,
            is_text_cell,
            fallback_bad_formula_to_text,
        );

        if let ClassifiedCellInput::Formula(_) = &classified {
            #[cfg(feature = "collab")]
            let _ = self.use_collab_for_mutation();
        } else {
            #[cfg(feature = "collab")]
            let _ = self.use_collab_for_mutation();
        }

        match classified {
            ClassifiedCellInput::Formula(raw_formula) => {
                // Validate every external workbook `[n]` index BEFORE mutating `CalcGraph`
                // or `Workbook` so entering `=[9]Sheet1!Q7` when only `1..=external_link_count`
                // exist is rejected cleanly with `[WASM_INVALID_EXTERNAL_LINK]` (and never
                // downgraded to text or corrupting an existing formula on `coord`).
                self.validate_external_links_in_formula(sheet_id, &raw_formula)?;

                #[cfg(feature = "collab")]
                let _ = self.use_collab_for_mutation();

                #[cfg(feature = "collab")]
                let pending_prev = (!self.collab_bootstrapped
                    && self.local_undo.needs_capture_cell_content(coord))
                .then(|| self.capture_cell_content_for_local_undo(coord));

                match self.bind_formula_with_locale_fallback(coord, &raw_formula, true) {
                    Ok(mut rec) => {
                        let format = (is_general && brings_format)
                            .then(|| self.calc.ast_of(rec.fid))
                            .flatten()
                            .and_then(|ast| {
                                typed_formula_format(&self.wb, &self.culture, sheet_id, ast)
                            });
                        #[cfg(feature = "collab")]
                        if !self.collab_bootstrapped {
                            self.local_undo.begin_group();
                            if let Some(prev) = pending_prev {
                                self.local_undo
                                    .record_entry(LocalUndoEntry::CellContent { coord, prev });
                            }
                            if format.is_some() {
                                self.record_local_undo_cell_style_if_unbootstrapped(coord);
                            }
                            self.local_undo.end_group();
                        }
                        if let Some((id, code)) = format {
                            let mut style = self.effective_cell_style(cur_style_id).clone();
                            style.num_fmt_id = id;
                            style.num_fmt_code = code;
                            self.write_cell_style(coord, style, now_u64)?;
                        }
                        self.remove_verbatim_formula_entry(coord);
                        rec.is_cse_array = is_cse_array;
                        let fid = rec.fid;
                        #[cfg(feature = "collab")]
                        if self.collab_bootstrapped {
                            let collab_src = rec.ensure_collab_src(&self.wb, &self.calc).to_string();
                            let anchored_ref = rec.ensure_anchored_ast(&self.wb, &self.calc);
                            let unreg_axes = find_unregistered_live_axes(
                                &self.wb,
                                &self.collab,
                                sheet_id,
                                anchored_ref,
                            );
                            self.bound_formulas.insert(coord, rec);
                            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                                store.set_formula(rid, cid, Some(fid));
                            }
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
                        } else {
                            self.bound_formulas.insert(coord, rec);
                            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                                store.set_formula(rid, cid, Some(fid));
                                store.set_value(rid, cid, CellValue::Empty);
                            }
                        }
                        #[cfg(not(feature = "collab"))]
                        {
                            self.bound_formulas.insert(coord, rec);
                            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                                store.set_formula(rid, cid, Some(fid));
                                store.set_value(rid, cid, CellValue::Empty);
                            }
                        }
                    }
                    Err(_) if fallback_bad_formula_to_text => {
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
                self.write_plain_cell_value(coord, CellValue::Empty, None, now_u64)?;
            }
            ClassifiedCellInput::Number {
                value,
                auto_format,
            } => {
                let style_override = if let Some((fmt_id, code)) = auto_format {
                    if is_general {
                        let mut next = self.effective_cell_style(cur_style_id).clone();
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
                self.write_plain_cell_value(coord, CellValue::Bool(b), None, now_u64)?;
            }
            ClassifiedCellInput::Error(err) => {
                self.write_plain_cell_value(coord, CellValue::Error(err), None, now_u64)?;
            }
            ClassifiedCellInput::Text {
                text,
                force_text_format,
            } => {
                let style_override = if force_text_format && !is_text_cell {
                    let mut next = self.effective_cell_style(cur_style_id).clone();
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
            if self.use_collab_for_mutation() {
                self.retire_formula_if_present(coord);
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
                    self.write_cell_style(coord, style, now_u64)?;
                }
            } else {
                if style_override.is_some() {
                    self.local_undo.begin_group();
                }
                self.record_local_undo_cell_content_if_unbootstrapped(coord);
                if style_override.is_some() {
                    self.record_local_undo_cell_style_if_unbootstrapped(coord);
                    self.local_undo.end_group();
                }
                self.retire_formula_if_present(coord);
                let new_style_id = style_override.map(|st| self.wb.styles.intern(st));
                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                    let st_id =
                        new_style_id.unwrap_or_else(|| store.get_style(coord.row, coord.col));
                    store.set_cell(coord.row, coord.col, value, None, st_id);
                }
            }
        }

        #[cfg(not(feature = "collab"))]
        {
            let _ = now_u64;
            self.retire_formula_if_present(coord);
            let new_style_id = style_override.map(|st| self.wb.styles.intern(st));
            if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                let st_id = new_style_id.unwrap_or_else(|| store.get_style(coord.row, coord.col));
                store.set_cell(coord.row, coord.col, value, None, st_id);
            }
        }

        Ok(())
    }

    /// Gives a cell a style, as a shared edit when the workbook is shared.
    fn write_cell_style(
        &mut self,
        coord: CellCoord,
        style: CellStyle,
        now_u64: u64,
    ) -> Result<(), WasmEngineError> {
        #[cfg(feature = "collab")]
        if self.collab_bootstrapped {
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
            return Ok(());
        }
        let _ = now_u64;
        let id = self.wb.styles.intern(style);
        if let Some(store) = self.wb.sheet_mut(coord.sheet) {
            store.set_style(coord.row, coord.col, id);
        }
        Ok(())
    }

    /// Binds a formula kept in its `en-US` form, whatever language the workbook is shown in: read as
    /// Vietnamese, `1,2` would be one number.
    fn bind_stored_formula(
        &mut self,
        coord: CellCoord,
        formula_a1: &str,
    ) -> Result<BoundFormulaRecord, rspreadsheet_calc::ParseError> {
        let culture = std::mem::replace(&mut self.culture, NumberCulture::EN_US);
        let bound = self.bind_formula_with_locale_fallback(coord, formula_a1, true);
        self.culture = culture;
        bound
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
        let mut anchored_ast = self
            .calc
            .ast_of(fid)
            .map(|ast| detach_ast_for_collab(&self.wb, ast))
            .unwrap_or(ExprAst::OmittedArg);
        #[cfg(feature = "collab")]
        if !self.collab_bootstrapped {
            let _ =
                upgrade_anchored_ast_pending_tails(&self.wb, None, coord.sheet, &mut anchored_ast);
        }
        #[cfg(not(feature = "collab"))]
        let mut anchored_ast = self
            .calc
            .ast_of(fid)
            .map(|ast| detach_ast_strings(&self.wb, ast))
            .unwrap_or(ExprAst::OmittedArg);
        #[cfg(not(feature = "collab"))]
        let _ = upgrade_anchored_ast_pending_tails(&self.wb, coord.sheet, &mut anchored_ast);
        // Only the undo of a workbook without a replica reads this text again.
        #[cfg(feature = "collab")]
        let keeps_text = !self.collab_bootstrapped;
        #[cfg(not(feature = "collab"))]
        let keeps_text = true;
        let installed_a1 = keeps_text.then(|| {
            Self::canonical_formula_from_calc(&self.calc, &self.wb, coord.sheet, fid)
                .unwrap_or_else(|| formula_src.to_string())
        });
        Ok(BoundFormulaRecord {
            fid,
            collab_src: None,
            anchored_ast: Some(anchored_ast),
            installed_a1,
            is_cse_array: false,
            is_legacy_implicit: false,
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
                if self.culture.decimal_sep == ','
                    && !Self::formula_has_unquoted_comma_decimal(formula_src)
                {
                    self.calc
                        .parse_and_bind(&self.wb, cell_tuple, formula_src)
                        .map_err(|_| primary_err)
                } else {
                    Err(primary_err)
                }
            }
        }
    }

    fn formula_has_unquoted_comma_decimal(src: &str) -> bool {
        let bytes = src.as_bytes();
        let mut i = 0;
        while i < bytes.len() {
            match bytes[i] {
                b'"' => {
                    i += 1;
                    while i < bytes.len() {
                        if bytes[i] == b'"' {
                            i += 1;
                            if i < bytes.len() && bytes[i] == b'"' {
                                i += 1;
                            } else {
                                break;
                            }
                        } else {
                            i += 1;
                        }
                    }
                }
                b'\'' => {
                    i += 1;
                    while i < bytes.len() {
                        if bytes[i] == b'\'' {
                            i += 1;
                            if i < bytes.len() && bytes[i] == b'\'' {
                                i += 1;
                            } else {
                                break;
                            }
                        } else {
                            i += 1;
                        }
                    }
                }
                b'[' => {
                    i += 1;
                    let mut depth = 1usize;
                    while i < bytes.len() && depth > 0 {
                        if bytes[i] == b'\'' {
                            i += if i + 1 < bytes.len() { 2 } else { 1 };
                            continue;
                        }
                        if bytes[i] == b'[' {
                            depth += 1;
                        } else if bytes[i] == b']' {
                            depth -= 1;
                        }
                        i += 1;
                    }
                }
                b',' => {
                    if i > 0
                        && i + 1 < bytes.len()
                        && bytes[i - 1].is_ascii_digit()
                        && bytes[i + 1].is_ascii_digit()
                    {
                        let mut k = i - 1;
                        while k > 0 && bytes[k - 1].is_ascii_digit() {
                            k -= 1;
                        }
                        let is_cell_ref_row = k > 0
                            && (bytes[k - 1].is_ascii_alphabetic()
                                || matches!(bytes[k - 1], b'_' | b'$' | b'.' | b':'));
                        // Check if this `<digits>,<digits>` is part of an unspaced 3+ integer list
                        // such as `=SEQUENCE(3,1,10,5)` or `=DATE(2026,12,29)`.
                        let prev_chained = k >= 2
                            && bytes[k - 1] == b','
                            && bytes[k - 2].is_ascii_digit();
                        let mut m = i + 1;
                        while m < bytes.len() && bytes[m].is_ascii_digit() {
                            m += 1;
                        }
                        let next_chained = m + 1 < bytes.len()
                            && bytes[m] == b','
                            && bytes[m + 1].is_ascii_digit();
                        if !is_cell_ref_row && !prev_chained && !next_chained {
                            return true;
                        }
                    }
                    i += 1;
                }
                _ => i += 1,
            }
        }
        false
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
        // Every way to name another workbook has its index or file name in brackets.
        if !formula_src.contains('[') {
            return Ok(());
        }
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
        #[cfg(feature = "collab")]
        let _ = self.use_collab_for_mutation();
        #[cfg(feature = "collab")]
        let pending_prev = (!self.collab_bootstrapped
            && self.local_undo.needs_capture_cell_content(coord))
        .then(|| self.capture_cell_content_for_local_undo(coord));
        match self.bind_formula_with_locale_fallback(coord, formula_src, true) {
            Ok(mut rec) => {
                #[cfg(feature = "collab")]
                if !self.collab_bootstrapped {
                    if let Some(prev) = pending_prev {
                        self.local_undo
                            .record_entry(LocalUndoEntry::CellContent { coord, prev });
                    }
                }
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
                if self.collab_bootstrapped {
                    let collab_src = rec.ensure_collab_src(&self.wb, &self.calc).to_string();
                    let anchored_ref = rec.ensure_anchored_ast(&self.wb, &self.calc);
                    let unreg_axes = find_unregistered_live_axes(
                        &self.wb,
                        &self.collab,
                        sheet_id,
                        anchored_ref,
                    );
                    self.bound_formulas.insert(coord, rec);
                    if let Some(store) = self.wb.sheet_mut(sheet_id) {
                        store.set_formula(rid, cid, Some(fid));
                    }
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
                } else {
                    self.bound_formulas.insert(coord, rec);
                    if let Some(store) = self.wb.sheet_mut(sheet_id) {
                        store.set_formula(rid, cid, Some(fid));
                        store.set_value(rid, cid, seed_val);
                    }
                }
                #[cfg(not(feature = "collab"))]
                {
                    self.bound_formulas.insert(coord, rec);
                    if let Some(store) = self.wb.sheet_mut(sheet_id) {
                        store.set_formula(rid, cid, Some(fid));
                        store.set_value(rid, cid, seed_val.clone());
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
        #[cfg(feature = "collab")]
        let _ = self.use_collab_for_mutation();
        #[cfg(feature = "collab")]
        self.record_local_undo_cell_content_if_unbootstrapped(coord);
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
            if self.collab_bootstrapped {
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
            } else if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                let st_id = store.get_style(coord.row, coord.col);
                store.set_cell(coord.row, coord.col, cached_value, fid, st_id);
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
        self.recent_flash_seeds.clear_sheet(edited_sheet);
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
            Some(Arc::new(ext_cache))
        };
        self.calc
            .set_sheet_resolver(self.external_link_resolver.clone());
    }

    fn retire_formula_if_present(&mut self, coord: CellCoord) {
        self.remove_verbatim_formula_entry(coord);
        if let Some(rec) = self.bound_formulas.remove(&coord) {
            if let Some(raw_collab) = rec.collab_src.as_deref() {
                #[cfg(feature = "collab")]
                let (unwrapped_src, _, _, _) = decode_crdt_formula_envelope(raw_collab);
                #[cfg(not(feature = "collab"))]
                let (unwrapped_src, _, _) =
                    rspreadsheet_model::formula_refs::decode_crdt_array_formula_meta(raw_collab);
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
            }
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }
    }

    /// Upgrades any `BoundAxis::PendingTail` coordinates in [`Self::bound_formulas`] whenever
    /// their target sheets expand to cover those indices in unbootstrapped or non-CRDT mode.
    fn upgrade_bound_formulas_pending_tails_any_mode(&mut self) -> bool {
        let mut upgraded_coords: Vec<CellCoord> = Vec::new();
        for (&coord, rec) in &mut self.bound_formulas {
            let anchored_ref = rec.ensure_anchored_ast(&self.wb, &self.calc);
            #[cfg(feature = "collab")]
            let upgraded =
                upgrade_anchored_ast_pending_tails(&self.wb, None, coord.sheet, anchored_ref);
            #[cfg(not(feature = "collab"))]
            let upgraded =
                upgrade_anchored_ast_pending_tails(&self.wb, coord.sheet, anchored_ref);
            if upgraded {
                rec.collab_src = None;
                upgraded_coords.push(coord);
            }
        }
        for coord in &upgraded_coords {
            let Some((anchored_ast, is_legacy_implicit)) = self
                .bound_formulas
                .get(coord)
                .and_then(|r| r.anchored_ast.clone().map(|a| (a, r.is_legacy_implicit)))
            else {
                continue;
            };
            #[cfg(feature = "collab")]
            let projected_a1 = project_anchored_ast(&self.wb, None, coord.sheet, &anchored_ast);
            #[cfg(not(feature = "collab"))]
            let projected_a1 = project_anchored_ast(&self.wb, coord.sheet, &anchored_ast);
            let tuple = (coord.sheet, coord.row, coord.col);
            if let Ok(new_fid) = self.calc.parse_and_bind(&self.wb, tuple, &projected_a1) {
                self.calc
                    .set_legacy_implicit_intersection(new_fid, is_legacy_implicit);
                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                    store.set_formula(coord.row, coord.col, Some(new_fid));
                }
                if let Some(rec) = self.bound_formulas.get_mut(coord) {
                    rec.fid = new_fid;
                    rec.installed_a1 = Some(projected_a1);
                }
            }
        }
        !upgraded_coords.is_empty()
    }

    #[cfg(not(feature = "collab"))]
    fn upgrade_bound_formulas_pending_tails(&mut self) -> bool {
        self.upgrade_bound_formulas_pending_tails_any_mode()
    }

    /// Re-projects every live formula's un-shrunk `StableId`-anchored [`ExprAst`] onto the current
    /// `self.wb` (and purely from converged `self.collab` CRDT state when `collab` is bootstrapped)
    /// and re-binds into `self.calc` so row/col insertions, range shrinking on deletions, and range
    /// restorations on `undo()`/`redo()` remain 100% deterministic across all peers.
    fn reproject_all_live_formulas(&mut self) {
        // Spilled values read from the file would block the arrays about to be calculated.
        #[cfg(feature = "collab")]
        if !self.collab_bootstrapped {
            self.flush_pending_loaded_spill_ghosts(None);
        }
        // A workbook built anew has other axes than the ones ranges remember their rows from.
        #[cfg(feature = "collab")]
        let same_axes = self.attached_epoch == self.collab.projection_epoch();
        #[cfg(feature = "collab")]
        let mut proj_ctx = CollabProjectionCtx::new(
            &self.wb,
            self.collab_bootstrapped.then_some(&self.collab),
        );
        for (&coord, rec) in &mut self.bound_formulas {
            let _ = rec.ensure_anchored_ast(&self.wb, &self.calc);
            let Some(anchored_ast) = &rec.anchored_ast else {
                continue;
            };
            // Most formulas of a sheet still point at the same rows and columns after an edit.
            #[cfg(feature = "collab")]
            if self.collab_bootstrapped
                && self.calc.is_settled_binding(coord, rec.fid)
                && self.calc.ast_of(rec.fid).is_some_and(|bound| {
                    is_bound_as_anchored(&self.wb, coord.sheet, bound, anchored_ast, same_axes)
                })
            {
                self.calc
                    .set_legacy_implicit_intersection(rec.fid, rec.is_legacy_implicit);
                rec.installed_a1 = None;
                continue;
            }
            #[cfg(feature = "collab")]
            let projected_a1 = proj_ctx.project(coord.sheet, anchored_ast);
            #[cfg(not(feature = "collab"))]
            let projected_a1 = project_anchored_ast(&self.wb, coord.sheet, anchored_ast);
            let tuple = (coord.sheet, coord.row, coord.col);
            if let Ok(new_fid) = self.calc.parse_and_bind(&self.wb, tuple, &projected_a1) {
                self.calc
                    .set_legacy_implicit_intersection(new_fid, rec.is_legacy_implicit);
                rec.fid = new_fid;
                rec.installed_a1 = Some(projected_a1);
            }
        }
    }

    /// Re-attaches `FormulaId`s whenever `CollabReplica::materialize_workbook` rebuilt `self.wb`
    /// and runs either `recalculate_all` (after full rematerialization) or incremental
    /// `recalculate_dirty` (after in-place fast patches).
    fn resync_formulas_and_recalc(&mut self, dirty_seeds: &[(SheetId, RowId, ColId)]) {
        self.preserved_cached_volatiles.clear();
        // Clear any un-evaluated cached `.xlsx` spill ghosts except cells explicitly edited just now.
        let edited: CoordHashSet<CellCoord> = if self.pending_loaded_spill_ghosts.is_empty()
            && self.bound_formulas.is_empty()
        {
            CoordHashSet::default()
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
                if self.collab_bootstrapped
                    && (self.attached_epoch != self.collab.projection_epoch()
                        || !self.formula_axes_unchanged())
                {
                    sync_wb_axis_watermarks_with_collab(&mut self.wb, &self.collab);
                    self.attached_epoch = self.collab.projection_epoch();
                    self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                } else if !self.collab_bootstrapped && !self.formula_axes_unchanged() {
                    self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                }
            }
            let report = self.calc.recalculate_dirty(&mut self.wb, dirty_seeds);
            self.invalidate_rules_for_recalc(dirty_seeds, &report.changed_cells);
            self.reapply_all_active_local_filter_views();
            return;
        }

        #[cfg(feature = "collab")]
        let mut rematerialized =
            self.collab_bootstrapped && self.attached_epoch != self.collab.projection_epoch();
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

        #[cfg(feature = "collab")]
        if !self.collab_bootstrapped {
            let _ = self.upgrade_bound_formulas_pending_tails_any_mode();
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
            if self.collab_bootstrapped {
                sync_wb_axis_watermarks_with_collab(&mut self.wb, &self.collab);
            }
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
            if self.collab_bootstrapped {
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
        self.reconcile_formulas_after_undo(dirty, &CoordHashSet::default());
    }

    /// Cells of which the operations since `oplog_start` changed the look and not the content.
    #[cfg(feature = "collab")]
    fn cells_only_restyled(&self, oplog_start: usize) -> CoordHashSet<CellCoord> {
        let ops = self.collab.oplog().get(oplog_start..).unwrap_or_default();
        let mut cells: CoordHashSet<CellCoord> = ops
            .iter()
            .filter_map(|op| match op.payload {
                OpPayload::SetCellStyle { coord, .. } => Some(coord),
                _ => None,
            })
            .collect();
        for op in ops {
            if let OpPayload::SetCellContent { coord, .. } = op.payload {
                cells.remove(&coord);
            }
        }
        cells
    }

    /// Whether some formula may give another result for a cell that only looks different.
    #[cfg(feature = "collab")]
    fn formulas_read_looks(&self) -> bool {
        self.wb
            .defined_names
            .iter()
            .any(|name| name.formula.to_ascii_uppercase().contains("CELL"))
            || self
                .bound_formulas
                .values()
                .any(|rec| self.calc.ast_of(rec.fid).is_some_and(|ast| ast.calls_function("CELL")))
    }

    /// Like [`Self::reconcile_formulas_from_collab`]; the cells in `restyled` kept their content, and
    /// with it their formula.
    #[cfg(feature = "collab")]
    fn reconcile_formulas_after_undo(
        &mut self,
        dirty: &[CellCoord],
        restyled: &CoordHashSet<CellCoord>,
    ) {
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
                let preserve: CoordHashSet<CellCoord> = self
                    .pending_loaded_spill_ghosts
                    .iter()
                    .copied()
                    .filter(|&g| self.collab.cell_has_content(g))
                    .collect();
                self.flush_pending_loaded_spill_ghosts(Some(&preserve));
            }
            let rewritten: Vec<CellCoord> = dirty
                .iter()
                .copied()
                .filter(|coord| !restyled.contains(coord))
                .collect();
            self.reconcile_dirty_formula_bindings(&rewritten);
            for &coord in &rewritten {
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
            // Finding out that no formula reads looks takes a pass over all of them.
            let seeds = if restyled.len() > 256 && !self.formulas_read_looks() {
                &rewritten
            } else {
                dirty
            };
            let dirty_seeds: Vec<(SheetId, RowId, ColId)> = seeds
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
            let (unwrapped_src, _, _, _) = decode_crdt_formula_envelope(source);
            let is_cse_array = self.collab.cell_is_cse_array(coord);
            let known = self
                .bound_formulas
                .get_mut(&coord)
                .is_some_and(|rec| {
                    rec.ensure_collab_src(&self.wb, &self.calc) == source
                        && rec.is_cse_array == is_cse_array
                });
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
                    let (decoded_src, meta_is_da, meta_array_ref, meta_is_legacy_implicit) =
                        decode_crdt_formula_envelope(&collab_owned);
                    let unchanged_bound = self.bound_formulas.get_mut(&coord).is_some_and(|rec| {
                        rec.ensure_collab_src(&self.wb, &self.calc) == collab_owned
                            && rec.is_cse_array == collab_is_cse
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
                                    self.calc.set_legacy_implicit_intersection(
                                        fid,
                                        meta_is_legacy_implicit,
                                    );
                                    self.bound_formulas.insert(
                                        coord,
                                        BoundFormulaRecord {
                                            fid,
                                            collab_src: Some(collab_owned),
                                            anchored_ast: Some(anchored_ast),
                                            installed_a1: Some(projected_a1),
                                            is_cse_array: collab_is_cse,
                                            is_legacy_implicit: meta_is_legacy_implicit,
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
                                self.calc.set_legacy_implicit_intersection(
                                    rec.fid,
                                    meta_is_legacy_implicit,
                                );
                                rec.collab_src = Some(collab_owned);
                                rec.is_cse_array = collab_is_cse;
                                rec.is_legacy_implicit = meta_is_legacy_implicit;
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

    fn flush_pending_loaded_spill_ghosts(&mut self, preserve_edited: Option<&CoordHashSet<CellCoord>>) {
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

    /// Makes the arrays read from the file live, so an edit about to read or move cells tells spilled
    /// values from typed ones.
    pub(crate) fn settle_loaded_spills(&mut self) {
        if !self.pending_loaded_spill_ghosts.is_empty() {
            self.resync_formulas_and_recalc(&[]);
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
    fn capture_cell_content_for_local_undo(&self, coord: CellCoord) -> SavedCellContent {
        let cur_val = self
            .wb
            .sheet(coord.sheet)
            .map_or(CellValue::Empty, |s| s.get_value(coord.row, coord.col));
        if let Some(rec) = self.bound_formulas.get(&coord) {
            let formula_a1 =
                Self::canonical_formula_from_calc(&self.calc, &self.wb, coord.sheet, rec.fid)
                    .or_else(|| rec.installed_a1.clone())
                    .unwrap_or_default();
            return SavedCellContent::BoundFormula {
                formula_a1,
                cached_value: cur_val,
                is_cse_array: rec.is_cse_array,
                is_legacy_implicit: rec.is_legacy_implicit,
                loaded_is_dynamic_array: rec.loaded_is_dynamic_array,
                loaded_array_ref: rec.loaded_array_ref,
            };
        }
        if let Some(vrec) = self.verbatim_formulas.get(&coord) {
            return SavedCellContent::VerbatimFormula {
                display_formula: vrec.display_formula.clone(),
                cached_value: cur_val,
                is_dynamic_array: vrec.is_dynamic_array,
                is_cse_array: vrec.is_cse_array,
                array_ref: vrec.array_ref,
                unshifted: vrec.unshifted,
            };
        }
        let is_ghost = self
            .calc
            .is_spill_ghost((coord.sheet, coord.row, coord.col))
            .is_some()
            || self.pending_loaded_spill_ghosts.contains(&coord);
        SavedCellContent::Plain(if is_ghost { CellValue::Empty } else { cur_val })
    }

    #[cfg(feature = "collab")]
    fn record_local_undo_cell_content_if_unbootstrapped(&mut self, coord: CellCoord) {
        if self.collab_bootstrapped || !self.local_undo.needs_capture_cell_content(coord) {
            return;
        }
        let prev = self.capture_cell_content_for_local_undo(coord);
        self.local_undo
            .record_entry(LocalUndoEntry::CellContent { coord, prev });
    }

    #[cfg(feature = "collab")]
    fn record_local_undo_cell_style_if_unbootstrapped(&mut self, coord: CellCoord) {
        if self.collab_bootstrapped {
            return;
        }
        let prev_style = self
            .wb
            .sheet(coord.sheet)
            .map_or(StyleId::DEFAULT, |s| s.get_style(coord.row, coord.col));
        self.local_undo
            .record_entry(LocalUndoEntry::CellStyle { coord, prev_style });
    }

    #[cfg(feature = "collab")]
    pub(crate) fn apply_edit_local_unbootstrapped(
        &mut self,
        edit: ui::SheetEdit,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = match &edit {
            ui::SheetEdit::Style(at, _) => {
                self.record_local_undo_cell_style_if_unbootstrapped(*at);
                at.sheet
            }
            ui::SheetEdit::Comment(at, _) => {
                let prev_comment = self
                    .wb
                    .sheet(at.sheet)
                    .and_then(|s| s.get_comment(at.row, at.col).cloned());
                self.local_undo.record_entry(LocalUndoEntry::CellComment {
                    coord: *at,
                    prev_comment,
                });
                at.sheet
            }
            ui::SheetEdit::Hyperlink(at, _) => {
                let prev_link = self
                    .wb
                    .sheet(at.sheet)
                    .and_then(|s| s.get_hyperlink(at.row, at.col).cloned());
                self.local_undo.record_entry(LocalUndoEntry::CellHyperlink {
                    coord: *at,
                    prev_link,
                });
                at.sheet
            }
            ui::SheetEdit::Row(s, row, _) => {
                if let Some(store) = self.wb.sheet(*s) {
                    self.local_undo.record_entry(LocalUndoEntry::RowMetric {
                        sheet: *s,
                        row: *row,
                        prev_metric: store.rows.metric_of(*row),
                    });
                }
                *s
            }
            ui::SheetEdit::BulkRowVisibility { sheet, .. } => {
                if self.local_undo.needs_capture_row_visibility(*sheet) {
                    if let Some(store) = self.wb.sheet(*sheet) {
                        let prev_packed = ui::capture_sheet_row_visibility_packed(store);
                        self.local_undo
                            .record_entry(LocalUndoEntry::BulkRowVisibility {
                                sheet: *sheet,
                                row_count: store.rows.len(),
                                prev_packed,
                            });
                    }
                }
                *sheet
            }
            ui::SheetEdit::Col(s, col, _) => {
                if let Some(store) = self.wb.sheet(*s) {
                    self.local_undo.record_entry(LocalUndoEntry::ColMetric {
                        sheet: *s,
                        col: *col,
                        prev_metric: store.cols.metric_of(*col),
                    });
                }
                *s
            }
            ui::SheetEdit::Freeze(s, ..) => {
                // Freeze panes is a shared view setting (never enters Undo history, matching Excel &
                // `CollabReplica`), but we record its load-time baseline so turning on LAN syncs it!
                if let Some(store) = self.wb.sheet(*s) {
                    self.local_undo.record_baseline_freeze(
                        *s,
                        store.frozen_rows,
                        store.frozen_cols,
                    );
                }
                *s
            }
            ui::SheetEdit::AutoFilter(s, _) => {
                if let Some(store) = self.wb.sheet(*s) {
                    self.local_undo.record_entry(LocalUndoEntry::AutoFilter {
                        sheet: *s,
                        prev_filter: store.auto_filter.clone(),
                    });
                }
                *s
            }
            ui::SheetEdit::Merge(s, _) | ui::SheetEdit::Unmerge(s, _) => {
                if let Some(store) = self.wb.sheet(*s) {
                    self.local_undo.record_entry(LocalUndoEntry::SheetMerges {
                        sheet: *s,
                        prev_merges: store.merges.clone(),
                    });
                }
                *s
            }
            ui::SheetEdit::ConditionalFormat(s, id, _) => {
                if let Some(store) = self.wb.sheet(*s) {
                    let prev_rule = store
                        .conditional_formats
                        .iter()
                        .enumerate()
                        .find(|(_, r)| r.id == *id)
                        .map(|(idx, r)| (idx, r.clone()));
                    self.local_undo
                        .record_entry(LocalUndoEntry::ConditionalFormat {
                            sheet: *s,
                            id: *id,
                            prev_rule,
                        });
                }
                *s
            }
            ui::SheetEdit::Validation(s, id, _) => {
                if let Some(store) = self.wb.sheet(*s) {
                    let prev_rule = store
                        .data_validations
                        .iter()
                        .enumerate()
                        .find(|(_, r)| r.id == *id)
                        .map(|(idx, r)| (idx, r.clone()));
                    self.local_undo
                        .record_entry(LocalUndoEntry::DataValidation {
                            sheet: *s,
                            id: *id,
                            prev_rule,
                        });
                }
                *s
            }
            ui::SheetEdit::PageSetup(s, _) => {
                if let Some(store) = self.wb.sheet(*s) {
                    self.local_undo.record_entry(LocalUndoEntry::PageSetup {
                        sheet: *s,
                        prev_setup: Box::new(store.page_setup.clone()),
                    });
                }
                *s
            }
            ui::SheetEdit::Drawing(s, ..) | ui::SheetEdit::Chart(s, _) => {
                let id = match &edit {
                    ui::SheetEdit::Drawing(_, id, _) => *id,
                    ui::SheetEdit::Chart(_, drawing) => drawing.id,
                    _ => 0,
                };
                let live = self
                    .wb
                    .sheet(*s)
                    .and_then(|store| store.drawings.iter().find(|d| d.id == id));
                self.local_undo.record_entry(LocalUndoEntry::Drawing {
                    sheet: *s,
                    id,
                    prev: live.map(|d| Box::new(d.clone())),
                });
                *s
            }
            ui::SheetEdit::Name(scope, name, defined) => {
                let lower_name = name.to_lowercase();
                let prev_defined = self
                    .wb
                    .defined_names
                    .iter()
                    .enumerate()
                    .find(|(_, n)| n.scope == *scope && n.name.to_lowercase() == lower_name)
                    .map(|(idx, n)| (idx, n.clone()));
                self.local_undo.record_entry(LocalUndoEntry::DefinedName {
                    scope: *scope,
                    lower_name: lower_name.clone(),
                    prev_defined,
                });
                self.wb
                    .defined_names
                    .retain(|n| n.scope != *scope || n.name.to_lowercase() != lower_name);
                self.wb.defined_names.extend(defined.clone());
                match scope {
                    Some(sid) => self.rule_cache.invalidate_sheet(*sid),
                    None => self.rule_cache.clear(),
                }
                return Ok(());
            }
        };

        let style_id = match &edit {
            ui::SheetEdit::Style(_, style) => self.wb.styles.intern(style.clone()),
            _ => StyleId::DEFAULT,
        };
        let Some(store) = self.wb.sheet_mut(sheet_id) else {
            return Ok(());
        };
        match edit {
            ui::SheetEdit::Style(at, _) => store.set_style(at.row, at.col, style_id),
            ui::SheetEdit::Row(_, row, metric) => {
                store.rows.set_metric(row, metric);
            }
            ui::SheetEdit::BulkRowVisibility {
                start_row,
                row_count,
                next_packed,
                ..
            } => {
                ui::apply_packed_row_visibility(store, start_row, row_count, &next_packed);
            }
            ui::SheetEdit::Col(_, col, metric) => {
                store.cols.set_metric(col, metric);
            }
            ui::SheetEdit::Freeze(_, rows, cols) => {
                store.frozen_rows = rows;
                store.frozen_cols = cols;
            }
            ui::SheetEdit::AutoFilter(_, filter) => store.auto_filter = filter,
            ui::SheetEdit::Comment(at, comment) => store.set_comment(at.row, at.col, comment),
            ui::SheetEdit::Hyperlink(at, link) => store.set_hyperlink(at.row, at.col, link),
            ui::SheetEdit::ConditionalFormat(_, id, rule) => {
                store.conditional_formats.retain(|r| r.id != id);
                store.conditional_formats.extend(rule);
            }
            ui::SheetEdit::Validation(_, id, rule) => {
                store.data_validations.retain(|r| r.id != id);
                store.data_validations.extend(rule);
            }
            ui::SheetEdit::PageSetup(_, setup) => {
                store.page_setup = *setup;
            }
            ui::SheetEdit::Drawing(_, id, placement) => {
                if let Some(d) = store.drawings.iter_mut().find(|d| d.id == id) {
                    d.place(placement);
                }
            }
            ui::SheetEdit::Chart(_, drawing) => {
                store.swap_drawing(drawing.id, Some(drawing));
            }
            ui::SheetEdit::Name(..) => {}
            ui::SheetEdit::Merge(_, region) => {
                let _ = store.add_merge(region);
            }
            ui::SheetEdit::Unmerge(_, m) => {
                let range = StableRange::new(m.top_row, m.left_col, m.bottom_row, m.right_col);
                if let Some(rect) = resolve_stable_range(&range, &store.rows, &store.cols) {
                    store.unmerge_intersecting(rect);
                }
            }
        }
        self.rule_cache.invalidate_sheet(sheet_id);
        Ok(())
    }

    #[cfg(feature = "collab")]
    fn apply_local_undo_tx(&mut self, tx: LocalUndoTx) -> LocalUndoTx {
        let mut inverse_entries = Vec::with_capacity(tx.entries.len());
        let mut dirty_seeds: Vec<(SheetId, RowId, ColId)> = Vec::new();
        let mut touched_sheets: HashSet<SheetId> = HashSet::new();
        let mut clear_all_rules = false;
        let names_moved = tx.entries.iter().any(|entry| {
            matches!(entry, LocalUndoEntry::RuleTexts { texts, .. }
                if texts.iter().any(|(owner, _)| matches!(owner, RuleOwner::Name(..))))
        });

        for entry in tx.entries.into_iter().rev() {
            match entry {
                LocalUndoEntry::CellContent { coord, prev } => {
                    self.recent_flash_seeds.remove(coord);
                    let cur = self.capture_cell_content_for_local_undo(coord);
                    inverse_entries.push(LocalUndoEntry::CellContent { coord, prev: cur });
                    self.retire_formula_if_present(coord);
                    match prev {
                        SavedCellContent::Plain(val) => {
                            if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                                let st_id = store.get_style(coord.row, coord.col);
                                store.set_cell(coord.row, coord.col, val, None, st_id);
                            }
                        }
                        SavedCellContent::BoundFormula {
                            formula_a1,
                            cached_value,
                            is_cse_array,
                            is_legacy_implicit,
                            loaded_is_dynamic_array,
                            loaded_array_ref,
                        } => {
                            if let Ok(mut rec) = self.bind_stored_formula(coord, &formula_a1) {
                                rec.is_cse_array = is_cse_array;
                                rec.is_legacy_implicit = is_legacy_implicit;
                                rec.loaded_is_dynamic_array = loaded_is_dynamic_array;
                                rec.loaded_array_ref = loaded_array_ref;
                                let fid = rec.fid;
                                self.calc
                                    .set_legacy_implicit_intersection(fid, is_legacy_implicit);
                                let keep_cached = !cached_value.is_empty()
                                    && self.calc.ast_of(fid).is_some_and(|ast| {
                                        self.calc.ast_has_uncached_or_unparseable_dep(
                                            &self.wb,
                                            coord.sheet,
                                            ast,
                                        )
                                    });
                                self.bound_formulas.insert(coord, rec);
                                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                                    store.set_formula(coord.row, coord.col, Some(fid));
                                    store.set_value(
                                        coord.row,
                                        coord.col,
                                        if keep_cached {
                                            cached_value
                                        } else {
                                            CellValue::Empty
                                        },
                                    );
                                }
                            }
                        }
                        SavedCellContent::VerbatimFormula {
                            display_formula,
                            cached_value,
                            is_dynamic_array,
                            is_cse_array,
                            array_ref,
                            unshifted,
                        } => {
                            let fid = self.register_verbatim_formula(
                                coord,
                                display_formula,
                                is_dynamic_array,
                                is_cse_array,
                                array_ref,
                                unshifted,
                            );
                            if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                                let st_id = store.get_style(coord.row, coord.col);
                                store.set_cell(coord.row, coord.col, cached_value, fid, st_id);
                            }
                        }
                    }
                    dirty_seeds.push((coord.sheet, coord.row, coord.col));
                    touched_sheets.insert(coord.sheet);
                }
                LocalUndoEntry::CellStyle { coord, prev_style } => {
                    if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                        let cur_style = store.get_style(coord.row, coord.col);
                        inverse_entries.push(LocalUndoEntry::CellStyle {
                            coord,
                            prev_style: cur_style,
                        });
                        store.set_style(coord.row, coord.col, prev_style);
                        touched_sheets.insert(coord.sheet);
                    }
                }
                LocalUndoEntry::CellComment {
                    coord,
                    prev_comment,
                } => {
                    if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                        let cur = store.get_comment(coord.row, coord.col).cloned();
                        inverse_entries.push(LocalUndoEntry::CellComment {
                            coord,
                            prev_comment: cur,
                        });
                        store.set_comment(coord.row, coord.col, prev_comment);
                        touched_sheets.insert(coord.sheet);
                    }
                }
                LocalUndoEntry::CellHyperlink { coord, prev_link } => {
                    if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                        let cur = store.get_hyperlink(coord.row, coord.col).cloned();
                        inverse_entries.push(LocalUndoEntry::CellHyperlink {
                            coord,
                            prev_link: cur,
                        });
                        store.set_hyperlink(coord.row, coord.col, prev_link);
                        touched_sheets.insert(coord.sheet);
                    }
                }
                LocalUndoEntry::RowMetric {
                    sheet,
                    row,
                    prev_metric,
                } => {
                    if let Some(store) = self.wb.sheet_mut(sheet) {
                        let cur = store.rows.metric_of(row);
                        inverse_entries.push(LocalUndoEntry::RowMetric {
                            sheet,
                            row,
                            prev_metric: cur,
                        });
                        store.rows.set_metric(row, prev_metric);
                        touched_sheets.insert(sheet);
                    }
                }
                LocalUndoEntry::ColMetric {
                    sheet,
                    col,
                    prev_metric,
                } => {
                    if let Some(store) = self.wb.sheet_mut(sheet) {
                        let cur = store.cols.metric_of(col);
                        inverse_entries.push(LocalUndoEntry::ColMetric {
                            sheet,
                            col,
                            prev_metric: cur,
                        });
                        store.cols.set_metric(col, prev_metric);
                        touched_sheets.insert(sheet);
                    }
                }
                LocalUndoEntry::BulkRowVisibility {
                    sheet,
                    row_count,
                    prev_packed,
                } => {
                    if let Some(store) = self.wb.sheet_mut(sheet) {
                        let cur_packed = ui::capture_sheet_row_visibility_packed(store);
                        let cur_len = store.rows.len();
                        inverse_entries.push(LocalUndoEntry::BulkRowVisibility {
                            sheet,
                            row_count: cur_len,
                            prev_packed: cur_packed,
                        });
                        ui::apply_packed_row_visibility(store, 0, row_count, &prev_packed);
                        touched_sheets.insert(sheet);
                    }
                }
                LocalUndoEntry::AutoFilter { sheet, prev_filter } => {
                    if let Some(store) = self.wb.sheet_mut(sheet) {
                        let cur = std::mem::replace(&mut store.auto_filter, prev_filter);
                        inverse_entries.push(LocalUndoEntry::AutoFilter {
                            sheet,
                            prev_filter: cur,
                        });
                        touched_sheets.insert(sheet);
                    }
                }
                LocalUndoEntry::SheetMerges { sheet, prev_merges } => {
                    if let Some(store) = self.wb.sheet_mut(sheet) {
                        let cur = store.merges.clone();
                        inverse_entries.push(LocalUndoEntry::SheetMerges {
                            sheet,
                            prev_merges: cur,
                        });
                        store.merges.clear();
                        for m in prev_merges {
                            let _ = store.add_merge(m);
                        }
                        touched_sheets.insert(sheet);
                    }
                }
                LocalUndoEntry::ConditionalFormat {
                    sheet,
                    id,
                    prev_rule,
                } => {
                    if let Some(store) = self.wb.sheet_mut(sheet) {
                        let cur = store
                            .conditional_formats
                            .iter()
                            .enumerate()
                            .find(|(_, r)| r.id == id)
                            .map(|(idx, r)| (idx, r.clone()));
                        inverse_entries.push(LocalUndoEntry::ConditionalFormat {
                            sheet,
                            id,
                            prev_rule: cur,
                        });
                        store.conditional_formats.retain(|r| r.id != id);
                        if let Some((idx, rule)) = prev_rule {
                            let pos = idx.min(store.conditional_formats.len());
                            store.conditional_formats.insert(pos, rule);
                        }
                        touched_sheets.insert(sheet);
                    }
                }
                LocalUndoEntry::DataValidation {
                    sheet,
                    id,
                    prev_rule,
                } => {
                    if let Some(store) = self.wb.sheet_mut(sheet) {
                        let cur = store
                            .data_validations
                            .iter()
                            .enumerate()
                            .find(|(_, r)| r.id == id)
                            .map(|(idx, r)| (idx, r.clone()));
                        inverse_entries.push(LocalUndoEntry::DataValidation {
                            sheet,
                            id,
                            prev_rule: cur,
                        });
                        store.data_validations.retain(|r| r.id != id);
                        if let Some((idx, rule)) = prev_rule {
                            let pos = idx.min(store.data_validations.len());
                            store.data_validations.insert(pos, rule);
                        }
                        touched_sheets.insert(sheet);
                    }
                }
                LocalUndoEntry::DefinedName {
                    scope,
                    lower_name,
                    prev_defined,
                } => {
                    let cur = self
                        .wb
                        .defined_names
                        .iter()
                        .enumerate()
                        .find(|(_, n)| n.scope == scope && n.name.to_lowercase() == lower_name)
                        .map(|(idx, n)| (idx, n.clone()));
                    inverse_entries.push(LocalUndoEntry::DefinedName {
                        scope,
                        lower_name: lower_name.clone(),
                        prev_defined: cur,
                    });
                    self.wb
                        .defined_names
                        .retain(|n| n.scope != scope || n.name.to_lowercase() != lower_name);
                    if let Some((idx, dn)) = prev_defined {
                        let pos = idx.min(self.wb.defined_names.len());
                        self.wb.defined_names.insert(pos, dn);
                    }
                    self.reproject_all_live_formulas();
                    let _ = self.calc.recalculate_all(&mut self.wb);
                    clear_all_rules = true;
                }
                LocalUndoEntry::PageSetup { sheet, prev_setup } => {
                    if let Some(store) = self.wb.sheet_mut(sheet) {
                        let cur = std::mem::replace(&mut store.page_setup, *prev_setup);
                        inverse_entries.push(LocalUndoEntry::PageSetup {
                            sheet,
                            prev_setup: Box::new(cur),
                        });
                        touched_sheets.insert(sheet);
                    }
                }
                LocalUndoEntry::Drawing { sheet, id, prev } => {
                    if let Some(store) = self.wb.sheet_mut(sheet) {
                        let prev = store.swap_drawing(id, prev);
                        inverse_entries.push(LocalUndoEntry::Drawing { sheet, id, prev });
                        touched_sheets.insert(sheet);
                    }
                }
                structural_entry => {
                    if let Some(inv) = self.apply_structural_local_undo_entry(structural_entry) {
                        inverse_entries.push(inv);
                        clear_all_rules = true;
                    }
                }
            }
        }

        // `inverse_entries` runs from the last change to the first, so taking it from the back, as this
        // function does, redoes the changes in the order they were made.
        if !dirty_seeds.is_empty() {
            self.resync_formulas_and_recalc(&dirty_seeds);
        }
        if names_moved {
            // Formulas took the meaning of a name when they were bound, and only now are the rows and
            // columns back where these names say.
            self.reproject_all_live_formulas();
            let _ = self.calc.recalculate_all(&mut self.wb);
        }
        if clear_all_rules {
            self.rule_cache.clear();
        } else if !touched_sheets.is_empty() {
            self.rule_cache.invalidate_sheets(touched_sheets);
        }
        self.ensure_min_grid();
        self.ensure_spatials_synced();

        LocalUndoTx {
            entries: inverse_entries,
        }
    }

    #[cfg(feature = "collab")]
    fn restore_saved_cell_content_for_local_undo(
        &mut self,
        coord: CellCoord,
        prev: SavedCellContent,
    ) {
        self.retire_formula_if_present(coord);
        match prev {
            SavedCellContent::Plain(val) => {
                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                    let st_id = store.get_style(coord.row, coord.col);
                    store.set_cell(coord.row, coord.col, val, None, st_id);
                }
            }
            SavedCellContent::BoundFormula {
                formula_a1,
                cached_value,
                is_cse_array,
                is_legacy_implicit,
                loaded_is_dynamic_array,
                loaded_array_ref,
            } => {
                if let Ok(mut rec) = self.bind_stored_formula(coord, &formula_a1) {
                    rec.is_cse_array = is_cse_array;
                    rec.is_legacy_implicit = is_legacy_implicit;
                    rec.loaded_is_dynamic_array = loaded_is_dynamic_array;
                    rec.loaded_array_ref = loaded_array_ref;
                    let fid = rec.fid;
                    self.calc
                        .set_legacy_implicit_intersection(fid, is_legacy_implicit);
                    let keep_cached = !cached_value.is_empty()
                        && self.calc.ast_of(fid).is_some_and(|ast| {
                            self.calc.ast_has_uncached_or_unparseable_dep(
                                &self.wb,
                                coord.sheet,
                                ast,
                            )
                        });
                    self.bound_formulas.insert(coord, rec);
                    if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                        store.set_formula(coord.row, coord.col, Some(fid));
                        store.set_value(
                            coord.row,
                            coord.col,
                            if keep_cached {
                                cached_value
                            } else {
                                CellValue::Empty
                            },
                        );
                    }
                }
            }
            SavedCellContent::VerbatimFormula {
                display_formula,
                cached_value,
                is_dynamic_array,
                is_cse_array,
                array_ref,
                unshifted,
            } => {
                let fid = self.register_verbatim_formula(
                    coord,
                    display_formula,
                    is_dynamic_array,
                    is_cse_array,
                    array_ref,
                    unshifted,
                );
                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                    let st_id = store.get_style(coord.row, coord.col);
                    store.set_cell(coord.row, coord.col, cached_value, fid, st_id);
                }
            }
        }
    }

    #[cfg(feature = "collab")]
    fn take_and_invalidate_bound_formula_caches(
        &mut self,
        captured: &[(CellCoord, Arc<ExprAst>)],
    ) -> Vec<(CellCoord, Option<ExprAst>)> {
        let mut prev_anchored = Vec::with_capacity(captured.len());
        for (coord, _) in captured {
            let taken = if let Some(rec) = self.bound_formulas.get_mut(coord) {
                rec.installed_a1 = None;
                rec.collab_src = None;
                rec.anchored_ast.take()
            } else {
                None
            };
            prev_anchored.push((*coord, taken));
        }
        prev_anchored
    }

    #[cfg(feature = "collab")]
    fn restore_prev_anchored_asts(&mut self, prev: Vec<(CellCoord, Option<ExprAst>)>) {
        for (coord, anch) in prev {
            if let Some(rec) = self.bound_formulas.get_mut(&coord) {
                rec.anchored_ast = anch;
                rec.installed_a1 = None;
                rec.collab_src = None;
            }
        }
    }

    #[cfg(feature = "collab")]
    fn execute_offline_delete_rows(
        &mut self,
        sheet_id: SheetId,
        rows_to_delete: &[RowId],
        moved_rules: Option<&mut RuleTexts>,
    ) -> Option<DeletedRowsSnapshot> {
        let runs = self.wb.sheet(sheet_id)?.rows.runs_of(rows_to_delete);
        if runs.is_empty() {
            return None;
        }
        let bases = self.rule_bases(sheet_id);
        let _ = self.upgrade_bound_formulas_pending_tails_any_mode();
        self.flush_pending_loaded_spill_ghosts(None);

        let (
            rows_meta,
            cells,
            page_setup,
            merges,
            auto_filter,
            conditional_formats,
            data_validations,
            tables,
            drawings,
        ) = {
            let store = self.wb.sheet(sheet_id)?;
            let col_hi = store.cols.len().saturating_sub(1);
            let rows_meta: Vec<(RowId, rspreadsheet_model::AxisMetric)> = rows_to_delete
                .iter()
                .map(|&rid| (rid, store.rows.metric_of(rid)))
                .collect();

            let mut cells = Vec::new();
            if !store.cols.is_empty() {
                let mut seen_cells = HashSet::new();
                for &(start, end) in &runs {
                    let band = VisualRect::normalized(start, 0, end - 1, col_hi);
                    store.for_each_cell_in_visual_rect(band, |_, _, rid, cid, view| {
                        seen_cells.insert((rid, cid));
                        let coord = CellCoord::new(sheet_id, rid, cid);
                        cells.push(DeletedCellSnapshot {
                            row: rid,
                            col: cid,
                            content: self.capture_cell_content_for_local_undo(coord),
                            style: view.style,
                            extra: store.get_extra(rid, cid).cloned(),
                        });
                    });
                }
                let row_set: HashSet<RowId> = rows_to_delete.iter().copied().collect();
                for &coord in self.bound_formulas.keys() {
                    if coord.sheet == sheet_id
                        && row_set.contains(&coord.row)
                        && seen_cells.insert((coord.row, coord.col))
                    {
                        cells.push(DeletedCellSnapshot {
                            row: coord.row,
                            col: coord.col,
                            content: self.capture_cell_content_for_local_undo(coord),
                            style: store.get_style(coord.row, coord.col),
                            extra: store.get_extra(coord.row, coord.col).cloned(),
                        });
                    }
                }
                for &coord in self.verbatim_formulas.keys() {
                    if coord.sheet == sheet_id
                        && row_set.contains(&coord.row)
                        && seen_cells.insert((coord.row, coord.col))
                    {
                        cells.push(DeletedCellSnapshot {
                            row: coord.row,
                            col: coord.col,
                            content: self.capture_cell_content_for_local_undo(coord),
                            style: store.get_style(coord.row, coord.col),
                            extra: store.get_extra(coord.row, coord.col).cloned(),
                        });
                    }
                }
            }

            (
                rows_meta,
                cells,
                store.page_setup.clone(),
                store.merges.clone(),
                store.auto_filter.clone(),
                store.conditional_formats.clone(),
                store.data_validations.clone(),
                store.tables.clone(),
                store.drawings.clone(),
            )
        };

        let pre_shrink_asts = self
            .calc
            .on_before_remove_rows_capturing(&self.wb, sheet_id, &runs);
        let prev_anchored_asts = self.take_and_invalidate_bound_formula_caches(&pre_shrink_asts);

        let row_set: HashSet<RowId> = rows_to_delete.iter().copied().collect();
        let doomed_b: Vec<CellCoord> = self
            .bound_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id && row_set.contains(&c.row))
            .collect();
        for coord in doomed_b {
            self.bound_formulas.remove(&coord);
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }
        let doomed_v: Vec<CellCoord> = self
            .verbatim_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id && row_set.contains(&c.row))
            .collect();
        for coord in doomed_v {
            self.remove_verbatim_formula_entry(coord);
        }

        let peer_id = self.collab.peer_id();
        let appended_padding_rows = {
            let store = self.wb.sheet_mut(sheet_id)?;
            store.remove_rows(rows_to_delete);
            let len_after_remove = store.rows.len();
            if len_after_remove < MIN_VIEWPORT_GRID_ROWS {
                let pad = MIN_VIEWPORT_GRID_ROWS - len_after_remove;
                if store
                    .insert_rows_at(len_after_remove, pad, peer_id)
                    .is_ok()
                {
                    let cur_len = store.rows.len();
                    store.rows.as_slice()[len_after_remove as usize..cur_len as usize].to_vec()
                } else {
                    Vec::new()
                }
            } else {
                Vec::new()
            }
        };
        self.ensure_min_grid();

        // Redo has the new formulas in its own entry.
        if let Some(moved) = moved_rules {
            *moved = self.shifted_rule_formulas(sheet_id, true, &bases, &|i| {
                rspreadsheet_model::index_without_runs(&runs, i)
            });
        }
        let _ = self.calc.recalculate_after_shift(&mut self.wb, sheet_id);
        self.rule_cache.clear();
        self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);

        Some(DeletedRowsSnapshot {
            sheet: sheet_id,
            runs,
            rows: rows_meta,
            appended_padding_rows,
            cells,
            pre_shrink_asts,
            prev_anchored_asts,
            page_setup,
            merges,
            auto_filter,
            conditional_formats,
            data_validations,
            tables,
            drawings,
        })
    }

    #[cfg(feature = "collab")]
    fn execute_offline_delete_cols(
        &mut self,
        sheet_id: SheetId,
        cols_to_delete: &[ColId],
        moved_rules: Option<&mut RuleTexts>,
    ) -> Option<DeletedColsSnapshot> {
        let runs = self.wb.sheet(sheet_id)?.cols.runs_of(cols_to_delete);
        if runs.is_empty() {
            return None;
        }
        let bases = self.rule_bases(sheet_id);
        let _ = self.upgrade_bound_formulas_pending_tails_any_mode();
        self.flush_pending_loaded_spill_ghosts(None);

        let (
            cols_meta,
            cells,
            page_setup,
            merges,
            auto_filter,
            conditional_formats,
            data_validations,
            tables,
            drawings,
        ) = {
            let store = self.wb.sheet(sheet_id)?;
            let row_hi = store.rows.len().saturating_sub(1);
            let cols_meta: Vec<(ColId, rspreadsheet_model::AxisMetric)> = cols_to_delete
                .iter()
                .map(|&cid| (cid, store.cols.metric_of(cid)))
                .collect();

            let mut cells = Vec::new();
            if !store.rows.is_empty() {
                let mut seen_cells = HashSet::new();
                for &(start, end) in &runs {
                    let band = VisualRect::normalized(0, start, row_hi, end - 1);
                    store.for_each_cell_in_visual_rect(band, |_, _, rid, cid, view| {
                        seen_cells.insert((rid, cid));
                        let coord = CellCoord::new(sheet_id, rid, cid);
                        cells.push(DeletedCellSnapshot {
                            row: rid,
                            col: cid,
                            content: self.capture_cell_content_for_local_undo(coord),
                            style: view.style,
                            extra: store.get_extra(rid, cid).cloned(),
                        });
                    });
                }
                let col_set: HashSet<ColId> = cols_to_delete.iter().copied().collect();
                for &coord in self.bound_formulas.keys() {
                    if coord.sheet == sheet_id
                        && col_set.contains(&coord.col)
                        && seen_cells.insert((coord.row, coord.col))
                    {
                        cells.push(DeletedCellSnapshot {
                            row: coord.row,
                            col: coord.col,
                            content: self.capture_cell_content_for_local_undo(coord),
                            style: store.get_style(coord.row, coord.col),
                            extra: store.get_extra(coord.row, coord.col).cloned(),
                        });
                    }
                }
                for &coord in self.verbatim_formulas.keys() {
                    if coord.sheet == sheet_id
                        && col_set.contains(&coord.col)
                        && seen_cells.insert((coord.row, coord.col))
                    {
                        cells.push(DeletedCellSnapshot {
                            row: coord.row,
                            col: coord.col,
                            content: self.capture_cell_content_for_local_undo(coord),
                            style: store.get_style(coord.row, coord.col),
                            extra: store.get_extra(coord.row, coord.col).cloned(),
                        });
                    }
                }
            }

            (
                cols_meta,
                cells,
                store.page_setup.clone(),
                store.merges.clone(),
                store.auto_filter.clone(),
                store.conditional_formats.clone(),
                store.data_validations.clone(),
                store.tables.clone(),
                store.drawings.clone(),
            )
        };

        let pre_shrink_asts = self
            .calc
            .on_before_remove_cols_capturing(&self.wb, sheet_id, &runs);
        let prev_anchored_asts = self.take_and_invalidate_bound_formula_caches(&pre_shrink_asts);

        let col_set: HashSet<ColId> = cols_to_delete.iter().copied().collect();
        let doomed_b: Vec<CellCoord> = self
            .bound_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id && col_set.contains(&c.col))
            .collect();
        for coord in doomed_b {
            self.bound_formulas.remove(&coord);
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }
        let doomed_v: Vec<CellCoord> = self
            .verbatim_formulas
            .keys()
            .copied()
            .filter(|c| c.sheet == sheet_id && col_set.contains(&c.col))
            .collect();
        for coord in doomed_v {
            self.remove_verbatim_formula_entry(coord);
        }

        let peer_id = self.collab.peer_id();
        let appended_padding_cols = {
            let store = self.wb.sheet_mut(sheet_id)?;
            store.remove_cols(cols_to_delete);
            let len_after_remove = store.cols.len();
            if len_after_remove < MIN_VIEWPORT_GRID_COLS {
                let pad = MIN_VIEWPORT_GRID_COLS - len_after_remove;
                if store
                    .insert_cols_at(len_after_remove, pad, peer_id)
                    .is_ok()
                {
                    let cur_len = store.cols.len();
                    store.cols.as_slice()[len_after_remove as usize..cur_len as usize].to_vec()
                } else {
                    Vec::new()
                }
            } else {
                Vec::new()
            }
        };
        self.ensure_min_grid();

        // Redo has the new formulas in its own entry.
        if let Some(moved) = moved_rules {
            *moved = self.shifted_rule_formulas(sheet_id, false, &bases, &|i| {
                rspreadsheet_model::index_without_runs(&runs, i)
            });
        }
        let _ = self.calc.recalculate_after_shift(&mut self.wb, sheet_id);
        self.rule_cache.clear();
        self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);

        Some(DeletedColsSnapshot {
            sheet: sheet_id,
            runs,
            cols: cols_meta,
            appended_padding_cols,
            cells,
            pre_shrink_asts,
            prev_anchored_asts,
            page_setup,
            merges,
            auto_filter,
            conditional_formats,
            data_validations,
            tables,
            drawings,
        })
    }

    #[cfg(feature = "collab")]
    fn execute_offline_remove_sheet(&mut self, sheet_id: SheetId) -> Option<DeletedSheetSnapshot> {
        self.flush_pending_loaded_spill_ghosts(None);
        let at_idx = self.wb.sheets.iter().position(|s| s.id == sheet_id)?;
        let prev_active_sheet = self.wb.active_sheet;
        let view_flags = self.view.sheet_view_flags.get(&sheet_id).copied();

        let mut local_defined_names = Vec::new();
        for (idx, dn) in self.wb.defined_names.iter().enumerate() {
            if dn.scope == Some(sheet_id) {
                local_defined_names.push((idx, dn.clone()));
            }
        }

        let formula_coords: Vec<CellCoord> = self
            .bound_formulas
            .keys()
            .chain(self.verbatim_formulas.keys())
            .copied()
            .filter(|c| c.sheet == sheet_id)
            .collect();
        let mut seen_f = HashSet::with_capacity(formula_coords.len());
        let mut cell_formulas = Vec::with_capacity(formula_coords.len());
        for coord in formula_coords {
            if seen_f.insert(coord) {
                cell_formulas.push((coord, self.capture_cell_content_for_local_undo(coord)));
            }
        }
        let mut formulas_elsewhere = Vec::new();
        for (&coord, rec) in &mut self.bound_formulas {
            let mut refers = false;
            ui::for_each_reference(rec.ensure_anchored_ast(&self.wb, &self.calc), |node| {
                refers |= match node {
                    ExprAst::CellRef(r) => r.sheet == BoundSheet::Local(sheet_id),
                    ExprAst::RangeRef(r) => r.sheet == BoundSheet::Local(sheet_id),
                    ExprAst::StructuredRef(r) => r.table_sheet == Some(sheet_id),
                    _ => false,
                };
            });
            if refers && coord.sheet != sheet_id {
                formulas_elsewhere.push(coord);
            }
        }
        let formulas_elsewhere = formulas_elsewhere
            .into_iter()
            .map(|coord| (coord, self.capture_cell_content_for_local_undo(coord)))
            .collect();

        for &(coord, _) in &cell_formulas {
            if self.bound_formulas.remove(&coord).is_some() {
                self.calc
                    .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
            }
            self.remove_verbatim_formula_entry(coord);
        }

        let store = self.wb.remove_sheet(sheet_id).ok()?;
        self.geometry_epochs.borrow_mut().remove(&sheet_id);
        self.reproject_all_live_formulas();
        let _ = self.calc.recalculate_all(&mut self.wb);
        self.rule_cache.clear();
        self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);

        Some(DeletedSheetSnapshot {
            at_idx,
            store,
            prev_active_sheet,
            local_defined_names,
            cell_formulas,
            formulas_elsewhere,
            view_flags,
        })
    }

    #[cfg(feature = "collab")]
    fn apply_structural_local_undo_entry(
        &mut self,
        entry: LocalUndoEntry,
    ) -> Option<LocalUndoEntry> {
        let seq = self.local_undo.alloc_structural_seq();
        match entry {
            LocalUndoEntry::SheetRename {
                sheet, prev_name, ..
            } => {
                let cur_name = self.wb.sheet(sheet).map(|s| s.name.clone())?;
                if self.wb.rename_sheet(sheet, &prev_name).is_err() {
                    return None;
                }
                self.reproject_all_live_formulas();
                let _ = self.calc.recalculate_all(&mut self.wb);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::SheetRename {
                    seq,
                    sheet,
                    prev_name: cur_name,
                })
            }
            LocalUndoEntry::RuleTexts { mut texts, .. } => {
                swap_rule_texts(&mut self.wb, &mut texts);
                Some(LocalUndoEntry::RuleTexts { seq, texts })
            }
            LocalUndoEntry::SheetOrder { prev_order, .. } => {
                let cur_order: Vec<SheetId> = self.wb.sheets.iter().map(|s| s.id).collect();
                let mut reordered = Vec::with_capacity(self.wb.sheets.len());
                for id in prev_order {
                    if let Some(pos) = self.wb.sheets.iter().position(|s| s.id == id) {
                        reordered.push(self.wb.sheets.remove(pos));
                    }
                }
                reordered.append(&mut self.wb.sheets);
                self.wb.sheets = reordered;
                self.reproject_all_live_formulas();
                let _ = self.calc.recalculate_all(&mut self.wb);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::SheetOrder {
                    seq,
                    prev_order: cur_order,
                })
            }
            LocalUndoEntry::SheetProps {
                sheet,
                prev_visible,
                prev_tab_color,
                ..
            } => {
                let store = self.wb.sheet_mut(sheet)?;
                let cur_vis = store.visible;
                let cur_color = store.tab_color_argb;
                store.visible = prev_visible;
                store.tab_color_argb = prev_tab_color;
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::SheetProps {
                    seq,
                    sheet,
                    prev_visible: cur_vis,
                    prev_tab_color: cur_color,
                })
            }
            LocalUndoEntry::RemoveAddedSheet {
                sheet,
                prev_active_sheet,
                ..
            } => {
                let snap = self.execute_offline_remove_sheet(sheet)?;
                if self.wb.sheet(prev_active_sheet).is_some() {
                    self.wb.active_sheet = prev_active_sheet;
                }
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::RestoreDeletedSheet {
                    seq,
                    snapshot: Box::new(snap),
                })
            }
            LocalUndoEntry::RestoreDeletedSheet { snapshot, .. } => {
                let snap = *snapshot;
                let cur_active = self.wb.active_sheet;
                let sheet_id = snap.store.id;
                let insert_pos = snap.at_idx.min(self.wb.sheets.len());
                self.wb.sheets.insert(insert_pos, snap.store);
                for (idx, dn) in snap.local_defined_names {
                    let pos = idx.min(self.wb.defined_names.len());
                    self.wb.defined_names.insert(pos, dn);
                }
                if let Some(flags) = snap.view_flags {
                    self.view.sheet_view_flags.insert(sheet_id, flags);
                }
                for (coord, content) in snap
                    .cell_formulas
                    .into_iter()
                    .chain(snap.formulas_elsewhere)
                {
                    self.restore_saved_cell_content_for_local_undo(coord, content);
                }
                if self.wb.sheet(snap.prev_active_sheet).is_some() {
                    self.wb.active_sheet = snap.prev_active_sheet;
                }
                self.reproject_all_live_formulas();
                let _ = self.calc.recalculate_all(&mut self.wb);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::RemoveAddedSheet {
                    seq,
                    sheet: sheet_id,
                    prev_active_sheet: cur_active,
                })
            }
            LocalUndoEntry::RemoveInsertedRows {
                sheet,
                at_row,
                rows,
                ..
            } => {
                let row_set: HashSet<RowId> = rows.iter().copied().collect();
                let doomed_b: Vec<CellCoord> = self
                    .bound_formulas
                    .keys()
                    .copied()
                    .filter(|c| c.sheet == sheet && row_set.contains(&c.row))
                    .collect();
                for coord in doomed_b {
                    self.bound_formulas.remove(&coord);
                    self.calc
                        .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
                }
                let doomed_v: Vec<CellCoord> = self
                    .verbatim_formulas
                    .keys()
                    .copied()
                    .filter(|c| c.sheet == sheet && row_set.contains(&c.row))
                    .collect();
                for coord in doomed_v {
                    self.remove_verbatim_formula_entry(coord);
                }
                if let Some(store) = self.wb.sheet_mut(sheet) {
                    store.remove_rows(&rows);
                }
                let _ = self.calc.recalculate_after_shift(&mut self.wb, sheet);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::ReinsertRows {
                    seq,
                    sheet,
                    at_row,
                    rows,
                })
            }
            LocalUndoEntry::ReinsertRows {
                sheet,
                at_row,
                rows,
                ..
            } => {
                if let Some(store) = self.wb.sheet_mut(sheet) {
                    store.rows.insert_raw_ids(at_row, &rows);
                }
                let _ = self.calc.recalculate_after_shift(&mut self.wb, sheet);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::RemoveInsertedRows {
                    seq,
                    sheet,
                    at_row,
                    rows,
                })
            }
            LocalUndoEntry::RestoreDeletedRows { snapshot, .. } => {
                let snap = *snapshot;
                let sheet_id = snap.sheet;
                let rids: Vec<RowId> = snap.rows.iter().map(|&(rid, _)| rid).collect();

                if let Some(store) = self.wb.sheet_mut(sheet_id) {
                    store.remove_rows(&snap.appended_padding_rows);
                    store.rows.insert_runs(&snap.runs, &rids);
                    for (rid, metric) in snap.rows {
                        store.rows.set_metric(rid, metric);
                    }
                    store.page_setup = snap.page_setup;
                    store.merges.clear();
                    for m in snap.merges {
                        let _ = store.add_merge(m);
                    }
                    store.auto_filter = snap.auto_filter;
                    store.conditional_formats = snap.conditional_formats;
                    store.data_validations = snap.data_validations;
                    store.tables = snap.tables;
                    store.drawings = snap.drawings;
                }

                for cell in snap.cells {
                    let coord = CellCoord::new(sheet_id, cell.row, cell.col);
                    self.restore_saved_cell_content_for_local_undo(coord, cell.content);
                    if let Some(store) = self.wb.sheet_mut(sheet_id) {
                        store.set_style(cell.row, cell.col, cell.style);
                        if let Some(extra) = cell.extra {
                            store.set_rich_text(cell.row, cell.col, extra.rich_text);
                            store.set_comment(cell.row, cell.col, extra.comment);
                            store.set_hyperlink(cell.row, cell.col, extra.hyperlink);
                            store.set_checkbox(cell.row, cell.col, extra.checkbox);
                        }
                    }
                }

                let padding_count = snap.appended_padding_rows.len() as u32;
                let _ = self
                    .calc
                    .swap_captured_formula_asts(&self.wb, snap.pre_shrink_asts);
                self.restore_prev_anchored_asts(snap.prev_anchored_asts);

                let _ = self.calc.recalculate_all(&mut self.wb);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::ReapplyDeleteRows {
                    seq,
                    sheet: sheet_id,
                    padding_count,
                    rows: rids,
                })
            }
            LocalUndoEntry::ReapplyDeleteRows { sheet, rows, .. } => {
                let snap = self.execute_offline_delete_rows(sheet, &rows, None)?;
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::RestoreDeletedRows {
                    seq,
                    snapshot: Box::new(snap),
                })
            }
            LocalUndoEntry::RemoveInsertedCols {
                sheet,
                at_col,
                cols,
                ..
            } => {
                let col_set: HashSet<ColId> = cols.iter().copied().collect();
                let doomed_b: Vec<CellCoord> = self
                    .bound_formulas
                    .keys()
                    .copied()
                    .filter(|c| c.sheet == sheet && col_set.contains(&c.col))
                    .collect();
                for coord in doomed_b {
                    self.bound_formulas.remove(&coord);
                    self.calc
                        .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
                }
                let doomed_v: Vec<CellCoord> = self
                    .verbatim_formulas
                    .keys()
                    .copied()
                    .filter(|c| c.sheet == sheet && col_set.contains(&c.col))
                    .collect();
                for coord in doomed_v {
                    self.remove_verbatim_formula_entry(coord);
                }
                if let Some(store) = self.wb.sheet_mut(sheet) {
                    store.remove_cols(&cols);
                }
                let _ = self.calc.recalculate_after_shift(&mut self.wb, sheet);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::ReinsertCols {
                    seq,
                    sheet,
                    at_col,
                    cols,
                })
            }
            LocalUndoEntry::ReinsertCols {
                sheet,
                at_col,
                cols,
                ..
            } => {
                if let Some(store) = self.wb.sheet_mut(sheet) {
                    store.cols.insert_raw_ids(at_col, &cols);
                }
                let _ = self.calc.recalculate_after_shift(&mut self.wb, sheet);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::RemoveInsertedCols {
                    seq,
                    sheet,
                    at_col,
                    cols,
                })
            }
            LocalUndoEntry::RestoreDeletedCols { snapshot, .. } => {
                let snap = *snapshot;
                let sheet_id = snap.sheet;
                let cids: Vec<ColId> = snap.cols.iter().map(|&(cid, _)| cid).collect();

                if let Some(store) = self.wb.sheet_mut(sheet_id) {
                    store.remove_cols(&snap.appended_padding_cols);
                    store.cols.insert_runs(&snap.runs, &cids);
                    for (cid, metric) in snap.cols {
                        store.cols.set_metric(cid, metric);
                    }
                    store.page_setup = snap.page_setup;
                    store.merges.clear();
                    for m in snap.merges {
                        let _ = store.add_merge(m);
                    }
                    store.auto_filter = snap.auto_filter;
                    store.conditional_formats = snap.conditional_formats;
                    store.data_validations = snap.data_validations;
                    store.tables = snap.tables;
                    store.drawings = snap.drawings;
                }

                for cell in snap.cells {
                    let coord = CellCoord::new(sheet_id, cell.row, cell.col);
                    self.restore_saved_cell_content_for_local_undo(coord, cell.content);
                    if let Some(store) = self.wb.sheet_mut(sheet_id) {
                        store.set_style(cell.row, cell.col, cell.style);
                        if let Some(extra) = cell.extra {
                            store.set_rich_text(cell.row, cell.col, extra.rich_text);
                            store.set_comment(cell.row, cell.col, extra.comment);
                            store.set_hyperlink(cell.row, cell.col, extra.hyperlink);
                            store.set_checkbox(cell.row, cell.col, extra.checkbox);
                        }
                    }
                }

                let padding_count = snap.appended_padding_cols.len() as u32;
                let _ = self
                    .calc
                    .swap_captured_formula_asts(&self.wb, snap.pre_shrink_asts);
                self.restore_prev_anchored_asts(snap.prev_anchored_asts);

                let _ = self.calc.recalculate_all(&mut self.wb);
                self.formula_axis_stamps = Self::capture_formula_axis_stamps(&self.wb);
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::ReapplyDeleteCols {
                    seq,
                    sheet: sheet_id,
                    padding_count,
                    cols: cids,
                })
            }
            LocalUndoEntry::ReapplyDeleteCols { sheet, cols, .. } => {
                let snap = self.execute_offline_delete_cols(sheet, &cols, None)?;
                self.rebuild_all_spatials();
                Some(LocalUndoEntry::RestoreDeletedCols {
                    seq,
                    snapshot: Box::new(snap),
                })
            }
            _ => None,
        }
    }

    #[cfg(feature = "collab")]
    fn reconcile_formulas_if_rematerialized(&mut self) {
        if !self.collab_bootstrapped || self.attached_epoch == self.collab.projection_epoch() {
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
                .or_else(|| rec.installed_a1.clone())
                .unwrap_or_default();
            formulas.push((
                coord,
                live,
                rec.is_cse_array,
                rec.is_legacy_implicit,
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
        for (
            coord,
            src,
            is_cse_array,
            is_legacy_implicit,
            loaded_is_dynamic_array,
            loaded_array_ref,
        ) in snap.formulas
        {
            let tuple = (coord.sheet, coord.row, coord.col);
            if let Ok(fid) = self.calc.parse_and_bind(&self.wb, tuple, &src) {
                self.calc
                    .set_legacy_implicit_intersection(fid, is_legacy_implicit);
                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                    store.set_formula(coord.row, coord.col, Some(fid));
                }
                self.bound_formulas.insert(
                    coord,
                    BoundFormulaRecord {
                        fid,
                        collab_src: None,
                        anchored_ast: None,
                        installed_a1: Some(src),
                        is_cse_array,
                        is_legacy_implicit,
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
    Accumulating {
        buf: Vec<u8>,
        expected_bytes: u64,
        recalculate: bool,
    },
    RswbStreaming {
        decoder: Option<Box<RswbStreamDecoder>>,
        received_bytes: u64,
        expected_bytes: u64,
        recalculate: bool,
        chunks_finished: bool,
    },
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

/// Incremental, resumable `.xlsx`/`.csv`/`RSWB` load session exported to WebAssembly so browser
/// and Desktop UI threads can stream input in bounded chunks (`0` `160 MiB` double-buffering!),
/// step parsing in ~16–24 ms slices, report exact byte progress, and remain 100% interactive.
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

    /// Pre-allocates a single contiguous WASM buffer of `expected_bytes` so callers can stream
    /// `2–4 MiB` slices via [`Self::push_chunk`] + [`Self::finish_chunks`] without ever holding
    /// two full-file copies simultaneously in WASM32 linear memory.
    pub fn begin_chunked(
        expected_bytes: u32,
        recalculate: bool,
    ) -> Result<WorkbookLoadSession, JsValue> {
        Self::begin_chunked_native(expected_bytes as usize, recalculate)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Appends a slice (`<= MAX_WASM_INPUT_BYTES` total) into a chunked load session.
    pub fn push_chunk(&mut self, chunk: &[u8]) -> Result<(), JsValue> {
        self.push_chunk_native(chunk)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Finalizes chunk ingestion without cloning the accumulated buffer and transitions the
    /// session into `RSWB`, `.xlsx`, or `.csv` decoding.
    pub fn finish_chunks(&mut self) -> Result<(), JsValue> {
        self.finish_chunks_native()
            .map_err(|err| JsValue::from_str(&err.to_string()))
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
    /// Pure-Rust native equivalent of [`Self::begin_chunked`].
    ///
    /// Allocates `0` bytes upfront: `RSWB\x01` payloads stream directly through
    /// [`RswbStreamDecoder`] on each [`Self::push_chunk_native`] call without ever holding a
    /// full-file `Vec<u8>` in WASM32 linear memory, while `.xlsx`/`.csv` payloads reserve their
    /// buffer only after magic-byte classification on the first chunk.
    pub fn begin_chunked_native(
        expected_bytes: usize,
        recalculate: bool,
    ) -> Result<Self, WasmEngineError> {
        if expected_bytes == 0 {
            return Err(WasmEngineError::EmptyInput);
        }
        if expected_bytes > MAX_RSWB_INPUT_BYTES {
            return Err(WasmEngineError::InputTooLarge {
                size: expected_bytes,
                max: MAX_RSWB_INPUT_BYTES,
            });
        }
        Ok(Self {
            kind: LoadSessionKind::Accumulating {
                buf: Vec::new(),
                expected_bytes: (expected_bytes as u64).max(1),
                recalculate,
            },
        })
    }

    /// Pure-Rust native equivalent of [`Self::push_chunk`].
    pub fn push_chunk_native(&mut self, chunk: &[u8]) -> Result<(), WasmEngineError> {
        match &mut self.kind {
            LoadSessionKind::RswbStreaming {
                decoder,
                received_bytes,
                chunks_finished,
                ..
            } => {
                if *chunks_finished || decoder.is_none() {
                    return Err(WasmEngineError::Io(
                        "WorkbookLoadSession is not in chunk-accumulation state".to_string(),
                    ));
                }
                if chunk.is_empty() {
                    return Ok(());
                }
                let next_len = received_bytes.saturating_add(chunk.len() as u64);
                if next_len > MAX_RSWB_INPUT_BYTES as u64 {
                    return Err(WasmEngineError::InputTooLarge {
                        size: usize::try_from(next_len).unwrap_or(usize::MAX),
                        max: MAX_RSWB_INPUT_BYTES,
                    });
                }
                if let Some(dec) = decoder.as_mut() {
                    dec.push_chunk(chunk)?;
                }
                *received_bytes = next_len;
                Ok(())
            }
            LoadSessionKind::Accumulating {
                buf,
                expected_bytes,
                recalculate,
            } => {
                if chunk.is_empty() {
                    return Ok(());
                }
                // Determine whether the accumulated header starts with `RSWB\x01`.
                let mut head = [0u8; 5];
                let have = buf.len().min(5);
                head[..have].copy_from_slice(&buf[..have]);
                let need = 5 - have;
                let from_chunk = chunk.len().min(need);
                head[have..have + from_chunk].copy_from_slice(&chunk[..from_chunk]);
                let known_len = have + from_chunk;
                let is_rswb = known_len == 5 && head == RSWB_MAGIC;
                let could_still_be_rswb =
                    known_len < 5 && head[..known_len] == RSWB_MAGIC[..known_len];

                if is_rswb {
                    let next_len = (buf.len() as u64).saturating_add(chunk.len() as u64);
                    if next_len > MAX_RSWB_INPUT_BYTES as u64 {
                        return Err(WasmEngineError::InputTooLarge {
                            size: usize::try_from(next_len).unwrap_or(usize::MAX),
                            max: MAX_RSWB_INPUT_BYTES,
                        });
                    }
                    let prefix = std::mem::take(buf);
                    let exp = *expected_bytes;
                    let recalc = *recalculate;
                    let mut dec = Box::new(RswbStreamDecoder::new());
                    if !prefix.is_empty() {
                        dec.push_chunk(&prefix)?;
                    }
                    drop(prefix);
                    dec.push_chunk(chunk)?;
                    self.kind = LoadSessionKind::RswbStreaming {
                        decoder: Some(dec),
                        received_bytes: next_len,
                        expected_bytes: exp.max(next_len),
                        recalculate: recalc,
                        chunks_finished: false,
                    };
                    return Ok(());
                }

                if could_still_be_rswb {
                    buf.extend_from_slice(chunk);
                    return Ok(());
                }

                if (*expected_bytes as usize) > MAX_WASM_INPUT_BYTES {
                    return Err(WasmEngineError::InputTooLarge {
                        size: *expected_bytes as usize,
                        max: MAX_WASM_INPUT_BYTES,
                    });
                }
                let next_len = buf.len().saturating_add(chunk.len());
                if next_len > MAX_WASM_INPUT_BYTES {
                    return Err(WasmEngineError::InputTooLarge {
                        size: next_len,
                        max: MAX_WASM_INPUT_BYTES,
                    });
                }
                let target = (*expected_bytes as usize).min(MAX_WASM_INPUT_BYTES);
                if buf.capacity() < target && target > buf.len() {
                    buf.reserve_exact(target - buf.len());
                }
                buf.extend_from_slice(chunk);
                Ok(())
            }
            _ => Err(WasmEngineError::Io(
                "WorkbookLoadSession is not in chunk-accumulation state".to_string(),
            )),
        }
    }

    /// Pure-Rust native equivalent of [`Self::finish_chunks`].
    pub fn finish_chunks_native(&mut self) -> Result<(), WasmEngineError> {
        match &mut self.kind {
            LoadSessionKind::RswbStreaming {
                received_bytes,
                expected_bytes,
                chunks_finished,
                ..
            } if !*chunks_finished => {
                if *received_bytes == 0 {
                    return Err(WasmEngineError::EmptyInput);
                }
                *expected_bytes = (*received_bytes).max(1);
                *chunks_finished = true;
                Ok(())
            }
            LoadSessionKind::Accumulating {
                buf, recalculate, ..
            } => {
                let owned = std::mem::take(buf);
                let recalc = *recalculate;
                self.kind = Self::kind_from_owned_bytes(owned, recalc)?;
                Ok(())
            }
            _ => Err(WasmEngineError::Io(
                "WorkbookLoadSession is not in chunk-accumulation state".to_string(),
            )),
        }
    }

    fn kind_from_owned_bytes(
        bytes: Vec<u8>,
        recalculate: bool,
    ) -> Result<LoadSessionKind, WasmEngineError> {
        if bytes.is_empty() {
            return Err(WasmEngineError::EmptyInput);
        }
        let is_rswb = bytes.starts_with(&RSWB_MAGIC);
        let max_allowed = if is_rswb {
            MAX_RSWB_INPUT_BYTES
        } else {
            MAX_WASM_INPUT_BYTES
        };
        if bytes.len() > max_allowed {
            return Err(WasmEngineError::InputTooLarge {
                size: bytes.len(),
                max: max_allowed,
            });
        }
        if is_rswb {
            let total_bytes = (bytes.len() as u64).max(1);
            let mut dec = Box::new(RswbStreamDecoder::new());
            dec.push_chunk(&bytes)?;
            drop(bytes);
            return Ok(LoadSessionKind::RswbStreaming {
                decoder: Some(dec),
                received_bytes: total_bytes,
                expected_bytes: total_bytes,
                recalculate,
                chunks_finished: true,
            });
        }
        match detect_format_magic(&bytes) {
            SpreadsheetFileFormat::Xls => Err(WasmEngineError::LegacyXlsDetected),
            SpreadsheetFileFormat::Xlsx => {
                let opts = LoadOptions {
                    recalculate_on_load: recalculate,
                    ..LoadOptions::default()
                };
                let loader = XlsxStreamLoader::start(bytes, opts)?;
                Ok(LoadSessionKind::Xlsx {
                    loader: Some(Box::new(loader)),
                    recalculate,
                })
            }
            SpreadsheetFileFormat::Csv => Ok(LoadSessionKind::Csv {
                total_bytes: (bytes.len() as u64).max(1),
                bytes: Some(bytes),
            }),
        }
    }

    /// Pure-Rust native equivalent of [`Self::start`].
    pub fn start_native(bytes: &[u8], recalculate: bool) -> Result<Self, WasmEngineError> {
        if bytes.is_empty() {
            return Err(WasmEngineError::EmptyInput);
        }
        let is_rswb = bytes.starts_with(&RSWB_MAGIC);
        let max_allowed = if is_rswb {
            MAX_RSWB_INPUT_BYTES
        } else {
            MAX_WASM_INPUT_BYTES
        };
        if bytes.len() > max_allowed {
            return Err(WasmEngineError::InputTooLarge {
                size: bytes.len(),
                max: max_allowed,
            });
        }
        if is_rswb {
            let total_bytes = (bytes.len() as u64).max(1);
            let (wb, deferred, xf0_style) = decode_hydrated_xlsx_bundle(bytes)?;
            let engine =
                WorkbookEngine::finalize_loaded_xlsx_with_xf0(wb, deferred, recalculate, xf0_style)?;
            return Ok(Self {
                kind: LoadSessionKind::Ready {
                    engine: Some(Box::new(engine)),
                    total_bytes,
                },
            });
        }
        Ok(Self {
            kind: Self::kind_from_owned_bytes(bytes.to_vec(), recalculate)?,
        })
    }

    /// Pure-Rust native equivalent of [`Self::step`].
    pub fn step_native(&mut self, max_items: usize) -> Result<bool, WasmEngineError> {
        match &mut self.kind {
            LoadSessionKind::Accumulating { .. } => {
                self.finish_chunks_native()?;
                self.step_native(max_items)
            }
            LoadSessionKind::Ready { .. } => Ok(true),
            LoadSessionKind::RswbStreaming {
                decoder,
                received_bytes,
                recalculate,
                chunks_finished,
                ..
            } => {
                *chunks_finished = true;
                let total = (*received_bytes).max(1);
                let recalc = *recalculate;
                let Some(dec) = decoder.take() else {
                    return Err(WasmEngineError::Io(
                        "RSWB stream decoder already consumed".to_string(),
                    ));
                };
                let (wb, deferred, xf0_style) = dec.finish()?;
                let engine =
                    WorkbookEngine::finalize_loaded_xlsx_with_xf0(wb, deferred, recalc, xf0_style)?;
                self.kind = LoadSessionKind::Ready {
                    engine: Some(Box::new(engine)),
                    total_bytes: total,
                };
                Ok(true)
            }
            LoadSessionKind::Csv { bytes, total_bytes } => {
                let raw = bytes.take().unwrap_or_default();
                let total = *total_bytes;
                let engine = WorkbookEngine::load_csv_internal(&raw)?;
                drop(raw);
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
            LoadSessionKind::Accumulating {
                buf,
                expected_bytes,
                ..
            } => (
                (buf.len() as u64).min(*expected_bytes),
                *expected_bytes,
                XlsxLoadPhase::SharedStrings,
            ),
            LoadSessionKind::RswbStreaming {
                received_bytes,
                expected_bytes,
                chunks_finished,
                ..
            } => {
                let total = (*expected_bytes).max(*received_bytes).max(1);
                let phase = if *chunks_finished {
                    XlsxLoadPhase::Finalizing
                } else {
                    XlsxLoadPhase::Worksheets
                };
                ((*received_bytes).min(total), total, phase)
            }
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

fn parse_simple_a1_coord(cell_ref: &str) -> Option<(u32, u32)> {
    let trimmed = cell_ref.trim();
    if trimmed.is_empty() {
        return None;
    }
    let bytes = trimmed.as_bytes();
    let mut i = 0usize;
    if bytes.get(i) == Some(&b'$') {
        i += 1;
    }
    let col_start = i;
    let mut col_1based: u32 = 0;
    while let Some(&b) = bytes.get(i) {
        if b.is_ascii_alphabetic() {
            let digit = u32::from(b.to_ascii_uppercase() - b'A') + 1;
            col_1based = col_1based.checked_mul(26)?.checked_add(digit)?;
            i += 1;
        } else {
            break;
        }
    }
    if i == col_start || col_1based == 0 {
        return None;
    }
    if bytes.get(i) == Some(&b'$') {
        i += 1;
    }
    let row_str = trimmed.get(i..)?;
    if row_str.is_empty() || !row_str.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let row_1based: u32 = row_str.parse().ok()?;
    let row = row_1based.checked_sub(1)?;
    let col = col_1based.checked_sub(1)?;
    if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
        return None;
    }
    Some((row, col))
}

fn parse_a1_spill_ref_to_visual_rect(spill_ref: &str) -> Option<VisualRect> {
    if let Some((a, b)) = spill_ref.split_once(':') {
        let (r1, c1) = parse_simple_a1_coord(a)?;
        let (r2, c2) = parse_simple_a1_coord(b)?;
        Some(VisualRect::normalized(r1, c1, r2, c2))
    } else {
        let (r, c) = parse_simple_a1_coord(spill_ref)?;
        Some(VisualRect::normalized(r, c, r, c))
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

#[cfg(feature = "collab")]
fn ast_has_pending_tail_or_named_sheet(root: &ExprAst) -> bool {
    let mut stack = vec![root];
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::CellRef(cr) => {
                if matches!(cr.sheet, BoundSheet::Named(_))
                    || matches!(cr.row, BoundAxis::PendingTail(_))
                    || matches!(cr.col, BoundAxis::PendingTail(_))
                {
                    return true;
                }
            }
            ExprAst::RangeRef(rr) => {
                if matches!(rr.sheet, BoundSheet::Named(_))
                    || matches!(rr.r1, BoundAxis::PendingTail(_))
                    || matches!(rr.c1, BoundAxis::PendingTail(_))
                    || matches!(rr.r2, BoundAxis::PendingTail(_))
                    || matches!(rr.c2, BoundAxis::PendingTail(_))
                {
                    return true;
                }
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(c) = func {
                    stack.push(c);
                }
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
    false
}

#[cfg(feature = "collab")]
fn resolve_ast_target_sheet(wb: &Workbook, owner_sheet: SheetId, sheet: &BoundSheet) -> Option<SheetId> {
    match sheet {
        BoundSheet::Current => Some(owner_sheet),
        BoundSheet::Local(sid) => wb.sheet(*sid).map(|s| s.id),
        BoundSheet::Named(name) => wb.sheet_id_by_name(name),
        BoundSheet::External(_) => None,
    }
}

#[cfg(feature = "collab")]
fn normalize_ast_post_s0_p0_axes(
    wb_base: &Workbook,
    init_p0_axes: &HashMap<SheetId, (u64, u64)>,
    owner_sheet: SheetId,
    root: &mut ExprAst,
) {
    if init_p0_axes.is_empty() {
        return;
    }
    let mut stack = vec![root];
    while let Some(node) = stack.pop() {
        match node {
            ExprAst::CellRef(cr) => {
                if let Some(sid) = resolve_ast_target_sheet(wb_base, owner_sheet, &cr.sheet) {
                    if let (Some(st), Some(&(max_r, max_c))) =
                        (wb_base.sheet(sid), init_p0_axes.get(&sid))
                    {
                        if let BoundAxis::Live { id, absolute } = cr.row {
                            if id.peer_id() == BOOTSTRAP_PEER_ID && id.seq() > max_r {
                                let v_idx = st
                                    .rows
                                    .len()
                                    .saturating_add((id.seq() - max_r - 1) as u32);
                                cr.row = BoundAxis::bind_on_axis(
                                    Some(&st.rows),
                                    v_idx,
                                    absolute,
                                    EXCEL_MAX_ROWS,
                                );
                            }
                        }
                        if let BoundAxis::Live { id, absolute } = cr.col {
                            if id.peer_id() == BOOTSTRAP_PEER_ID && id.seq() > max_c {
                                let v_idx = st
                                    .cols
                                    .len()
                                    .saturating_add((id.seq() - max_c - 1) as u32);
                                cr.col = BoundAxis::bind_on_axis(
                                    Some(&st.cols),
                                    v_idx,
                                    absolute,
                                    EXCEL_MAX_COLS,
                                );
                            }
                        }
                    }
                }
            }
            ExprAst::RangeRef(rr) => {
                if let Some(sid) = resolve_ast_target_sheet(wb_base, owner_sheet, &rr.sheet) {
                    if let (Some(st), Some(&(max_r, max_c))) =
                        (wb_base.sheet(sid), init_p0_axes.get(&sid))
                    {
                        for r in [&mut rr.r1, &mut rr.r2] {
                            if let BoundAxis::Live { id, absolute } = *r {
                                if id.peer_id() == BOOTSTRAP_PEER_ID && id.seq() > max_r {
                                    let v_idx = st
                                        .rows
                                        .len()
                                        .saturating_add((id.seq() - max_r - 1) as u32);
                                    *r = BoundAxis::bind_on_axis(
                                        Some(&st.rows),
                                        v_idx,
                                        absolute,
                                        EXCEL_MAX_ROWS,
                                    );
                                }
                            }
                        }
                        for c in [&mut rr.c1, &mut rr.c2] {
                            if let BoundAxis::Live { id, absolute } = *c {
                                if id.peer_id() == BOOTSTRAP_PEER_ID && id.seq() > max_c {
                                    let v_idx = st
                                        .cols
                                        .len()
                                        .saturating_add((id.seq() - max_c - 1) as u32);
                                    *c = BoundAxis::bind_on_axis(
                                        Some(&st.cols),
                                        v_idx,
                                        absolute,
                                        EXCEL_MAX_COLS,
                                    );
                                }
                            }
                        }
                    }
                }
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            ExprAst::FuncCall { func, args } => {
                if let BuiltinOrLambda::Callee(c) = func {
                    stack.push(c);
                }
                for arg in args {
                    stack.push(arg);
                }
            }
            _ => {}
        }
    }
}
