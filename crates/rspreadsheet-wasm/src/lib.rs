//! `rspreadsheet-wasm` — Core WebAssembly facade (`WorkbookEngine`) uniting:
//! - `rspreadsheet-model`: `StableId` axes, `64`-row sparse chunks + `DenseNumericRow`, lossless `UnknownPartsStore`
//! - `rspreadsheet-locale`: pinned `vi-VN` / `en-US` `NumberCulture`, 1900/1904 dates, 15-digit IEEE 754 SSF formatting
//! - `rspreadsheet-calc`: incremental dirty-subgraph DAG, dynamic array spill (`#SPILL!`, `A1#`), and 303 Excel 365 functions
//! - `rspreadsheet-layout`: `O(log N)` Fenwick `ViewportSpatialIndex`, WCAG 4.5:1 `CellInkMap`, zero-copy Little-Endian `RSF1` v1 frames
//! - `rspreadsheet-xlsx`: pure-Rust OPC `.xlsx` reader/writer preserving Unknown Parts + `_xlfn.` + `XLDAPR` and SIMD RFC 4180 CSV
//! - `rspreadsheet-collab` (`collab` feature, enabled by default): 2D CRDT `CollabReplica`, per-peer transaction Undo/Redo, and `RSOP v1` delta sync.
//!
//! Legacy `.xls` (OLE2 BIFF8/BIFF5) is intentionally excluded from this core bundle so `calamine`
//! and `encoding_rs` never bloat initial startup; `load_bytes` detects OLE2 magic bytes and returns
//! `[WASM_LEGACY_XLS]` so `WasmBackendAdapter` lazy-loads `@rspreadsheet/wasm-xls` on demand.

#![forbid(unsafe_code)]
#![cfg_attr(target_arch = "wasm32", allow(clippy::incompatible_msrv))]

pub mod error;
pub mod formula_codec;
pub mod tsv;

use std::collections::{HashMap, HashSet};
#[cfg(feature = "collab")]
use std::sync::atomic::{AtomicU32, Ordering};

use rspreadsheet_calc::{
    CalcGraph, ExprAst, FormulaDialect, builtin_function_count, format_expr_ast,
};
#[cfg(feature = "collab")]
use rspreadsheet_collab::{
    BOOTSTRAP_PEER_ID, CellContent, CollabReplica, CrdtOp, CrdtValue, FracKey, Hlc, LocalMutation,
    OpId, OpPayload, StateVector, decode_compacted_state, encode_rsop_delta,
};
use rspreadsheet_layout::{
    CellInkMap, FrameEncoder, RenderFrameInput, SpillOverlayInput, ThemePalette,
    ViewportSpatialIndex,
};
use rspreadsheet_locale::{
    NumberCulture, builtin_num_fmt_code, format_excel_text, format_excel_value,
    round_15_significant, try_read_strict,
};
use rspreadsheet_model::{
    CellCoord, CellError, CellStyle, CellValue, ColId, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId,
    RowId, SheetId, SheetStore, SheetVisibility, VisualRect, Workbook,
};
#[cfg(feature = "collab")]
use rspreadsheet_xlsx::DeferredFormula;
use rspreadsheet_xlsx::{
    FormulaExport, FormulaExportSource, LoadOptions, SpreadsheetFileFormat, detect_format_magic,
    read_csv_streaming, read_xlsx_bytes, write_csv_bytes, write_xlsx_bytes,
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

struct CalcFormulaExportAdapter<'a> {
    wb: &'a Workbook,
    calc: &'a CalcGraph,
}

impl FormulaExportSource for CalcFormulaExportAdapter<'_> {
    fn formula_for_cell(&self, _coord: CellCoord, formula_id: FormulaId) -> Option<FormulaExport> {
        let exp = self.calc.formula_export(self.wb, formula_id)?;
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
    formulas: Vec<(CellCoord, String)>,
}

#[cfg(not(feature = "collab"))]
#[derive(Default)]
struct FallbackUndoStack {
    undo_stack: Vec<FallbackSnapshot>,
    redo_stack: Vec<FallbackSnapshot>,
}

#[cfg(not(feature = "collab"))]
impl FallbackUndoStack {
    const MAX_DEPTH: usize = 128;

    fn record(&mut self, snap: FallbackSnapshot) {
        if self.undo_stack.len() >= Self::MAX_DEPTH {
            self.undo_stack.remove(0);
        }
        self.undo_stack.push(snap);
        self.redo_stack.clear();
    }
}

#[derive(Clone, Debug)]
enum ClassifiedCellInput {
    Empty,
    Formula(String),
    Number {
        value: f64,
        auto_percent_fmt_id: Option<u16>,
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
fn culture_for_locale_id(locale_id: &str) -> NumberCulture {
    if is_vi_locale_id(locale_id) {
        NumberCulture::VI_VN_PINNED
    } else {
        NumberCulture::EN_US
    }
}

#[inline]
fn default_first_sheet_name(locale_id: &str) -> &'static str {
    if is_vi_locale_id(locale_id) {
        "Trang tính 1"
    } else {
        "Sheet1"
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

fn try_parse_culture_number(input: &str, culture: &NumberCulture) -> Option<(f64, Option<u16>)> {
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

    let auto_percent_fmt_id = if is_percent {
        let has_decimal = core.contains(culture.decimal_sep) || core.contains('.');
        Some(if has_decimal { 10 } else { 9 })
    } else {
        None
    };

    Some((value, auto_percent_fmt_id))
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

    if let Some((value, auto_percent_fmt_id)) = try_parse_culture_number(input, culture) {
        return ClassifiedCellInput::Number {
            value,
            auto_percent_fmt_id,
        };
    }

    ClassifiedCellInput::Text {
        text: input.to_string(),
        force_text_format: false,
    }
}

/// Core WebAssembly spreadsheet engine (`docs/ENGINE_DECISION.md` §4.3(8)).
#[wasm_bindgen]
pub struct WorkbookEngine {
    wb: Workbook,
    calc: CalcGraph,
    encoder: FrameEncoder,
    spatials: Vec<ViewportSpatialIndex>,
    ink_map: CellInkMap,
    theme: ThemeState,
    culture: NumberCulture,
    locale_id: String,
    /// Tracks active `StableId`-anchored formula bindings per live formula cell so
    /// ASTs survive row/column insertions & deletions across CRDT peers and `undo`/`redo`.
    bound_formulas: HashMap<CellCoord, BoundFormulaRecord>,
    /// Remembers shifted live formula strings right before an external non-`StableId` formula cell
    /// is overwritten by a constant so undoing the overwrite restores the post-shift formula.
    retired_formula_remap: HashMap<(CellCoord, String), String>,
    /// Cached non-anchor dynamic-array spill cells loaded from OpenXML `<f t="array" ref="...">`
    /// when `recalculate == false`; cleared automatically right before the first recalculation pass
    /// so Excel's own cached spill values never false-trigger `#SPILL!`.
    pending_loaded_spill_ghosts: HashSet<CellCoord>,
    #[cfg(feature = "collab")]
    has_axis_tombstones: bool,
    #[cfg(feature = "collab")]
    collab: CollabReplica,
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

        #[cfg(feature = "collab")]
        let mut collab = CollabReplica::new(alloc_distinct_peer_id());
        #[cfg(feature = "collab")]
        collab.bootstrap_from_workbook(&wb, 0);

        Self {
            wb,
            calc,
            encoder,
            spatials,
            ink_map,
            theme,
            culture,
            locale_id: normalized_locale,
            bound_formulas: HashMap::new(),
            retired_formula_remap: HashMap::new(),
            pending_loaded_spill_ghosts: HashSet::new(),
            #[cfg(feature = "collab")]
            has_axis_tombstones: false,
            #[cfg(feature = "collab")]
            collab,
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
            #[cfg(feature = "collab")]
            if self
                .ensure_edit_grid_past_tombstones(sheet_id, at_row, col_len, now_u64)
                .is_err()
            {
                return;
            }
            #[cfg(not(feature = "collab"))]
            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                if store.ensure_grid_size(at_row, col_len).is_err() {
                    return;
                }
            }
        }

        #[cfg(feature = "collab")]
        {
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
            if res.is_err() {
                self.reconcile_formulas_if_rematerialized();
                return;
            }
            self.has_axis_tombstones = true;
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
                let r = store.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
                let c = store.cols.len().max(MIN_VIEWPORT_GRID_COLS);
                let _ = store.ensure_grid_size(r, c);
            }
            self.fallback_undo.record(snap);
            self.resync_formulas_and_recalc(&[]);
        }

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
            #[cfg(feature = "collab")]
            if self
                .ensure_edit_grid_past_tombstones(sheet_id, row_len, at_col, now_u64)
                .is_err()
            {
                return;
            }
            #[cfg(not(feature = "collab"))]
            if let Some(store) = self.wb.sheet_mut(sheet_id) {
                if store.ensure_grid_size(row_len, at_col).is_err() {
                    return;
                }
            }
        }

        #[cfg(feature = "collab")]
        {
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
            if res.is_err() {
                self.reconcile_formulas_if_rematerialized();
                return;
            }
            self.has_axis_tombstones = true;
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
                let r = store.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
                let c = store.cols.len().max(MIN_VIEWPORT_GRID_COLS);
                let _ = store.ensure_grid_size(r, c);
            }
            self.fallback_undo.record(snap);
            self.resync_formulas_and_recalc(&[]);
        }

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
        let spatial = &self.spatials[idx];

        let mut input =
            RenderFrameInput::new(&self.wb, sheet_id, spatial, scroll_x, scroll_y, vw, vh);
        input.culture = &self.culture;
        input.dpr = if dpr.is_finite() && dpr > 0.0 { dpr } else { 1.0 };
        input.dark_mode_override = Some(self.theme.dark_mode);
        input.spills = &spill_overlays;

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
            if !self.collab.undo_manager().can_undo() {
                return false;
            }
            let now_u64 = sanitize_now_ms(now_ms);
            let oplog_before = self.collab.oplog_len();
            let dirty = self.collab.undo(&mut self.wb, now_u64);
            let changed = self.collab.oplog_len() > oplog_before || !dirty.is_empty();
            if changed {
                self.has_axis_tombstones = true;
                self.reconcile_formulas_from_collab(&dirty);
                self.rebuild_all_spatials();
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
            if !self.collab.undo_manager().can_redo() {
                return false;
            }
            let now_u64 = sanitize_now_ms(now_ms);
            let oplog_before = self.collab.oplog_len();
            let dirty = self.collab.redo(&mut self.wb, now_u64);
            let changed = self.collab.oplog_len() > oplog_before || !dirty.is_empty();
            if changed {
                self.has_axis_tombstones = true;
                self.reconcile_formulas_from_collab(&dirty);
                self.rebuild_all_spatials();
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
            self.collab.begin_transaction();
            let added = self.collab.try_apply_local_mutation(
                &mut self.wb,
                LocalMutation::AddSheet {
                    name: resolved_name.clone(),
                },
                0,
            );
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

        self.rebuild_all_spatials();
        true
    }

    /// Encodes this replica's causal `StateVector` (`RSSV v1` compact binary format).
    #[cfg(feature = "collab")]
    #[must_use]
    pub fn collab_state_vector(&self) -> Vec<u8> {
        self.collab.encode_state_vector()
    }

    /// Exports all CRDT operations unseen by `remote_sv` as an `RSOP v1` binary delta.
    #[cfg(feature = "collab")]
    pub fn collab_export_delta(&self, remote_sv: &[u8]) -> Result<Vec<u8>, JsValue> {
        self.collab_export_delta_native(remote_sv)
            .map_err(|err| JsValue::from_str(&err.to_string()))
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
        if safe_id == self.collab.peer_id() {
            return;
        }
        let snap = self.collab.export_compacted_snapshot(&self.wb);
        let mut next_replica = CollabReplica::new(safe_id);
        if next_replica
            .import_compacted_snapshot(&mut self.wb, &snap)
            .is_ok()
        {
            self.collab = next_replica;
            self.has_axis_tombstones = true;
            self.reconcile_formulas_from_collab(&[]);
            self.rebuild_all_spatials();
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
        let cell_view = sheet_store.get_cell(rid, cid);
        let style = self.wb.styles.get(cell_view.style);
        let extra = if cell_view.has_extra {
            sheet_store.get_extra(rid, cid)
        } else {
            None
        };

        let fmt_opt = style
            .num_fmt_code
            .as_deref()
            .filter(|s| !s.trim().is_empty())
            .or_else(|| builtin_num_fmt_code(style.num_fmt_id));

        match cell_view.value {
            CellValue::Empty => {
                if let Some(runs) = extra.and_then(|e| e.rich_text.as_deref()) {
                    let mut out = String::new();
                    for run in runs {
                        out.push_str(&run.text);
                    }
                    out
                } else {
                    String::new()
                }
            }
            CellValue::Bool(b) => (if b { "TRUE" } else { "FALSE" }).to_string(),
            CellValue::Error(err) => err.as_str().to_string(),
            CellValue::Text(sid) => {
                let raw = self.wb.strings.get(sid);
                if let Some(code) = fmt_opt {
                    let trimmed = code.trim();
                    if !trimmed.is_empty()
                        && !trimmed.eq_ignore_ascii_case("General")
                        && trimmed != "@"
                    {
                        return format_excel_text(raw, code).text;
                    }
                }
                raw.to_string()
            }
            CellValue::Number(n) => {
                let code = fmt_opt.unwrap_or("General");
                format_excel_value(n, code, &self.culture, self.wb.date_system_1904).text
            }
        }
    }

    /// Returns the localized formula string (with leading `'='`) bound to `(sheet, row, col)`,
    /// or `None` if the cell is not a formula anchor.
    #[must_use]
    pub fn get_cell_formula(&self, sheet: u16, row: u32, col: u32) -> Option<String> {
        let sheet_store = self.wb.sheets.get(sheet as usize)?;
        let (rid, cid) = sheet_store.cell_ids_at(row, col)?;
        let fid = sheet_store.get_formula(rid, cid)?;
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
        self.flush_pending_loaded_spill_ghosts(None);
        let report = self.calc.recalculate_all(&mut self.wb);
        #[cfg(not(feature = "collab"))]
        let _ = self.upgrade_bound_formulas_pending_tails();
        self.sync_spatials_if_dimensions_grew();
        report.evaluated_count.min(u32::MAX as usize) as u32
    }

    /// Total number of built-in Excel & Excel 365 functions supported by `rspreadsheet-calc` (`303`).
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
            csv_delimiter_override: None,
            preserve_leading_zeros_in_csv: true,
            max_uncompressed_bytes: MAX_WASM_INPUT_BYTES,
        };
        let (mut wb, deferred_formulas) = read_xlsx_bytes(bytes, &opts)?;
        for sheet in &mut wb.sheets {
            let r = sheet.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
            let c = sheet.cols.len().max(MIN_VIEWPORT_GRID_COLS);
            let _ = sheet.ensure_grid_size(r, c);
        }

        let locale_id = "vi-VN".to_string();
        let culture = NumberCulture::VI_VN_PINNED;
        let mut calc = CalcGraph::with_culture(culture);
        let mut bound_formulas = HashMap::with_capacity(deferred_formulas.len());
        let mut formula_seeds = Vec::with_capacity(deferred_formulas.len());
        let formula_coord_set: HashSet<CellCoord> =
            deferred_formulas.iter().map(|df| df.coord).collect();

        // Collect non-anchor cells inside OpenXML `<f t="array" ref="...">` spill rectangles:
        // Excel writes cached `<v>` values into spilled cells, which must not be treated as
        // user-entered constants in CRDT state or obstruct recalculation with false `#SPILL!`.
        let mut loaded_spill_ghosts: HashSet<CellCoord> = HashSet::new();
        for df in &deferred_formulas {
            if let Some(rect) = df.array_ref {
                if !rect.is_single_cell() {
                    if let Some(sheet) = wb.sheet(df.coord.sheet) {
                        for vr in rect.top_row..=rect.bottom_row {
                            for vc in rect.left_col..=rect.right_col {
                                if let Some((rid, cid)) = sheet.cell_ids_at(vr, vc) {
                                    let c = CellCoord::new(df.coord.sheet, rid, cid);
                                    if c != df.coord && !formula_coord_set.contains(&c) {
                                        loaded_spill_ghosts.insert(c);
                                    }
                                }
                            }
                        }
                    }
                }
            }
        }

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
                    },
                );
                formula_seeds.push(cell_tuple);
            }
        }

        // Temporarily extract cached non-anchor spill values from `wb` so CRDT bootstrap never
        // treats Excel's cached `<v>` spill ghosts as user-entered constants (0 `Workbook::clone`!).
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
        let collab =
            Self::bootstrap_collab_with_formulas(&mut wb, &deferred_formulas, &bound_formulas)?;

        // Re-attach `FormulaId`s (in case `import_remote_delta` rematerialized `wb`) and either
        // recalculate immediately or restore cached `<v>` spill ghosts for zero-recalc first paint.
        for (&coord, rec) in &bound_formulas {
            if let Some(sheet) = wb.sheet_mut(coord.sheet) {
                sheet.set_formula(coord.row, coord.col, Some(rec.fid));
            }
        }
        for sheet in &mut wb.sheets {
            let r = sheet.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
            let c = sheet.cols.len().max(MIN_VIEWPORT_GRID_COLS);
            let _ = sheet.ensure_grid_size(r, c);
        }

        let pending_loaded_spill_ghosts = if recalculate && !formula_seeds.is_empty() {
            let _ = calc.recalculate_dirty(&mut wb, &formula_seeds);
            HashSet::new()
        } else {
            for (g, val) in saved_ghost_values {
                if let Some(sheet) = wb.sheet_mut(g.sheet) {
                    sheet.set_value(g.row, g.col, val);
                }
            }
            loaded_spill_ghosts
        };

        let theme = ThemeState::default();
        let palette = theme.to_palette();
        let ink_map = CellInkMap::from_palette(&palette);
        let encoder = FrameEncoder::with_palette(palette);
        let spatials = wb.sheets.iter().map(ViewportSpatialIndex::from_sheet).collect();

        Ok(Self {
            wb,
            calc,
            encoder,
            spatials,
            ink_map,
            theme,
            culture,
            locale_id,
            bound_formulas,
            retired_formula_remap: HashMap::new(),
            pending_loaded_spill_ghosts,
            #[cfg(feature = "collab")]
            has_axis_tombstones: false,
            #[cfg(feature = "collab")]
            collab,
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
        let mut collab = CollabReplica::new(alloc_distinct_peer_id());
        #[cfg(feature = "collab")]
        collab.bootstrap_from_workbook(&wb, 0);

        let theme = ThemeState::default();
        let palette = theme.to_palette();
        let ink_map = CellInkMap::from_palette(&palette);
        let encoder = FrameEncoder::with_palette(palette);
        let spatials = wb.sheets.iter().map(ViewportSpatialIndex::from_sheet).collect();

        Ok(Self {
            wb,
            calc,
            encoder,
            spatials,
            ink_map,
            theme,
            culture,
            locale_id,
            bound_formulas: HashMap::new(),
            retired_formula_remap: HashMap::new(),
            pending_loaded_spill_ghosts: HashSet::new(),
            #[cfg(feature = "collab")]
            has_axis_tombstones: false,
            #[cfg(feature = "collab")]
            collab,
            #[cfg(not(feature = "collab"))]
            fallback_undo: FallbackUndoStack::default(),
        })
    }

    #[cfg(feature = "collab")]
    fn bootstrap_collab_with_formulas(
        wb: &mut Workbook,
        deferred_formulas: &[DeferredFormula],
        bound_formulas: &HashMap<CellCoord, BoundFormulaRecord>,
    ) -> Result<CollabReplica, WasmEngineError> {
        let mut collab = CollabReplica::new(alloc_distinct_peer_id());
        collab.bootstrap_from_workbook(wb, 0);

        if !deferred_formulas.is_empty() {
            // Deterministically seed formula strings in O(N) under `BOOTSTRAP_PEER_ID = 0` at
            // `Hlc::new(1, 1, BOOTSTRAP_PEER_ID)` (> `Hlc::BOOTSTRAP`) with 0 `Workbook::clone()`
            // and 0 local `PeerUndoManager` entries!
            let sv = StateVector::decode(&collab.encode_state_vector())?;
            let mut boot_seq = sv.max_seq_for_peer(BOOTSTRAP_PEER_ID);
            let seed_hlc = Hlc::new(1, 1, BOOTSTRAP_PEER_ID);
            let mut seed_ops = Vec::with_capacity(deferred_formulas.len());

            for df in deferred_formulas {
                let Some(rec) = bound_formulas.get(&df.coord) else {
                    continue;
                };
                let cached_val = wb
                    .sheet(df.coord.sheet)
                    .map(|s| s.get_value(df.coord.row, df.coord.col))
                    .unwrap_or(CellValue::Empty);
                let crdt_val = CrdtValue::from_model(&cached_val, wb);
                boot_seq = boot_seq.saturating_add(1);
                seed_ops.push(CrdtOp {
                    id: OpId::new(BOOTSTRAP_PEER_ID, boot_seq),
                    hlc: seed_hlc,
                    payload: OpPayload::SetCellContent {
                        coord: df.coord,
                        content: CellContent {
                            value: crdt_val,
                            formula: Some(rec.collab_src.clone()),
                        },
                    },
                });
            }

            if !seed_ops.is_empty() {
                let formula_seed_delta = encode_rsop_delta(&seed_ops);
                let _ = collab.import_remote_delta(wb, &formula_seed_delta, 1)?;
            }
        }

        Ok(collab)
    }

    /// Pure-Rust native equivalent of [`Self::save_xlsx`].
    pub fn save_xlsx_native(&self) -> Result<Vec<u8>, WasmEngineError> {
        let adapter = CalcFormulaExportAdapter {
            wb: &self.wb,
            calc: &self.calc,
        };
        let bytes = write_xlsx_bytes(&self.wb, &adapter)?;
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

        #[cfg(feature = "collab")]
        self.ensure_edit_grid_past_tombstones(sheet_id, row + 1, col + 1, now_u64)?;

        #[cfg(not(feature = "collab"))]
        let pre_snap = self.capture_fallback_snapshot();

        #[cfg(feature = "collab")]
        self.collab.begin_transaction();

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

        self.update_calc_clock(now_ms);
        let now_u64 = sanitize_now_ms(now_ms);

        #[cfg(feature = "collab")]
        {
            let max_width = rows.iter().map(Vec::len).max().unwrap_or(0);
            if max_width > 0 {
                let end_r = start_row
                    .saturating_add((rows.len() as u32).saturating_sub(1))
                    .min(EXCEL_MAX_ROWS - 1);
                let end_c = start_col
                    .saturating_add((max_width as u32).saturating_sub(1))
                    .min(EXCEL_MAX_COLS - 1);
                self.ensure_edit_grid_past_tombstones(sheet_id, end_r + 1, end_c + 1, now_u64)?;
            }
        }

        #[cfg(not(feature = "collab"))]
        let pre_snap = self.capture_fallback_snapshot();

        let mut dirty_seeds: Vec<(SheetId, RowId, ColId)> = Vec::new();

        #[cfg(feature = "collab")]
        self.collab.begin_transaction();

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

        #[cfg(feature = "collab")]
        self.collab.commit_transaction();

        if let Err(err) = batch_res {
            #[cfg(feature = "collab")]
            self.reconcile_formulas_if_rematerialized();
            self.sync_spatials_if_dimensions_grew();
            return Err(err);
        }

        #[cfg(not(feature = "collab"))]
        if !dirty_seeds.is_empty() {
            self.fallback_undo.record(pre_snap);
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

        #[cfg(feature = "collab")]
        {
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
        Ok(())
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
        let delta = self.collab.export_delta_since(remote_sv)?;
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
        self.update_calc_clock(now_ms);
        let now_u64 = sanitize_now_ms(now_ms);
        let oplog_before = self.collab.oplog_len();
        let dirty = self
            .collab
            .import_remote_delta(&mut self.wb, delta, now_u64)?;
        let applied_ops = self.collab.oplog_len().saturating_sub(oplog_before);
        if applied_ops > 0 || !dirty.is_empty() {
            self.has_axis_tombstones = true;
            self.reconcile_formulas_from_collab(&dirty);
            self.rebuild_all_spatials();
        }
        Ok(dirty.len().max(applied_ops).min(u32::MAX as usize) as u32)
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
        let cur_style = self.wb.styles.get(cur_style_id).clone();
        let is_text_cell = is_explicit_text_style(&cur_style);

        let classified = classify_user_input(
            input,
            &self.culture,
            is_text_cell,
            fallback_bad_formula_to_text,
        );

        match classified {
            ClassifiedCellInput::Formula(raw_formula) => {
                match self.bind_formula_with_locale_fallback(coord, &raw_formula, true) {
                    Ok(rec) => {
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
                            self.collab.try_apply_local_mutation(
                                &mut self.wb,
                                LocalMutation::SetCell {
                                    sheet: sheet_id,
                                    row: rid,
                                    col: cid,
                                    value: CrdtValue::Empty,
                                    formula: Some(collab_src),
                                },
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
                auto_percent_fmt_id,
            } => {
                self.retire_formula_if_present(coord);
                let style_override = if let Some(fmt_id) = auto_percent_fmt_id {
                    if cur_style.num_fmt_id == 0 && cur_style.num_fmt_code.is_none() {
                        let mut next = cur_style;
                        next.num_fmt_id = fmt_id;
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

    fn retire_formula_if_present(&mut self, coord: CellCoord) {
        if let Some(rec) = self.bound_formulas.remove(&coord) {
            if !is_encoded_crdt_formula(&rec.collab_src) {
                if let Some(live_canonical) =
                    Self::canonical_formula_from_calc(&self.calc, &self.wb, coord.sheet, rec.fid)
                {
                    if live_canonical != rec.collab_src {
                        self.retired_formula_remap
                            .insert((coord, rec.collab_src), live_canonical);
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
        // Clear any un-evaluated cached `.xlsx` spill ghosts except cells explicitly edited just now.
        let edited: HashSet<CellCoord> = dirty_seeds
            .iter()
            .map(|&(s, r, c)| CellCoord::new(s, r, c))
            .collect();
        self.flush_pending_loaded_spill_ghosts(Some(&edited));

        if self.bound_formulas.is_empty() {
            #[cfg(feature = "collab")]
            sync_wb_axis_watermarks_with_collab(&mut self.wb, &self.collab);
            let _ = self.calc.recalculate_dirty(&mut self.wb, dirty_seeds);
            return;
        }

        let mut orphaned = Vec::new();
        let mut rematerialized = false;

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

        for coord in orphaned {
            self.bound_formulas.remove(&coord);
            self.calc
                .remove_formula(&mut self.wb, (coord.sheet, coord.row, coord.col));
        }

        if rematerialized {
            #[cfg(feature = "collab")]
            sync_wb_axis_watermarks_with_collab(&mut self.wb, &self.collab);
            for sheet in &mut self.wb.sheets {
                let r = sheet.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
                let c = sheet.cols.len().max(MIN_VIEWPORT_GRID_COLS);
                let _ = sheet.ensure_grid_size(r, c);
            }
            #[cfg(not(feature = "collab"))]
            let _ = self.upgrade_bound_formulas_pending_tails();
            self.reproject_all_live_formulas();
            for (&coord, rec) in &self.bound_formulas {
                if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                    store.set_formula(coord.row, coord.col, Some(rec.fid));
                }
            }
            let _ = self.calc.recalculate_all(&mut self.wb);
            #[cfg(not(feature = "collab"))]
            let _ = self.upgrade_bound_formulas_pending_tails();
        } else {
            #[cfg(not(feature = "collab"))]
            let _ = self.upgrade_bound_formulas_pending_tails();
            let _ = self.calc.recalculate_dirty(&mut self.wb, dirty_seeds);
            #[cfg(not(feature = "collab"))]
            let _ = self.upgrade_bound_formulas_pending_tails();
        }
    }

    /// Synchronizes `CalcGraph` after `CollabReplica::undo`, `redo`, `import_remote_delta`, or
    /// structural sheet/row/column mutations.
    #[cfg(feature = "collab")]
    fn reconcile_formulas_from_collab(&mut self, dirty: &[CellCoord]) {
        // 1. Prune formulas on any sheet/row/col tombstoned by this transition.
        self.pending_loaded_spill_ghosts.clear();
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

        // 2. Advance `peer_id == 0` sequence watermarks past any tombstoned CRDT axes, then ensure
        //    minimum viewport grid dimensions on every live sheet prior to binding/projecting.
        sync_wb_axis_watermarks_with_collab(&mut self.wb, &self.collab);
        for sheet in &mut self.wb.sheets {
            let r = sheet.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
            let c = sheet.cols.len().max(MIN_VIEWPORT_GRID_COLS);
            let _ = sheet.ensure_grid_size(r, c);
        }

        // 3. Reconcile formula bindings on dirty cells purely from CRDT `collab_src` (decoding
        //    `\x1fRSF1:...` StableId ASTs or falling back to A1 parsing for external peers).
        for &coord in dirty {
            let is_live = self.wb.sheet(coord.sheet).is_some_and(|s| {
                s.rows.contains(coord.row) && s.cols.contains(coord.col)
            });
            if !is_live {
                continue;
            }

            let collab_formula = self.collab.cell_formula(coord).map(str::to_string);
            match collab_formula {
                None => {
                    self.retire_formula_if_present(coord);
                }
                Some(collab_owned) => {
                    let unchanged = self
                        .bound_formulas
                        .get(&coord)
                        .is_some_and(|rec| rec.collab_src == collab_owned);
                    if !unchanged {
                        self.retire_formula_if_present(coord);
                        if is_encoded_crdt_formula(&collab_owned) {
                            if let Some(anchored_ast) = decode_anchored_formula(&collab_owned) {
                                let projected_a1 = CollabProjectionCtx::new(
                                    &self.wb,
                                    Some(&self.collab),
                                )
                                .project(coord.sheet, &anchored_ast);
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
                                        },
                                    );
                                }
                            }
                        } else {
                            let effective_src = self
                                .retired_formula_remap
                                .remove(&(coord, collab_owned.clone()))
                                .unwrap_or_else(|| collab_owned.clone());
                            if let Ok(mut rec) = self.bind_formula_with_locale_fallback(
                                coord,
                                &effective_src,
                                false,
                            ) {
                                rec.collab_src = collab_owned;
                                self.bound_formulas.insert(coord, rec);
                            }
                        }
                    }
                }
            }
        }

        // 4. Pure CRDT projection of all live formulas against `(self.wb, self.collab)` (restoring
        //    shrunk/deleted ranges on `undo()` and shifting/shrinking identically across all peers),
        //    re-attaching `FormulaId`s, and running topological DAG recalculation.
        self.reproject_all_live_formulas();
        for (&coord, rec) in &self.bound_formulas {
            if let Some(store) = self.wb.sheet_mut(coord.sheet) {
                store.set_formula(coord.row, coord.col, Some(rec.fid));
            }
        }
        let _ = self.calc.recalculate_all(&mut self.wb);
    }

    fn flush_pending_loaded_spill_ghosts(&mut self, preserve_edited: Option<&HashSet<CellCoord>>) {
        if self.pending_loaded_spill_ghosts.is_empty() {
            return;
        }
        let ghosts: Vec<CellCoord> = self.pending_loaded_spill_ghosts.drain().collect();
        for g in ghosts {
            if preserve_edited.is_some_and(|set| set.contains(&g)) {
                continue;
            }
            if let Some(sheet) = self.wb.sheet_mut(g.sheet) {
                if sheet.get_formula(g.row, g.col).is_none() {
                    sheet.set_value(g.row, g.col, CellValue::Empty);
                }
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
    }

    fn collect_sheet_spill_overlays(&self, sheet_id: SheetId) -> Vec<SpillOverlayInput> {
        let mut out = Vec::new();
        let Some(store) = self.wb.sheet(sheet_id) else {
            return out;
        };

        for &coord in self.bound_formulas.keys() {
            if coord.sheet != sheet_id {
                continue;
            }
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
        if now_ms.is_finite() && now_ms > 0.0 {
            self.calc.set_clock_unix_ms(now_ms);
        }
    }

    fn generate_unique_sheet_name(&self) -> String {
        let vi = is_vi_locale_id(&self.locale_id);
        let mut idx = (self.wb.sheets.len() as u32).saturating_add(1);
        loop {
            let candidate = if vi {
                format!("Trang tính {idx}")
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
        if self.spatials.len() != self.wb.sheets.len() {
            self.rebuild_all_spatials();
            return;
        }
        if let (Some(spatial), Some(sheet)) = (
            self.spatials.get_mut(sheet_idx),
            self.wb.sheets.get(sheet_idx),
        ) {
            spatial.rebuild_from_sheet(sheet);
        }
    }

    fn rebuild_all_spatials(&mut self) {
        self.spatials.clear();
        self.spatials.reserve(self.wb.sheets.len());
        for sheet in &self.wb.sheets {
            self.spatials.push(ViewportSpatialIndex::from_sheet(sheet));
        }
    }

    fn ensure_spatials_synced(&mut self) {
        if self.spatials.len() != self.wb.sheets.len() {
            self.rebuild_all_spatials();
            return;
        }
        for (spatial, sheet) in self.spatials.iter_mut().zip(self.wb.sheets.iter()) {
            if spatial.row_count() != sheet.rows.len()
                || spatial.col_count() != sheet.cols.len()
                || spatial.frozen_rows() != sheet.frozen_rows.min(sheet.rows.len())
                || spatial.frozen_cols() != sheet.frozen_cols.min(sheet.cols.len())
            {
                spatial.rebuild_from_sheet(sheet);
            }
        }
    }

    fn sync_spatials_if_dimensions_grew(&mut self) {
        self.ensure_spatials_synced();
    }

    /// Ensures that any newly materialized tail `peer_id == 0` rows/columns on `sheet_id` receive
    /// `FracKey`s strictly greater than all existing live AND tombstoned axes on `sheet_id`, so
    /// subsequent `undo()` of a tail `delete_rows` / `delete_cols` restores the deleted span cleanly
    /// without interleaving post-deletion tail rows/columns inside revived coordinates.
    #[cfg(feature = "collab")]
    fn ensure_edit_grid_past_tombstones(
        &mut self,
        sheet_id: SheetId,
        min_rows: u32,
        min_cols: u32,
        now_u64: u64,
    ) -> Result<(), WasmEngineError> {
        if !self.has_axis_tombstones {
            return Ok(());
        }
        let (need_r_expand, need_c_expand) = match self.wb.sheet(sheet_id) {
            Some(st) => (min_rows > st.rows.len(), min_cols > st.cols.len()),
            None => return Ok(()),
        };
        if !need_r_expand && !need_c_expand {
            return Ok(());
        }
        if let Some(store) = self.wb.sheet_mut(sheet_id) {
            let r = store.rows.len().max(min_rows);
            let c = store.cols.len().max(min_cols);
            store.ensure_grid_size(r, c)?;
        }
        let (unreg_rows, last_live_r_fk, unreg_cols, last_live_c_fk) = {
            let Some(store) = self.wb.sheet(sheet_id) else {
                return Ok(());
            };
            let r_slice = store.rows.as_slice();
            let reg_r_len = r_slice
                .partition_point(|&rid| self.collab.row_frackey(sheet_id, rid).is_some());
            let last_r_fk = if reg_r_len > 0 {
                self.collab
                    .row_frackey(sheet_id, r_slice[reg_r_len - 1])
                    .cloned()
            } else {
                None
            };
            let unreg_r: Vec<(RowId, rspreadsheet_model::AxisMetric)> = r_slice[reg_r_len..]
                .iter()
                .map(|&rid| (rid, store.rows.metric_of(rid)))
                .collect();

            let c_slice = store.cols.as_slice();
            let reg_c_len = c_slice
                .partition_point(|&cid| self.collab.col_frackey(sheet_id, cid).is_some());
            let last_c_fk = if reg_c_len > 0 {
                self.collab
                    .col_frackey(sheet_id, c_slice[reg_c_len - 1])
                    .cloned()
            } else {
                None
            };
            let unreg_c: Vec<(ColId, rspreadsheet_model::AxisMetric)> = c_slice[reg_c_len..]
                .iter()
                .map(|&cid| (cid, store.cols.metric_of(cid)))
                .collect();
            (unreg_r, last_r_fk, unreg_c, last_c_fk)
        };
        if unreg_rows.is_empty() && unreg_cols.is_empty() {
            return Ok(());
        }

        let snap_bytes = self.collab.export_compacted_snapshot(&self.wb);
        let Ok(snap) = decode_compacted_state(&snap_bytes) else {
            return Ok(());
        };
        let Some(sc) = snap.sheets.get(&sheet_id) else {
            return Ok(());
        };

        let max_all_r_fk = sc.rows.values().map(|e| &e.pos.value).max();
        let need_custom_r = !unreg_rows.is_empty() && max_all_r_fk > last_live_r_fk.as_ref();

        let max_all_c_fk = sc.cols.values().map(|e| &e.pos.value).max();
        let need_custom_c = !unreg_cols.is_empty() && max_all_c_fk > last_live_c_fk.as_ref();

        if !need_custom_r && !need_custom_c {
            return Ok(());
        }

        let peer_id = self.collab.peer_id();
        let sv = StateVector::decode(&self.collab.encode_state_vector())?;
        let mut next_seq = sv.max_seq_for_peer(peer_id);
        let mut hlc = self.collab.current_hlc();
        let mut ops = Vec::with_capacity(
            (if need_custom_r { unreg_rows.len() } else { 0 })
                + (if need_custom_c { unreg_cols.len() } else { 0 }),
        );

        if need_custom_r {
            let keys = FracKey::try_between_n(max_all_r_fk, None, unreg_rows.len())?;
            for ((rid, metric), pos) in unreg_rows.into_iter().zip(keys) {
                let op_hlc = hlc.try_tick(now_u64)?;
                next_seq = next_seq.saturating_add(1);
                ops.push(CrdtOp {
                    id: OpId::new(peer_id, next_seq),
                    hlc: op_hlc,
                    payload: OpPayload::UpsertRow {
                        sheet: sheet_id,
                        row: rid,
                        pos,
                        metric,
                    },
                });
            }
        }

        if need_custom_c {
            let keys = FracKey::try_between_n(max_all_c_fk, None, unreg_cols.len())?;
            for ((cid, metric), pos) in unreg_cols.into_iter().zip(keys) {
                let op_hlc = hlc.try_tick(now_u64)?;
                next_seq = next_seq.saturating_add(1);
                ops.push(CrdtOp {
                    id: OpId::new(peer_id, next_seq),
                    hlc: op_hlc,
                    payload: OpPayload::UpsertCol {
                        sheet: sheet_id,
                        col: cid,
                        pos,
                        metric,
                    },
                });
            }
        }

        if !ops.is_empty() {
            self.flush_pending_loaded_spill_ghosts(None);
            let delta = encode_rsop_delta(&ops);
            let _ = self
                .collab
                .import_remote_delta(&mut self.wb, &delta, hlc.wall_ms())?;
            self.reconcile_formulas_from_collab(&[]);
            self.rebuild_all_spatials();
        }
        Ok(())
    }

    #[cfg(feature = "collab")]
    fn reconcile_formulas_if_rematerialized(&mut self) {
        let needs_reconcile = self.bound_formulas.iter().any(|(&coord, rec)| {
            self.wb
                .sheet(coord.sheet)
                .is_none_or(|s| s.get_formula(coord.row, coord.col) != Some(rec.fid))
        });
        if needs_reconcile {
            self.reconcile_formulas_from_collab(&[]);
            self.rebuild_all_spatials();
        }
    }

    #[cfg(not(feature = "collab"))]
    fn capture_fallback_snapshot(&self) -> FallbackSnapshot {
        let mut formulas = Vec::with_capacity(self.bound_formulas.len());
        for (&coord, rec) in &self.bound_formulas {
            let live = self
                .canonical_formula_for_sheet(coord.sheet, rec.fid)
                .unwrap_or_else(|| rec.installed_a1.clone());
            formulas.push((coord, live));
        }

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
                let has_formula =
                    view.formula.is_some() || self.bound_formulas.contains_key(&coord);
                if is_ghost || has_formula {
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
        }
    }

    #[cfg(not(feature = "collab"))]
    fn restore_fallback_snapshot(&mut self, snap: FallbackSnapshot) {
        self.wb = snap.wb;
        self.pending_loaded_spill_ghosts.clear();
        self.calc = CalcGraph::with_culture(self.culture);
        self.bound_formulas.clear();
        for (coord, src) in snap.formulas {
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
                    },
                );
            }
        }
        let _ = self.calc.recalculate_all(&mut self.wb);
        self.rebuild_all_spatials();
    }
}
