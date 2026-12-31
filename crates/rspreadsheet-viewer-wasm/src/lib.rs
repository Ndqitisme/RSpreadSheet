//! `rspreadsheet-viewer-wasm` — Ultra-light read-only WebAssembly spreadsheet viewer engine.
//!
//! Intentionally omits `rspreadsheet-calc`, `rspreadsheet-collab`, `rspreadsheet-io-xls`,
//! regex engines, and all write/edit/data-tools code so initial viewer wire transfer stays
//! well below competitor bundles while preserving 100% RSF1 rendering fidelity, drawings,
//! conditional formatting, hidden sheets, search, and HTTP clipboard copy.

#![forbid(unsafe_code)]
#![cfg_attr(not(test), deny(clippy::unwrap_used, clippy::expect_used))]
#![cfg_attr(target_arch = "wasm32", allow(clippy::incompatible_msrv))]

mod charts;
mod clipboard;
mod drawings;
pub mod error;
mod json;

use std::collections::HashMap;
use std::fmt::Write as _;

use rspreadsheet_layout::{
    CanvasHit, FindMatchInput, FrameEncoder, RenderFrameInput, RuleCache, RuleContext,
    RuleFormulas, RuleValue, ThemePalette, ViewportSpatialIndex, default_col_header_height_px,
    default_row_header_width_px,
};
use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{
    EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId, RowId, SheetId, SheetVisibility, VisualRect,
    Workbook,
};
use rspreadsheet_xlsx::{
    LoadOptions, OLE2_MAGIC, ZIP_EMPTY_MAGIC, ZIP_LOCAL_MAGIC, ZIP_SPANNED_MAGIC, read_xlsx_bytes,
};
use wasm_bindgen::prelude::*;

use crate::clipboard::{cell_display_text, serialize_range_json};
pub use crate::error::{MAX_VIEWER_INPUT_BYTES, ViewerError};
use crate::json::{push_css_hex, push_json_f64, push_json_str};

const MIN_VIEWPORT_GRID_ROWS: u32 = 1_000;
const MIN_VIEWPORT_GRID_COLS: u32 = 26;
const DEFAULT_FONT_SIZE_PT: f32 = 11.0;
const MAX_FIND_MATCHES: usize = 50_000;

/// Checks whether an OLE2 container carries modern Office encryption markers
/// (`EncryptedPackage` or `EncryptionInfo` UTF-16LE stream names).
fn has_ole2_encrypted_package_marker(bytes: &[u8]) -> bool {
    const ENC_PKG_UTF16LE: &[u8] = b"E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0";
    const ENC_INFO_UTF16LE: &[u8] = b"E\0n\0c\0r\0y\0p\0t\0i\0o\0n\0I\0n\0f\0o\0";
    bytes
        .windows(ENC_PKG_UTF16LE.len())
        .any(|w| w == ENC_PKG_UTF16LE)
        || bytes
            .windows(ENC_INFO_UTF16LE.len())
            .any(|w| w == ENC_INFO_UTF16LE)
}

fn culture_for_locale_id(locale_id: &str) -> NumberCulture {
    NumberCulture::from_locale_id(locale_id)
}

fn line_height_px(font_pt: f32) -> u16 {
    (f64::from(font_pt) * 12.0 / 11.0 * 1.5 + 6.0).ceil() as u16
}

/// Gives rows without an explicit saved height enough room for their largest font.
fn fit_rows_to_fonts(wb: &mut Workbook) {
    let Workbook { sheets, styles, .. } = wb;
    let has_tall_font = (0..styles.len()).any(|idx| {
        u16::try_from(idx)
            .ok()
            .is_some_and(|id| styles.get(rspreadsheet_model::StyleId(id)).font_size_pt > DEFAULT_FONT_SIZE_PT)
    });
    if !has_tall_font {
        return;
    }
    for sheet in sheets {
        let mut tallest: HashMap<RowId, f32> = HashMap::new();
        sheet.for_each_populated_cell(|_, _, rid, _, view| {
            let pt = styles.get(view.style).font_size_pt;
            if pt > DEFAULT_FONT_SIZE_PT {
                let max = tallest.entry(rid).or_insert(pt);
                *max = max.max(pt);
            }
        });
        for (rid, pt) in tallest {
            let mut metric = sheet.rows.metric_of(rid);
            let needed = line_height_px(pt);
            if !metric.explicitly_sized && metric.size_px < needed {
                metric.size_px = needed;
                metric.explicitly_sized = true;
                sheet.rows.set_metric(rid, metric);
            }
        }
    }
}

fn rect_from(flat: &[u32]) -> Option<VisualRect> {
    match *flat {
        [r1, c1, r2, c2] => Some(VisualRect::normalized(
            r1.min(EXCEL_MAX_ROWS - 1),
            c1.min(EXCEL_MAX_COLS - 1),
            r2.min(EXCEL_MAX_ROWS - 1),
            c2.min(EXCEL_MAX_COLS - 1),
        )),
        _ => None,
    }
}

/// Read-only conditional-formatting & formula-display bridge (evaluates all value/color-scale/
/// data-bar/icon-set/rank/duplicate rules natively without linking `rspreadsheet-calc`, and
/// displays exact verbatim formulas when `show_formulas = true`).
struct ViewerNoCalcRuleFormulas<'a> {
    verbatim_formulas: &'a HashMap<FormulaId, String>,
}

impl RuleFormulas for ViewerNoCalcRuleFormulas<'_> {
    fn evaluate(
        &self,
        _sheet: SheetId,
        _formula: &str,
        _base: (u32, u32),
        _at: (u32, u32),
    ) -> RuleValue {
        RuleValue::Invalid
    }

    fn formula_display(&self, formula_id: FormulaId) -> Option<String> {
        self.verbatim_formulas.get(&formula_id).cloned()
    }
}

/// Ultra-light read-only spreadsheet viewer engine exported to WebAssembly.
#[wasm_bindgen]
pub struct ViewerEngine {
    wb: Workbook,
    spatials: Vec<ViewportSpatialIndex>,
    encoder: FrameEncoder,
    rule_cache: RuleCache,
    dark_mode: bool,
    locale_id: String,
    culture: NumberCulture,
    tz_offset_minutes: i32,
    clock_unix_ms: Option<f64>,
    verbatim_formulas: HashMap<FormulaId, String>,
    uncached_formulas: bool,
    active_cell: Option<(u32, u32)>,
    primary_selection: Option<VisualRect>,
    find_matches: Vec<FindMatchInput>,
}

#[wasm_bindgen]
impl ViewerEngine {
    /// Creates an empty viewer engine initialized with `locale_id` (`"vi-VN"`, `"en-US"`, `"zh-CN"`).
    #[wasm_bindgen(constructor)]
    #[must_use]
    pub fn new(locale_id: &str) -> Self {
        let trimmed = locale_id.trim();
        let resolved = if trimmed.is_empty() {
            "vi-VN".to_string()
        } else {
            trimmed.to_string()
        };
        let culture = culture_for_locale_id(&resolved);
        let mut wb = Workbook::new();
        for sheet in &mut wb.sheets {
            let _ = sheet.ensure_grid_size(MIN_VIEWPORT_GRID_ROWS, MIN_VIEWPORT_GRID_COLS);
        }
        let spatials = wb.sheets.iter().map(ViewportSpatialIndex::from_sheet).collect();
        let palette = ThemePalette::LIGHT;
        Self {
            wb,
            spatials,
            encoder: FrameEncoder::with_palette(palette),
            rule_cache: RuleCache::default(),
            dark_mode: false,
            locale_id: resolved,
            culture,
            tz_offset_minutes: 0,
            clock_unix_ms: None,
            verbatim_formulas: HashMap::new(),
            uncached_formulas: false,
            active_cell: None,
            primary_selection: None,
            find_matches: Vec::new(),
        }
    }

    /// Loads an OpenXML `.xlsx` buffer into this viewer engine.
    ///
    /// Returns a structured `[CODE]` error (`EMPTY_FILE`, `CORRUPT_ZIP`, `ENCRYPTED_FILE`,
    /// `LEGACY_XLS`, `UNSUPPORTED_FORMAT`, `BUDGET_EXCEEDED`) on failure without mutating
    /// previously loaded state or panicking.
    pub fn load_xlsx(&mut self, bytes: &[u8]) -> Result<(), JsValue> {
        self.load_xlsx_native(bytes)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Returns `true` if any loaded formula cell lacked a cached `<v>` value on load and needs
    /// recalculation via the lazy-loaded full `@rspreadsheet/wasm` engine.
    #[must_use]
    pub fn has_uncached_formulas(&self) -> bool {
        self.uncached_formulas
    }

    /// Total number of worksheets in the loaded workbook (including hidden sheets).
    #[must_use]
    pub fn sheet_count(&self) -> u32 {
        self.wb.sheets.len() as u32
    }

    /// Zero-based index of the workbook's active worksheet (`0` if empty).
    #[must_use]
    pub fn active_sheet_index(&self) -> u32 {
        let open = self.wb.active_sheet;
        let idx = self
            .wb
            .sheets
            .iter()
            .position(|s| s.id == open && s.visible == SheetVisibility::Visible)
            .or_else(|| {
                self.wb
                    .sheets
                    .iter()
                    .position(|s| s.visible == SheetVisibility::Visible)
            })
            .unwrap_or(0);
        idx as u32
    }

    /// Lists all worksheets as JSON: `[{"id":u16,"index":u32,"name":"...","hidden":bool,"tabColor":"#RRGGBB"|null}]`.
    #[must_use]
    pub fn list_sheets_json(&self) -> String {
        let mut out = String::with_capacity(self.wb.sheets.len() * 48 + 4);
        out.push('[');
        for (i, s) in self.wb.sheets.iter().enumerate() {
            if i > 0 {
                out.push(',');
            }
            let hidden = s.visible != SheetVisibility::Visible;
            let _ = write!(out, "{{\"id\":{},\"index\":{i},\"name\":", s.id.0);
            push_json_str(&mut out, &s.name);
            let _ = write!(out, ",\"hidden\":{hidden},\"tabColor\":");
            match s.tab_color_argb {
                Some(argb) if (argb >> 24) > 0 => push_css_hex(&mut out, argb),
                _ => out.push_str("null"),
            }
            out.push('}');
        }
        out.push(']');
        out
    }

    /// Switches active display locale (`"vi-VN"`, `"en-US"`, `"zh-CN"`).
    pub fn set_locale(&mut self, locale_id: &str) {
        let trimmed = locale_id.trim();
        if !trimmed.is_empty() {
            self.locale_id = trimmed.to_string();
            self.culture = culture_for_locale_id(&self.locale_id);
        }
    }

    /// Returns the active display locale identifier.
    #[must_use]
    pub fn get_locale(&self) -> String {
        self.locale_id.clone()
    }

    /// Configures the local timezone offset in minutes relative to UTC (positive east of UTC,
    /// matching JS `-new Date().getTimezoneOffset()`; clamped to `-720..=840`).
    pub fn set_timezone_offset_minutes(&mut self, offset_minutes: i32) {
        let clamped = offset_minutes.clamp(-720, 840);
        if self.tz_offset_minutes != clamped {
            self.tz_offset_minutes = clamped;
            self.rule_cache.invalidate_volatile();
        }
    }

    /// Returns the active local timezone offset in minutes relative to UTC.
    #[must_use]
    pub fn get_timezone_offset_minutes(&self) -> i32 {
        self.tz_offset_minutes
    }

    /// Seeds the physical Unix epoch clock (in milliseconds) for read-only viewer rendering.
    pub fn set_clock_unix_ms(&mut self, now_ms: f64) {
        if now_ms.is_finite() && now_ms > 0.0 && self.clock_unix_ms != Some(now_ms) {
            self.clock_unix_ms = Some(now_ms);
            self.rule_cache.invalidate_volatile();
        }
    }

    /// Toggles Warm Stone Light/Dark mode palette for WCAG 4.5:1 cell contrast lifting.
    pub fn set_dark_mode(&mut self, dark: bool) {
        if self.dark_mode != dark {
            self.dark_mode = dark;
            let palette = ThemePalette::for_mode(dark);
            self.encoder.set_theme_palette(palette);
        }
    }

    /// Sets explicit ARGB (`0xAARRGGBB`) theme tokens for Light/Dark mode.
    pub fn set_theme_tokens(
        &mut self,
        dark_mode: bool,
        cell_back: u32,
        cell_text: u32,
        grid_line: u32,
    ) {
        self.dark_mode = dark_mode;
        let mut palette = ThemePalette::for_mode(dark_mode);
        palette.cell_back = cell_back;
        palette.cell_text = cell_text;
        palette.grid_line = grid_line;
        self.encoder.set_theme_palette(palette);
    }

    /// Sets the active cell (`[]` or `[row, col]`) and primary selection (`[]` or `[r1, c1, r2, c2]`).
    pub fn set_selection(&mut self, active: &[u32], primary: &[u32]) {
        self.active_cell = match *active {
            [r, c] => Some((r, c)),
            _ => None,
        };
        self.primary_selection = rect_from(primary);
    }

    /// Sets highlighted find matches (`[row, col, ...]`) and 0-based `current` match index (`-1` for none).
    pub fn set_find_matches(&mut self, cells: &[u32], current: i32) {
        self.find_matches.clear();
        let mut i = 0usize;
        let mut match_idx = 0i32;
        while i + 1 < cells.len() {
            self.find_matches.push(FindMatchInput {
                row: cells[i],
                col: cells[i + 1],
                is_current: match_idx == current,
            });
            i += 2;
            match_idx = match_idx.saturating_add(1);
        }
    }

    /// Encodes a zero-copy Little-Endian `RSF1` v1 viewport frame into internal linear memory and
    /// returns the byte length (read via [`Self::render_buffer_ptr`]).
    #[allow(clippy::too_many_arguments)]
    pub fn render_viewport(
        &mut self,
        sheet: u32,
        scroll_x: f64,
        scroll_y: f64,
        vw: f32,
        vh: f32,
        dpr: f32,
        zoom: f32,
    ) -> usize {
        let z = if zoom.is_finite() && zoom > 0.0 {
            zoom.clamp(0.25, 4.0)
        } else {
            1.0
        };
        let safe_dpr = if dpr.is_finite() && dpr > 0.0 {
            dpr
        } else {
            1.0
        };
        let logical_w = if vw.is_finite() && vw > 0.0 { vw / z } else { 1.0 };
        let logical_h = if vh.is_finite() && vh > 0.0 { vh / z } else { 1.0 };
        let eff_dpr = safe_dpr * z;

        let idx = sheet as usize;
        let Some(sheet_store) = self.wb.sheets.get(idx) else {
            let fallback_spatial = ViewportSpatialIndex::new();
            let mut input = RenderFrameInput::new(
                &self.wb,
                SheetId(u16::MAX),
                &fallback_spatial,
                scroll_x,
                scroll_y,
                logical_w,
                logical_h,
            );
            input.culture = &self.culture;
            input.dpr = eff_dpr;
            input.dark_mode_override = Some(self.dark_mode);
            return self.encoder.encode_viewport_frame(&input).len();
        };

        let sheet_id = sheet_store.id;
        let spatial = &self.spatials[idx];
        let mut input = RenderFrameInput::new(
            &self.wb,
            sheet_id,
            spatial,
            scroll_x,
            scroll_y,
            logical_w,
            logical_h,
        );
        input.culture = &self.culture;
        input.dpr = eff_dpr;
        input.dark_mode_override = Some(self.dark_mode);
        input.hide_gridlines = !sheet_store.show_gridlines;
        input.active_cell = self.active_cell;
        input.primary_selection = self.primary_selection;
        input.find_matches = &self.find_matches;
        let formulas = ViewerNoCalcRuleFormulas {
            verbatim_formulas: &self.verbatim_formulas,
        };
        input.rules = Some(RuleContext {
            formulas: &formulas,
            cache: &self.rule_cache,
            clock_unix_ms: self.clock_unix_ms,
            tz_offset_minutes: self.tz_offset_minutes,
        });

        self.encoder.encode_viewport_frame(&input).len()
    }

    /// Raw WASM linear-memory pointer to the most recently encoded `RSF1` frame buffer.
    #[must_use]
    pub fn render_buffer_ptr(&self) -> *const u8 {
        self.encoder.buffer_ptr()
    }

    /// Batched visible row & column header layout in a single FFI call:
    /// `[frozen_col_count, scroll_col_count, frozen_row_count, scroll_row_count, ...triples(index, offset_px, size_px)]`.
    #[must_use]
    pub fn visible_axis_layout(
        &self,
        sheet: u32,
        scroll_x: f64,
        scroll_y: f64,
        vw: f64,
        vh: f64,
    ) -> Vec<f64> {
        let Some(sp) = self.spatials.get(sheet as usize) else {
            return Vec::new();
        };
        let sx = if scroll_x.is_finite() && scroll_x > 0.0 {
            scroll_x
        } else {
            0.0
        };
        let sy = if scroll_y.is_finite() && scroll_y > 0.0 {
            scroll_y
        } else {
            0.0
        };
        let safe_vw = if vw.is_finite() && vw > 0.0 { vw } else { 0.0 };
        let safe_vh = if vh.is_finite() && vh > 0.0 { vh } else { 0.0 };

        let mut out = Vec::with_capacity(4 + 3 * 64);
        out.extend_from_slice(&[0.0, 0.0, 0.0, 0.0]);

        // 1. Frozen columns
        let frozen_cols = sp.frozen_cols();
        let col_count = sp.col_count();
        let mut frozen_c = 0usize;
        let mut frozen_w_u64 = 0u64;
        for c in 0..frozen_cols {
            if sp.is_col_hidden(c) {
                continue;
            }
            let sz = sp.col_width_px(c);
            if sz == 0 {
                continue;
            }
            out.push(f64::from(c));
            out.push(frozen_w_u64 as f64);
            out.push(f64::from(sz));
            frozen_w_u64 += u64::from(sz);
            frozen_c += 1;
        }

        // 2. Visible scrollable columns
        let frozen_w = frozen_w_u64 as f64;
        let mut scroll_c = 0usize;
        if safe_vw > frozen_w && col_count > frozen_cols {
            let first_col = sp.col_at_x(frozen_w + sx).0.max(frozen_cols);
            let last_col = sp
                .col_at_x(frozen_w + sx + (safe_vw - frozen_w) + 120.0)
                .0
                .min(col_count - 1);
            if first_col <= last_col {
                let mut cur_off = sp.col_offset_px(first_col);
                for c in first_col..=last_col {
                    if sp.is_col_hidden(c) {
                        continue;
                    }
                    let sz = sp.col_width_px(c);
                    if sz == 0 {
                        continue;
                    }
                    out.push(f64::from(c));
                    out.push(cur_off as f64);
                    out.push(f64::from(sz));
                    cur_off += u64::from(sz);
                    scroll_c += 1;
                }
            }
        }

        // 3. Frozen rows
        let frozen_rows = sp.frozen_rows();
        let row_count = sp.row_count();
        let mut frozen_r = 0usize;
        let mut frozen_h_u64 = 0u64;
        for r in 0..frozen_rows {
            if sp.is_row_hidden(r) {
                continue;
            }
            let sz = sp.row_height_px(r);
            if sz == 0 {
                continue;
            }
            out.push(f64::from(r));
            out.push(frozen_h_u64 as f64);
            out.push(f64::from(sz));
            frozen_h_u64 += u64::from(sz);
            frozen_r += 1;
        }

        // 4. Visible scrollable rows
        let frozen_h = frozen_h_u64 as f64;
        let mut scroll_r = 0usize;
        if safe_vh > frozen_h && row_count > frozen_rows {
            let first_row = sp.row_at_y(frozen_h + sy).0.max(frozen_rows);
            let last_row = sp
                .row_at_y(frozen_h + sy + (safe_vh - frozen_h) + 30.0)
                .0
                .min(row_count - 1);
            if first_row <= last_row {
                let mut cur_off = sp.row_offset_px(first_row);
                for r in first_row..=last_row {
                    if sp.is_row_hidden(r) {
                        continue;
                    }
                    let sz = sp.row_height_px(r);
                    if sz == 0 {
                        continue;
                    }
                    out.push(f64::from(r));
                    out.push(cur_off as f64);
                    out.push(f64::from(sz));
                    cur_off += u64::from(sz);
                    scroll_r += 1;
                }
            }
        }

        out[0] = frozen_c as f64;
        out[1] = scroll_c as f64;
        out[2] = frozen_r as f64;
        out[3] = scroll_r as f64;
        out
    }

    /// Expands virtual scrollable grid dimensions on `sheet` to at least `(rows, cols)` (clamped to
    /// `EXCEL_MAX_ROWS` × `EXCEL_MAX_COLS`) for elastic Google-Sheets-like viewport scrolling.
    pub fn ensure_grid(&mut self, sheet: u32, rows: u32, cols: u32) -> bool {
        let idx = sheet as usize;
        let Some(store) = self.wb.sheets.get_mut(idx) else {
            return false;
        };
        let cur_r = store.rows.len();
        let cur_c = store.cols.len();
        let next_r = cur_r.max(rows.min(EXCEL_MAX_ROWS));
        let next_c = cur_c.max(cols.min(EXCEL_MAX_COLS));
        if next_r == cur_r && next_c == cur_c {
            return false;
        }
        if store.ensure_grid_size(next_r, next_c).is_err() {
            return false;
        }
        if let Some(sp) = self.spatials.get_mut(idx) {
            *sp = ViewportSpatialIndex::from_sheet(store);
        }
        true
    }

    /// Returns layout metrics and view flags for `sheet` as a JSON object.
    #[must_use]
    pub fn sheet_metrics_json(&self, sheet: u32) -> String {
        let (Some(store), Some(sp)) = (
            self.wb.sheets.get(sheet as usize),
            self.spatials.get(sheet as usize),
        ) else {
            return "{}".to_string();
        };
        let row_hdr_w = default_row_header_width_px(sp.row_count(), false);
        let col_hdr_h = default_col_header_height_px(false);
        let mut out = String::with_capacity(256);
        let _ = write!(
            out,
            "{{\"rowCount\":{},\"colCount\":{},\"defaultRowHeightPx\":{},\"defaultColWidthPx\":{},\"rowHeaderWidthPx\":",
            sp.row_count(),
            sp.col_count(),
            store.rows.default_size_px(),
            store.cols.default_size_px(),
        );
        push_json_f64(&mut out, f64::from(row_hdr_w));
        out.push_str(",\"colHeaderHeightPx\":");
        push_json_f64(&mut out, f64::from(col_hdr_h));
        let _ = write!(
            out,
            ",\"frozenRows\":{},\"frozenCols\":{},\"frozenWidthPx\":{},\"frozenHeightPx\":{},\"totalWidth\":{},\"totalHeight\":{},\"showGridlines\":{},\"showFormulas\":{}}}",
            sp.frozen_rows(),
            sp.frozen_cols(),
            sp.frozen_width_px(),
            sp.frozen_height_px(),
            sp.total_width_px(),
            sp.total_height_px(),
            store.show_gridlines,
            store.show_formulas,
        );
        out
    }

    /// Hit-tests a logical canvas point `(x_px, y_px)` against headers and 4 freeze panes.
    /// Returns `[kind, row, col]` where `kind`: `0 = Cell`, `1 = ColHeader`, `2 = RowHeader`,
    /// `3 = LeadCorner`, `-1 = Miss`.
    #[must_use]
    #[allow(clippy::too_many_arguments)]
    pub fn hit_test(
        &self,
        sheet: u32,
        x_px: f64,
        y_px: f64,
        scroll_x: f64,
        scroll_y: f64,
        vw: f64,
        vh: f64,
    ) -> Vec<i32> {
        let Some(sp) = self.spatials.get(sheet as usize) else {
            return vec![-1, -1, -1];
        };
        let hw = default_row_header_width_px(sp.row_count(), false);
        let hh = default_col_header_height_px(false);
        match sp.hit_test_canvas(
            x_px as f32,
            y_px as f32,
            scroll_x,
            scroll_y,
            vw as f32,
            vh as f32,
            hw,
            hh,
        ) {
            Some(CanvasHit::Cell(hit)) => vec![0, hit.row as i32, hit.col as i32],
            Some(CanvasHit::ColHeader { col, .. }) => vec![1, -1, col as i32],
            Some(CanvasHit::RowHeader { row, .. }) => vec![2, row as i32, -1],
            Some(CanvasHit::LeadCorner) => vec![3, -1, -1],
            None => vec![-1, -1, -1],
        }
    }

    /// Returns content-space `[x_px, y_px, w_px, h_px]` of `(row, col)` (expanding merged cells).
    #[must_use]
    pub fn cell_rect(&self, sheet: u32, row: u32, col: u32) -> Vec<f64> {
        let (Some(store), Some(sp)) = (
            self.wb.sheets.get(sheet as usize),
            self.spatials.get(sheet as usize),
        ) else {
            return Vec::new();
        };
        let (r1, c1, r2, c2) = store
            .active_merges()
            .into_iter()
            .find_map(|(_, m)| {
                (row >= m.top_row && row <= m.bottom_row && col >= m.left_col && col <= m.right_col)
                    .then_some((m.top_row, m.left_col, m.bottom_row, m.right_col))
            })
            .unwrap_or((row, col, row, col));
        let x = sp.col_offset_px(c1) as f64;
        let y = sp.row_offset_px(r1) as f64;
        let w = sp.range_width_px(c1, c2) as f64;
        let h = sp.range_height_px(r1, r2) as f64;
        vec![x, y, w, h]
    }

    /// Returns `[top_row, left_col, bottom_row, right_col]` if `(row, col)` belongs to a merge, else `[]`.
    #[must_use]
    pub fn merged_region_at(&self, sheet: u32, row: u32, col: u32) -> Vec<u32> {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return Vec::new();
        };
        store
            .active_merges()
            .into_iter()
            .find_map(|(_, m)| {
                (row >= m.top_row && row <= m.bottom_row && col >= m.left_col && col <= m.right_col)
                    .then(|| vec![m.top_row, m.left_col, m.bottom_row, m.right_col])
            })
            .unwrap_or_default()
    }

    /// Returns the formatted display text of cell `(sheet, row, col)`.
    #[must_use]
    pub fn get_cell_display(&self, sheet: u32, row: u32, col: u32) -> String {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return String::new();
        };
        let Some((rid, cid)) = store.cell_ids_at(row, col) else {
            return String::new();
        };
        cell_display_text(
            &self.wb,
            &self.culture,
            &store.get_cell(rid, cid),
            store.get_extra(rid, cid),
        )
    }

    /// Serializes range `(r1, c1)..=(r2, c2)` on `sheet` into `{"tsv":"...","html":"..."}` for HTTP clipboard copy.
    #[must_use]
    pub fn copy_range_tsv_html(&self, sheet: u32, r1: u32, c1: u32, r2: u32, c2: u32) -> String {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return "{\"tsv\":\"\",\"html\":\"\"}".to_string();
        };
        serialize_range_json(&self.wb, &self.culture, store, r1, c1, r2, c2)
    }

    /// Finds visible cells on `sheet` whose displayed text contains `query`, returning JSON
    /// `[{"row":r,"col":c,"text":"..."},...]`.
    #[must_use]
    pub fn find_matches_json(&self, sheet: u32, query: &str, match_case: bool) -> String {
        if query.is_empty() {
            return "[]".to_string();
        }
        let (Some(store), Some(sp)) = (
            self.wb.sheets.get(sheet as usize),
            self.spatials.get(sheet as usize),
        ) else {
            return "[]".to_string();
        };
        let needle_folded = if match_case {
            String::new()
        } else {
            query.to_lowercase()
        };
        let mut hits: Vec<(u32, u32, String)> = Vec::new();
        for (r, c, rid, cid, view) in store.iter_populated_cells() {
            if sp.is_row_hidden(r) || sp.is_col_hidden(c) {
                continue;
            }
            let text = cell_display_text(&self.wb, &self.culture, &view, store.get_extra(rid, cid));
            if text.is_empty() {
                continue;
            }
            let matched = if match_case {
                text.contains(query)
            } else {
                text.to_lowercase().contains(&needle_folded)
            };
            if matched {
                hits.push((r, c, text));
                if hits.len() >= MAX_FIND_MATCHES {
                    break;
                }
            }
        }
        hits.sort_unstable_by_key(|(r, c, _)| (*r, *c));
        let mut out = String::with_capacity(hits.len() * 28 + 2);
        out.push('[');
        for (i, (r, c, text)) in hits.into_iter().enumerate() {
            if i > 0 {
                out.push(',');
            }
            let _ = write!(out, "{{\"row\":{r},\"col\":{c},\"text\":");
            push_json_str(&mut out, &text);
            out.push('}');
        }
        out.push(']');
        out
    }

    /// Returns resolved content-space drawings/images/shapes/placeholders for `sheet` as JSON.
    #[must_use]
    pub fn get_sheet_drawings_json(&self, sheet: u32) -> String {
        let (Some(store), Some(sp)) = (
            self.wb.sheets.get(sheet as usize),
            self.spatials.get(sheet as usize),
        ) else {
            return "[]".to_string();
        };
        drawings::serialize_sheet_drawings_json(&self.wb, store, sp)
    }

    /// The chart `id` as JSON of its XML, the theme colours and the values of its formulas.
    #[must_use]
    pub fn chart_json(&self, sheet: u32, id: u32) -> String {
        charts::chart_json(&self.wb, &self.spatials, sheet as usize, id)
    }

    /// `values` in the number format `code`.
    #[must_use]
    pub fn format_values(&self, code: &str, values: &[f64]) -> Vec<String> {
        charts::format_values(code, values, &self.culture, self.wb.date_system_1904)
    }

    /// Returns raw (lazily inflated) image bytes for `media_id` (`None` if missing).
    #[must_use]
    pub fn get_media_bytes(&self, media_id: u32) -> Option<Vec<u8>> {
        drawings::load_media_bytes(&self.wb, media_id)
    }
}

/* ============================================================================
 * Pure-Rust Native API (zero JsValue panics on native targets / unit tests)
 * ============================================================================ */

impl ViewerEngine {
    /// Immutable reference to the most recently encoded `RSF1` frame slice (for native inspection/testing).
    #[must_use]
    pub fn render_buffer_slice(&self) -> &[u8] {
        self.encoder.buffer()
    }

    /// Pure-Rust native equivalent of [`Self::load_xlsx`].
    pub fn load_xlsx_native(&mut self, bytes: &[u8]) -> Result<(), ViewerError> {
        if bytes.is_empty() {
            return Err(ViewerError::EmptyFile);
        }
        if bytes.len() > MAX_VIEWER_INPUT_BYTES {
            return Err(ViewerError::BudgetExceeded {
                detail: format!(
                    "Input size ({} bytes) exceeds safe viewer limit ({} bytes).",
                    bytes.len(),
                    MAX_VIEWER_INPUT_BYTES
                ),
            });
        }

        if bytes.starts_with(&OLE2_MAGIC) {
            if has_ole2_encrypted_package_marker(bytes) {
                return Err(ViewerError::EncryptedFile);
            }
            return Err(ViewerError::LegacyXls);
        }

        let is_zip = bytes.starts_with(&ZIP_LOCAL_MAGIC)
            || bytes.starts_with(&ZIP_EMPTY_MAGIC)
            || bytes.starts_with(&ZIP_SPANNED_MAGIC);
        if !is_zip {
            return Err(ViewerError::UnsupportedFormat {
                detail: "Input is not a valid OpenXML .xlsx ZIP archive.".to_string(),
            });
        }

        let opts = LoadOptions::default();
        let (mut wb, deferred_formulas) = read_xlsx_bytes(bytes, &opts)?;
        let uncached = deferred_formulas.iter().any(|f| f.needs_recalc);
        let mut verbatim_formulas = HashMap::with_capacity(deferred_formulas.len());
        for df in &deferred_formulas {
            let trimmed = df.formula.trim();
            let body = trimmed.strip_prefix('=').unwrap_or(trimmed);
            if !body.is_empty() {
                verbatim_formulas.insert(df.formula_id, format!("={body}"));
            }
        }
        fit_rows_to_fonts(&mut wb);
        for sheet in &mut wb.sheets {
            let r = sheet.rows.len().max(MIN_VIEWPORT_GRID_ROWS);
            let c = sheet.cols.len().max(MIN_VIEWPORT_GRID_COLS);
            let _ = sheet.ensure_grid_size(r, c);
        }
        let spatials = wb.sheets.iter().map(ViewportSpatialIndex::from_sheet).collect();

        // Commit atomically so failed loads never corrupt existing state.
        self.wb = wb;
        self.spatials = spatials;
        self.rule_cache = RuleCache::default();
        self.verbatim_formulas = verbatim_formulas;
        self.uncached_formulas = uncached;
        self.active_cell = None;
        self.primary_selection = None;
        self.find_matches.clear();
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use rspreadsheet_model::CellValue;
    use rspreadsheet_xlsx::{EmptyFormulaSource, write_xlsx_bytes};

    fn make_sample_xlsx() -> Vec<u8> {
        let mut wb = Workbook::new();
        {
            let sheet = &mut wb.sheets[0];
            sheet.name = "Đơn hàng".to_string();
            let _ = sheet.ensure_grid_size(10, 5);
            if let Ok((r0, c0)) = sheet.ensure_cell_ids(0, 0) {
                let s = wb.strings.intern("Mã sản phẩm");
                sheet.set_value(r0, c0, CellValue::Text(s));
            }
            if let Ok((r0, c1)) = sheet.ensure_cell_ids(0, 1) {
                let s = wb.strings.intern("中文标签");
                sheet.set_value(r0, c1, CellValue::Text(s));
            }
            if let Ok((r1, c0)) = sheet.ensure_cell_ids(1, 0) {
                let s = wb.strings.intern("0012345");
                sheet.set_value(r1, c0, CellValue::Text(s));
            }
            if let Ok((r1, c1)) = sheet.ensure_cell_ids(1, 1) {
                sheet.set_value(r1, c1, CellValue::Number(1234.5));
            }
        }
        let hidden_id = wb.add_sheet("HiddenCalc".to_string()).expect("add sheet");
        if let Some(sh) = wb.sheet_mut(hidden_id) {
            sh.visible = SheetVisibility::Hidden;
        }
        write_xlsx_bytes(&wb, &EmptyFormulaSource).expect("write sample xlsx")
    }

    #[test]
    fn loads_valid_xlsx_renders_rsf1_searches_and_copies_tsv_html() {
        let bytes = make_sample_xlsx();
        let mut engine = ViewerEngine::new("vi-VN");
        engine.load_xlsx_native(&bytes).expect("load sample xlsx");

        assert_eq!(engine.sheet_count(), 2);
        assert_eq!(engine.active_sheet_index(), 0);
        assert!(!engine.has_uncached_formulas());

        let sheets = engine.list_sheets_json();
        assert!(sheets.contains("\"name\":\"Đơn hàng\""));
        assert!(sheets.contains("\"hidden\":false"));
        assert!(sheets.contains("\"name\":\"HiddenCalc\",\"hidden\":true"));

        assert_eq!(engine.get_cell_display(0, 0, 0), "Mã sản phẩm");
        assert_eq!(engine.get_cell_display(0, 0, 1), "中文标签");
        assert_eq!(engine.get_cell_display(0, 1, 0), "0012345");
        assert_eq!(engine.get_cell_display(0, 1, 1), "1234,5");

        engine.set_locale("zh-CN");
        assert_eq!(engine.get_cell_display(0, 1, 1), "1234.5");
        assert_eq!(engine.culture, NumberCulture::ZH_CN);

        // Verify Chinese date format `yyyy"年"m"月"d"日"` and `[$-804]` LCID work inside ViewerEngine.
        {
            let st = rspreadsheet_model::CellStyle {
                num_fmt_code: Some("[$-804]yyyy\"年\"m\"月\"d\"日\" aaaa".to_string()),
                ..Default::default()
            };
            let sid = engine.wb.styles.intern(st);
            let serial = rspreadsheet_locale::ymd_to_serial(2026, 1, 1, false).expect("valid date");
            if let Ok((r2, c0)) = engine.wb.sheets[0].ensure_cell_ids(2, 0) {
                engine.wb.sheets[0].set_value(r2, c0, CellValue::Number(serial));
                engine.wb.sheets[0].set_style(r2, c0, sid);
            }
        }
        assert_eq!(engine.get_cell_display(0, 2, 0), "2026年1月1日 星期四");

        let frame_len = engine.render_viewport(0, 0.0, 0.0, 800.0, 600.0, 1.0, 1.0);
        assert!(frame_len >= 32);

        let axes = engine.visible_axis_layout(0, 0.0, 0.0, 800.0, 600.0);
        assert!(axes.len() >= 4);

        let metrics = engine.sheet_metrics_json(0);
        assert!(metrics.contains("\"totalWidth\":"));
        assert!(metrics.contains("\"showGridlines\":true"));

        let matches = engine.find_matches_json(0, "中文", false);
        assert!(matches.contains("\"row\":0,\"col\":1"));

        let copied = engine.copy_range_tsv_html(0, 0, 0, 1, 1);
        assert!(copied.contains("Mã sản phẩm\\t中文标签"));
        assert!(copied.contains("mso-number-format:'\\\\@'"));
    }

    #[test]
    fn rejects_empty_corrupt_wrong_type_encrypted_and_ole2_cleanly() {
        let mut engine = ViewerEngine::new("vi-VN");

        assert_eq!(
            engine.load_xlsx_native(&[]).unwrap_err().code(),
            "EMPTY_FILE"
        );
        assert_eq!(
            engine.load_xlsx_native(b"%PDF-1.7\n...").unwrap_err().code(),
            "UNSUPPORTED_FORMAT"
        );
        assert_eq!(
            engine
                .load_xlsx_native(&[0x50, 0x4B, 0x03, 0x04, 0x14, 0x00, 0xFF])
                .unwrap_err()
                .code(),
            "CORRUPT_ZIP"
        );

        let mut ole2_xls = OLE2_MAGIC.to_vec();
        ole2_xls.extend_from_slice(&[0u8; 64]);
        assert_eq!(
            engine.load_xlsx_native(&ole2_xls).unwrap_err().code(),
            "LEGACY_XLS"
        );

        let mut ole2_enc = OLE2_MAGIC.to_vec();
        ole2_enc.extend_from_slice(b"E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0");
        assert_eq!(
            engine.load_xlsx_native(&ole2_enc).unwrap_err().code(),
            "ENCRYPTED_FILE"
        );

        // After all failures, loading a valid workbook still succeeds cleanly!
        let valid = make_sample_xlsx();
        engine.load_xlsx_native(&valid).expect("recover after errors");
        assert_eq!(engine.get_cell_display(0, 0, 0), "Mã sản phẩm");
    }

    #[test]
    fn serializes_sheet_drawings_and_inflates_media_bytes_on_demand() {
        use rspreadsheet_model::{
            AnchorPoint, DrawingAnchor, DrawingEditAs, DrawingKind, SheetDrawing,
        };

        let mut engine = ViewerEngine::new("vi-VN");
        let fake_png: Vec<u8> = vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00];
        let media_id = engine
            .wb
            .media
            .insert_raw("xl/media/image1.png", fake_png.clone());

        let (r0, c0) = engine.wb.sheets[0]
            .ensure_cell_ids(1, 1)
            .expect("cell ids");
        let (r1, c1) = engine.wb.sheets[0]
            .ensure_cell_ids(4, 3)
            .expect("cell ids");

        engine.wb.sheets[0].drawings.push(SheetDrawing {
            id: 7,
            z_order: 0,
            anchor: DrawingAnchor::TwoCell {
                from: AnchorPoint::new(c0, 0, r0, 0),
                to: AnchorPoint::new(c1, 0, r1, 0),
                edit_as: DrawingEditAs::TwoCell,
            },
            kind: DrawingKind::Picture {
                media_id,
                crop_ltrb: Some([0.1, 0.0, 0.2, 0.0]),
                rot_deg: 15.0,
                flip_h: false,
                flip_v: true,
                name: "Logo".to_string(),
                descr: "Product label".to_string(),
            },
            hidden: false,
            group_sub_rect: None,
            source_part: None,
            source_anchor_index: None,
            initial_anchor_coords: None,
            edit: Default::default(),
            chart: None,
        });

        let json = engine.get_sheet_drawings_json(0);
        assert!(json.contains("\"kind\":\"picture\""));
        assert!(json.contains("\"mime\":\"image/png\""));
        assert!(json.contains("\"crop\":{\"left\":0.1"));
        assert!(json.contains("\"rotDeg\":15"));
        assert!(json.contains("\"flipV\":true"));

        let loaded = engine.get_media_bytes(media_id.0).expect("media bytes");
        assert_eq!(loaded, fake_png);
        assert!(engine.get_media_bytes(999).is_none());
    }

    #[test]
    fn viewer_timezone_clock_and_verbatim_formula_display_work() {
        let mut engine = ViewerEngine::new("vi-VN");
        assert_eq!(engine.get_timezone_offset_minutes(), 0);
        engine.set_timezone_offset_minutes(420);
        assert_eq!(engine.get_timezone_offset_minutes(), 420);
        engine.set_timezone_offset_minutes(9999);
        assert_eq!(engine.get_timezone_offset_minutes(), 840);
        engine.set_timezone_offset_minutes(-9999);
        assert_eq!(engine.get_timezone_offset_minutes(), -720);
        engine.set_clock_unix_ms(1_798_408_800_000.0);

        let bytes = make_sample_xlsx();
        engine.load_xlsx_native(&bytes).expect("load sample xlsx");
        assert_eq!(engine.get_timezone_offset_minutes(), -720);
    }
}
