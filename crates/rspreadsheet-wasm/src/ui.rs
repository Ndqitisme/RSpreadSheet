//! Everything a grid UI needs from [`WorkbookEngine`] besides cell input and rendering: cell
//! snapshots, formatting, merges, freeze panes, row/column sizes, filter, sort, find & replace,
//! comments, layout queries and selection overlays.
//!
//! The JavaScript side keeps no copy of the workbook. Structured results are returned as JSON whose
//! shape matches the TypeScript types in `packages/core/src/backend.ts`; ranges are passed as flat
//! `[top, left, bottom, right]` arrays.

use std::collections::{BTreeMap, HashMap, HashSet};
use std::fmt::Write as _;

use rspreadsheet_layout::{
    FindMatchInput, PeerOverlayInput, RenderFrameInput, default_col_header_height_px,
    default_row_header_width_px,
};
use rspreadsheet_locale::{is_date_num_fmt, serial_to_ymdhms};
use rspreadsheet_model::{
    AutoFilterState, AxisMetric, BorderEdge, BorderStyle, CellComment, CellExtra, CellView,
    ColumnFilter, ColumnFilterKind, ComparisonOperator, HorizontalAlign, MergedRegion, SortOrder,
    SortSpec, StableRange, UnderlineStyle, VerticalAlign, resolve_stable_range,
};
use rspreadsheet_xlsx::xlsx::translate_shared_formula;

#[cfg(feature = "collab")]
use rspreadsheet_collab::FreezePanes;

use super::*;

/// Smallest row height and column width a user can set.
const MIN_ROW_HEIGHT_PX: f64 = 20.0;
const MIN_COL_WIDTH_PX: f64 = 36.0;
const MAX_AXIS_SIZE_PX: f64 = 2_000.0;
const MAX_AUTO_FIT_PX: f64 = 420.0;
/// Formatting more cells than this is limited to the used area of the sheet.
const MAX_STYLED_BLANK_CELLS: u64 = 200_000;
const DEFAULT_FONT_SIZE_PT: f32 = 11.0;

struct PeerView {
    peer_id: u32,
    color_slot: u8,
    sheet_id: u16,
    range: VisualRect,
    name: String,
}

/// Per-session view state. It is never saved to the file nor shared with other users.
#[derive(Default)]
pub(crate) struct ViewState {
    table_mode: bool,
    cell_coord_tags: bool,
    active_cell: Option<(u32, u32)>,
    primary: Option<VisualRect>,
    extras: Vec<VisualRect>,
    copy: Option<(VisualRect, bool)>,
    peers: Vec<PeerView>,
    find: Vec<FindMatchInput>,
    /// Rows and columns to keep available for scrolling, beyond those that hold data.
    grid_floor: HashMap<SheetId, (u32, u32)>,
}

impl ViewState {
    pub(crate) fn fill_overlays<'a>(
        &'a self,
        input: &mut RenderFrameInput<'a>,
        peers: &'a [PeerOverlayInput<'a>],
    ) {
        input.table_mode = self.table_mode;
        input.emit_cell_coord_tags = self.cell_coord_tags;
        input.active_cell = self.active_cell;
        input.primary_selection = self.primary;
        input.extra_selections = &self.extras;
        input.marching_ants = self.copy;
        input.find_matches = &self.find;
        input.peers = peers;
    }

    /// Other users' cursors on one sheet. Hosts without stable sheet ids send the tab index instead.
    pub(crate) fn peer_overlays(&self, sheet_id: SheetId, idx: usize) -> Vec<PeerOverlayInput<'_>> {
        self.peers
            .iter()
            .filter(|p| p.sheet_id == sheet_id.0 || p.sheet_id as usize == idx)
            .map(|p| PeerOverlayInput {
                peer_id: p.peer_id,
                color_slot: p.color_slot,
                display_name: &p.name,
                range: p.range,
                show_name_tag: true,
            })
            .collect()
    }
}

/// A sheet change other than cell contents.
enum SheetEdit {
    Style(CellCoord, CellStyle),
    Row(SheetId, RowId, AxisMetric),
    Col(SheetId, ColId, AxisMetric),
    Freeze(SheetId, u32, u32),
    AutoFilter(SheetId, Option<AutoFilterState>),
    Comment(CellCoord, Option<CellComment>),
    Merge(SheetId, MergedRegion),
    Unmerge(SheetId, MergedRegion),
}

/// Contents and formatting of one cell, detached from its position.
#[derive(Clone)]
struct CellRecord {
    value: CellValue,
    /// Localized formula text with the leading `=`.
    formula: Option<String>,
    style: CellStyle,
    comment: Option<CellComment>,
}

impl Default for CellRecord {
    fn default() -> Self {
        Self {
            value: CellValue::Empty,
            formula: None,
            style: CellStyle::default(),
            comment: None,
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

fn rects_from(flat: &[u32]) -> Vec<VisualRect> {
    flat.as_chunks::<4>().0.iter().filter_map(|r| rect_from(r)).collect()
}

fn flat_rect(r: VisualRect) -> [u32; 4] {
    [r.top_row, r.left_col, r.bottom_row, r.right_col]
}

fn push_json_str(out: &mut String, s: &str) {
    out.push('"');
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => {
                let _ = write!(out, "\\u{:04x}", c as u32);
            }
            c => out.push(c),
        }
    }
    out.push('"');
}

fn push_css_color(out: &mut String, argb: u32) {
    let _ = write!(out, "\"#{:06X}\"", argb & 0x00FF_FFFF);
}

fn effective_num_fmt_code(style: &CellStyle) -> Option<&str> {
    style
        .num_fmt_code
        .as_deref()
        .filter(|s| !s.trim().is_empty())
        .or_else(|| builtin_num_fmt_code(style.num_fmt_id))
}

/// Toolbar category of a number format.
fn number_format_category(style: &CellStyle) -> &'static str {
    if is_explicit_text_style(style) {
        return "text";
    }
    let Some(code) = effective_num_fmt_code(style) else {
        return "general";
    };
    if code.trim().eq_ignore_ascii_case("General") {
        "general"
    } else if is_date_num_fmt(style.num_fmt_id, style.num_fmt_code.as_deref()) {
        "date"
    } else if code.contains('%') {
        "percent"
    } else if code.contains(['₫', '$', '€', '£', '¥']) {
        "currency"
    } else {
        "number"
    }
}

const fn border_style_name(style: BorderStyle) -> &'static str {
    match style {
        BorderStyle::None => "none",
        BorderStyle::Thin | BorderStyle::Hair => "thin",
        BorderStyle::Medium => "medium",
        BorderStyle::Thick => "thick",
        BorderStyle::Dashed
        | BorderStyle::MediumDashed
        | BorderStyle::DashDot
        | BorderStyle::MediumDashDot
        | BorderStyle::DashDotDot
        | BorderStyle::MediumDashDotDot
        | BorderStyle::SlantDashDot => "dashed",
        BorderStyle::Dotted => "dotted",
        BorderStyle::Double => "double",
    }
}

/// Comma-separating writer for the members of one JSON object.
struct JsonFields<'a> {
    out: &'a mut String,
    first: bool,
}

impl<'a> JsonFields<'a> {
    fn open(out: &'a mut String) -> Self {
        out.push('{');
        Self { out, first: true }
    }

    fn key(&mut self, name: &str) -> &mut String {
        if !self.first {
            self.out.push(',');
        }
        self.first = false;
        let _ = write!(self.out, "\"{name}\":");
        self.out
    }

    fn close(self) {
        self.out.push('}');
    }
}

/// Writes the properties that differ from an unformatted cell.
fn push_style_json(out: &mut String, style: &CellStyle) {
    let base = CellStyle::default();
    let mut json = JsonFields::open(out);
    if let Some(font) = &style.font_family {
        push_json_str(json.key("fontFamily"), font);
    }
    if style.font_size_pt != base.font_size_pt {
        let _ = write!(json.key("fontSizePt"), "{}", style.font_size_pt);
    }
    for (name, on) in [
        ("bold", style.bold),
        ("italic", style.italic),
        ("underline", style.underline.is_underlined()),
        ("strike", style.strike),
        ("wrap", style.wrap_text),
        ("checkbox", style.checkbox),
    ] {
        if on {
            json.key(name).push_str("true");
        }
    }
    if let Some(argb) = style.fg_argb {
        push_css_color(json.key("fgColor"), argb);
    }
    if let Some(argb) = style.bg_argb {
        push_css_color(json.key("bgColor"), argb);
    }
    let h_align = match style.h_align {
        HorizontalAlign::General | HorizontalAlign::Fill => None,
        HorizontalAlign::Left | HorizontalAlign::Justify => Some("left"),
        HorizontalAlign::Center
        | HorizontalAlign::CenterContinuous
        | HorizontalAlign::Distributed => Some("center"),
        HorizontalAlign::Right => Some("right"),
    };
    if let Some(name) = h_align {
        push_json_str(json.key("hAlign"), name);
    }
    if style.v_align != base.v_align {
        let name = match style.v_align {
            VerticalAlign::Top | VerticalAlign::Justify => "top",
            VerticalAlign::Middle | VerticalAlign::Distributed => "middle",
            VerticalAlign::Bottom => "bottom",
        };
        push_json_str(json.key("vAlign"), name);
    }
    if style.indent > 0 {
        let _ = write!(json.key("indent"), "{}", style.indent);
    }
    let category = number_format_category(style);
    if category != "general" {
        push_json_str(json.key("numberFormat"), category);
        if let Some(code) = effective_num_fmt_code(style) {
            push_json_str(json.key("numberFormatCode"), code);
        }
    }
    let edges = [
        ("top", style.borders.top),
        ("right", style.borders.right),
        ("bottom", style.borders.bottom),
        ("left", style.borders.left),
    ];
    if edges.iter().any(|(_, e)| e.style != BorderStyle::None) {
        let mut borders = JsonFields::open(json.key("borders"));
        for (name, edge) in edges {
            if edge.style == BorderStyle::None {
                continue;
            }
            let mut fields = JsonFields::open(borders.key(name));
            push_json_str(fields.key("style"), border_style_name(edge.style));
            if let Some(argb) = edge.color_argb {
                push_css_color(fields.key("color"), argb);
            }
            fields.close();
        }
        borders.close();
    }
    json.close();
}

fn parse_argb(raw: &str) -> Option<u32> {
    u32::from_str_radix(raw, 16).ok()
}

fn parse_border_edge(raw: &str) -> BorderEdge {
    let (name, color) = raw.split_once(':').unwrap_or((raw, ""));
    let style = match name {
        "thin" => BorderStyle::Thin,
        "medium" => BorderStyle::Medium,
        "thick" => BorderStyle::Thick,
        "dashed" => BorderStyle::Dashed,
        "dotted" => BorderStyle::Dotted,
        "double" => BorderStyle::Double,
        _ => return BorderEdge::NONE,
    };
    BorderEdge::new(style, parse_argb(color))
}

fn set_number_format(style: &mut CellStyle, name: &str, vietnamese: bool) {
    let (id, code) = match name {
        "number" => (4, None),
        "percent" => (10, None),
        "currency" if vietnamese => (164, Some("#,##0\\ \"₫\"")),
        "currency" => (164, Some("\"$\"#,##0.00")),
        "date" if vietnamese => (14, None),
        "date" => (164, Some("mm/dd/yyyy")),
        "text" => (49, Some("@")),
        "general" | "" => (0, None),
        custom => (164, Some(custom)),
    };
    style.num_fmt_id = id;
    style.num_fmt_code = code.map(str::to_string);
}

/// Applies one `key=value` formatting change. Keys are written by `encodeStylePatch` in
/// `packages/core/src/backend.ts`; an empty value clears an optional property.
fn apply_style_key(style: &mut CellStyle, key: &str, value: &str, vietnamese: bool) {
    let on = value == "1";
    match key {
        "font" => style.font_family = (!value.is_empty()).then(|| value.to_string()),
        "size" => {
            if let Some(pt) = value.parse::<f32>().ok().filter(|v| v.is_finite()) {
                style.font_size_pt = pt.clamp(1.0, 409.0);
            }
        }
        "b" => style.bold = on,
        "i" => style.italic = on,
        "u" => {
            if !on {
                style.underline = UnderlineStyle::None;
            } else if !style.underline.is_underlined() {
                style.underline = UnderlineStyle::Single;
            }
        }
        "s" => style.strike = on,
        "wrap" => style.wrap_text = on,
        "check" => style.checkbox = on,
        "fg" => style.fg_argb = parse_argb(value),
        "bg" => style.bg_argb = parse_argb(value),
        "indent" => style.indent = value.parse::<u8>().unwrap_or(0).min(15),
        "ha" => {
            style.h_align = match value {
                "left" => HorizontalAlign::Left,
                "center" => HorizontalAlign::Center,
                "right" => HorizontalAlign::Right,
                _ => HorizontalAlign::General,
            }
        }
        "va" => {
            style.v_align = match value {
                "top" => VerticalAlign::Top,
                "bottom" => VerticalAlign::Bottom,
                _ => VerticalAlign::Middle,
            }
        }
        "fmt" => set_number_format(style, value, vietnamese),
        "bt" => style.borders.top = parse_border_edge(value),
        "br" => style.borders.right = parse_border_edge(value),
        "bb" => style.borders.bottom = parse_border_edge(value),
        "bl" => style.borders.left = parse_border_edge(value),
        _ => {}
    }
}

/// Byte ranges of `needle` in `hay`, compared character by character so case folding that changes
/// the byte length of a letter cannot shift a match.
fn find_occurrences(hay: &str, needle: &str, match_case: bool) -> Vec<(usize, usize)> {
    let fold = |c: char| -> Vec<char> {
        if match_case {
            vec![c]
        } else {
            c.to_lowercase().collect()
        }
    };
    let pattern: Vec<Vec<char>> = needle.chars().map(fold).collect();
    if pattern.is_empty() {
        return Vec::new();
    }
    let text: Vec<(usize, Vec<char>)> = hay.char_indices().map(|(i, c)| (i, fold(c))).collect();
    let mut out = Vec::new();
    let mut i = 0;
    while i + pattern.len() <= text.len() {
        if pattern.iter().zip(&text[i..]).all(|(p, (_, c))| p == c) {
            let end = text.get(i + pattern.len()).map_or(hay.len(), |t| t.0);
            out.push((text[i].0, end));
            i += pattern.len();
        } else {
            i += 1;
        }
    }
    out
}

fn replace_occurrences(hay: &str, needle: &str, with: &str, match_case: bool) -> Option<String> {
    let hits = find_occurrences(hay, needle, match_case);
    if hits.is_empty() {
        return None;
    }
    let mut out = String::with_capacity(hay.len());
    let mut at = 0;
    for (start, end) in hits {
        out.push_str(&hay[at..start]);
        out.push_str(with);
        at = end;
    }
    out.push_str(&hay[at..]);
    Some(out)
}

fn numeric_filter_passes(n: f64, op: ComparisonOperator, v1: f64, v2: Option<f64>) -> bool {
    let hi = v2.unwrap_or(v1);
    match op {
        ComparisonOperator::Equal => n == v1,
        ComparisonOperator::NotEqual => n != v1,
        ComparisonOperator::GreaterThan => n > v1,
        ComparisonOperator::GreaterOrEqual => n >= v1,
        ComparisonOperator::LessThan => n < v1,
        ComparisonOperator::LessOrEqual => n <= v1,
        ComparisonOperator::Between => n >= v1 && n <= hi,
        ComparisonOperator::NotBetween => n < v1 || n > hi,
    }
}

/// Row height that fits one line of text at `font_pt`, using the UI scale of 12px for 11pt.
fn line_height_px(font_pt: f32) -> u16 {
    (f64::from(font_pt) * 12.0 / 11.0 * 1.5 + 6.0).ceil() as u16
}

/// Gives rows without a saved height enough room for their largest font, as Excel does on opening.
pub(crate) fn fit_rows_to_fonts(wb: &mut Workbook) {
    let Workbook { sheets, styles, .. } = wb;
    for sheet in sheets {
        let mut tallest: HashMap<RowId, f32> = HashMap::new();
        for (_, _, rid, _, view) in sheet.iter_populated_cells() {
            let pt = styles.get(view.style).font_size_pt;
            if pt > DEFAULT_FONT_SIZE_PT {
                let max = tallest.entry(rid).or_insert(pt);
                *max = max.max(pt);
            }
        }
        for (rid, pt) in tallest {
            let mut metric = sheet.rows.metric_of(rid);
            if !metric.explicitly_sized && metric.size_px < line_height_px(pt) {
                metric.size_px = line_height_px(pt);
                metric.explicitly_sized = true;
                sheet.rows.set_metric(rid, metric);
            }
        }
    }
}

fn clamp_axis_px(px: f64, min: f64) -> u16 {
    if px.is_finite() {
        px.round().clamp(min, MAX_AXIS_SIZE_PX) as u16
    } else {
        min as u16
    }
}

fn js_err(err: WasmEngineError) -> JsValue {
    JsValue::from_str(&err.to_string())
}

#[wasm_bindgen]
impl WorkbookEngine {
    /* ---------------------------------------------------------------- view state */

    /// Switches between the spreadsheet (`false`) and table (`true`) look.
    pub fn set_table_mode(&mut self, table_mode: bool) {
        self.view.table_mode = table_mode;
    }

    /// Tags every drawn cell with its row and column, needed by cell decorator plugins.
    pub fn set_cell_coord_tags(&mut self, enabled: bool) {
        self.view.cell_coord_tags = enabled;
    }

    /// Sets what the selection overlay draws: `active` is `[]` or `[row, col]`, `primary` and `copy`
    /// are `[]` or one range, `extras` holds any number of ranges.
    pub fn set_selection(
        &mut self,
        active: &[u32],
        primary: &[u32],
        extras: &[u32],
        copy: &[u32],
        is_cut: bool,
    ) {
        self.view.active_cell = match *active {
            [r, c] => Some((r, c)),
            _ => None,
        };
        self.view.primary = rect_from(primary);
        self.view.extras = rects_from(extras);
        self.view.copy = rect_from(copy).map(|r| (r, is_cut));
    }

    /// Sets the other users' cursors. `meta` holds `[peer_id, color_slot, sheet_id, top, left,
    /// bottom, right]` per user, in the same order as `names`.
    pub fn set_peers(&mut self, meta: &[u32], names: Vec<String>) {
        self.view.peers = meta
            .as_chunks::<7>()
            .0
            .iter()
            .zip(names)
            .filter_map(|(m, name)| {
                Some(PeerView {
                    peer_id: m[0],
                    color_slot: (m[1] % 12) as u8,
                    sheet_id: u16::try_from(m[2]).ok()?,
                    range: rect_from(&m[3..7])?,
                    name,
                })
            })
            .collect();
    }

    /// Highlights search results given as `[row, col, ...]`; `current` is the index of the active one.
    pub fn set_find_matches(&mut self, cells: &[u32], current: i32) {
        self.view.find = cells
            .as_chunks::<2>()
            .0
            .iter()
            .enumerate()
            .map(|(i, rc)| FindMatchInput {
                row: rc[0],
                col: rc[1],
                is_current: i32::try_from(i) == Ok(current),
            })
            .collect();
    }

    /* ---------------------------------------------------------------- layout */

    /// Makes at least `rows` × `cols` cells available for scrolling and editing. Blank rows and
    /// columns added this way are not saved to the file.
    pub fn ensure_grid(&mut self, sheet: u16, rows: u32, cols: u32) {
        let Some(sheet_id) = self.sheet_id_at(sheet) else {
            return;
        };
        let floor = self.view.grid_floor.entry(sheet_id).or_default();
        floor.0 = floor.0.max(rows.min(EXCEL_MAX_ROWS));
        floor.1 = floor.1.max(cols.min(EXCEL_MAX_COLS));
        self.ensure_min_grid();
        self.ensure_spatials_synced();
    }

    /// `[rows, cols, default_row_px, default_col_px, row_header_px, col_header_px, frozen_rows,
    /// frozen_cols, frozen_width_px, frozen_height_px, total_width_px, total_height_px]`.
    #[must_use]
    pub fn sheet_metrics(&self, sheet: u16) -> Vec<f64> {
        let (Some(store), Some(sp)) = (
            self.wb.sheets.get(sheet as usize),
            self.spatials.get(sheet as usize),
        ) else {
            return Vec::new();
        };
        let table = self.view.table_mode;
        vec![
            f64::from(sp.row_count()),
            f64::from(sp.col_count()),
            f64::from(store.rows.default_size_px()),
            f64::from(store.cols.default_size_px()),
            f64::from(default_row_header_width_px(sp.row_count(), table)),
            f64::from(default_col_header_height_px(table)),
            f64::from(sp.frozen_rows()),
            f64::from(sp.frozen_cols()),
            sp.frozen_width_px() as f64,
            sp.frozen_height_px() as f64,
            sp.total_width_px() as f64,
            sp.total_height_px() as f64,
        ]
    }

    #[must_use]
    pub fn row_offset_px(&self, sheet: u16, row: u32) -> f64 {
        self.spatials
            .get(sheet as usize)
            .map_or(0.0, |s| s.row_offset_px(row) as f64)
    }

    #[must_use]
    pub fn col_offset_px(&self, sheet: u16, col: u32) -> f64 {
        self.spatials
            .get(sheet as usize)
            .map_or(0.0, |s| s.col_offset_px(col) as f64)
    }

    #[must_use]
    pub fn row_height_px(&self, sheet: u16, row: u32) -> f64 {
        self.spatials
            .get(sheet as usize)
            .map_or(0.0, |s| f64::from(s.row_height_px(row)))
    }

    #[must_use]
    pub fn col_width_px(&self, sheet: u16, col: u32) -> f64 {
        self.spatials
            .get(sheet as usize)
            .map_or(0.0, |s| f64::from(s.col_width_px(col)))
    }

    #[must_use]
    pub fn is_row_hidden(&self, sheet: u16, row: u32) -> bool {
        self.spatials
            .get(sheet as usize)
            .is_some_and(|s| s.is_row_hidden(row))
    }

    #[must_use]
    pub fn is_col_hidden(&self, sheet: u16, col: u32) -> bool {
        self.spatials
            .get(sheet as usize)
            .is_some_and(|s| s.is_col_hidden(col))
    }

    /// Row under the content coordinate `y`.
    #[must_use]
    pub fn row_at(&self, sheet: u16, y: f64) -> u32 {
        self.spatials
            .get(sheet as usize)
            .map_or(0, |s| s.row_at_y(y).0)
    }

    /// Column under the content coordinate `x`.
    #[must_use]
    pub fn col_at(&self, sheet: u16, x: f64) -> u32 {
        self.spatials
            .get(sheet as usize)
            .map_or(0, |s| s.col_at_x(x).0)
    }

    /// Shows a new row height while the user is still dragging, without recording an edit.
    pub fn preview_row_height(&mut self, sheet: u16, row: u32, px: f64) {
        if let Some(sp) = self.spatials.get_mut(sheet as usize) {
            sp.update_row_height(row, clamp_axis_px(px, MIN_ROW_HEIGHT_PX));
        }
    }

    /// Shows a new column width while the user is still dragging, without recording an edit.
    pub fn preview_col_width(&mut self, sheet: u16, col: u32, px: f64) {
        if let Some(sp) = self.spatials.get_mut(sheet as usize) {
            sp.update_col_width(col, clamp_axis_px(px, MIN_COL_WIDTH_PX));
        }
    }

    pub fn set_row_height(
        &mut self,
        sheet: u16,
        row: u32,
        px: f64,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_row_height_native(sheet, row, px, now_ms)
            .map_err(js_err)
    }

    pub fn set_col_width(
        &mut self,
        sheet: u16,
        col: u32,
        px: f64,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_col_width_native(sheet, col, px, now_ms)
            .map_err(js_err)
    }

    /// Sizes column `col` to its widest text and returns the new width.
    pub fn auto_fit_col(&mut self, sheet: u16, col: u32, now_ms: f64) -> Result<f64, JsValue> {
        self.auto_fit_col_native(sheet, col, now_ms)
            .map_err(js_err)
    }

    pub fn set_freeze(
        &mut self,
        sheet: u16,
        rows: u32,
        cols: u32,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_freeze_native(sheet, rows, cols, now_ms)
            .map_err(js_err)
    }

    /* ---------------------------------------------------------------- sheets & cells */

    /// Stable worksheet identifiers in tab order. Unlike the index, they are the same for every
    /// user editing the workbook together.
    #[must_use]
    pub fn sheet_ids(&self) -> Vec<u16> {
        self.wb.sheets.iter().map(|s| s.id.0).collect()
    }

    /// Tab colors (`0xAARRGGBB`, `0` when unset) in tab order.
    #[must_use]
    pub fn sheet_tab_colors(&self) -> Vec<u32> {
        self.wb
            .sheets
            .iter()
            .map(|s| s.tab_color_argb.unwrap_or(0))
            .collect()
    }

    /// `1` for each worksheet hidden in the file, in tab order.
    #[must_use]
    pub fn sheet_hidden_flags(&self) -> Vec<u8> {
        self.wb
            .sheets
            .iter()
            .map(|s| u8::from(s.visible != SheetVisibility::Visible))
            .collect()
    }

    /// `[top, left, bottom, right]` of the cells holding data or formatting, `[]` on a blank sheet.
    #[must_use]
    pub fn used_bounds(&self, sheet: u16) -> Vec<u32> {
        self.wb
            .sheets
            .get(sheet as usize)
            .and_then(SheetStore::used_visual_bounds)
            .map_or_else(Vec::new, |r| flat_rect(r).to_vec())
    }

    /// One cell as a JSON `CellSnapshot`.
    #[must_use]
    pub fn cell_snapshot(&self, sheet: u16, row: u32, col: u32) -> String {
        let mut out = String::with_capacity(160);
        self.push_cell_json(&mut out, sheet, row, col);
        out
    }

    /// JSON array of `CellSnapshot`s for the cells of a range that hold data or formatting.
    #[must_use]
    pub fn range_snapshot(&self, sheet: u16, range: &[u32]) -> String {
        let mut cells = Vec::new();
        if let (Some(store), Some(rect)) = (self.wb.sheets.get(sheet as usize), rect_from(range)) {
            store.for_each_cell_in_visual_rect(rect, |r, c, _, _, _| cells.push((r, c)));
        }
        let mut out = String::from("[");
        for (i, (r, c)) in cells.into_iter().enumerate() {
            if i > 0 {
                out.push(',');
            }
            self.push_cell_json(&mut out, sheet, r, c);
        }
        out.push(']');
        out
    }

    /// `[filled, numeric, sum, min, max]` over the union of `ranges`.
    #[must_use]
    pub fn aggregates(&self, sheet: u16, ranges: &[u32]) -> Vec<f64> {
        let rects = rects_from(ranges);
        let mut seen = HashSet::new();
        let (mut filled, mut numeric, mut sum) = (0.0, 0.0, 0.0);
        let (mut min, mut max) = (f64::INFINITY, f64::NEG_INFINITY);
        if let Some(store) = self.wb.sheets.get(sheet as usize) {
            for &rect in &rects {
                store.for_each_cell_in_visual_rect(rect, |r, c, _, _, view| {
                    if view.value.is_empty() || (rects.len() > 1 && !seen.insert((r, c))) {
                        return;
                    }
                    filled += 1.0;
                    if let CellValue::Number(n) = view.value {
                        numeric += 1.0;
                        sum += n;
                        min = min.min(n);
                        max = max.max(n);
                    }
                });
            }
        }
        vec![filled, numeric, round_15_significant(sum), min, max]
    }

    /* ---------------------------------------------------------------- editing */

    /// Groups the edits made until [`Self::end_edit_group`] into one Undo step.
    pub fn begin_edit_group(&mut self) {
        #[cfg(feature = "collab")]
        {
            self.collab.begin_transaction();
            self.collab.defer_projection();
        }
        #[cfg(not(feature = "collab"))]
        self.fallback_undo.begin_group();
    }

    pub fn end_edit_group(&mut self) {
        self.close_edit_group();
        self.settle_after_edits();
    }

    /// Clears values and formulas in `range`, keeping formatting.
    pub fn clear_range(&mut self, sheet: u16, range: &[u32], now_ms: f64) -> Result<(), JsValue> {
        self.clear_range_native(sheet, range, now_ms)
            .map_err(js_err)
    }

    /// Applies formatting. Each line of `patches` is `top left bottom right` followed by
    /// tab-separated `key=value` pairs (see `encodeStylePatch` in `backend.ts`).
    pub fn apply_styles(&mut self, sheet: u16, patches: &str, now_ms: f64) -> Result<(), JsValue> {
        self.apply_styles_native(sheet, patches, now_ms)
            .map_err(js_err)
    }

    /// Copies `source` over `target`, repeating it as needed and shifting relative references.
    pub fn fill_range(
        &mut self,
        sheet: u16,
        source: &[u32],
        target: &[u32],
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.fill_range_native(sheet, source, target, now_ms)
            .map_err(js_err)
    }

    /// Moves the relative references of `formula` by the given number of rows and columns.
    #[must_use]
    pub fn shift_formula(formula: &str, rows: i32, cols: i32) -> String {
        let from = (rows.min(0).unsigned_abs(), cols.min(0).unsigned_abs());
        let to = (rows.max(0).unsigned_abs(), cols.max(0).unsigned_abs());
        translate_shared_formula(formula, from, to)
    }

    /// Sets the note on a cell; `None` or blank text removes it.
    pub fn set_comment(
        &mut self,
        sheet: u16,
        row: u32,
        col: u32,
        text: Option<String>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_comment_native(sheet, row, col, text, now_ms)
            .map_err(js_err)
    }

    /// Merges `range`. Returns `false` for a single cell or when it overlaps a merged range.
    pub fn merge(&mut self, sheet: u16, range: &[u32], now_ms: f64) -> Result<bool, JsValue> {
        self.merge_native(sheet, range, now_ms).map_err(js_err)
    }

    /// Splits every merged range touching `range`. Returns `false` when there is none.
    pub fn unmerge(&mut self, sheet: u16, range: &[u32], now_ms: f64) -> Result<bool, JsValue> {
        self.unmerge_native(sheet, range, now_ms).map_err(js_err)
    }

    /// Merged ranges as a flat array.
    #[must_use]
    pub fn merges(&self, sheet: u16) -> Vec<u32> {
        self.wb
            .sheets
            .get(sheet as usize)
            .map_or_else(Vec::new, |s| {
                s.active_merges()
                    .into_iter()
                    .flat_map(|(_, r)| flat_rect(r))
                    .collect()
            })
    }

    /* ---------------------------------------------------------------- filter, sort, find */

    /// Turns the filter on for `range` (first row is the header), or off when `range` is empty.
    pub fn set_auto_filter(
        &mut self,
        sheet: u16,
        range: &[u32],
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_auto_filter_native(sheet, range, now_ms)
            .map_err(js_err)
    }

    /// Filter range, or `[]` when the filter is off.
    #[must_use]
    pub fn auto_filter_range(&self, sheet: u16) -> Vec<u32> {
        self.filter_rect(sheet)
            .map_or_else(Vec::new, |r| flat_rect(r).to_vec())
    }

    /// Distinct displayed values of a filter column as JSON `FilterValueEntry[]`, unsorted.
    #[must_use]
    pub fn column_values(&self, sheet: u16, col: u32) -> String {
        let mut counts: BTreeMap<String, u32> = BTreeMap::new();
        if let (Some(rows), Some(store)) = (
            self.data_rows(sheet),
            self.wb.sheets.get(sheet as usize),
        ) {
            for r in rows {
                *counts.entry(self.display_at(store, r, col)).or_default() += 1;
            }
        }
        let filter = self.column_filter(sheet, col);
        let mut out = String::from("[");
        for (i, (text, count)) in counts.iter().enumerate() {
            if i > 0 {
                out.push(',');
            }
            let selected = match filter {
                Some(ColumnFilterKind::Values {
                    allowed,
                    include_blanks,
                }) => {
                    if text.is_empty() {
                        *include_blanks
                    } else {
                        allowed.contains(text)
                    }
                }
                _ => true,
            };
            let mut json = JsonFields::open(&mut out);
            push_json_str(json.key("displayText"), text);
            let _ = write!(json.key("count"), "{count}");
            let _ = write!(json.key("selected"), "{selected}");
            json.close();
        }
        out.push(']');
        out
    }

    /// Shows only the rows whose text in `col` is one of `allowed`; `None` removes the condition.
    pub fn filter_column(
        &mut self,
        sheet: u16,
        col: u32,
        allowed: Option<Vec<String>>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.filter_column_native(sheet, col, allowed, now_ms)
            .map_err(js_err)
    }

    #[must_use]
    pub fn is_column_filtered(&self, sheet: u16, col: u32) -> bool {
        self.column_filter(sheet, col).is_some()
    }

    /// `1` ascending, `-1` descending, `0` when the filter column is not sorted.
    #[must_use]
    pub fn column_sort_order(&self, sheet: u16, col: u32) -> i32 {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return 0;
        };
        store
            .auto_filter
            .iter()
            .flat_map(|af| &af.sort_specs)
            .find(|s| store.cols.index_of(s.col) == Some(col))
            .map_or(0, |s| match s.order {
                SortOrder::Ascending => 1,
                SortOrder::Descending => -1,
            })
    }

    /// `[first_row, last_row]` that [`Self::reorder_rows`] acts on, or `[]` when there is no data.
    #[must_use]
    pub fn data_row_span(&self, sheet: u16) -> Vec<u32> {
        self.data_rows(sheet)
            .map_or_else(Vec::new, |r| vec![*r.start(), *r.end()])
    }

    /// Rearranges the data rows so that the `i`-th row of the block receives the cells of row
    /// `order[i]`, then marks `sort_col` as the sorted column. The caller computes `order` because
    /// only the host has locale-aware text collation.
    pub fn reorder_rows(
        &mut self,
        sheet: u16,
        order: &[u32],
        sort_col: u32,
        ascending: bool,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.reorder_rows_native(sheet, order, sort_col, ascending, now_ms)
            .map_err(js_err)
    }

    /// Cells whose displayed text contains `query`, as `[row, col, ...]`. Hidden rows and columns
    /// are skipped.
    #[must_use]
    pub fn find(&self, sheet: u16, query: &str, match_case: bool) -> Vec<u32> {
        let (Some(store), Some(sp)) = (
            self.wb.sheets.get(sheet as usize),
            self.spatials.get(sheet as usize),
        ) else {
            return Vec::new();
        };
        let mut hits: Vec<(u32, u32)> = store
            .iter_populated_cells()
            .into_iter()
            .filter(|(r, c, rid, cid, view)| {
                let text = self.display_text(view, store.get_extra(*rid, *cid));
                !sp.is_row_hidden(*r)
                    && !sp.is_col_hidden(*c)
                    && !find_occurrences(&text, query, match_case).is_empty()
            })
            .map(|(r, c, ..)| (r, c))
            .collect();
        hits.sort_unstable();
        hits.into_iter().flat_map(|(r, c)| [r, c]).collect()
    }

    /// Replaces `query` in the given `[row, col, ...]` cells and returns how many changed. Formula
    /// cells are left alone.
    pub fn replace(
        &mut self,
        sheet: u16,
        cells: &[u32],
        query: &str,
        replacement: &str,
        match_case: bool,
        now_ms: f64,
    ) -> Result<u32, JsValue> {
        self.replace_native(sheet, cells, query, replacement, match_case, now_ms)
            .map_err(js_err)
    }
}

impl WorkbookEngine {
    /// Restores the scrollable blank area after the workbook was rebuilt from its saved rows.
    pub(crate) fn ensure_min_grid(&mut self) {
        for sheet in &mut self.wb.sheets {
            let floor = self
                .view
                .grid_floor
                .get(&sheet.id)
                .copied()
                .unwrap_or_default();
            let r = sheet.rows.len().max(MIN_VIEWPORT_GRID_ROWS).max(floor.0);
            let c = sheet.cols.len().max(MIN_VIEWPORT_GRID_COLS).max(floor.1);
            let _ = sheet.ensure_grid_size(r, c);
        }
    }

    pub(crate) fn close_edit_group(&mut self) {
        #[cfg(feature = "collab")]
        {
            self.collab.commit_transaction();
            self.collab.flush_projection(&mut self.wb);
        }
        #[cfg(not(feature = "collab"))]
        self.fallback_undo.end_group();
    }

    /// Brings formulas, blank rows and layout back in line after a batch of edits.
    fn settle_after_edits(&mut self) {
        #[cfg(feature = "collab")]
        self.reconcile_formulas_if_rematerialized();
        self.ensure_min_grid();
        self.rebuild_all_spatials();
    }

    /// Applies `edits` as one Undo step.
    fn apply_edits(&mut self, edits: Vec<SheetEdit>, now_ms: f64) -> Result<(), WasmEngineError> {
        if edits.is_empty() {
            return Ok(());
        }
        self.update_calc_clock(now_ms);
        self.begin_edit_group();
        let result = edits
            .into_iter()
            .try_for_each(|edit| self.apply_edit(edit, sanitize_now_ms(now_ms)));
        self.end_edit_group();
        result
    }

    #[cfg(feature = "collab")]
    fn apply_edit(&mut self, edit: SheetEdit, now: u64) -> Result<(), WasmEngineError> {
        let mutation = match edit {
            SheetEdit::Style(at, style) => LocalMutation::SetStyle {
                sheet: at.sheet,
                row: at.row,
                col: at.col,
                style,
            },
            SheetEdit::Row(sheet, row, metric) => LocalMutation::SetRowMetric { sheet, row, metric },
            SheetEdit::Col(sheet, col, metric) => LocalMutation::SetColMetric { sheet, col, metric },
            SheetEdit::Freeze(sheet, rows, cols) => LocalMutation::SetFreeze {
                sheet,
                freeze: FreezePanes { rows, cols },
            },
            SheetEdit::AutoFilter(sheet, filter) => LocalMutation::SetAutoFilter { sheet, filter },
            SheetEdit::Comment(at, comment) => LocalMutation::SetComment {
                sheet: at.sheet,
                row: at.row,
                col: at.col,
                comment,
            },
            SheetEdit::Merge(sheet, region) => LocalMutation::AddMerge { sheet, region },
            SheetEdit::Unmerge(sheet, region) => LocalMutation::RemoveMerge { sheet, region },
        };
        self.collab
            .try_apply_local_mutation(&mut self.wb, mutation, now)?;
        Ok(())
    }

    #[cfg(not(feature = "collab"))]
    fn apply_edit(&mut self, edit: SheetEdit, _now: u64) -> Result<(), WasmEngineError> {
        self.record_fallback_step();
        let sheet_id = match &edit {
            SheetEdit::Style(at, _) | SheetEdit::Comment(at, _) => at.sheet,
            SheetEdit::Row(s, ..)
            | SheetEdit::Col(s, ..)
            | SheetEdit::Freeze(s, ..)
            | SheetEdit::AutoFilter(s, _)
            | SheetEdit::Merge(s, _)
            | SheetEdit::Unmerge(s, _) => *s,
        };
        let style_id = match &edit {
            SheetEdit::Style(_, style) => self.wb.styles.intern(style.clone()),
            _ => Default::default(),
        };
        let Some(store) = self.wb.sheet_mut(sheet_id) else {
            return Ok(());
        };
        match edit {
            SheetEdit::Style(at, _) => store.set_style(at.row, at.col, style_id),
            SheetEdit::Row(_, row, metric) => {
                store.rows.set_metric(row, metric);
            }
            SheetEdit::Col(_, col, metric) => {
                store.cols.set_metric(col, metric);
            }
            SheetEdit::Freeze(_, rows, cols) => {
                store.frozen_rows = rows;
                store.frozen_cols = cols;
            }
            SheetEdit::AutoFilter(_, filter) => store.auto_filter = filter,
            SheetEdit::Comment(at, comment) => store.set_comment(at.row, at.col, comment),
            SheetEdit::Merge(_, region) => {
                let _ = store.add_merge(region);
            }
            SheetEdit::Unmerge(_, m) => {
                let range = StableRange::new(m.top_row, m.left_col, m.bottom_row, m.right_col);
                if let Some(rect) = resolve_stable_range(&range, &store.rows, &store.cols) {
                    store.unmerge_intersecting(rect);
                }
            }
        }
        Ok(())
    }

    /// Saves the workbook for Undo unless the current edit group already did.
    #[cfg(not(feature = "collab"))]
    pub(crate) fn record_fallback_step(&mut self) {
        if !self.fallback_undo.recorded_in_group() {
            let snap = self.capture_fallback_snapshot();
            self.fallback_undo.record(snap);
        }
    }

    /// Stable coordinate of a cell, extending the grid when needed. Extending can rebuild the
    /// workbook, so bulk edits ask for their bottom-right cell before reading anything.
    fn coord_at(&mut self, sheet: u16, row: u32, col: u32) -> Result<CellCoord, WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
            return Err(WasmEngineError::CellOutOfBounds { row, col });
        }
        let (rid, cid) = self.wb.sheets[sheet as usize].ensure_cell_ids(row, col)?;
        Ok(CellCoord::new(sheet_id, rid, cid))
    }

    /* ---------------------------------------------------------------- reading */

    pub(crate) fn display_text(&self, view: &CellView, extra: Option<&CellExtra>) -> String {
        let style = self.wb.styles.get(view.style);
        match &view.value {
            CellValue::Empty => extra
                .and_then(|e| e.rich_text.as_deref())
                .map_or_else(String::new, |runs| {
                    runs.iter().map(|run| run.text.as_str()).collect()
                }),
            CellValue::Bool(b) => (if *b { "TRUE" } else { "FALSE" }).to_string(),
            CellValue::Error(err) => err.as_str().to_string(),
            CellValue::Text(sid) => {
                let raw = self.wb.strings.get(*sid);
                match effective_num_fmt_code(style).map(str::trim) {
                    Some(code) if !code.eq_ignore_ascii_case("General") && code != "@" => {
                        format_excel_text(raw, code).text
                    }
                    _ => raw.to_string(),
                }
            }
            CellValue::Number(n) => {
                let code = effective_num_fmt_code(style).unwrap_or("General");
                format_excel_value(*n, code, &self.culture, self.wb.date_system_1904).text
            }
        }
    }

    fn display_at(&self, store: &SheetStore, row: u32, col: u32) -> String {
        store
            .cell_ids_at(row, col)
            .map_or_else(String::new, |(rid, cid)| {
                self.display_text(&store.get_cell(rid, cid), store.get_extra(rid, cid))
            })
    }

    /// Text that recreates the cell's value when typed back into it.
    fn edit_text(&self, value: &CellValue, style: &CellStyle) -> String {
        let decimal = |n: f64| {
            let s = NumberCulture::format_edit_text(n);
            if self.culture.decimal_sep == ',' {
                s
            } else {
                s.replace(',', ".")
            }
        };
        match value {
            CellValue::Empty => String::new(),
            CellValue::Bool(b) => (if *b { "TRUE" } else { "FALSE" }).to_string(),
            CellValue::Error(err) => err.as_str().to_string(),
            CellValue::Number(n) => match number_format_category(style) {
                "percent" => format!("{}%", decimal(round_15_significant(*n * 100.0))),
                "date" => self.date_edit_text(*n).unwrap_or_else(|| decimal(*n)),
                _ => decimal(*n),
            },
            CellValue::Text(sid) => {
                let raw = self.wb.strings.get(*sid);
                let is_text = is_explicit_text_style(style);
                match classify_user_input(
                    raw,
                    &self.culture,
                    self.wb.date_system_1904,
                    is_text,
                    true,
                ) {
                    ClassifiedCellInput::Text { text, .. } if text == raw => raw.to_string(),
                    _ => format!("'{raw}"),
                }
            }
        }
    }

    fn date_edit_text(&self, serial: f64) -> Option<String> {
        if serial < 1.0 {
            return None;
        }
        let (y, m, d, hh, mm, ss) = serial_to_ymdhms(serial, self.wb.date_system_1904)?;
        let mut out = if self.culture.decimal_sep == ',' {
            format!("{d:02}/{m:02}/{y:04}")
        } else {
            format!("{m:02}/{d:02}/{y:04}")
        };
        if (hh, mm, ss) != (0, 0, 0) {
            let _ = write!(out, " {hh:02}:{mm:02}:{ss:02}");
        }
        Some(out)
    }

    fn push_cell_json(&self, out: &mut String, sheet: u16, row: u32, col: u32) {
        let cell = self.wb.sheets.get(sheet as usize).and_then(|store| {
            let (rid, cid) = store.cell_ids_at(row, col)?;
            Some((store.get_cell(rid, cid), store.get_extra(rid, cid)))
        });
        let (view, extra) = cell.unwrap_or_default();
        let style = self.wb.styles.get(view.style);
        let formula = self.get_cell_formula(sheet, row, col);
        let edit = formula
            .clone()
            .unwrap_or_else(|| self.edit_text(&view.value, style));

        let mut json = JsonFields::open(out);
        let _ = write!(json.key("row"), "{row}");
        let _ = write!(json.key("col"), "{col}");
        push_json_str(json.key("rawInput"), &edit);
        push_json_str(json.key("editText"), &edit);
        push_json_str(json.key("displayText"), &self.display_text(&view, extra));
        if let Some(f) = &formula {
            push_json_str(json.key("formula"), f);
        }
        let kind = match view.value {
            CellValue::Empty => "empty",
            CellValue::Number(_) => "number",
            CellValue::Text(_) => "text",
            CellValue::Bool(_) => "boolean",
            CellValue::Error(_) => "error",
        };
        push_json_str(json.key("valueKind"), kind);
        let raw = json.key("rawValue");
        match view.value {
            CellValue::Empty => raw.push_str("null"),
            CellValue::Number(n) => {
                let _ = write!(raw, "{n}");
            }
            CellValue::Bool(b) => {
                let _ = write!(raw, "{b}");
            }
            CellValue::Text(sid) => push_json_str(raw, self.wb.strings.get(sid)),
            CellValue::Error(err) => push_json_str(raw, err.as_str()),
        }
        if let Some(comment) = extra.and_then(|e| e.comment.as_ref()) {
            push_json_str(json.key("comment"), &comment.text);
        }
        push_style_json(json.key("style"), style);
        json.close();
    }

    fn read_record(&self, sheet: u16, row: u32, col: u32) -> CellRecord {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return CellRecord::default();
        };
        let Some((rid, cid)) = store.cell_ids_at(row, col) else {
            return CellRecord::default();
        };
        let view = store.get_cell(rid, cid);
        let formula = self.get_cell_formula(sheet, row, col);
        let coord = CellCoord::new(store.id, rid, cid);
        let computed = formula.is_some()
            || self.calc.is_spill_ghost((store.id, rid, cid)).is_some()
            || self.pending_loaded_spill_ghosts.contains(&coord);
        CellRecord {
            value: if computed {
                CellValue::Empty
            } else {
                view.value
            },
            formula,
            style: self.wb.styles.get(view.style).clone(),
            comment: store.get_comment(rid, cid).cloned(),
        }
    }

    /* ---------------------------------------------------------------- writing */

    /// Runs `write` as one Undo step and recalculates the cells it returns.
    fn edit_cells(
        &mut self,
        now_ms: f64,
        write: impl FnOnce(&mut Self, u64) -> Result<Vec<CellCoord>, WasmEngineError>,
    ) -> Result<(), WasmEngineError> {
        self.update_calc_clock(now_ms);
        self.begin_edit_group();
        #[cfg(not(feature = "collab"))]
        self.record_fallback_step();
        let result = write(self, sanitize_now_ms(now_ms));
        self.close_edit_group();
        let seeds: Vec<_> = result
            .iter()
            .flatten()
            .map(|c| (c.sheet, c.row, c.col))
            .collect();
        self.resync_formulas_and_recalc(&seeds);
        self.ensure_min_grid();
        self.rebuild_all_spatials();
        result.map(|_| ())
    }

    /// Writes `rec`, read at `from`, to `to`, shifting its formula by the distance it moved.
    fn write_record(
        &mut self,
        sheet: u16,
        to: (u32, u32),
        rec: &CellRecord,
        from: (u32, u32),
        now: u64,
    ) -> Result<CellCoord, WasmEngineError> {
        let coord = self.coord_at(sheet, to.0, to.1)?;
        if let Some(formula) = &rec.formula {
            let shifted = translate_shared_formula(formula, from, to);
            self.apply_single_cell_edit(coord.sheet, to.0, to.1, &shifted, now, true)?;
        } else {
            self.retire_formula_if_present(coord);
            self.write_plain_cell_value(coord, rec.value.clone(), None, now)?;
        }
        let current = self.wb.sheets[sheet as usize].get_style(coord.row, coord.col);
        if *self.wb.styles.get(current) != rec.style {
            self.apply_edit(SheetEdit::Style(coord, rec.style.clone()), now)?;
        }
        Ok(coord)
    }

    pub fn set_row_height_native(
        &mut self,
        sheet: u16,
        row: u32,
        px: f64,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let at = self.coord_at(sheet, row, 0)?;
        let mut metric = self.wb.sheets[sheet as usize].rows.metric_of(at.row);
        metric.size_px = clamp_axis_px(px, MIN_ROW_HEIGHT_PX);
        metric.explicitly_sized = true;
        self.apply_edits(vec![SheetEdit::Row(at.sheet, at.row, metric)], now_ms)
    }

    pub fn set_col_width_native(
        &mut self,
        sheet: u16,
        col: u32,
        px: f64,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let at = self.coord_at(sheet, 0, col)?;
        let mut metric = self.wb.sheets[sheet as usize].cols.metric_of(at.col);
        metric.size_px = clamp_axis_px(px, MIN_COL_WIDTH_PX);
        metric.explicitly_sized = true;
        self.apply_edits(vec![SheetEdit::Col(at.sheet, at.col, metric)], now_ms)
    }

    pub fn auto_fit_col_native(
        &mut self,
        sheet: u16,
        col: u32,
        now_ms: f64,
    ) -> Result<f64, WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let store = &self.wb.sheets[sheet as usize];
        let mut width = MIN_COL_WIDTH_PX;
        if let Some(used) = store.used_visual_bounds() {
            let column = VisualRect::normalized(used.top_row, col, used.bottom_row, col);
            store.for_each_cell_in_visual_rect(column, |_, _, rid, cid, view| {
                let text = self.display_text(&view, store.get_extra(rid, cid));
                let style = self.wb.styles.get(view.style);
                let scale = f64::from(style.font_size_pt / DEFAULT_FONT_SIZE_PT)
                    * if style.bold { 1.08 } else { 1.0 };
                let chars = text.lines().map(|l| l.chars().count()).max().unwrap_or(0);
                width = width.max(chars as f64 * 7.5 * scale + 20.0);
            });
        }
        let filtered = self
            .filter_rect(sheet)
            .is_some_and(|r| (r.left_col..=r.right_col).contains(&col));
        if filtered {
            width += 24.0;
        }
        let width = width.min(MAX_AUTO_FIT_PX).round();
        self.set_col_width_native(sheet, col, width, now_ms)?;
        Ok(width)
    }

    pub fn set_freeze_native(
        &mut self,
        sheet: u16,
        rows: u32,
        cols: u32,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let store = &self.wb.sheets[sheet as usize];
        let rows = rows.min(store.rows.len().saturating_sub(1));
        let cols = cols.min(store.cols.len().saturating_sub(1));
        self.apply_edits(vec![SheetEdit::Freeze(sheet_id, rows, cols)], now_ms)
    }

    pub fn clear_range_native(
        &mut self,
        sheet: u16,
        range: &[u32],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let Some(rect) = rect_from(range) else {
            return Ok(());
        };
        let mut cells = Vec::new();
        self.wb.sheets[sheet as usize].for_each_cell_in_visual_rect(rect, |_, _, r, c, view| {
            if !view.value.is_empty() || view.formula.is_some() {
                cells.push(CellCoord::new(sheet_id, r, c));
            }
        });
        if cells.is_empty() {
            return Ok(());
        }
        self.edit_cells(now_ms, |engine, now| {
            for &coord in &cells {
                engine.retire_formula_if_present(coord);
                engine.write_plain_cell_value(coord, CellValue::Empty, None, now)?;
            }
            Ok(cells)
        })
    }

    pub fn apply_styles_native(
        &mut self,
        sheet: u16,
        patches: &str,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let vi = is_vi_locale_id(&self.locale_id);
        let used = self.wb.sheets[sheet as usize].used_visual_bounds();
        let mut styles: BTreeMap<(u32, u32), CellStyle> = BTreeMap::new();
        let mut new_checkboxes = Vec::new();
        for line in patches.lines() {
            let mut parts = line.split('\t');
            let nums: Vec<u32> = parts
                .next()
                .unwrap_or("")
                .split(' ')
                .filter_map(|n| n.parse().ok())
                .collect();
            let Some(mut rect) = rect_from(&nums) else {
                continue;
            };
            let keys: Vec<(&str, &str)> = parts.filter_map(|p| p.split_once('=')).collect();
            if u64::from(rect.row_span()) * u64::from(rect.col_span()) > MAX_STYLED_BLANK_CELLS {
                let Some(u) = used.filter(|u| u.intersects(rect)) else {
                    continue;
                };
                rect.bottom_row = rect.bottom_row.min(u.bottom_row);
                rect.right_col = rect.right_col.min(u.right_col);
            }
            let checks = keys.contains(&("check", "1"));
            let store = &self.wb.sheets[sheet as usize];
            for row in rect.top_row..=rect.bottom_row {
                for col in rect.left_col..=rect.right_col {
                    let view = store
                        .cell_ids_at(row, col)
                        .map(|(r, c)| store.get_cell(r, c))
                        .unwrap_or_default();
                    let style = styles
                        .entry((row, col))
                        .or_insert_with(|| self.wb.styles.get(view.style).clone());
                    for (key, value) in &keys {
                        apply_style_key(style, key, value, vi);
                    }
                    if checks && view.value.is_empty() && view.formula.is_none() {
                        new_checkboxes.push((row, col));
                    }
                }
            }
        }

        if let (Some(row), Some(col)) = (
            styles.keys().map(|k| k.0).max(),
            styles.keys().map(|k| k.1).max(),
        ) {
            self.coord_at(sheet, row, col)?;
        }
        let mut edits = Vec::with_capacity(styles.len());
        let mut tallest: BTreeMap<u32, f32> = BTreeMap::new();
        for ((row, col), style) in styles {
            let coord = self.coord_at(sheet, row, col)?;
            if style.font_size_pt > DEFAULT_FONT_SIZE_PT {
                let pt = tallest.entry(row).or_insert(0.0);
                *pt = pt.max(style.font_size_pt);
            }
            edits.push(SheetEdit::Style(coord, style));
        }
        // Rows grow when the new font does not fit.
        for (row, pt) in tallest {
            let at = self.coord_at(sheet, row, 0)?;
            let mut metric = self.wb.sheets[sheet as usize].rows.metric_of(at.row);
            let needed = line_height_px(pt);
            if metric.size_px < needed {
                metric.size_px = needed;
                metric.explicitly_sized = true;
                edits.push(SheetEdit::Row(sheet_id, at.row, metric));
            }
        }
        if new_checkboxes.is_empty() {
            return self.apply_edits(edits, now_ms);
        }
        self.edit_cells(now_ms, |engine, now| {
            for edit in edits {
                engine.apply_edit(edit, now)?;
            }
            let mut touched = Vec::with_capacity(new_checkboxes.len());
            for (row, col) in new_checkboxes {
                let coord = engine.coord_at(sheet, row, col)?;
                engine.write_plain_cell_value(coord, CellValue::Bool(false), None, now)?;
                touched.push(coord);
            }
            Ok(touched)
        })
    }

    pub fn fill_range_native(
        &mut self,
        sheet: u16,
        source: &[u32],
        target: &[u32],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let (Some(src), Some(dst)) = (rect_from(source), rect_from(target)) else {
            return Ok(());
        };
        self.coord_at(sheet, dst.bottom_row, dst.right_col)?;
        let mut records = HashMap::new();
        for r in src.top_row..=src.bottom_row {
            for c in src.left_col..=src.right_col {
                records.insert((r, c), self.read_record(sheet, r, c));
            }
        }
        let wrap = |at: u32, start: u32, span: u32| {
            start + (i64::from(at) - i64::from(start)).rem_euclid(i64::from(span)) as u32
        };
        self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::new();
            for row in dst.top_row..=dst.bottom_row {
                for col in dst.left_col..=dst.right_col {
                    if src.contains(row, col) {
                        continue;
                    }
                    let from = (
                        wrap(row, src.top_row, src.row_span()),
                        wrap(col, src.left_col, src.col_span()),
                    );
                    let rec = &records[&from];
                    touched.push(engine.write_record(sheet, (row, col), rec, from, now)?);
                }
            }
            Ok(touched)
        })
    }

    pub fn set_comment_native(
        &mut self,
        sheet: u16,
        row: u32,
        col: u32,
        text: Option<String>,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let coord = self.coord_at(sheet, row, col)?;
        let current = self.wb.sheets[sheet as usize]
            .get_comment(coord.row, coord.col)
            .cloned();
        let next = text
            .map(|t| t.trim().to_string())
            .filter(|t| !t.is_empty())
            .map(|text| CellComment {
                text,
                ..current.unwrap_or_default()
            });
        self.apply_edits(vec![SheetEdit::Comment(coord, next)], now_ms)
    }

    pub fn merge_native(
        &mut self,
        sheet: u16,
        range: &[u32],
        now_ms: f64,
    ) -> Result<bool, WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let Some(rect) = rect_from(range).filter(|r| !r.is_single_cell()) else {
            return Ok(false);
        };
        let taken = self.wb.sheets[sheet as usize]
            .active_merges()
            .iter()
            .any(|&(_, m)| m.intersects(rect));
        if taken {
            return Ok(false);
        }
        let top = self.coord_at(sheet, rect.top_row, rect.left_col)?;
        let bottom = self.coord_at(sheet, rect.bottom_row, rect.right_col)?;
        let region = MergedRegion::new(top.row, top.col, bottom.row, bottom.col);
        self.apply_edits(vec![SheetEdit::Merge(top.sheet, region)], now_ms)?;
        Ok(true)
    }

    pub fn unmerge_native(
        &mut self,
        sheet: u16,
        range: &[u32],
        now_ms: f64,
    ) -> Result<bool, WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let Some(rect) = rect_from(range) else {
            return Ok(false);
        };
        let edits: Vec<_> = self.wb.sheets[sheet as usize]
            .active_merges()
            .into_iter()
            .filter(|&(_, m)| m.intersects(rect))
            .map(|(region, _)| SheetEdit::Unmerge(sheet_id, region))
            .collect();
        let found = !edits.is_empty();
        self.apply_edits(edits, now_ms)?;
        Ok(found)
    }

    /* ---------------------------------------------------------------- filter, sort, find */

    fn filter_rect(&self, sheet: u16) -> Option<VisualRect> {
        let store = self.wb.sheets.get(sheet as usize)?;
        let af = store.auto_filter.as_ref()?;
        resolve_stable_range(&af.range, &store.rows, &store.cols)
    }

    fn column_filter(&self, sheet: u16, col: u32) -> Option<&ColumnFilterKind> {
        let store = self.wb.sheets.get(sheet as usize)?;
        store
            .auto_filter
            .as_ref()?
            .column_filters
            .iter()
            .find(|f| store.cols.index_of(f.col) == Some(col))
            .map(|f| &f.kind)
    }

    /// Rows that filter and sort act on: the filter range, or the used area, without its header row.
    fn data_rows(&self, sheet: u16) -> Option<std::ops::RangeInclusive<u32>> {
        let (header, last) = match self.filter_rect(sheet) {
            Some(r) => (r.top_row, r.bottom_row),
            None => {
                let used = self.wb.sheets.get(sheet as usize)?.used_visual_bounds()?;
                (0, used.bottom_row)
            }
        };
        (last > header).then(|| header + 1..=last)
    }

    fn stable_range(&mut self, sheet: u16, r: VisualRect) -> Result<StableRange, WasmEngineError> {
        let a = self.coord_at(sheet, r.top_row, r.left_col)?;
        let b = self.coord_at(sheet, r.bottom_row, r.right_col)?;
        Ok(StableRange::new(a.row, a.col, b.row, b.col))
    }

    pub fn set_auto_filter_native(
        &mut self,
        sheet: u16,
        range: &[u32],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let current = self.filter_rect(sheet);
        let next = rect_from(range);
        if next == current {
            return Ok(());
        }
        let mut edits = Vec::new();
        let filtering = self.wb.sheets[sheet as usize]
            .auto_filter
            .as_ref()
            .is_some_and(|af| !af.column_filters.is_empty());
        if let Some(old) = current.filter(|_| filtering) {
            self.push_row_visibility(&mut edits, sheet, old.top_row + 1..=old.bottom_row, |_| {
                false
            });
        }
        let state = match next {
            Some(rect) => Some(AutoFilterState {
                range: self.stable_range(sheet, rect)?,
                column_filters: Vec::new(),
                sort_specs: Vec::new(),
            }),
            None => None,
        };
        edits.push(SheetEdit::AutoFilter(sheet_id, state));
        self.apply_edits(edits, now_ms)
    }

    pub fn filter_column_native(
        &mut self,
        sheet: u16,
        col: u32,
        allowed: Option<Vec<String>>,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let mut state = match self.wb.sheets[sheet as usize].auto_filter.clone() {
            Some(af) => af,
            None => {
                let Some(mut used) = self.wb.sheets[sheet as usize].used_visual_bounds() else {
                    return Ok(());
                };
                used.top_row = 0;
                used.left_col = used.left_col.min(col);
                used.right_col = used.right_col.max(col);
                AutoFilterState {
                    range: self.stable_range(sheet, used)?,
                    column_filters: Vec::new(),
                    sort_specs: Vec::new(),
                }
            }
        };
        let col_id = self.coord_at(sheet, 0, col)?.col;
        state.column_filters.retain(|f| f.col != col_id);
        if let Some(values) = allowed {
            let mut allowed: HashSet<String> = values.into_iter().collect();
            let include_blanks = allowed.remove("");
            state.column_filters.push(ColumnFilter {
                col: col_id,
                kind: ColumnFilterKind::Values {
                    allowed,
                    include_blanks,
                },
            });
        }

        let store = &self.wb.sheets[sheet as usize];
        let mut edits = Vec::new();
        if let Some(rect) = resolve_stable_range(&state.range, &store.rows, &store.cols) {
            self.push_row_visibility(
                &mut edits,
                sheet,
                rect.top_row + 1..=rect.bottom_row,
                |row| !self.row_passes(store, &state.column_filters, row),
            );
        }
        edits.push(SheetEdit::AutoFilter(sheet_id, Some(state)));
        self.apply_edits(edits, now_ms)
    }

    fn row_passes(&self, store: &SheetStore, filters: &[ColumnFilter], row: u32) -> bool {
        filters.iter().all(|f| {
            let Some(col) = store.cols.index_of(f.col) else {
                return true;
            };
            match &f.kind {
                ColumnFilterKind::Values {
                    allowed,
                    include_blanks,
                } => {
                    let text = self.display_at(store, row, col);
                    if text.is_empty() {
                        *include_blanks
                    } else {
                        allowed.contains(&text)
                    }
                }
                ColumnFilterKind::ContainsText {
                    query,
                    case_sensitive,
                } => {
                    let text = self.display_at(store, row, col);
                    query.is_empty() || !find_occurrences(&text, query, *case_sensitive).is_empty()
                }
                ColumnFilterKind::Numeric {
                    operator,
                    value1,
                    value2,
                } => match store.get_value_at(row, col) {
                    CellValue::Number(n) => numeric_filter_passes(n, *operator, *value1, *value2),
                    _ => false,
                },
            }
        })
    }

    /// Queues row metric changes so that exactly the rows for which `hide` returns true are hidden.
    fn push_row_visibility(
        &self,
        edits: &mut Vec<SheetEdit>,
        sheet: u16,
        rows: std::ops::RangeInclusive<u32>,
        hide: impl Fn(u32) -> bool,
    ) {
        let store = &self.wb.sheets[sheet as usize];
        for row in rows {
            let Some(rid) = store.rows.id_at(row) else {
                break;
            };
            let mut metric = store.rows.metric_of(rid);
            let hidden = hide(row);
            if metric.hidden != hidden {
                metric.hidden = hidden;
                edits.push(SheetEdit::Row(store.id, rid, metric));
            }
        }
    }

    pub fn reorder_rows_native(
        &mut self,
        sheet: u16,
        order: &[u32],
        sort_col: u32,
        ascending: bool,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let Some(rows) = self.data_rows(sheet) else {
            return Ok(());
        };
        let (first, last) = (*rows.start(), *rows.end());
        let mut check = order.to_vec();
        check.sort_unstable();
        if !check.iter().copied().eq(first..=last) {
            return Err(WasmEngineError::InvalidRowOrder);
        }
        let store = &self.wb.sheets[sheet as usize];
        let (left, right) = match self.filter_rect(sheet) {
            Some(r) => (r.left_col, r.right_col),
            None => (0, store.used_visual_bounds().map_or(0, |u| u.right_col)),
        };
        let block = VisualRect::normalized(first, left, last, right);
        if store
            .active_merges()
            .iter()
            .any(|&(_, m)| m.intersects(block))
        {
            return Err(WasmEngineError::SortAcrossMergedCells);
        }

        let mut moves = Vec::new();
        for (row, &from) in (first..=last).zip(order) {
            if row != from {
                for col in left..=right {
                    moves.push((row, from, col, self.read_record(sheet, from, col)));
                }
            }
        }
        let filter = store.auto_filter.clone().map(|mut af| {
            af.sort_specs.clear();
            af.sort_specs
                .extend(store.cols.id_at(sort_col).map(|col| SortSpec {
                    col,
                    order: if ascending {
                        SortOrder::Ascending
                    } else {
                        SortOrder::Descending
                    },
                }));
            af
        });

        self.begin_edit_group();
        let result = self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::with_capacity(moves.len());
            for (row, from, col, rec) in moves {
                let coord = engine.write_record(sheet, (row, col), &rec, (from, col), now)?;
                engine.apply_edit(SheetEdit::Comment(coord, rec.comment), now)?;
                touched.push(coord);
            }
            if filter.is_some() {
                engine.apply_edit(SheetEdit::AutoFilter(sheet_id, filter), now)?;
            }
            Ok(touched)
        });
        // Rows moved under the filter, so which of them it hides has to be worked out again.
        let mut edits = Vec::new();
        let store = &self.wb.sheets[sheet as usize];
        if let Some(af) = store.auto_filter.as_ref() {
            if !af.column_filters.is_empty() {
                self.push_row_visibility(&mut edits, sheet, first..=last, |row| {
                    !self.row_passes(store, &af.column_filters, row)
                });
            }
        }
        let result = result.and_then(|()| self.apply_edits(edits, now_ms));
        self.end_edit_group();
        result
    }

    pub fn replace_native(
        &mut self,
        sheet: u16,
        cells: &[u32],
        query: &str,
        replacement: &str,
        match_case: bool,
        now_ms: f64,
    ) -> Result<u32, WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let store = &self.wb.sheets[sheet as usize];
        let mut edits = Vec::new();
        for rc in cells.as_chunks::<2>().0 {
            let Some((rid, cid)) = store.cell_ids_at(rc[0], rc[1]) else {
                continue;
            };
            let view = store.get_cell(rid, cid);
            if view.formula.is_some() || self.calc.is_spill_ghost((sheet_id, rid, cid)).is_some() {
                continue;
            }
            // Numbers are found by their displayed text, but the stored value is what gets edited:
            // try the plain text first so grouping dots and currency signs do not end up in it.
            let edit = self.edit_text(&view.value, self.wb.styles.get(view.style));
            let next = replace_occurrences(&edit, query, replacement, match_case).or_else(|| {
                let shown = self.display_text(&view, store.get_extra(rid, cid));
                replace_occurrences(&shown, query, replacement, match_case)
            });
            if let Some(text) = next {
                edits.push((rc[0], rc[1], text));
            }
        }
        if edits.is_empty() {
            return Ok(0);
        }
        let count = edits.len() as u32;
        self.edit_cells(now_ms, |engine, now| {
            edits
                .iter()
                .map(|(row, col, text)| {
                    engine.apply_single_cell_edit(sheet_id, *row, *col, text, now, true)
                })
                .collect()
        })?;
        Ok(count)
    }
}
