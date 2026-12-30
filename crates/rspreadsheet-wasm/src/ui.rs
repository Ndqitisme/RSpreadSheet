//! Everything a grid UI needs from [`WorkbookEngine`] besides cell input and rendering: cell
//! snapshots, formatting, merges, freeze panes, row/column sizes, filter, sort, find & replace,
//! comments, layout queries and selection overlays.
//!
//! The JavaScript side keeps no copy of the workbook. Structured results are returned as JSON whose
//! shape matches the TypeScript types in `packages/core/src/backend.ts`; ranges are passed as flat
//! `[top, left, bottom, right]` arrays.

mod clip;
mod clip_rules;
pub(crate) mod outline;
mod series;
pub(crate) mod structure;

pub(crate) use clip::{for_each_reference, Clip};

use std::borrow::Cow;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::fmt::Write as _;

use rspreadsheet_layout::{
    FindMatchInput, PeerOverlayInput, RenderFrameInput, default_col_header_height_px,
    default_row_header_width_px,
};
use rspreadsheet_locale::{LocaleId, is_date_num_fmt, serial_to_ymdhms};
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    AnchorPoint, AutoFilterState, AxisMetric, BorderEdge, BorderStyle, CellComment, CellExtra,
    CellView, ColumnFilter, ColumnFilterKind, ConditionalFormatRule, DataValidationRule, DefinedName,
    DrawingAnchor, DrawingEdit, DrawingKind, DrawingPlacement, EMU_PER_PX, HorizontalAlign, Hyperlink, MediaId,
    MergedRegion, OUTLINE_SUMMARY_ABOVE, PageSetup, RuleId, SheetDrawing, SortOrder, StableRange, StyleId,
    UnderlineStyle, VerticalAlign, outline_groups, resolve_stable_range,
};
use rspreadsheet_xlsx::inflate_media_asset;
use rspreadsheet_xlsx::xlsx::translate_shared_formula;

/// Shifts local same-sheet relative references when rearranging rows on `own_sheet_name`
/// (`sort_range` / `remove_duplicates`), while keeping cross-sheet (`Other!A2`) and external
/// workbook (`[1]Sheet1!Z2`, `'C:\Data\[Book.xlsx]Sheet1'!A2`) references anchored to their
/// target rows — matching Excel's `Range.Sort` formula shifting semantics.
fn translate_sorted_row_formula(
    formula: &str,
    own_sheet_name: &str,
    from: (u32, u32),
    to: (u32, u32),
) -> String {
    use rspreadsheet_model::formula_refs::{
        AxisRef, FormulaPiece, is_external_sheet_piece, split_formula_refs,
    };
    if from == to || formula.is_empty() {
        return formula.to_string();
    }
    let shift_axis = |(idx, abs): AxisRef, src: u32, dst: u32, limit: u32| -> Option<AxisRef> {
        if abs {
            return Some((idx, abs));
        }
        let moved = i64::from(idx) + i64::from(dst) - i64::from(src);
        u32::try_from(moved).ok().filter(|&i| i < limit).map(|i| (i, abs))
    };

    let pieces = split_formula_refs(formula);
    let mut out = String::with_capacity(formula.len());
    let mut foreign_sheet_active = false;
    let mut prev_was_foreign_colon = false;
    for piece in pieces {
        match piece {
            FormulaPiece::Sheet(s) => {
                let is_foreign = if is_external_sheet_piece(s) || prev_was_foreign_colon {
                    true
                } else if let Some(body) = s.strip_suffix('!') {
                    let unquoted = rspreadsheet_model::unquote_sheet_name(body);
                    !rspreadsheet_model::excel_names_eq_ignore_case(
                        unquoted.as_deref().unwrap_or(body),
                        own_sheet_name,
                    )
                } else {
                    false
                };
                foreign_sheet_active = is_foreign;
                prev_was_foreign_colon = false;
                out.push_str(s);
            }
            FormulaPiece::Cell { row, col } => {
                prev_was_foreign_colon = false;
                if foreign_sheet_active {
                    out.push_str(&piece.to_string());
                } else {
                    match shift_axis(row, from.0, to.0, EXCEL_MAX_ROWS)
                        .zip(shift_axis(col, from.1, to.1, EXCEL_MAX_COLS))
                    {
                        Some((r, c)) => out.push_str(&FormulaPiece::Cell { row: r, col: c }.to_string()),
                        None => out.push_str("#REF!"),
                    }
                }
            }
            FormulaPiece::Rows { from: r1, op, to: r2 } => {
                prev_was_foreign_colon = false;
                if foreign_sheet_active {
                    out.push_str(&piece.to_string());
                } else {
                    match shift_axis(r1, from.0, to.0, EXCEL_MAX_ROWS)
                        .zip(shift_axis(r2, from.0, to.0, EXCEL_MAX_ROWS))
                    {
                        Some((a, b)) => {
                            out.push_str(&FormulaPiece::Rows { from: a, op, to: b }.to_string());
                        }
                        None => out.push_str("#REF!"),
                    }
                }
            }
            FormulaPiece::Cols { from: c1, op, to: c2 } => {
                prev_was_foreign_colon = false;
                if foreign_sheet_active {
                    out.push_str(&piece.to_string());
                } else {
                    match shift_axis(c1, from.1, to.1, EXCEL_MAX_COLS)
                        .zip(shift_axis(c2, from.1, to.1, EXCEL_MAX_COLS))
                    {
                        Some((a, b)) => {
                            out.push_str(&FormulaPiece::Cols { from: a, op, to: b }.to_string());
                        }
                        None => out.push_str("#REF!"),
                    }
                }
            }
            FormulaPiece::Text(":") => {
                if foreign_sheet_active {
                    prev_was_foreign_colon = true;
                }
                out.push(':');
            }
            other => {
                foreign_sheet_active = false;
                prev_was_foreign_colon = false;
                out.push_str(&other.to_string());
            }
        }
    }
    out
}

#[cfg(feature = "collab")]
use rspreadsheet_collab::{FreezePanes, Record, RecordKey};

use super::filter::{column_tests, evaluate_column_test_refs_mask, row_passes};
use super::*;

/// Smallest row height and column width a user can set.
const MIN_ROW_HEIGHT_PX: f64 = 20.0;
const MIN_COL_WIDTH_PX: f64 = 36.0;
const MAX_AXIS_SIZE_PX: f64 = 2_000.0;
const MAX_AUTO_FIT_PX: f64 = 420.0;
/// Excel's highest row, 409 points.
const MAX_ROW_FIT_PX: f64 = 545.0;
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
    /// Per-sheet `(show_gridlines, show_formulas)` view flags preserved across CRDT rematerialization.
    pub(crate) sheet_view_flags: HashMap<SheetId, (bool, bool)>,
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

    /// Other users' cursors on one sheet, matched strictly by stable [`SheetId`].
    pub(crate) fn peer_overlays(&self, sheet_id: SheetId) -> Vec<PeerOverlayInput<'_>> {
        self.peers
            .iter()
            .filter(|p| p.sheet_id == sheet_id.0)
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
pub(crate) enum SheetEdit {
    Style(CellCoord, CellStyle),
    Row(SheetId, RowId, AxisMetric),
    BulkRowVisibility {
        sheet: SheetId,
        start_row: u32,
        row_count: u32,
        next_packed: Vec<u64>,
    },
    Col(SheetId, ColId, AxisMetric),
    Freeze(SheetId, u32, u32),
    AutoFilter(SheetId, Option<AutoFilterState>),
    Comment(CellCoord, Option<CellComment>),
    Merge(SheetId, MergedRegion),
    Unmerge(SheetId, MergedRegion),
    ConditionalFormat(SheetId, RuleId, Option<ConditionalFormatRule>),
    Validation(SheetId, RuleId, Option<DataValidationRule>),
    Hyperlink(CellCoord, Option<Hyperlink>),
    Name(Option<SheetId>, String, Option<DefinedName>),
    PageSetup(SheetId, Box<PageSetup>),
    /// Drawing id and where it goes; `None` deletes it.
    Drawing(SheetId, u32, Option<DrawingPlacement>),
    /// A chart, put on the sheet or in the place of the drawing with its id.
    Chart(SheetId, Box<SheetDrawing>),
}

/// What people working together are told about the chart in `drawing`.
#[cfg(feature = "collab")]
pub(crate) fn chart_record(drawing: &SheetDrawing) -> Option<Record> {
    let chart = drawing.chart.as_ref()?;
    let inserted = drawing.source_part.is_none().then(|| drawing.placement());
    Some(Record::Chart(Box::new((inserted, (**chart).clone()))))
}

#[inline]
pub(crate) fn pack_row_vis_nibble(m: AxisMetric) -> u64 {
    u64::from(m.hidden)
        | (u64::from(m.hidden_by_hand) << 1)
        | (u64::from(m.hidden_by_filter) << 2)
        | (u64::from(m.collapsed) << 3)
}

/// `metric` with the visibility packed for line `idx`.
#[inline]
pub(crate) fn with_row_vis_nibble(metric: AxisMetric, packed: &[u64], idx: u32) -> AxisMetric {
    let word = packed.get((idx / 16) as usize).copied().unwrap_or(0);
    let nib = (word >> ((idx % 16) * 4)) & 0xF;
    AxisMetric {
        hidden: (nib & 1) != 0,
        hidden_by_hand: (nib & 2) != 0,
        hidden_by_filter: (nib & 4) != 0,
        collapsed: (nib & 8) != 0,
        ..metric
    }
}

#[cfg(feature = "collab")]
pub(crate) fn capture_sheet_row_visibility_packed(store: &SheetStore) -> Vec<u64> {
    let len = store.rows.len();
    let mut packed = vec![0u64; (len as usize).div_ceil(16)];
    let custom_cnt = store.rows.custom_metric_count();
    if custom_cnt == 0 {
        return packed;
    }
    if custom_cnt.saturating_mul(4) < len as usize {
        for rid in store.rows.custom_metric_ids() {
            if let Some(idx) = store.rows.index_of(rid) {
                let nib = pack_row_vis_nibble(store.rows.metric_of(rid));
                if nib != 0 {
                    let i = idx as usize;
                    packed[i / 16] |= nib << ((i % 16) * 4);
                }
            }
        }
    } else {
        for (idx, &rid) in store.rows.as_slice().iter().enumerate() {
            let nib = pack_row_vis_nibble(store.rows.metric_of(rid));
            if nib != 0 {
                packed[idx / 16] |= nib << ((idx % 16) * 4);
            }
        }
    }
    packed
}

pub(crate) fn apply_packed_row_visibility(
    store: &mut SheetStore,
    start_row: u32,
    row_count: u32,
    packed: &[u64],
) {
    let max_len = store.rows.len();
    if start_row >= max_len || row_count == 0 {
        return;
    }
    let count = row_count.min(max_len - start_row);
    for off in 0..count {
        let Some(rid) = store.rows.id_at(start_row + off) else {
            break;
        };
        let cur = store.rows.metric_of(rid);
        let next = with_row_vis_nibble(cur, packed, off);
        if next != cur {
            store.rows.set_metric(rid, next);
        }
    }
}

/// Contents and formatting of one cell, detached from its position.
#[derive(Clone, Default)]
pub(crate) struct CellRecord {
    value: CellValue,
    /// Localized formula text with the leading `=`.
    pub(crate) formula: Option<String>,
    /// `Some((is_dynamic_array, is_cse_array, array_ref, unshifted))` when `formula` is an
    /// unparseable verbatim formula preserved outside `CalcGraph`.
    verbatim_meta: Option<(bool, bool, Option<VisualRect>, bool)>,
    /// `Some((is_cse_array, loaded_is_dynamic_array, loaded_array_ref))` for bound formulas.
    bound_meta: Option<(bool, bool, Option<VisualRect>)>,
    pub(crate) style: CellStyle,
    pub(crate) comment: Option<CellComment>,
    pub(crate) link: Option<Hyperlink>,
}

pub(crate) fn rect_from(flat: &[u32]) -> Option<VisualRect> {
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

pub(crate) fn rects_from(flat: &[u32]) -> Vec<VisualRect> {
    flat.as_chunks::<4>().0.iter().filter_map(|r| rect_from(r)).collect()
}

pub(crate) fn flat_rect(r: VisualRect) -> [u32; 4] {
    [r.top_row, r.left_col, r.bottom_row, r.right_col]
}

pub(crate) fn push_json_str(out: &mut String, s: &str) {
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

pub(crate) fn time_edit_text(serial: f64) -> Option<String> {
    if !serial.is_finite() || !(0.0..1.0).contains(&serial) {
        return None;
    }
    const MS_PER_DAY: u64 = 86_400_000;
    let total_ms = ((serial * (MS_PER_DAY as f64)).round() as u64).min(MS_PER_DAY - 1);
    let total_secs = (total_ms / 1_000) as u32;
    let rem_ms = (total_ms % 1_000) as u32;
    let h = total_secs / 3600;
    let m = (total_secs / 60) % 60;
    let s = total_secs % 60;
    Some(if rem_ms != 0 {
        let frac = format!("{rem_ms:03}");
        let trimmed = frac.trim_end_matches('0');
        format!("{h:02}:{m:02}:{s:02}.{trimmed}")
    } else if s == 0 {
        format!("{h:02}:{m:02}")
    } else {
        format!("{h:02}:{m:02}:{s:02}")
    })
}

pub(crate) fn push_css_color(out: &mut String, argb: u32) {
    let _ = write!(out, "\"#{:06X}\"", argb & 0x00FF_FFFF);
}

pub(crate) fn effective_num_fmt_code(style: &CellStyle) -> Option<&str> {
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
pub(crate) struct JsonFields<'a> {
    out: &'a mut String,
    first: bool,
}

impl<'a> JsonFields<'a> {
    pub(crate) fn open(out: &'a mut String) -> Self {
        out.push('{');
        Self { out, first: true }
    }

    pub(crate) fn key(&mut self, name: &str) -> &mut String {
        if !self.first {
            self.out.push(',');
        }
        self.first = false;
        let _ = write!(self.out, "\"{name}\":");
        self.out
    }

    /// The text written so far, to continue the value of the last key.
    pub(crate) fn out(&mut self) -> &mut String {
        self.out
    }

    pub(crate) fn close(self) {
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

fn set_number_format(style: &mut CellStyle, name: &str, locale: LocaleId) {
    let (id, code) = match name {
        "number" => (4, None),
        "percent" => (10, None),
        "currency" => match locale {
            LocaleId::ViVn => (164, Some("#,##0\\ \"₫\"")),
            LocaleId::ZhCn => (164, Some("\"¥\"#,##0.00")),
            LocaleId::EnUs => (164, Some("\"$\"#,##0.00")),
        },
        "date" => match locale {
            LocaleId::ViVn => (14, None),
            LocaleId::ZhCn => (164, Some("yyyy/m/d")),
            LocaleId::EnUs => (164, Some("mm/dd/yyyy")),
        },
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
    let locale = if vietnamese {
        LocaleId::ViVn
    } else {
        LocaleId::EnUs
    };
    apply_style_key_for_locale(style, key, value, locale);
}

fn apply_style_key_for_locale(style: &mut CellStyle, key: &str, value: &str, locale: LocaleId) {
    apply_style_key_with_default(style, &CellStyle::default(), key, value, locale);
}

fn apply_style_key_with_default(
    style: &mut CellStyle,
    default_style: &CellStyle,
    key: &str,
    value: &str,
    locale: LocaleId,
) {
    let on = value == "1";
    match key {
        "reset" | "clear" => {
            if on {
                *style = default_style.clone();
            }
        }
        "font" => {
            style.font_family = if value.is_empty()
                || value.eq_ignore_ascii_case("null")
                || value.eq_ignore_ascii_case("default")
            {
                default_style.font_family.clone()
            } else {
                Some(value.to_string())
            };
        }
        "size" => {
            if value.is_empty()
                || value == "0"
                || value.eq_ignore_ascii_case("null")
                || value.eq_ignore_ascii_case("default")
            {
                style.font_size_pt = default_style.font_size_pt;
            } else if let Some(pt) = value.parse::<f32>().ok().filter(|v| v.is_finite() && *v > 0.0)
            {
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
        "fmt" => set_number_format(style, value, locale),
        "bt" => style.borders.top = parse_border_edge(value),
        "br" => style.borders.right = parse_border_edge(value),
        "bb" => style.borders.bottom = parse_border_edge(value),
        "bl" => style.borders.left = parse_border_edge(value),
        _ => {}
    }
}

/// Reusable flat scratch buffers for Unicode case-insensitive substring matching (zero per-cell
/// `Vec<Vec<char>>` allocations!).
#[derive(Default)]
struct UnicodeFoldScratch {
    chars: Vec<char>,
    /// Per haystack char: `(byte_offset, folded_start, folded_end)` into `self.chars`.
    spans: Vec<(usize, u32, u32)>,
}

/// Precompiled substring matcher hoisted outside `WorkbookEngine::find()` / `replace_native()`:
/// - Case-sensitive: zero-alloc `str::contains` / `str::match_indices`.
/// - Case-insensitive ASCII on ASCII haystack: zero-alloc byte scan (`eq_ignore_ascii_case`).
/// - Case-insensitive Unicode: single reused flat buffer (`UnicodeFoldScratch`), exact character
///   comparison so multi-byte / multi-char case folds (`İ`, `ß`, Vietnamese diacritics) never shift.
enum NeedleMatcher<'a> {
    Empty,
    Exact(&'a str),
    CaseInsensitive {
        ascii_bytes: Option<&'a [u8]>,
        /// Flattened lowercased chars of each needle char.
        folded_chars: Vec<char>,
        /// `(folded_start, folded_end)` slice into `folded_chars` for each original needle char.
        char_spans: Vec<(u32, u32)>,
    },
}

impl<'a> NeedleMatcher<'a> {
    fn compile(needle: &'a str, match_case: bool) -> Self {
        if needle.is_empty() {
            return Self::Empty;
        }
        if match_case {
            return Self::Exact(needle);
        }
        let ascii_bytes = needle.is_ascii().then_some(needle.as_bytes());
        let mut folded_chars = Vec::with_capacity(needle.len());
        let mut char_spans = Vec::with_capacity(needle.len());
        for c in needle.chars() {
            let start = folded_chars.len() as u32;
            folded_chars.extend(c.to_lowercase());
            let end = folded_chars.len() as u32;
            char_spans.push((start, end));
        }
        Self::CaseInsensitive {
            ascii_bytes,
            folded_chars,
            char_spans,
        }
    }

    fn contains_in(&self, hay: &str, scratch: &mut UnicodeFoldScratch) -> bool {
        match self {
            Self::Empty => false,
            Self::Exact(needle) => hay.contains(needle),
            Self::CaseInsensitive {
                ascii_bytes: Some(nb),
                ..
            } if hay.is_ascii() => {
                let hb = hay.as_bytes();
                let nlen = nb.len();
                hb.len() >= nlen && hb.windows(nlen).any(|w| w.eq_ignore_ascii_case(nb))
            }
            Self::CaseInsensitive {
                folded_chars,
                char_spans,
                ..
            } => {
                Self::fold_haystack(hay, scratch);
                let pat_len = char_spans.len();
                if scratch.spans.len() < pat_len {
                    return false;
                }
                let max_i = scratch.spans.len() - pat_len;
                for i in 0..=max_i {
                    if Self::matches_at(i, folded_chars, char_spans, scratch) {
                        return true;
                    }
                }
                false
            }
        }
    }

    fn find_all_in(
        &self,
        hay: &str,
        scratch: &mut UnicodeFoldScratch,
        out: &mut Vec<(usize, usize)>,
    ) {
        out.clear();
        match self {
            Self::Empty => {}
            Self::Exact(needle) => {
                for (start, m) in hay.match_indices(needle) {
                    out.push((start, start + m.len()));
                }
            }
            Self::CaseInsensitive {
                ascii_bytes: Some(nb),
                ..
            } if hay.is_ascii() => {
                let hb = hay.as_bytes();
                let nlen = nb.len();
                let mut i = 0;
                while i + nlen <= hb.len() {
                    if hb[i..i + nlen].eq_ignore_ascii_case(nb) {
                        out.push((i, i + nlen));
                        i += nlen;
                    } else {
                        i += 1;
                    }
                }
            }
            Self::CaseInsensitive {
                folded_chars,
                char_spans,
                ..
            } => {
                Self::fold_haystack(hay, scratch);
                let pat_len = char_spans.len();
                let mut i = 0;
                while i + pat_len <= scratch.spans.len() {
                    if Self::matches_at(i, folded_chars, char_spans, scratch) {
                        let start = scratch.spans[i].0;
                        let end = scratch
                            .spans
                            .get(i + pat_len)
                            .map_or(hay.len(), |t| t.0);
                        out.push((start, end));
                        i += pat_len;
                    } else {
                        i += 1;
                    }
                }
            }
        }
    }

    fn fold_haystack(hay: &str, scratch: &mut UnicodeFoldScratch) {
        scratch.chars.clear();
        scratch.spans.clear();
        for (byte_idx, c) in hay.char_indices() {
            let start = scratch.chars.len() as u32;
            scratch.chars.extend(c.to_lowercase());
            let end = scratch.chars.len() as u32;
            scratch.spans.push((byte_idx, start, end));
        }
    }

    #[inline]
    fn matches_at(
        pos: usize,
        pat_chars: &[char],
        pat_spans: &[(u32, u32)],
        scratch: &UnicodeFoldScratch,
    ) -> bool {
        for (k, &(ps, pe)) in pat_spans.iter().enumerate() {
            let (_, hs, he) = scratch.spans[pos + k];
            if pat_chars[ps as usize..pe as usize] != scratch.chars[hs as usize..he as usize] {
                return false;
            }
        }
        true
    }
}

fn replace_with_matcher(
    hay: &str,
    matcher: &NeedleMatcher<'_>,
    with: &str,
    scratch: &mut UnicodeFoldScratch,
    hits: &mut Vec<(usize, usize)>,
) -> Option<String> {
    matcher.find_all_in(hay, scratch, hits);
    if hits.is_empty() {
        return None;
    }
    let mut out = String::with_capacity(hay.len());
    let mut at = 0;
    for &(start, end) in hits.iter() {
        out.push_str(&hay[at..start]);
        out.push_str(with);
        at = end;
    }
    out.push_str(&hay[at..]);
    Some(out)
}

#[inline]
pub(crate) fn is_plain_text_display_style(style: &CellStyle) -> bool {
    match effective_num_fmt_code(style).map(str::trim) {
        None => true,
        Some(code) => code.eq_ignore_ascii_case("General") || code == "@",
    }
}

/// Text a cell shows.
pub(crate) fn shown_text(
    wb: &Workbook,
    culture: &NumberCulture,
    view: &CellView,
    extra: Option<&CellExtra>,
) -> String {
    let style = wb.styles.get(view.style);
    match &view.value {
        CellValue::Empty => extra
            .and_then(|e| e.rich_text.as_deref())
            .map_or_else(String::new, |runs| {
                runs.iter().map(|run| run.text.as_str()).collect()
            }),
        CellValue::Bool(b) => (if *b { "TRUE" } else { "FALSE" }).to_string(),
        CellValue::Error(err) => err.as_str().to_string(),
        CellValue::Text(sid) => {
            let raw = wb.strings.get(*sid);
            match effective_num_fmt_code(style).map(str::trim) {
                Some(code) if !code.eq_ignore_ascii_case("General") && code != "@" => {
                    format_excel_text(raw, code).text
                }
                _ => raw.to_string(),
            }
        }
        CellValue::Number(n) => {
            let code = effective_num_fmt_code(style).unwrap_or("General");
            format_excel_value(*n, code, culture, wb.date_system_1904).text
        }
    }
}

pub(crate) fn shown_text_at(
    wb: &Workbook,
    culture: &NumberCulture,
    store: &SheetStore,
    row: u32,
    col: u32,
) -> String {
    store
        .cell_ids_at(row, col)
        .map_or_else(String::new, |(rid, cid)| {
            shown_text(wb, culture, &store.get_cell(rid, cid), store.get_extra(rid, cid))
        })
}

/// Tells the rows a file keeps hidden by hand from those its filter hides: the format does not.
pub(crate) fn mark_rows_hidden_by_hand(wb: &mut Workbook, culture: &NumberCulture) {
    let mut by_hand = Vec::new();
    let mut by_filter = Vec::new();
    for (i, store) in wb.sheets.iter().enumerate() {
        if store.rows.custom_metric_count() == 0 {
            continue;
        }
        // Without the dates a period stood for, or the formulas of icon rules, the file does not tell
        // which rows the filter let through: the reader has marked them all as hidden by it.
        let is_open = |f: &ColumnFilter| match &f.kind {
            ColumnFilterKind::Period { period, window } => window.is_none() && period.months().is_none(),
            ColumnFilterKind::Icon { .. } | ColumnFilterKind::ForeignIcon { .. } => true,
            _ => false,
        };
        let active_filter = store
            .auto_filter
            .as_ref()
            .filter(|af| !af.column_filters.is_empty() && !af.column_filters.iter().any(is_open))
            .and_then(|af| {
                let rect = resolve_stable_range(&af.range, &store.rows, &store.cols)?;
                let rows = rect.top_row + 1..=rect.bottom_row;
                let tests = column_tests(wb, store, af, &rows, None);
                Some((rows, tests))
            });
        for (row, rid) in store.rows.iter() {
            if !store.rows.metric_of(rid).hidden {
                continue;
            }
            match &active_filter {
                Some((rows, tests)) if rows.contains(&row) => {
                    if row_passes(wb, culture, store, tests, row) {
                        by_hand.push((i, rid));
                    } else {
                        by_filter.push((i, rid));
                    }
                }
                // The reader marks the rows that the filter of a table hides.
                _ if store.rows.metric_of(rid).hidden_by_filter => {}
                _ => {
                    by_hand.push((i, rid));
                }
            }
        }
    }
    for (i, rid) in by_hand {
        let rows = &mut wb.sheets[i].rows;
        let mut metric = rows.metric_of(rid);
        metric.hidden_by_hand = true;
        metric.hidden_by_filter = false;
        rows.set_metric(rid, metric);
    }
    for (i, rid) in by_filter {
        let rows = &mut wb.sheets[i].rows;
        let mut metric = rows.metric_of(rid);
        metric.hidden_by_hand = false;
        metric.hidden_by_filter = true;
        rows.set_metric(rid, metric);
    }
    // Rows of a group the file marks as shut stay hidden when the filter lets them through.
    for i in 0..wb.sheets.len() {
        let above = wb.unknown_parts.outline_flags(wb.sheets[i].id) & OUTLINE_SUMMARY_ABOVE != 0;
        let rows = &mut wb.sheets[i].rows;
        for g in outline_groups(rows, above) {
            if !g.collapsed {
                continue;
            }
            for row in g.first..=g.last {
                if let Some(rid) = rows.id_at(row) {
                    let metric = rows.metric_of(rid);
                    rows.set_metric(rid, AxisMetric { hidden_by_hand: true, ..metric });
                }
            }
        }
    }
}

/// Row height that fits one line of text at `font_pt`, using the UI scale of 12px for 11pt.
fn line_height_px(font_pt: f32) -> u16 {
    (f64::from(font_pt) * 12.0 / 11.0 * 1.5 + 6.0).ceil() as u16
}

/// Gives rows without a saved height enough room for their largest font, as Excel does on opening.
///
/// Inspects row-level Boyer-Moore `default_style` + `other_styles` directly on [`DenseNumericRow`]
/// and [`DenseMixedRow`] (`O(stored_rows)` instead of `O(all_cells)`), skipping explicitly sized
/// rows and leaving uniform default-font rows untouched so Fenwick trees stay on their fast path.
pub(crate) fn fit_rows_to_fonts(wb: &mut Workbook) {
    let Workbook { sheets, styles, .. } = wb;
    let mut tall_px_by_style: Vec<u16> = Vec::with_capacity(styles.len());
    let mut any_tall = false;
    for idx in 0..styles.len() {
        let px = u16::try_from(idx)
            .ok()
            .map(|id| styles.get(StyleId(id)).font_size_pt)
            .filter(|&pt| pt > DEFAULT_FONT_SIZE_PT)
            .map_or(0, line_height_px);
        if px > 0 {
            any_tall = true;
        }
        tall_px_by_style.push(px);
    }
    if !any_tall {
        return;
    }

    for sheet in sheets {
        let mut to_resize: Vec<(RowId, u16)> = Vec::new();
        for rid in sheet.iter_stored_row_ids() {
            let metric = sheet.rows.metric_of(rid);
            if metric.explicitly_sized {
                continue;
            }
            let mut max_px = 0u16;
            if let Some(dense) = sheet.dense_numeric_row(rid) {
                let pop = dense.valid_count();
                if pop == 0 {
                    continue;
                }
                let def_style = dense.default_style();
                let def_px = tall_px_by_style
                    .get(def_style.0 as usize)
                    .copied()
                    .unwrap_or(0);
                let others = dense.other_styles();
                if def_px > 0 {
                    let def_used = (pop as usize) > others.len()
                        || (0..dense.values().len())
                            .any(|i| dense.is_valid_at(i) && dense.style_at(i) == def_style);
                    if def_used {
                        max_px = def_px;
                    }
                }
                for &(off, st) in others {
                    let px = tall_px_by_style.get(st.0 as usize).copied().unwrap_or(0);
                    if px > max_px && dense.is_valid_at(off as usize) {
                        max_px = px;
                    }
                }
            } else if let Some(mixed) = sheet.dense_mixed_row(rid) {
                let pop = mixed.populated_count();
                if pop == 0 {
                    continue;
                }
                let def_style = mixed.default_style();
                let def_px = tall_px_by_style
                    .get(def_style.0 as usize)
                    .copied()
                    .unwrap_or(0);
                let others = mixed.other_styles();
                if def_px > 0 {
                    let def_used = pop > others.len() as u32
                        || (0..mixed.len())
                            .any(|i| mixed.is_present_at(i) && mixed.style_at(i) == def_style);
                    if def_used {
                        max_px = def_px;
                    }
                }
                for &(off, st) in others {
                    let px = tall_px_by_style.get(st.0 as usize).copied().unwrap_or(0);
                    if px > max_px && mixed.is_present_at(off as usize) {
                        max_px = px;
                    }
                }
            } else if let Some(vr) = sheet.rows.index_of(rid) {
                let last_col = sheet.cols.len().saturating_sub(1);
                let rect = VisualRect::normalized(vr, 0, vr, last_col);
                sheet.for_each_cell_in_visual_rect(rect, |_, _, _, _, view| {
                    let px = tall_px_by_style
                        .get(view.style.0 as usize)
                        .copied()
                        .unwrap_or(0);
                    if px > max_px {
                        max_px = px;
                    }
                });
            }
            if max_px > metric.size_px {
                to_resize.push((rid, max_px));
            }
        }
        for (rid, px) in to_resize {
            let mut metric = sheet.rows.metric_of(rid);
            metric.size_px = px;
            metric.explicitly_sized = true;
            sheet.rows.set_metric(rid, metric);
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

fn push_json_f64_2dp(out: &mut String, val: f64) {
    let v = if val.is_finite() {
        (val * 100.0).round() / 100.0
    } else {
        0.0
    };
    let clean = if v == 0.0 { 0.0 } else { v };
    let _ = write!(out, "{clean}");
}

fn push_json_f64_4dp(out: &mut String, val: f64) {
    let v = if val.is_finite() {
        (val * 10_000.0).round() / 10_000.0
    } else {
        0.0
    };
    let clean = if v == 0.0 { 0.0 } else { v };
    let _ = write!(out, "{clean}");
}

fn push_drawing_css_color(out: &mut String, argb: u32) {
    let a = (argb >> 24) & 0xFF;
    let r = (argb >> 16) & 0xFF;
    let g = (argb >> 8) & 0xFF;
    let b = argb & 0xFF;
    if a == 0xFF {
        let _ = write!(out, "\"#{:02X}{:02X}{:02X}\"", r, g, b);
    } else {
        let alpha = ((f64::from(a) / 255.0) * 1000.0).round() / 1000.0;
        let _ = write!(out, "\"rgba({r},{g},{b},{alpha})\"");
    }
}

#[inline]
fn col_offset_extrapolated(spatial: &ViewportSpatialIndex, store: &SheetStore, col: u32) -> f64 {
    if col < spatial.col_count() {
        spatial.col_offset_px(col) as f64
    } else {
        spatial.total_width_px() as f64
            + f64::from(col - spatial.col_count()) * f64::from(store.cols.default_size_px())
    }
}

#[inline]
fn col_width_extrapolated(spatial: &ViewportSpatialIndex, store: &SheetStore, col: u32) -> f64 {
    if col < spatial.col_count() {
        f64::from(spatial.col_width_px(col))
    } else {
        f64::from(store.cols.default_size_px())
    }
}

#[inline]
fn row_offset_extrapolated(spatial: &ViewportSpatialIndex, store: &SheetStore, row: u32) -> f64 {
    if row < spatial.row_count() {
        spatial.row_offset_px(row) as f64
    } else {
        spatial.total_height_px() as f64
            + f64::from(row - spatial.row_count()) * f64::from(store.rows.default_size_px())
    }
}

#[inline]
fn row_height_extrapolated(spatial: &ViewportSpatialIndex, store: &SheetStore, row: u32) -> f64 {
    if row < spatial.row_count() {
        f64::from(spatial.row_height_px(row))
    } else {
        f64::from(store.rows.default_size_px())
    }
}

#[inline]
fn clamp_emu_off_px(emu: i64, cell_span_px: f64) -> f64 {
    if cell_span_px <= 0.0 {
        0.0
    } else {
        (emu as f64 / EMU_PER_PX).clamp(0.0, cell_span_px)
    }
}

/// Resolves a [`SheetDrawing`]'s outer anchor to `(xPx, yPx, wPx, hPx, hidden, fromRow, fromCol, toRow, toCol)`.
#[allow(clippy::type_complexity)]
fn resolve_drawing_geometry(
    store: &SheetStore,
    spatial: &ViewportSpatialIndex,
    d: &SheetDrawing,
    is_connector: bool,
) -> (f64, f64, f64, f64, bool, u32, u32, Option<u32>, Option<u32>) {
    match d.anchor {
        DrawingAnchor::TwoCell { from, to, .. } => {
            let fr = store.rows.index_of(from.row);
            let tr = store.rows.index_of(to.row);
            let fc = store.cols.index_of(from.col);
            let tc = store.cols.index_of(to.col);
            if (fr.is_none() && tr.is_none()) || (fc.is_none() && tc.is_none()) {
                let init = d.initial_anchor_coords;
                return (
                    0.0,
                    0.0,
                    0.0,
                    0.0,
                    true,
                    init.map_or(0, |i| i.from_row),
                    init.map_or(0, |i| i.from_col),
                    init.and_then(|i| i.to_row),
                    init.and_then(|i| i.to_col),
                );
            }
            let (r1, off_r1, r2, off_r2) = match (fr, tr) {
                (Some(a), Some(b)) => (a, from.row_off_emu, b, to.row_off_emu),
                (None, Some(b)) => (
                    d.initial_anchor_coords.map_or(0, |i| i.from_row).min(b),
                    0,
                    b,
                    to.row_off_emu,
                ),
                (Some(a), None) => (
                    a,
                    from.row_off_emu,
                    a.saturating_add(1).min(store.rows.len()),
                    0,
                ),
                (None, None) => unreachable!(),
            };
            let (c1, off_c1, c2, off_c2) = match (fc, tc) {
                (Some(a), Some(b)) => (a, from.col_off_emu, b, to.col_off_emu),
                (None, Some(b)) => (
                    d.initial_anchor_coords.map_or(0, |i| i.from_col).min(b),
                    0,
                    b,
                    to.col_off_emu,
                ),
                (Some(a), None) => (
                    a,
                    from.col_off_emu,
                    a.saturating_add(1).min(store.cols.len()),
                    0,
                ),
                (None, None) => unreachable!(),
            };

            let x1 = col_offset_extrapolated(spatial, store, c1)
                + clamp_emu_off_px(off_c1, col_width_extrapolated(spatial, store, c1));
            let y1 = row_offset_extrapolated(spatial, store, r1)
                + clamp_emu_off_px(off_r1, row_height_extrapolated(spatial, store, r1));
            let x2 = col_offset_extrapolated(spatial, store, c2)
                + clamp_emu_off_px(off_c2, col_width_extrapolated(spatial, store, c2));
            let y2 = row_offset_extrapolated(spatial, store, r2)
                + clamp_emu_off_px(off_r2, row_height_extrapolated(spatial, store, r2));

            let x_px = x1.min(x2);
            let y_px = y1.min(y2);
            let w_px = (x2 - x1).abs();
            let h_px = (y2 - y1).abs();
            let lo_r = r1.min(r2);
            let hi_r = r1.max(r2);
            let lo_c = c1.min(c2);
            let hi_c = c1.max(c2);

            let collapsed = if is_connector {
                let all_rows_hidden = (lo_r..=hi_r).all(|r| spatial.is_row_hidden(r));
                let all_cols_hidden = (lo_c..=hi_c).all(|c| spatial.is_col_hidden(c));
                (w_px < 0.5 && h_px < 0.5) || all_rows_hidden || all_cols_hidden
            } else {
                w_px < 0.5 || h_px < 0.5
            };
            (
                x_px,
                y_px,
                w_px,
                h_px,
                d.hidden || collapsed,
                lo_r,
                lo_c,
                Some(hi_r),
                Some(hi_c),
            )
        }
        DrawingAnchor::OneCell {
            from,
            ext_cx_emu,
            ext_cy_emu,
        } => {
            let ((fr, row_off), (fc, col_off)) = d.one_cell_origin(from, store);
            let x_px = col_offset_extrapolated(spatial, store, fc)
                + clamp_emu_off_px(col_off, col_width_extrapolated(spatial, store, fc));
            let y_px = row_offset_extrapolated(spatial, store, fr)
                + clamp_emu_off_px(row_off, row_height_extrapolated(spatial, store, fr));
            let w_px = (ext_cx_emu as f64 / EMU_PER_PX).max(0.0);
            let h_px = (ext_cy_emu as f64 / EMU_PER_PX).max(0.0);
            let anchor_hidden = spatial.is_row_hidden(fr) || spatial.is_col_hidden(fc);
            let collapsed = if is_connector {
                w_px < 0.5 && h_px < 0.5
            } else {
                w_px < 0.5 || h_px < 0.5
            };
            (
                x_px,
                y_px,
                w_px,
                h_px,
                d.hidden || anchor_hidden || collapsed,
                fr,
                fc,
                None,
                None,
            )
        }
        DrawingAnchor::Absolute {
            x_emu,
            y_emu,
            cx_emu,
            cy_emu,
        } => {
            let x_px = (x_emu as f64 / EMU_PER_PX).max(0.0);
            let y_px = (y_emu as f64 / EMU_PER_PX).max(0.0);
            let w_px = (cx_emu as f64 / EMU_PER_PX).max(0.0);
            let h_px = (cy_emu as f64 / EMU_PER_PX).max(0.0);
            let fr = spatial.row_at_y(y_px).0;
            let fc = spatial.col_at_x(x_px).0;
            let collapsed = if is_connector {
                w_px < 0.5 && h_px < 0.5
            } else {
                w_px < 0.5 || h_px < 0.5
            };
            (x_px, y_px, w_px, h_px, d.hidden || collapsed, fr, fc, None, None)
        }
    }
}

#[wasm_bindgen]
impl WorkbookEngine {

    /// Switches between the spreadsheet (`false`) and table (`true`) look.
    pub fn set_table_mode(&mut self, table_mode: bool) {
        self.view.table_mode = table_mode;
    }

    /// Tags every drawn cell with its row and column, needed by cell decorator plugins.
    pub fn set_cell_coord_tags(&mut self, enabled: bool) {
        self.view.cell_coord_tags = enabled;
    }

    /// Returns worksheet view flags as JSON: `{"showGridlines":bool,"showFormulas":bool}`.
    #[must_use]
    pub fn get_sheet_view_flags(&self, sheet: u32) -> String {
        let (show_gridlines, show_formulas) = u16::try_from(sheet)
            .ok()
            .and_then(|s| self.wb.sheets.get(s as usize))
            .map_or((true, false), |st| (st.show_gridlines, st.show_formulas));
        format!("{{\"showGridlines\":{show_gridlines},\"showFormulas\":{show_formulas}}}")
    }

    /// Moves and resizes a drawing to `[x, y, w, h]` in sheet pixels, or deletes it without them.
    /// The members of a group go together.
    pub fn place_drawing(
        &mut self,
        sheet: u16,
        id: u32,
        rect: Vec<f64>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.place_drawing_native(sheet, id, &rect, now_ms)
            .map_err(js_err)
    }

    /// Returns resolved drawings (pictures, shapes, connectors, chart placeholders) on `sheet`
    /// as a JSON array matching `SheetDrawingItem[]` in `packages/core/src/backend.ts`.
    ///
    /// Anchors are resolved dynamically through `ViewportSpatialIndex` so custom row heights,
    /// column widths, hidden rows/columns, and row/column insertions/deletions stay pixel-exact.
    #[must_use]
    pub fn get_sheet_drawings_json(&self, sheet: u32) -> String {
        let Some(idx) = u16::try_from(sheet).ok().map(usize::from) else {
            return "[]".to_string();
        };
        let Some(store) = self.wb.sheets.get(idx) else {
            return "[]".to_string();
        };
        if store.drawings.is_empty() {
            return "[]".to_string();
        }

        let current_stamp = (
            store.id,
            store.rows.metric_epoch(),
            store.cols.metric_epoch(),
            store.frozen_rows,
            store.frozen_cols,
        );
        let spatial: Cow<'_, ViewportSpatialIndex> = match (
            self.spatials.get(idx),
            self.spatial_stamps.get(idx),
        ) {
            (Some(sp), Some(stamp)) if *stamp == current_stamp => Cow::Borrowed(sp),
            _ => Cow::Owned(ViewportSpatialIndex::from_sheet(store)),
        };

        let mut indices: Vec<usize> = (0..store.drawings.len()).collect();
        indices.compact_sort_by_key(|&i| (store.drawings[i].z_order, i));

        let mut out = String::with_capacity(store.drawings.len() * 192 + 2);
        out.push('[');
        for (emit_idx, &di) in indices.iter().enumerate() {
            if emit_idx > 0 {
                out.push(',');
            }
            let d = &store.drawings[di];
            let is_connector = matches!(d.kind, DrawingKind::Connector { .. });
            let (mut x_px, mut y_px, mut w_px, mut h_px, mut hidden, from_row, from_col, to_row, to_col) =
                resolve_drawing_geometry(store, &spatial, d, is_connector);

            let frame = d.group_sub_rect.map(|_| [x_px, y_px, w_px, h_px]);
            if let Some([u0, v0, uw, vh]) = d.group_sub_rect {
                let gx = x_px;
                let gy = y_px;
                let gw = w_px;
                let gh = h_px;
                x_px = gx + f64::from(u0) * gw;
                y_px = gy + f64::from(v0) * gh;
                w_px = (f64::from(uw) * gw).max(0.0);
                h_px = (f64::from(vh) * gh).max(0.0);
                if is_connector {
                    if w_px < 0.5 && h_px < 0.5 {
                        hidden = true;
                    }
                } else if w_px < 0.5 || h_px < 0.5 {
                    hidden = true;
                }
            }

            let mut json = JsonFields::open(&mut out);
            let _ = write!(json.key("id"), "{}", d.id);
            let _ = write!(json.key("zOrder"), "{}", d.z_order);
            let kind_str = match &d.kind {
                DrawingKind::Picture { .. } => "picture",
                DrawingKind::Shape { .. } => "shape",
                DrawingKind::Connector { .. } => "connector",
                DrawingKind::Placeholder { .. } => "placeholder",
            };
            push_json_str(json.key("kind"), kind_str);
            push_json_f64_2dp(json.key("xPx"), x_px);
            push_json_f64_2dp(json.key("yPx"), y_px);
            push_json_f64_2dp(json.key("wPx"), w_px);
            push_json_f64_2dp(json.key("hPx"), h_px);
            let _ = write!(json.key("hidden"), "{hidden}");
            if d.chart.is_some() {
                json.key("chart").push_str("true");
            }
            if let Some(frame) = frame {
                let group = store.drawings.iter().find(|o| o.shares_anchor(d)).map_or(d.id, |o| o.id);
                let mut at = JsonFields::open(json.key("frame"));
                let _ = write!(at.key("group"), "{group}");
                for (name, px) in ["x", "y", "w", "h"].into_iter().zip(frame) {
                    push_json_f64_2dp(at.key(name), px);
                }
                at.close();
            }
            let _ = write!(json.key("fromRow"), "{from_row}");
            let _ = write!(json.key("fromCol"), "{from_col}");
            if let Some(tr) = to_row {
                let _ = write!(json.key("toRow"), "{tr}");
            }
            if let Some(tc) = to_col {
                let _ = write!(json.key("toCol"), "{tc}");
            }

            match &d.kind {
                DrawingKind::Picture {
                    media_id,
                    crop_ltrb,
                    rot_deg,
                    flip_h,
                    flip_v,
                    name,
                    ..
                } => {
                    let _ = write!(json.key("mediaId"), "{}", media_id.0);
                    if let Some(asset) = self.wb.media.get(*media_id) {
                        push_json_str(json.key("mime"), asset.mime.as_mime_str());
                        if !asset.mime.is_browser_renderable() {
                            let badge = if name.trim().is_empty() {
                                asset.mime.kind_badge().to_string()
                            } else {
                                format!("{}: {}", asset.mime.kind_badge(), name.trim())
                            };
                            push_json_str(json.key("label"), &badge);
                        } else if !name.trim().is_empty() {
                            push_json_str(json.key("label"), name.trim());
                        }
                    }
                    if let Some([l, t, r, b]) = *crop_ltrb {
                        let mut crop = JsonFields::open(json.key("crop"));
                        push_json_f64_4dp(crop.key("left"), f64::from(l));
                        push_json_f64_4dp(crop.key("top"), f64::from(t));
                        push_json_f64_4dp(crop.key("right"), f64::from(r));
                        push_json_f64_4dp(crop.key("bottom"), f64::from(b));
                        crop.close();
                    }
                    push_json_f64_2dp(json.key("rotDeg"), f64::from(*rot_deg));
                    let _ = write!(json.key("flipH"), "{flip_h}");
                    let _ = write!(json.key("flipV"), "{flip_v}");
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
                    push_json_f64_2dp(json.key("rotDeg"), f64::from(*rot_deg));
                    let _ = write!(json.key("flipH"), "{flip_h}");
                    let _ = write!(json.key("flipV"), "{flip_v}");
                    let mut sh = JsonFields::open(json.key("shape"));
                    push_json_str(sh.key("prstGeom"), prst_geom);
                    push_json_str(sh.key("text"), text);
                    if let Some(argb) = *fill_argb {
                        push_drawing_css_color(sh.key("fillCss"), argb);
                    }
                    if let Some(argb) = *stroke_argb {
                        push_drawing_css_color(sh.key("strokeCss"), argb);
                    }
                    push_json_f64_2dp(sh.key("strokeWidthPx"), f64::from(*stroke_width_px));
                    if let Some(argb) = *font_argb {
                        push_drawing_css_color(sh.key("fontCss"), argb);
                    }
                    push_json_f64_2dp(sh.key("fontSizePt"), f64::from(*font_size_pt));
                    let _ = write!(sh.key("bold"), "{bold}");
                    push_json_str(sh.key("hAlign"), h_align.as_str());
                    push_json_str(sh.key("vAlign"), v_align.as_str());
                    sh.close();
                }
                DrawingKind::Connector {
                    prst_geom,
                    stroke_argb,
                    stroke_width_px,
                    rot_deg,
                    flip_h,
                    flip_v,
                } => {
                    push_json_f64_2dp(json.key("rotDeg"), f64::from(*rot_deg));
                    let _ = write!(json.key("flipH"), "{flip_h}");
                    let _ = write!(json.key("flipV"), "{flip_v}");
                    let mut sh = JsonFields::open(json.key("shape"));
                    push_json_str(sh.key("prstGeom"), prst_geom);
                    push_json_str(sh.key("text"), "");
                    if let Some(argb) = *stroke_argb {
                        push_drawing_css_color(sh.key("strokeCss"), argb);
                    }
                    push_json_f64_2dp(sh.key("strokeWidthPx"), f64::from(*stroke_width_px));
                    sh.close();
                }
                DrawingKind::Placeholder { kind_label, title } => {
                    json.key("rotDeg").push('0');
                    json.key("flipH").push_str("false");
                    json.key("flipV").push_str("false");
                    let label = match title.as_deref().map(str::trim).filter(|t| !t.is_empty()) {
                        Some(t) if t.to_ascii_lowercase().starts_with(&kind_label.to_ascii_lowercase()) => {
                            t.to_string()
                        }
                        Some(t) => format!("{kind_label}: {t}"),
                        None => kind_label.clone(),
                    };
                    push_json_str(json.key("label"), &label);
                }
            }
            json.close();
        }
        out.push(']');
        out
    }

    /// Inflates (if stored lazily deflated) and returns the raw bytes of embedded media `media_id`.
    #[must_use]
    pub fn get_media_bytes(&self, media_id: u32) -> Option<Vec<u8>> {
        let asset = self.wb.media.get(MediaId(media_id))?;
        inflate_media_asset(asset).ok()
    }

    /// Returns the sniffed MIME type string for embedded media `media_id` (e.g. `"image/png"`).
    #[must_use]
    pub fn get_media_mime(&self, media_id: u32) -> Option<String> {
        let asset = self.wb.media.get(MediaId(media_id))?;
        Some(asset.mime.as_mime_str().to_string())
    }

    /// Returns `true` if any loaded formula cell lacked a cached `<v>` value on load and has not
    /// been evaluated yet.
    #[must_use]
    pub fn has_uncached_formulas(&self) -> bool {
        self.has_uncached_formulas
    }

    /// Toggles ambient gridlines visibility on `sheet` (persisted in `.xlsx`, local-only in CRDT).
    pub fn set_sheet_show_gridlines(&mut self, sheet: u32, show: bool) -> bool {
        let Some(idx) = u16::try_from(sheet).ok().map(usize::from) else {
            return false;
        };
        let Some(st) = self.wb.sheets.get_mut(idx) else {
            return false;
        };
        st.show_gridlines = show;
        let entry = self
            .view
            .sheet_view_flags
            .entry(st.id)
            .or_insert((true, false));
        entry.0 = show;
        true
    }

    /// Toggles Excel Show Formulas mode (`Ctrl+\``) on `sheet` (persisted in `.xlsx`, local-only in CRDT).
    pub fn set_sheet_show_formulas(&mut self, sheet: u32, show: bool) -> bool {
        let Some(idx) = u16::try_from(sheet).ok().map(usize::from) else {
            return false;
        };
        let Some(st) = self.wb.sheets.get_mut(idx) else {
            return false;
        };
        st.show_formulas = show;
        let entry = self
            .view
            .sheet_view_flags
            .entry(st.id)
            .or_insert((true, false));
        entry.1 = show;
        true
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

    /// Batched visible row & column header layout in a single WASM call (reduces ~158 per-axis
    /// FFI calls during scroll frames down to 1, computing `prefix_sum` once per axis and walking
    /// sequentially while skipping hidden axes).
    ///
    /// Returns `[frozen_col_count, scroll_col_count, frozen_row_count, scroll_row_count,
    /// ...triples(index, offset_px, size_px)]` in order:
    /// frozen cols, visible scroll cols, frozen rows, visible scroll rows.
    #[must_use]
    pub fn visible_axis_layout(
        &self,
        sheet: u32,
        scroll_x: f64,
        scroll_y: f64,
        viewport_w: f64,
        viewport_h: f64,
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
        let vw = if viewport_w.is_finite() && viewport_w > 0.0 {
            viewport_w
        } else {
            0.0
        };
        let vh = if viewport_h.is_finite() && viewport_h > 0.0 {
            viewport_h
        } else {
            0.0
        };

        let mut out = Vec::with_capacity(4 + 3 * 64);
        out.extend_from_slice(&[0.0, 0.0, 0.0, 0.0]);

        // 1. Frozen columns (sequential prefix accumulation, 0 Fenwick queries).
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

        // 2. Visible scrollable columns (1 `prefix_sum` + sequential walk).
        let frozen_w = frozen_w_u64 as f64;
        let mut scroll_c = 0usize;
        if vw > frozen_w && col_count > frozen_cols {
            let first_col = sp.col_at_x(frozen_w + sx).0.max(frozen_cols);
            let last_col = sp
                .col_at_x(frozen_w + sx + (vw - frozen_w) + 120.0)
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

        // 3. Frozen rows (sequential prefix accumulation, 0 Fenwick queries).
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

        // 4. Visible scrollable rows (1 `prefix_sum` + sequential walk).
        let frozen_h = frozen_h_u64 as f64;
        let mut scroll_r = 0usize;
        if vh > frozen_h && row_count > frozen_rows {
            let first_row = sp.row_at_y(frozen_h + sy).0.max(frozen_rows);
            let last_row = sp
                .row_at_y(frozen_h + sy + (vh - frozen_h) + 30.0)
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
        self.set_axis_size_native(sheet, false, &[row, row], px, now_ms)
            .map_err(js_err)
    }

    pub fn set_col_width(
        &mut self,
        sheet: u16,
        col: u32,
        px: f64,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_axis_size_native(sheet, true, &[col, col], px, now_ms)
            .map_err(js_err)
    }

    /// Sizes column `col` to its widest text and returns the new width.
    pub fn auto_fit_col(&mut self, sheet: u16, col: u32, now_ms: f64) -> Result<f64, JsValue> {
        self.auto_fit_native(sheet, true, &[col, col], now_ms)
            .map_err(js_err)?;
        Ok(self.col_width_px(sheet, col))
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


    /// The sheet that was open when the workbook was saved.
    pub fn active_sheet(&self) -> u16 {
        let open = self.wb.active_sheet;
        self.wb.sheets.iter().position(|s| s.id == open).unwrap_or(0) as u16
    }

    /// Sets the sheet that is open when the saved file is opened.
    pub fn set_active_sheet(&mut self, sheet: u16) {
        if let Some(store) = self.wb.sheets.get(sheet as usize) {
            self.wb.active_sheet = store.id;
        }
    }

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
    ///
    /// Bounded to `MAX_RANGE_SNAPSHOT_CELLS` (`65,536`) and `MAX_RANGE_SNAPSHOT_BYTES` (`16 MiB`)
    /// so accidental whole-sheet calls on huge workbooks never OOM-trap the 32-bit WASM heap.
    #[must_use]
    pub fn range_snapshot(&self, sheet: u16, range: &[u32]) -> String {
        const MAX_RANGE_SNAPSHOT_CELLS: usize = 65_536;
        const MAX_RANGE_SNAPSHOT_BYTES: usize = 16 * 1024 * 1024;
        let mut cells = Vec::new();
        if let (Some(store), Some(rect)) = (self.wb.sheets.get(sheet as usize), rect_from(range)) {
            store.for_each_cell_in_visual_rect(rect, |r, c, _, _, _| {
                if cells.len() <= MAX_RANGE_SNAPSHOT_CELLS {
                    cells.push((r, c));
                }
            });
        }
        if cells.len() > MAX_RANGE_SNAPSHOT_CELLS {
            cells.truncate(MAX_RANGE_SNAPSHOT_CELLS);
        }
        let mut out = String::from("[");
        for (i, (r, c)) in cells.into_iter().enumerate() {
            if out.len() >= MAX_RANGE_SNAPSHOT_BYTES {
                break;
            }
            if i > 0 {
                out.push(',');
            }
            self.push_cell_json(&mut out, sheet, r, c);
        }
        out.push(']');
        out
    }

    /// `value` in the number format of a cell, or nothing when the cell has none.
    #[must_use]
    pub fn format_like(&self, sheet: u16, row: u32, col: u32, value: f64) -> String {
        let style = self.wb.sheets.get(sheet as usize).and_then(|store| {
            let (rid, cid) = store.cell_ids_at(row, col)?;
            Some(self.wb.styles.get(store.get_cell(rid, cid).style))
        });
        match style.and_then(effective_num_fmt_code) {
            Some(code) if code != "@" && !code.trim().eq_ignore_ascii_case("General") => {
                format_excel_value(value, code, &self.culture, self.wb.date_system_1904).text
            }
            _ => String::new(),
        }
    }

    /// `[filled, numeric, sum, min, max]` over the union of `ranges`.
    /// Skips rows hidden by `AutoFilter`, `LocalFilterView`, or manual row hiding so Status Bar
    /// aggregates match Excel and `SUBTOTAL(109)` / `SUBTOTAL(103)` 1:1.
    #[must_use]
    pub fn aggregates(&self, sheet: u16, ranges: &[u32]) -> Vec<f64> {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return vec![0.0, 0.0, 0.0, f64::INFINITY, f64::NEG_INFINITY];
        };
        let Some(used) = store.used_visual_bounds() else {
            return vec![0.0, 0.0, 0.0, f64::INFINITY, f64::NEG_INFINITY];
        };
        let rects: Vec<VisualRect> = rects_from(ranges)
            .into_iter()
            .filter_map(|r| {
                let top = r.top_row.max(used.top_row);
                let left = r.left_col.max(used.left_col);
                let bottom = r.bottom_row.min(used.bottom_row);
                let right = r.right_col.min(used.right_col);
                (top <= bottom && left <= right)
                    .then(|| VisualRect::normalized(top, left, bottom, right))
            })
            .collect();
        if rects.is_empty() {
            return vec![0.0, 0.0, 0.0, f64::INFINITY, f64::NEG_INFINITY];
        }

        let sp = self.spatials.get(sheet as usize);
        let spatial_exact = self
            .spatial_stamps
            .get(sheet as usize)
            .is_some_and(|&stamp| {
                stamp
                    == (
                        store.id,
                        store.rows.metric_epoch(),
                        store.cols.metric_epoch(),
                        store.frozen_rows,
                        store.frozen_cols,
                    )
            })
            && sp.is_some();

        let is_row_hidden = |r: u32, rid: RowId| -> bool {
            if spatial_exact {
                sp.is_some_and(|s| s.is_row_hidden(r))
            } else {
                sp.is_some_and(|s| s.is_row_hidden(r)) || store.rows.metric_of(rid).hidden
            }
        };

        let any_overlap = rects.len() > 1
            && rects
                .iter()
                .enumerate()
                .any(|(i, a)| rects[i + 1..].iter().any(|b| a.intersects(*b)));

        if !any_overlap {
            let (mut filled, mut numeric, mut sum) = (0.0, 0.0, 0.0);
            let (mut min, mut max) = (f64::INFINITY, f64::NEG_INFINITY);
            for &rect in &rects {
                store.aggregate_visual_rect_visible(
                    rect,
                    is_row_hidden,
                    &mut filled,
                    &mut numeric,
                    &mut sum,
                    &mut min,
                    &mut max,
                );
            }
            return vec![filled, numeric, round_15_significant(sum), min, max];
        }

        let mut seen = HashSet::new();
        let (mut filled, mut numeric, mut sum) = (0.0, 0.0, 0.0);
        let (mut min, mut max) = (f64::INFINITY, f64::NEG_INFINITY);
        for &rect in &rects {
            store.for_each_cell_in_visual_rect(rect, |r, c, rid, _, view| {
                if is_row_hidden(r, rid) || view.value.is_empty() || !seen.insert((r, c)) {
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
        vec![filled, numeric, round_15_significant(sum), min, max]
    }


    /// Groups the edits made until [`Self::end_edit_group`] into one Undo step.
    pub fn begin_edit_group(&mut self) {
        #[cfg(feature = "collab")]
        {
            if self.use_collab_for_mutation() {
                self.collab.begin_transaction();
                self.collab.defer_projection();
            } else {
                self.local_undo.begin_group();
            }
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

    /// Resets cell formatting in `range` back to the workbook's default `Normal` style (`xf[0]`),
    /// preserving cell values, formulas, comments, and hyperlinks.
    pub fn clear_formats(
        &mut self,
        sheet: u16,
        range: &[u32],
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.clear_formats_native(sheet, range, now_ms)
            .map_err(js_err)
    }

    /// Applies formatting. Each line of `patches` is `top left bottom right` followed by
    /// tab-separated `key=value` pairs (see `encodeStylePatch` in `backend.ts`).
    pub fn apply_styles(&mut self, sheet: u16, patches: &str, now_ms: f64) -> Result<(), JsValue> {
        self.apply_styles_native(sheet, patches, now_ms)
            .map_err(js_err)
    }

    /// Fills `target` from `source`: `copy` repeats the cells, `auto` continues their series as a drag
    /// of the fill handle does, `inverted` as one with Ctrl held, `series` continues every value,
    /// `formats` and `values` repeat only that part. Relative references shift.
    pub fn fill_range(
        &mut self,
        sheet: u16,
        source: &[u32],
        target: &[u32],
        mode: &str,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.fill_range_native(sheet, source, target, mode, now_ms)
            .map_err(js_err)
    }

    /// Sets the note on a cell; `None` or blank text removes it. `author` signs a new note, a changed
    /// one keeps its author.
    pub fn set_comment(
        &mut self,
        sheet: u16,
        row: u32,
        col: u32,
        text: Option<String>,
        author: Option<String>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_comment_native(sheet, row, col, text, author, now_ms)
            .map_err(js_err)
    }

    /// Merges `range`. Returns `false` for a single cell or when it overlaps a merged range.
    pub fn merge(&mut self, sheet: u16, range: &[u32], now_ms: f64) -> Result<bool, JsValue> {
        self.merge_native(sheet, range, now_ms).map_err(js_err)
    }

    /// Counts non-empty cells (having a non-ghost value or a formula) inside `range` in `O(used ∩ range)`,
    /// enabling the UI to check `count > 1` before showing the Excel Merge multi-value confirmation prompt.
    #[must_use]
    pub fn count_non_empty_in_range(&self, sheet: u16, range: &[u32]) -> u32 {
        let (Some(store), Some(req)) = (self.wb.sheets.get(sheet as usize), rect_from(range))
        else {
            return 0;
        };
        let Some(used) = store.used_visual_bounds() else {
            return 0;
        };
        if !req.intersects(used) {
            return 0;
        }
        let clamped = VisualRect::normalized(
            req.top_row.max(used.top_row),
            req.left_col.max(used.left_col),
            req.bottom_row.min(used.bottom_row),
            req.right_col.min(used.right_col),
        );
        let mut count = 0u32;
        store.for_each_cell_in_visual_rect(clamped, |_, _, rid, cid, view| {
            let is_ghost = view.formula.is_none()
                && (self.calc.is_spill_ghost((store.id, rid, cid)).is_some()
                    || self
                        .pending_loaded_spill_ghosts
                        .contains(&CellCoord::new(store.id, rid, cid)));
            if view.formula.is_some() || (!is_ghost && !view.value.is_empty()) {
                count = count.saturating_add(1);
            }
        });
        count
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

    /// Distinct displayed values of a filter column as JSON `FilterValueEntry[]`, unsorted,
    /// cascading across other active column filters (as in Excel).
    ///
    /// Groups cells by `(StyleId, StringId)` / `(StyleId, f64::to_bits)` prior to SSF formatting
    /// so scanning 200,000 rows with repeated status/category text formats each distinct value once.
    #[must_use]
    pub fn column_values(&self, sheet: u16, col: u32) -> String {
        let (Some(rows), Some(store)) = (
            self.data_rows(sheet),
            self.wb.sheets.get(sheet as usize),
        ) else {
            return "[]".to_string();
        };
        if store.rows.is_empty() {
            return "[]".to_string();
        }
        let r_start = *rows.start();
        let r_end = (*rows.end()).min(store.rows.len() - 1);
        if r_start > r_end {
            return "[]".to_string();
        }
        let row_range = r_start..=r_end;
        let tests = self.filter_tests(store, store.auto_filter.as_ref(), &row_range);
        let self_test = tests.iter().find(|(c, _)| *c == col).map(|(_, test)| test);
        let other_tests: Vec<&(u32, super::filter::ColumnTest<'_>)> =
            tests.iter().filter(|(c, _)| *c != col).collect();

        let other_mask = (!other_tests.is_empty()).then(|| {
            evaluate_column_test_refs_mask(
                &self.wb,
                &self.culture,
                store,
                &other_tests,
                r_start,
                r_end,
            )
        });
        let total_passing_rows: u32 = match &other_mask {
            None => r_end - r_start + 1,
            Some(mask) => mask.iter().map(|w| w.count_ones()).sum(),
        };
        if total_passing_rows == 0 {
            return "[]".to_string();
        }

        let str_pool_len = self.wb.strings.len();
        let use_flat_sid = str_pool_len <= 2_000_000;
        let mut flat_sid_counts: Vec<u32> = if use_flat_sid {
            vec![0u32; str_pool_len]
        } else {
            Vec::new()
        };
        let mut seen_default_sids: Vec<rspreadsheet_model::StringId> = Vec::new();

        let mut blank_count = 0u32;
        let mut bool_counts = [0u32; 2];
        let mut err_counts: HashMap<(StyleId, CellError), u32> = HashMap::new();
        let mut styled_text_counts: HashMap<(StyleId, rspreadsheet_model::StringId), u32> =
            HashMap::new();
        let mut num_counts: HashMap<(StyleId, u64), u32> = HashMap::new();
        let mut rich_empty_counts: HashMap<(StyleId, String), u32> = HashMap::new();

        let mut visited_passing = 0u32;
        if col < store.cols.len() {
            let col_rect = VisualRect::normalized(r_start, col, r_end, col);
            store.for_each_cell_in_visual_rect(col_rect, |vr, _, rid, cid, view| {
                if let Some(ref mask) = other_mask {
                    let idx = (vr - r_start) as usize;
                    if ((mask[idx >> 6] >> (idx & 63)) & 1) == 0 {
                        return;
                    }
                }
                visited_passing += 1;
                match view.value {
                    CellValue::Empty => {
                        if view.has_extra {
                            if let Some(runs) =
                                store.get_extra(rid, cid).and_then(|e| e.rich_text.as_deref())
                            {
                                let s: String = runs.iter().map(|run| run.text.as_str()).collect();
                                if s.is_empty() {
                                    blank_count += 1;
                                } else {
                                    *rich_empty_counts.entry((view.style, s)).or_insert(0) += 1;
                                }
                                return;
                            }
                        }
                        blank_count += 1;
                    }
                    CellValue::Text(sid) if use_flat_sid && view.style == StyleId::DEFAULT => {
                        let slot = &mut flat_sid_counts[sid.0 as usize];
                        if *slot == 0 {
                            seen_default_sids.push(sid);
                        }
                        *slot += 1;
                    }
                    CellValue::Text(sid) => {
                        *styled_text_counts.entry((view.style, sid)).or_insert(0) += 1;
                    }
                    CellValue::Number(n) => {
                        let bits = if n == 0.0 {
                            0.0_f64.to_bits()
                        } else {
                            n.to_bits()
                        };
                        *num_counts.entry((view.style, bits)).or_insert(0) += 1;
                    }
                    CellValue::Bool(b) => {
                        bool_counts[usize::from(b)] += 1;
                    }
                    CellValue::Error(err) => {
                        *err_counts.entry((view.style, err)).or_insert(0) += 1;
                    }
                }
            });
        }
        blank_count += total_passing_rows.saturating_sub(visited_passing);

        // Zero-allocation direct JSON streaming fast-path when all cells are plain `StyleId::DEFAULT`
        // strings / blanks (every `StringId` in `wb.strings` is already 1-to-1 deduplicated!).
        if styled_text_counts.is_empty()
            && num_counts.is_empty()
            && rich_empty_counts.is_empty()
            && bool_counts == [0, 0]
            && err_counts.is_empty()
        {
            for &sid in &seen_default_sids {
                if self.wb.strings.get(sid).is_empty() {
                    blank_count += flat_sid_counts[sid.0 as usize];
                }
            }
            let est = (seen_default_sids.len() + usize::from(blank_count > 0)).saturating_mul(48) + 2;
            let mut out = String::with_capacity(est);
            out.push('[');
            let mut first = true;
            let default_style = self.wb.styles.get(StyleId::DEFAULT);
            let mut emit = |text: &str, val: &CellValue, cnt: u32| {
                if cnt == 0 {
                    return;
                }
                let selected = self_test.is_none_or(|test| {
                    test.passes(val, default_style, text, self.wb.date_system_1904)
                });
                if !first {
                    out.push(',');
                }
                first = false;
                let mut json = JsonFields::open(&mut out);
                push_json_str(json.key("displayText"), text);
                let _ = write!(json.key("count"), "{cnt}");
                let _ = write!(json.key("selected"), "{selected}");
                json.close();
            };
            if blank_count > 0 {
                emit("", &CellValue::Empty, blank_count);
            }
            for &sid in &seen_default_sids {
                let raw = self.wb.strings.get(sid);
                if !raw.is_empty() {
                    emit(raw, &CellValue::Text(sid), flat_sid_counts[sid.0 as usize]);
                }
            }
            out.push(']');
            return out;
        }

        let mut values: BTreeMap<String, (u32, bool)> = BTreeMap::new();
        let mut add_group = |text: String, val: &CellValue, style_id: StyleId, cnt: u32| {
            if cnt == 0 {
                return;
            }
            let passes = self_test.is_none_or(|test| {
                test.passes(
                    val,
                    self.wb.styles.get(style_id),
                    &text,
                    self.wb.date_system_1904,
                )
            });
            let entry = values.entry(text).or_default();
            entry.0 += cnt;
            entry.1 |= passes;
        };

        for &sid in &seen_default_sids {
            let cnt = flat_sid_counts[sid.0 as usize];
            let raw = self.wb.strings.get(sid);
            if raw.is_empty() {
                blank_count += cnt;
            } else {
                add_group(raw.to_string(), &CellValue::Text(sid), StyleId::DEFAULT, cnt);
            }
        }
        if blank_count > 0 {
            add_group(
                String::new(),
                &CellValue::Empty,
                StyleId::DEFAULT,
                blank_count,
            );
        }
        for (b_idx, &cnt) in bool_counts.iter().enumerate() {
            if cnt > 0 {
                let b = b_idx != 0;
                add_group(
                    (if b { "TRUE" } else { "FALSE" }).to_string(),
                    &CellValue::Bool(b),
                    StyleId::DEFAULT,
                    cnt,
                );
            }
        }
        for ((st_id, err), cnt) in err_counts {
            add_group(
                err.as_str().to_string(),
                &CellValue::Error(err),
                st_id,
                cnt,
            );
        }
        for ((st_id, text), cnt) in rich_empty_counts {
            add_group(text, &CellValue::Empty, st_id, cnt);
        }
        for ((st_id, sid), cnt) in styled_text_counts {
            let style = self.wb.styles.get(st_id);
            let raw = self.wb.strings.get(sid);
            let text = if st_id == StyleId::DEFAULT || is_plain_text_display_style(style) {
                raw.to_string()
            } else {
                let code = effective_num_fmt_code(style).unwrap_or("General");
                format_excel_text(raw, code).text
            };
            add_group(text, &CellValue::Text(sid), st_id, cnt);
        }
        for ((st_id, bits), cnt) in num_counts {
            let n = f64::from_bits(bits);
            let style = self.wb.styles.get(st_id);
            let code = effective_num_fmt_code(style).unwrap_or("General");
            let text =
                format_excel_value(n, code, &self.culture, self.wb.date_system_1904).text;
            add_group(text, &CellValue::Number(n), st_id, cnt);
        }

        let mut out = String::with_capacity(values.len().saturating_mul(48) + 2);
        out.push('[');
        for (i, (text, (count, selected))) in values.iter().enumerate() {
            if i > 0 {
                out.push(',');
            }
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

    /// Cells whose displayed text contains `query`, as `[row, col, ...]`. Hidden rows and columns
    /// are skipped.
    #[must_use]
    pub fn find(&self, sheet: u16, query: &str, match_case: bool) -> Vec<u32> {
        if query.is_empty() {
            return Vec::new();
        }
        let (Some(store), Some(sp)) = (
            self.wb.sheets.get(sheet as usize),
            self.spatials.get(sheet as usize),
        ) else {
            return Vec::new();
        };
        let matcher = NeedleMatcher::compile(query, match_case);
        let mut scratch = UnicodeFoldScratch::default();
        let mut hits: Vec<(u32, u32)> = store
            .iter_populated_cells()
            .into_iter()
            .filter(|(r, c, rid, cid, view)| {
                if sp.is_row_hidden(*r) || sp.is_col_hidden(*c) {
                    return false;
                }
                let text = self.display_text(view, store.get_extra(*rid, *cid));
                matcher.contains_in(&text, &mut scratch)
            })
            .map(|(r, c, ..)| (r, c))
            .collect();
        hits.compact_sort();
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
    /// Restores the scrollable blank area and preserved per-sheet view flags after the workbook
    /// was rebuilt from its saved rows.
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
            if let Some(&(show_gridlines, show_formulas)) = self.view.sheet_view_flags.get(&sheet.id)
            {
                sheet.show_gridlines = show_gridlines;
                sheet.show_formulas = show_formulas;
            }
        }
    }

    pub(crate) fn close_edit_group(&mut self) {
        #[cfg(feature = "collab")]
        {
            if self.collab_bootstrapped {
                self.collab.commit_transaction();
                self.collab.flush_projection(&mut self.wb);
            } else {
                self.local_undo.end_group();
            }
        }
        #[cfg(not(feature = "collab"))]
        self.fallback_undo.end_group();
    }

    /// Brings formulas, blank rows and layout back in line after a batch of edits.
    fn settle_after_edits(&mut self) {
        #[cfg(feature = "collab")]
        if self.collab_bootstrapped {
            self.reconcile_formulas_if_rematerialized();
        }
        self.ensure_min_grid();
        self.ensure_spatials_synced();
    }

    /// Applies `edits` as one Undo step.
    pub(crate) fn apply_edits(&mut self, edits: Vec<SheetEdit>, now_ms: f64) -> Result<(), WasmEngineError> {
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
    pub(crate) fn apply_edit(&mut self, edit: SheetEdit, now: u64) -> Result<(), WasmEngineError> {
        if !self.use_collab_for_mutation() {
            return self.apply_edit_local_unbootstrapped(edit);
        }
        if let SheetEdit::BulkRowVisibility {
            sheet,
            start_row,
            row_count,
            next_packed,
        } = edit
        {
            let mut updates = Vec::new();
            if let Some(store) = self.wb.sheet(sheet) {
                for off in 0..row_count {
                    let Some(rid) = store.rows.id_at(start_row + off) else {
                        break;
                    };
                    let cur = store.rows.metric_of(rid);
                    let next = with_row_vis_nibble(cur, &next_packed, off);
                    if next != cur {
                        updates.push((rid, next));
                    }
                }
            }
            for (rid, metric) in updates {
                self.collab.try_apply_local_mutation(
                    &mut self.wb,
                    LocalMutation::SetRowMetric {
                        sheet,
                        row: rid,
                        metric,
                    },
                    now,
                )?;
            }
            self.rule_cache.invalidate_sheet(sheet);
            return Ok(());
        }
        let touched_sheet = match &edit {
            SheetEdit::Style(at, _) | SheetEdit::Comment(at, _) | SheetEdit::Hyperlink(at, _) => {
                Some(at.sheet)
            }
            SheetEdit::Row(s, ..)
            | SheetEdit::BulkRowVisibility { sheet: s, .. }
            | SheetEdit::Col(s, ..)
            | SheetEdit::Freeze(s, ..)
            | SheetEdit::AutoFilter(s, _)
            | SheetEdit::Merge(s, _)
            | SheetEdit::Unmerge(s, _)
            | SheetEdit::ConditionalFormat(s, ..)
            | SheetEdit::Validation(s, ..)
            | SheetEdit::PageSetup(s, _)
            | SheetEdit::Drawing(s, ..)
            | SheetEdit::Chart(s, _) => Some(*s),
            SheetEdit::Name(scope, ..) => *scope,
        };
        let mutation = match edit {
            SheetEdit::Style(at, style) => LocalMutation::SetStyle {
                sheet: at.sheet,
                row: at.row,
                col: at.col,
                style,
            },
            SheetEdit::Row(sheet, row, metric) => LocalMutation::SetRowMetric { sheet, row, metric },
            SheetEdit::BulkRowVisibility { .. } => return Ok(()),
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
            SheetEdit::ConditionalFormat(sheet, id, rule) => LocalMutation::SetRecord {
                key: RecordKey::ConditionalFormat(sheet, id),
                record: rule.map(Record::ConditionalFormat),
            },
            SheetEdit::Validation(sheet, id, rule) => LocalMutation::SetRecord {
                key: RecordKey::DataValidation(sheet, id),
                record: rule.map(Record::DataValidation),
            },
            SheetEdit::Hyperlink(at, link) => LocalMutation::SetRecord {
                key: RecordKey::Hyperlink(at),
                record: link.map(Record::Hyperlink),
            },
            SheetEdit::Name(scope, name, defined) => LocalMutation::SetRecord {
                key: RecordKey::defined_name(scope, &name),
                record: defined.map(Record::DefinedName),
            },
            SheetEdit::PageSetup(sheet, setup) => LocalMutation::SetRecord {
                key: RecordKey::PageSetup(sheet),
                record: Some(Record::PageSetup(setup)),
            },
            SheetEdit::Drawing(sheet, id, placement) => LocalMutation::SetRecord {
                key: RecordKey::Drawing(sheet, id),
                record: Some(Record::Drawing(placement)),
            },
            SheetEdit::Chart(sheet, drawing) => LocalMutation::SetRecord {
                key: RecordKey::Chart(sheet, drawing.id),
                record: chart_record(&drawing),
            },
        };
        self.collab
            .try_apply_local_mutation(&mut self.wb, mutation, now)?;
        match touched_sheet {
            Some(sid) => self.rule_cache.invalidate_sheet(sid),
            None => self.rule_cache.clear(),
        }
        Ok(())
    }

    #[cfg(not(feature = "collab"))]
    pub(crate) fn apply_edit(&mut self, edit: SheetEdit, _now: u64) -> Result<(), WasmEngineError> {
        // Freeze panes is a view setting, not an undoable edit step (matches `collab` mode).
        if !matches!(edit, SheetEdit::Freeze(..)) {
            self.record_fallback_step();
        }
        let sheet_id = match &edit {
            SheetEdit::Style(at, _) | SheetEdit::Comment(at, _) | SheetEdit::Hyperlink(at, _) => {
                at.sheet
            }
            SheetEdit::Name(scope, name, defined) => {
                self.wb
                    .defined_names
                    .retain(|n| n.scope != *scope || n.name.to_lowercase() != name.to_lowercase());
                self.wb.defined_names.extend(defined.clone());
                match scope {
                    Some(sid) => self.rule_cache.invalidate_sheet(*sid),
                    None => self.rule_cache.clear(),
                }
                return Ok(());
            }
            SheetEdit::Row(s, ..)
            | SheetEdit::BulkRowVisibility { sheet: s, .. }
            | SheetEdit::Col(s, ..)
            | SheetEdit::Freeze(s, ..)
            | SheetEdit::AutoFilter(s, _)
            | SheetEdit::Merge(s, _)
            | SheetEdit::Unmerge(s, _)
            | SheetEdit::ConditionalFormat(s, ..)
            | SheetEdit::Validation(s, ..)
            | SheetEdit::PageSetup(s, _)
            | SheetEdit::Drawing(s, ..)
            | SheetEdit::Chart(s, _) => *s,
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
            SheetEdit::BulkRowVisibility {
                start_row,
                row_count,
                next_packed,
                ..
            } => {
                apply_packed_row_visibility(store, start_row, row_count, &next_packed);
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
            SheetEdit::Hyperlink(at, link) => store.set_hyperlink(at.row, at.col, link),
            SheetEdit::ConditionalFormat(_, id, rule) => {
                store.conditional_formats.retain(|r| r.id != id);
                store.conditional_formats.extend(rule);
            }
            SheetEdit::Validation(_, id, rule) => {
                store.data_validations.retain(|r| r.id != id);
                store.data_validations.extend(rule);
            }
            SheetEdit::PageSetup(_, setup) => {
                store.page_setup = *setup;
            }
            SheetEdit::Drawing(_, id, placement) => {
                if let Some(d) = store.drawings.iter_mut().find(|d| d.id == id) {
                    d.place(placement);
                }
            }
            SheetEdit::Chart(_, drawing) => {
                store.swap_drawing(drawing.id, Some(drawing));
            }
            SheetEdit::Name(..) => {}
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
        self.rule_cache.invalidate_sheet(sheet_id);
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
    pub(crate) fn place_drawing_native(
        &mut self,
        sheet: u16,
        id: u32,
        rect: &[f64],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        self.ensure_spatials_synced();
        let store = &self.wb.sheets[sheet as usize];
        let live = |d: &&SheetDrawing| d.id == id && d.edit != DrawingEdit::Deleted;
        let Some(target) = store.drawings.iter().find(live) else {
            return Ok(());
        };
        let anchor = target.anchor;
        let ids: Vec<u32> = store
            .drawings
            .iter()
            .filter(|d| d.shares_anchor(target))
            .map(|d| d.id)
            .collect();
        let placed = match *rect {
            [x, y, w, h] if rect.iter().all(|v| v.is_finite()) => {
                let (x, y, w, h) = (x.max(0.0), y.max(0.0), w.max(0.0), h.max(0.0));
                let emu = |px: f64| (px * EMU_PER_PX).round() as i64;
                Some(match anchor {
                    DrawingAnchor::TwoCell { edit_as, .. } => DrawingAnchor::TwoCell {
                        from: self.anchor_point_at(sheet, x, y)?,
                        to: self.anchor_point_at(sheet, x + w, y + h)?,
                        edit_as,
                    },
                    DrawingAnchor::OneCell { .. } => DrawingAnchor::OneCell {
                        from: self.anchor_point_at(sheet, x, y)?,
                        ext_cx_emu: emu(w),
                        ext_cy_emu: emu(h),
                    },
                    DrawingAnchor::Absolute { .. } => DrawingAnchor::Absolute {
                        x_emu: emu(x),
                        y_emu: emu(y),
                        cx_emu: emu(w),
                        cy_emu: emu(h),
                    },
                })
            }
            _ => None,
        };
        let store = &self.wb.sheets[sheet as usize];
        let placed = placed.map(|anchor| DrawingPlacement::new(anchor, store));
        let edits = ids
            .into_iter()
            .map(|id| SheetEdit::Drawing(sheet_id, id, placed))
            .collect();
        self.apply_edits(edits, now_ms)
    }

    /// Cell under a point of the sheet, growing the sheet to reach it, and the way into that cell.
    pub(crate) fn anchor_point_at(&mut self, sheet: u16, x: f64, y: f64) -> Result<AnchorPoint, WasmEngineError> {
        let store = &self.wb.sheets[sheet as usize];
        let spatial = &self.spatials[sheet as usize];
        let past = |px: f64, total: u64, size: u16| ((px - total as f64) / f64::from(size)) as u32;
        let (width, height) = (spatial.total_width_px(), spatial.total_height_px());
        let col = if x < width as f64 {
            spatial.col_at_x(x).0
        } else {
            spatial.col_count() + past(x, width, store.cols.default_size_px())
        }
        .min(EXCEL_MAX_COLS - 1);
        let row = if y < height as f64 {
            spatial.row_at_y(y).0
        } else {
            spatial.row_count() + past(y, height, store.rows.default_size_px())
        }
        .min(EXCEL_MAX_ROWS - 1);
        let col_off = x - col_offset_extrapolated(spatial, store, col);
        let row_off = y - row_offset_extrapolated(spatial, store, row);
        let at = self.coord_at(sheet, row, col)?;
        let emu = |px: f64| (px.max(0.0) * EMU_PER_PX).round() as i64;
        Ok(AnchorPoint::new(at.col, emu(col_off), at.row, emu(row_off)))
    }

    pub(crate) fn coord_at(&mut self, sheet: u16, row: u32, col: u32) -> Result<CellCoord, WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        if row >= EXCEL_MAX_ROWS || col >= EXCEL_MAX_COLS {
            return Err(WasmEngineError::CellOutOfBounds { row, col });
        }
        let (rid, cid) = self.wb.sheets[sheet as usize].ensure_cell_ids(row, col)?;
        Ok(CellCoord::new(sheet_id, rid, cid))
    }

    /// Extends the sheet to hold `area` before many cells are written to it.
    pub(crate) fn make_room(
        &mut self,
        sheet: u16,
        area: VisualRect,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let corner = self.coord_at(sheet, area.bottom_row, area.right_col)?;
        #[cfg(feature = "collab")]
        if self.use_collab_for_mutation() {
            self.collab
                .register_axes(&self.wb, corner, sanitize_now_ms(now_ms))?;
        }
        #[cfg(not(feature = "collab"))]
        let _ = (corner, now_ms);
        Ok(())
    }


    pub(crate) fn display_text(&self, view: &CellView, extra: Option<&CellExtra>) -> String {
        shown_text(&self.wb, &self.culture, view, extra)
    }

    pub(crate) fn display_at(&self, store: &SheetStore, row: u32, col: u32) -> String {
        shown_text_at(&self.wb, &self.culture, store, row, col)
    }

    /// Text that recreates the cell's value when typed back into it.
    pub(crate) fn edit_text(&self, value: &CellValue, style: &CellStyle) -> String {
        match value {
            CellValue::Empty => String::new(),
            CellValue::Bool(b) => (if *b { "TRUE" } else { "FALSE" }).to_string(),
            CellValue::Error(err) => err.as_str().to_string(),
            CellValue::Number(n) => match number_format_category(style) {
                "percent" => format!("{}%", self.number_edit_text(round_15_significant(*n * 100.0))),
                "date" => self
                    .date_edit_text(*n)
                    .or_else(|| time_edit_text(*n))
                    .unwrap_or_else(|| self.number_edit_text(*n)),
                _ => self.number_edit_text(*n),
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

    pub(crate) fn number_edit_text(&self, n: f64) -> String {
        let s = NumberCulture::format_edit_text(n);
        if self.culture.decimal_sep == ',' {
            s
        } else {
            s.replace(',', ".")
        }
    }

    pub(crate) fn date_edit_text(&self, serial: f64) -> Option<String> {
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
        let cell_coord = self.wb.sheets.get(sheet as usize).and_then(|store| {
            let (rid, cid) = store.cell_ids_at(row, col)?;
            Some((
                CellCoord::new(store.id, rid, cid),
                store.get_cell(rid, cid),
                store.get_extra(rid, cid),
            ))
        });
        let (coord_opt, view, extra) = match cell_coord {
            Some((coord, view, extra)) => (Some(coord), view, extra),
            None => (None, CellView::default(), None),
        };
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
        if let Some(coord) = coord_opt {
            if let Some(vrec) = self.verbatim_formulas.get(&coord) {
                json.key("unparseableFormula").push_str("true");
                if vrec.unshifted {
                    json.key("unshiftedFormula").push_str("true");
                }
            }
            if self.calc.is_stale_from_external(coord) {
                json.key("staleExternalFormula").push_str("true");
            }
            if self.calc.is_stale_cached_cell(coord) {
                json.key("staleCachedFormula").push_str("true");
            }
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
            if !comment.author.is_empty() {
                push_json_str(json.key("commentAuthor"), &comment.author);
            }
        }
        push_style_json(json.key("style"), style);
        json.close();
    }

    pub(crate) fn read_record(&self, sheet: u16, row: u32, col: u32) -> CellRecord {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return CellRecord::default();
        };
        let Some((rid, cid)) = store.cell_ids_at(row, col) else {
            return CellRecord::default();
        };
        let view = store.get_cell(rid, cid);
        let formula = self.get_cell_formula(sheet, row, col);
        let coord = CellCoord::new(store.id, rid, cid);
        let verbatim_meta = self.verbatim_formulas.get(&coord).map(|v| {
            (
                v.is_dynamic_array,
                v.is_cse_array,
                v.array_ref,
                v.unshifted,
            )
        });
        let bound_meta = self.bound_formulas.get(&coord).map(|b| {
            (
                b.is_cse_array,
                b.loaded_is_dynamic_array,
                b.loaded_array_ref,
            )
        });
        let is_spill_ghost = formula.is_none()
            && (self.calc.is_spill_ghost((store.id, rid, cid)).is_some()
                || self.pending_loaded_spill_ghosts.contains(&coord));
        CellRecord {
            value: if is_spill_ghost {
                CellValue::Empty
            } else {
                view.value
            },
            formula,
            verbatim_meta,
            bound_meta,
            style: self.wb.styles.get(view.style).clone(),
            comment: store.get_comment(rid, cid).cloned(),
            link: store.get_hyperlink(rid, cid).cloned(),
        }
    }


    /// Runs `write` as one Undo step and recalculates the cells it returns.
    pub(crate) fn edit_cells(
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
        self.ensure_spatials_synced();
        result.map(|_| ())
    }

    /// Writes `rec`, read at `from`, to `to`, shifting its formula by the distance it moved.
    pub(crate) fn write_record(
        &mut self,
        sheet: u16,
        to: (u32, u32),
        rec: &CellRecord,
        from: (u32, u32),
        now: u64,
    ) -> Result<CellCoord, WasmEngineError> {
        let coord = self.coord_at(sheet, to.0, to.1)?;
        let shift_rect = |rect_opt: Option<VisualRect>| -> Option<VisualRect> {
            let rect = rect_opt?;
            let dr = i64::from(to.0) - i64::from(from.0);
            let dc = i64::from(to.1) - i64::from(from.1);
            let r1 = u32::try_from(i64::from(rect.top_row) + dr).ok()?;
            let c1 = u32::try_from(i64::from(rect.left_col) + dc).ok()?;
            let r2 = u32::try_from(i64::from(rect.bottom_row) + dr).ok()?;
            let c2 = u32::try_from(i64::from(rect.right_col) + dc).ok()?;
            if r2 >= EXCEL_MAX_ROWS || c2 >= EXCEL_MAX_COLS {
                return None;
            }
            Some(VisualRect::normalized(r1, c1, r2, c2))
        };
        if let Some(formula) = &rec.formula {
            if let Some((is_da, is_cse, array_ref, was_unshifted)) = rec.verbatim_meta {
                self.write_verbatim_formula_cell_with_meta(
                    coord,
                    formula,
                    rec.value.clone(),
                    is_da,
                    is_cse,
                    shift_rect(array_ref),
                    was_unshifted || from != to,
                    now,
                )?;
            } else {
                let own_sheet_name = self.wb.sheets[sheet as usize].name.clone();
                let shifted = translate_sorted_row_formula(formula, &own_sheet_name, from, to);
                let (is_cse, loaded_da, loaded_rect) = rec.bound_meta.unwrap_or((false, false, None));
                self.write_internal_formula_cell(
                    coord.sheet,
                    to.0,
                    to.1,
                    &shifted,
                    rec.value.clone(),
                    is_cse,
                    loaded_da,
                    shift_rect(loaded_rect),
                    now,
                )?;
            }
        } else {
            self.write_plain_cell_value(coord, rec.value.clone(), None, now)?;
        }
        let current = self.wb.sheets[sheet as usize].get_style(coord.row, coord.col);
        if *self.wb.styles.get(current) != rec.style {
            self.apply_edit(SheetEdit::Style(coord, rec.style.clone()), now)?;
        }
        Ok(coord)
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
        let mut linked = Vec::new();
        let store = &self.wb.sheets[sheet as usize];
        store.for_each_cell_in_visual_rect(rect, |_, _, r, c, view| {
            if !view.value.is_empty() || view.formula.is_some() {
                cells.push(CellCoord::new(sheet_id, r, c));
            }
            if store.get_hyperlink(r, c).is_some() {
                linked.push(CellCoord::new(sheet_id, r, c));
            }
        });
        if cells.is_empty() && linked.is_empty() {
            return Ok(());
        }
        self.edit_cells(now_ms, |engine, now| {
            for &coord in &cells {
                engine.write_plain_cell_value(coord, CellValue::Empty, None, now)?;
            }
            for coord in linked {
                engine.apply_edit(SheetEdit::Hyperlink(coord, None), now)?;
            }
            Ok(cells)
        })
    }

    pub fn clear_formats_native(
        &mut self,
        sheet: u16,
        range: &[u32],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let Some(rect) = rect_from(range) else {
            return Ok(());
        };
        let default_style = self.effective_cell_style(StyleId::DEFAULT).clone();
        let store = &self.wb.sheets[sheet as usize];
        let mut edits = Vec::new();
        store.for_each_cell_in_visual_rect(rect, |_, _, r, c, view| {
            if view.style != StyleId::DEFAULT
                && *self.effective_cell_style(view.style) != default_style
            {
                edits.push(SheetEdit::Style(
                    CellCoord::new(sheet_id, r, c),
                    default_style.clone(),
                ));
            }
        });
        if edits.is_empty() {
            return Ok(());
        }
        self.apply_edits(edits, now_ms)
    }

    pub fn apply_styles_native(
        &mut self,
        sheet: u16,
        patches: &str,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let locale = LocaleId::from_locale_tag_lossy(&self.locale_id);
        let default_style = self.effective_cell_style(StyleId::DEFAULT).clone();
        let used = self.wb.sheets[sheet as usize].used_visual_bounds();
        let mut styles: BTreeMap<(u32, u32), CellStyle> = BTreeMap::new();
        let mut new_checkboxes = Vec::new();
        let mut wrapped_rows = Vec::new();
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
            let wraps = keys.contains(&("wrap", "1"));
            let store = &self.wb.sheets[sheet as usize];
            for row in rect.top_row..=rect.bottom_row {
                if wraps {
                    wrapped_rows.push(row);
                }
                for col in rect.left_col..=rect.right_col {
                    let view = store
                        .cell_ids_at(row, col)
                        .map(|(r, c)| store.get_cell(r, c))
                        .unwrap_or_default();
                    let style = styles
                        .entry((row, col))
                        .or_insert_with(|| self.effective_cell_style(view.style).clone());
                    for (key, value) in &keys {
                        apply_style_key_with_default(style, &default_style, key, value, locale);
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
        wrapped_rows.compact_sort();
        wrapped_rows.dedup();
        let mut wrapped_spans = Vec::with_capacity(wrapped_rows.len() * 2);
        for &r in &wrapped_rows {
            let len = wrapped_spans.len();
            if len >= 2 && wrapped_spans[len - 1] + 1 == r {
                wrapped_spans[len - 1] = r;
            } else {
                wrapped_spans.push(r);
                wrapped_spans.push(r);
            }
        }
        self.push_taller_rows(sheet, tallest, &mut edits)?;
        if new_checkboxes.is_empty() && wrapped_spans.is_empty() {
            return self.apply_edits(edits, now_ms);
        }
        self.edit_cells(now_ms, |engine, now| {
            for edit in edits {
                engine.apply_edit(edit, now)?;
            }
            if !wrapped_spans.is_empty() {
                let needed_heights = engine.text_heights(sheet, &wrapped_spans);
                for (row, px) in needed_heights {
                    let needed = px.round() as u16;
                    let at = engine.coord_at(sheet, row, 0)?;
                    let mut metric = engine.wb.sheets[sheet as usize].rows.metric_of(at.row);
                    if metric.size_px < needed {
                        metric.size_px = needed;
                        metric.explicitly_sized = true;
                        engine.apply_edit(SheetEdit::Row(at.sheet, at.row, metric), now)?;
                    }
                }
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

    pub fn set_comment_native(
        &mut self,
        sheet: u16,
        row: u32,
        col: u32,
        text: Option<String>,
        author: Option<String>,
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
                ..current.unwrap_or_else(|| CellComment {
                    author: author.unwrap_or_default(),
                    ..CellComment::default()
                })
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

        let top_is_empty = {
            let store = &self.wb.sheets[sheet as usize];
            let view = store.get_cell(top.row, top.col);
            let is_ghost = view.formula.is_none()
                && (self.calc.is_spill_ghost((store.id, top.row, top.col)).is_some()
                    || self.pending_loaded_spill_ghosts.contains(&top));
            view.formula.is_none() && (is_ghost || view.value.is_empty())
        };

        let mut non_empty_subordinates: Vec<(u32, u32)> = Vec::new();
        {
            let store = &self.wb.sheets[sheet as usize];
            store.for_each_cell_in_visual_rect(rect, |r, c, rid, cid, view| {
                if r == rect.top_row && c == rect.left_col {
                    return;
                }
                let is_ghost = view.formula.is_none()
                    && (self.calc.is_spill_ghost((store.id, rid, cid)).is_some()
                        || self
                            .pending_loaded_spill_ghosts
                            .contains(&CellCoord::new(store.id, rid, cid)));
                if view.formula.is_some() || (!is_ghost && !view.value.is_empty()) {
                    non_empty_subordinates.push((r, c));
                }
            });
        }

        if non_empty_subordinates.is_empty() {
            self.apply_edits(vec![SheetEdit::Merge(top.sheet, region)], now_ms)?;
            return Ok(true);
        }

        non_empty_subordinates.compact_sort();
        let promoted = top_is_empty
            .then(|| non_empty_subordinates.first().copied())
            .flatten()
            .map(|(r, c)| self.read_record(sheet, r, c));

        self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::with_capacity(non_empty_subordinates.len() + 1);
            if let Some(donor) = promoted {
                if let Some(formula) = &donor.formula {
                    if let Some((is_da, is_cse, array_ref, was_unshifted)) = donor.verbatim_meta {
                        engine.write_verbatim_formula_cell_with_meta(
                            top,
                            formula,
                            donor.value,
                            is_da,
                            is_cse,
                            array_ref,
                            was_unshifted,
                            now,
                        )?;
                    } else {
                        let (is_cse, loaded_da, loaded_rect) =
                            donor.bound_meta.unwrap_or((false, false, None));
                        engine.write_internal_formula_cell(
                            top.sheet,
                            rect.top_row,
                            rect.left_col,
                            formula,
                            donor.value,
                            is_cse,
                            loaded_da,
                            loaded_rect,
                            now,
                        )?;
                    }
                } else {
                    engine.write_plain_cell_value(top, donor.value, None, now)?;
                }
                touched.push(top);
            }
            for (sub_r, sub_c) in non_empty_subordinates {
                let sub_coord = engine.coord_at(sheet, sub_r, sub_c)?;
                engine.write_plain_cell_value(sub_coord, CellValue::Empty, None, now)?;
                touched.push(sub_coord);
            }
            engine.apply_edit(SheetEdit::Merge(top.sheet, region), now)?;
            Ok(touched)
        })?;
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


    pub(crate) fn filter_rect(&self, sheet: u16) -> Option<VisualRect> {
        let store = self.wb.sheets.get(sheet as usize)?;
        let af = store.auto_filter.as_ref()?;
        resolve_stable_range(&af.range, &store.rows, &store.cols)
    }

    pub(crate) fn column_filter(&self, sheet: u16, col: u32) -> Option<&ColumnFilterKind> {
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
    pub(crate) fn data_rows(&self, sheet: u16) -> Option<std::ops::RangeInclusive<u32>> {
        let (header, last) = match self.filter_rect(sheet) {
            Some(r) => (r.top_row, r.bottom_row),
            None => {
                let used = self.wb.sheets.get(sheet as usize)?.used_visual_bounds()?;
                (0, used.bottom_row)
            }
        };
        (last > header).then(|| header + 1..=last)
    }

    /// Queues more height for the rows whose new font size, given in points, does not fit.
    fn push_taller_rows(
        &mut self,
        sheet: u16,
        tallest: BTreeMap<u32, f32>,
        edits: &mut Vec<SheetEdit>,
    ) -> Result<(), WasmEngineError> {
        for (row, pt) in tallest {
            let at = self.coord_at(sheet, row, 0)?;
            let mut metric = self.wb.sheets[sheet as usize].rows.metric_of(at.row);
            let needed = line_height_px(pt);
            if metric.size_px < needed {
                metric.size_px = needed;
                metric.explicitly_sized = true;
                edits.push(SheetEdit::Row(at.sheet, at.row, metric));
            }
        }
        Ok(())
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
        if let Some(old) = current.filter(|_| self.is_filtering(sheet)) {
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
        let kind = allowed.map(|values| {
            let mut allowed: HashSet<String> = values.into_iter().collect();
            ColumnFilterKind::Values {
                include_blanks: allowed.remove(""),
                allowed,
                dates: Vec::new(),
            }
        });
        self.set_column_filter(sheet, col, kind, now_ms)
    }

    pub(crate) fn set_column_filter(
        &mut self,
        sheet: u16,
        col: u32,
        kind: Option<ColumnFilterKind>,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.require_sheet_id(sheet)?;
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
        if let Some(kind) = kind {
            state.column_filters.push(ColumnFilter { col: col_id, kind });
        }
        self.apply_filter_state(sheet, state, now_ms)
    }

    pub(crate) fn is_date_style(&self, style: StyleId) -> bool {
        number_format_category(self.wb.styles.get(style)) == "date"
    }

    /// Whether the sheet's filter has a condition, so that hidden rows are left out of copying and
    /// filling.
    pub(crate) fn is_filtering(&self, sheet: u16) -> bool {
        let store = self.wb.sheets.get(sheet as usize);
        store.is_some_and(SheetStore::is_filtering)
    }

    /// Queues a compact packed row-visibility update so that the filter hides the rows for which
    /// `hide` returns true. Rows hidden by hand stay hidden whatever the filter says.
    pub(crate) fn push_row_visibility(
        &self,
        edits: &mut Vec<SheetEdit>,
        sheet: u16,
        rows: std::ops::RangeInclusive<u32>,
        hide: impl Fn(u32) -> bool,
    ) {
        let store = &self.wb.sheets[sheet as usize];
        let start_row = *rows.start();
        let end_row = (*rows.end()).min(store.rows.len().saturating_sub(1));
        if store.rows.is_empty() || start_row > end_row {
            return;
        }
        let row_count = end_row - start_row + 1;
        let mut next_packed = vec![0u64; (row_count as usize).div_ceil(16)];
        let filtering = self.is_filtering(sheet);
        let has_custom_metrics = store.rows.custom_metric_count() > 0;
        let default_metric = rspreadsheet_model::AxisMetric::default_for(store.rows.default_size_px());
        let row_slice = store.rows.as_slice();
        let mut any_changed = false;

        for off in 0..row_count {
            let row = start_row + off;
            let Some(&rid) = row_slice.get(row as usize) else {
                break;
            };
            let current = if has_custom_metrics {
                store.rows.metric_of(rid)
            } else {
                default_metric
            };
            let filtered_out = hide(row);
            let hidden_by_hand = current.hidden && (current.hidden_by_hand || !filtering);
            let hidden_by_filter = filtered_out;
            let hidden = hidden_by_hand || filtered_out;
            if current.hidden != hidden
                || current.hidden_by_hand != hidden_by_hand
                || current.hidden_by_filter != hidden_by_filter
            {
                any_changed = true;
            }
            let nib = pack_row_vis_nibble(AxisMetric { hidden, hidden_by_hand, hidden_by_filter, ..current });
            if nib != 0 {
                let idx = off as usize;
                next_packed[idx / 16] |= nib << ((idx % 16) * 4);
            }
        }

        if any_changed {
            edits.push(SheetEdit::BulkRowVisibility {
                sheet: store.id,
                start_row,
                row_count,
                next_packed,
            });
        }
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
        if query.is_empty() {
            return Ok(0);
        }
        self.settle_loaded_spills();
        let store = &self.wb.sheets[sheet as usize];
        let matcher = NeedleMatcher::compile(query, match_case);
        let mut scratch = UnicodeFoldScratch::default();
        let mut hit_buf = Vec::new();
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
            let next =
                replace_with_matcher(&edit, &matcher, replacement, &mut scratch, &mut hit_buf)
                    .or_else(|| {
                        let shown = self.display_text(&view, store.get_extra(rid, cid));
                        replace_with_matcher(
                            &shown,
                            &matcher,
                            replacement,
                            &mut scratch,
                            &mut hit_buf,
                        )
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
