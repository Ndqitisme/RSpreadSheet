//! Fast Excel-compatible TSV + HTML range serializer for read-only HTTP clipboard copy.

use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;

use rspreadsheet_locale::{
    NumberCulture, builtin_num_fmt_code, format_excel_text, format_excel_value,
};
use rspreadsheet_model::{
    BorderEdge, BorderStyle, CellExtra, CellStyle, CellValue, CellView, HorizontalAlign,
    SheetStore, VerticalAlign, VisualRect, Workbook,
};

use crate::json::push_json_str;

/// Cap copied cells so accidental full-sheet `Ctrl+A -> Ctrl+C` stays fast and memory-safe.
const MAX_COPY_CELLS: u64 = 250_000;

fn effective_num_fmt_code(style: &CellStyle) -> Option<&str> {
    style
        .num_fmt_code
        .as_deref()
        .filter(|s| !s.trim().is_empty())
        .or_else(|| builtin_num_fmt_code(style.num_fmt_id))
}

/// Formats the displayed text of a cell using `culture` and the workbook's 1900/1904 date system.
pub(crate) fn cell_display_text(
    wb: &Workbook,
    culture: &NumberCulture,
    view: &CellView,
    extra: Option<&CellExtra>,
) -> String {
    let style = wb.styles.get(view.style);
    match view.value {
        CellValue::Empty => extra
            .and_then(|e| e.rich_text.as_deref())
            .map_or_else(String::new, |runs| {
                runs.iter().map(|run| run.text.as_str()).collect()
            }),
        CellValue::Bool(b) => (if b { "TRUE" } else { "FALSE" }).to_string(),
        CellValue::Error(err) => err.as_str().to_string(),
        CellValue::Text(sid) => {
            let raw = wb.strings.get(sid);
            match effective_num_fmt_code(style).map(str::trim) {
                Some(code) if !code.eq_ignore_ascii_case("General") && code != "@" => {
                    format_excel_text(raw, code).text
                }
                _ => raw.to_string(),
            }
        }
        CellValue::Number(n) => {
            let code = effective_num_fmt_code(style).unwrap_or("General");
            format_excel_value(n, code, culture, wb.date_system_1904).text
        }
    }
}

fn push_tsv_field(out: &mut String, field: &str) {
    if field.contains(['\t', '\n', '\r', '"']) {
        out.push('"');
        for ch in field.chars() {
            if ch == '"' {
                out.push_str("\"\"");
            } else {
                out.push(ch);
            }
        }
        out.push('"');
    } else {
        out.push_str(field);
    }
}

fn push_html_escaped(out: &mut String, text: &str) {
    for ch in text.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\n' => out.push_str("<br>"),
            '\r' => {}
            c => out.push(c),
        }
    }
}

fn has_significant_leading_zero(text: &str) -> bool {
    let t = text.trim();
    t.len() >= 2 && t.starts_with('0') && t.bytes().all(|b| b.is_ascii_digit())
}

fn push_border_css(out: &mut String, side: &str, edge: BorderEdge) {
    let css_style = match edge.style {
        BorderStyle::None => return,
        BorderStyle::Thin | BorderStyle::Hair => "1px solid",
        BorderStyle::Medium => "2px solid",
        BorderStyle::Thick => "3px solid",
        BorderStyle::Dashed
        | BorderStyle::MediumDashed
        | BorderStyle::DashDot
        | BorderStyle::MediumDashDot
        | BorderStyle::DashDotDot
        | BorderStyle::MediumDashDotDot
        | BorderStyle::SlantDashDot => "1px dashed",
        BorderStyle::Dotted => "1px dotted",
        BorderStyle::Double => "3px double",
    };
    let color = edge.color_argb.unwrap_or(0xFF22_252A) & 0x00FF_FFFF;
    let _ = write!(out, "border-{side}:{css_style} #{color:06X};");
}

fn build_td_style(style: &CellStyle, view: &CellView, text: &str) -> String {
    let mut css = String::new();
    let explicit_text = effective_num_fmt_code(style).is_some_and(|c| c.trim() == "@");
    if explicit_text || (matches!(view.value, CellValue::Text(_)) && has_significant_leading_zero(text)) {
        css.push_str("mso-number-format:'\\@';");
    }
    if style.bold {
        css.push_str("font-weight:700;");
    }
    if style.italic {
        css.push_str("font-style:italic;");
    }
    if style.underline.is_underlined() && style.strike {
        css.push_str("text-decoration:underline line-through;");
    } else if style.underline.is_underlined() {
        css.push_str("text-decoration:underline;");
    } else if style.strike {
        css.push_str("text-decoration:line-through;");
    }
    if let Some(bg) = style.bg_argb {
        if (bg >> 24) > 0 {
            let _ = write!(css, "background-color:#{:06X};", bg & 0x00FF_FFFF);
        }
    }
    if let Some(fg) = style.fg_argb {
        if (fg >> 24) > 0 {
            let _ = write!(css, "color:#{:06X};", fg & 0x00FF_FFFF);
        }
    }
    match style.h_align {
        HorizontalAlign::Left | HorizontalAlign::Justify => css.push_str("text-align:left;"),
        HorizontalAlign::Center
        | HorizontalAlign::CenterContinuous
        | HorizontalAlign::Distributed => css.push_str("text-align:center;"),
        HorizontalAlign::Right => css.push_str("text-align:right;"),
        HorizontalAlign::General | HorizontalAlign::Fill => {}
    }
    match style.v_align {
        VerticalAlign::Top | VerticalAlign::Justify => css.push_str("vertical-align:top;"),
        VerticalAlign::Bottom => css.push_str("vertical-align:bottom;"),
        VerticalAlign::Middle | VerticalAlign::Distributed => {}
    }
    if style.wrap_text {
        css.push_str("white-space:pre-wrap;");
    }
    push_border_css(&mut css, "top", style.borders.top);
    push_border_css(&mut css, "right", style.borders.right);
    push_border_css(&mut css, "bottom", style.borders.bottom);
    push_border_css(&mut css, "left", style.borders.left);
    css
}

/// Serializes `[r1..=r2, c1..=c2]` on `store` into JSON `{"tsv":"...","html":"..."}`.
pub(crate) fn serialize_range_json(
    wb: &Workbook,
    culture: &NumberCulture,
    store: &SheetStore,
    r1: u32,
    c1: u32,
    r2: u32,
    c2: u32,
) -> String {
    let mut rect = VisualRect::normalized(r1, c1, r2, c2);
    let max_row = store.rows.len().saturating_sub(1);
    let max_col = store.cols.len().saturating_sub(1);
    rect.top_row = rect.top_row.min(max_row);
    rect.bottom_row = rect.bottom_row.min(max_row);
    rect.left_col = rect.left_col.min(max_col);
    rect.right_col = rect.right_col.min(max_col);

    // Trim oversized selections (e.g. Ctrl+A) to the sheet's used bounds so copy stays instant.
    let area = u64::from(rect.row_span()) * u64::from(rect.col_span());
    if area > MAX_COPY_CELLS {
        if let Some(used) = store.used_visual_bounds() {
            if !used.intersects(rect) {
                return "{\"tsv\":\"\",\"html\":\"\"}".to_string();
            }
            rect.top_row = rect.top_row.max(used.top_row);
            rect.left_col = rect.left_col.max(used.left_col);
            rect.bottom_row = rect.bottom_row.min(used.bottom_row);
            rect.right_col = rect.right_col.min(used.right_col);
        } else {
            return "{\"tsv\":\"\",\"html\":\"\"}".to_string();
        }
    }

    let filtering = store.is_filtering();
    let mut rows_to_copy = Vec::with_capacity(rect.row_span() as usize);
    for r in rect.top_row..=rect.bottom_row {
        if filtering {
            if let Some(rid) = store.rows.id_at(r) {
                if store.rows.metric_of(rid).hidden {
                    continue;
                }
            }
        }
        rows_to_copy.push(r);
        if (rows_to_copy.len() as u64) * u64::from(rect.col_span()) >= MAX_COPY_CELLS {
            break;
        }
    }

    if rows_to_copy.is_empty() {
        return "{\"tsv\":\"\",\"html\":\"\"}".to_string();
    }

    // Collect merge anchors & covered cells strictly within the copied rect (only when not filtering).
    let mut merge_anchors: HashMap<(u32, u32), (u32, u32)> = HashMap::new();
    let mut merge_covered: HashSet<(u32, u32)> = HashSet::new();
    if !filtering {
        for (_, m) in store.active_merges() {
            if m.top_row >= rect.top_row
                && m.bottom_row <= rect.bottom_row
                && m.left_col >= rect.left_col
                && m.right_col <= rect.right_col
            {
                let rspan = m.bottom_row - m.top_row + 1;
                let cspan = m.right_col - m.left_col + 1;
                if rspan > 1 || cspan > 1 {
                    merge_anchors.insert((m.top_row, m.left_col), (rspan, cspan));
                    for mr in m.top_row..=m.bottom_row {
                        for mc in m.left_col..=m.right_col {
                            if (mr, mc) != (m.top_row, m.left_col) {
                                merge_covered.insert((mr, mc));
                            }
                        }
                    }
                }
            }
        }
    }

    let mut tsv = String::with_capacity(rows_to_copy.len() * (rect.col_span() as usize) * 8);
    let mut html = String::with_capacity(rows_to_copy.len() * (rect.col_span() as usize) * 24 + 64);
    html.push_str("<table style=\"border-collapse:collapse;\"><tbody>");

    for (row_idx, &r) in rows_to_copy.iter().enumerate() {
        if row_idx > 0 {
            tsv.push_str("\r\n");
        }
        html.push_str("<tr>");
        for (col_idx, c) in (rect.left_col..=rect.right_col).enumerate() {
            if col_idx > 0 {
                tsv.push('\t');
            }
            let (view, extra) = store
                .cell_ids_at(r, c)
                .map(|(rid, cid)| (store.get_cell(rid, cid), store.get_extra(rid, cid)))
                .unwrap_or_default();
            let text = if merge_covered.contains(&(r, c)) {
                String::new()
            } else {
                cell_display_text(wb, culture, &view, extra)
            };
            push_tsv_field(&mut tsv, &text);

            if merge_covered.contains(&(r, c)) {
                continue;
            }
            html.push_str("<td");
            if let Some(&(rspan, cspan)) = merge_anchors.get(&(r, c)) {
                if rspan > 1 {
                    let _ = write!(html, " rowspan=\"{rspan}\"");
                }
                if cspan > 1 {
                    let _ = write!(html, " colspan=\"{cspan}\"");
                }
            }
            let style = wb.styles.get(view.style);
            let td_css = build_td_style(style, &view, &text);
            if !td_css.is_empty() {
                html.push_str(" style=\"");
                html.push_str(&td_css);
                html.push('"');
            }
            html.push('>');
            push_html_escaped(&mut html, &text);
            html.push_str("</td>");
        }
        html.push_str("</tr>");
    }
    html.push_str("</tbody></table>");

    let mut out = String::with_capacity(tsv.len() + html.len() + 32);
    out.push_str("{\"tsv\":");
    push_json_str(&mut out, &tsv);
    out.push_str(",\"html\":");
    push_json_str(&mut out, &html);
    out.push('}');
    out
}
