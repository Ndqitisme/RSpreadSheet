//! Charts: hands the page the XML of a chart and the values its formulas point at. Drawing is the
//! page's part. Without the calculation engine only plain references are read; for a name or a
//! function the page falls back to the values kept in the XML.

use std::fmt::Write as _;

use rspreadsheet_locale::{NumberCulture, format_excel_value};
use rspreadsheet_model::formula_refs::{FormulaPiece, split_formula_refs};
use rspreadsheet_model::{
    CellValue, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, SheetStore, VisualRect, Workbook, unquote_sheet_name,
};
use rspreadsheet_layout::ViewportSpatialIndex;
use rspreadsheet_xlsx::xlsx::ColorPalette;
use rspreadsheet_xlsx::xlsx::chart::chart_source;

use crate::clipboard::effective_num_fmt_code;
use crate::json::{push_css_hex, push_json_f64, push_json_str};

/// More cells than this in one formula are left out: no chart shows them apart.
const MAX_CHART_CELLS: usize = 1 << 20;

/// `{xml, theme, refs}` as the editor's engine has it, or nothing when the drawing is no chart.
pub(crate) fn chart_json(wb: &Workbook, spatials: &[ViewportSpatialIndex], sheet: usize, id: u32) -> String {
    let mut out = String::new();
    let drawing = wb.sheets.get(sheet).and_then(|s| s.drawings.iter().find(|d| d.id == id));
    let Some((chart, xml)) = drawing.and_then(|d| Some((d.chart.as_ref()?, chart_source(d, &wb.unknown_parts)?))) else {
        return out;
    };
    out.push_str("{\"xml\":");
    push_json_str(&mut out, xml);
    let theme = wb.unknown_parts.raw_zip_entries.get("xl/theme/theme1.xml");
    let palette = theme.map_or_else(ColorPalette::default, |raw| ColorPalette::from_theme_xml(raw));
    for (i, argb) in palette.theme.into_iter().enumerate() {
        out.push_str(if i == 0 { ",\"theme\":[" } else { "," });
        push_css_hex(&mut out, argb);
    }
    out.push_str("],\"refs\":[");
    for (i, formula) in chart.formulas.iter().enumerate() {
        out.push_str(if i == 0 { "{\"f\":" } else { ",{\"f\":" });
        push_json_str(&mut out, formula);
        if let Some(areas) = areas_of(wb, sheet, formula) {
            push_areas(&mut out, wb, spatials, &areas);
        }
        out.push('}');
    }
    out.push_str("]}");
    out
}

pub(crate) fn format_values(code: &str, values: &[f64], culture: &NumberCulture, date1904: bool) -> Vec<String> {
    values.iter().map(|&v| format_excel_value(v, code, culture, date1904).text).collect()
}

/// The areas of a formula that is a reference or a list of them in parentheses.
fn areas_of(wb: &Workbook, sheet: usize, formula: &str) -> Option<Vec<(usize, VisualRect)>> {
    let mut areas: Vec<(usize, VisualRect)> = Vec::new();
    let mut on = sheet;
    let mut to_corner = false;
    for piece in split_formula_refs(formula) {
        let rect = match piece {
            FormulaPiece::Sheet(name) => {
                let name = unquote_sheet_name(name.strip_suffix('!')?)?;
                on = wb.sheets.iter().position(|s| s.name.eq_ignore_ascii_case(&name) || s.name.to_lowercase() == name.to_lowercase())?;
                continue;
            }
            FormulaPiece::Text(text) => {
                if text == ":" {
                    to_corner = true;
                } else if !text.chars().all(|c| matches!(c, '(' | ')' | ',' | ' ')) {
                    return None;
                }
                continue;
            }
            FormulaPiece::Cell { row, col } => VisualRect::normalized(row.0, col.0, row.0, col.0),
            FormulaPiece::Rows { from, to, .. } => VisualRect::normalized(from.0, 0, to.0, EXCEL_MAX_COLS - 1),
            FormulaPiece::Cols { from, to, .. } => VisualRect::normalized(0, from.0, EXCEL_MAX_ROWS - 1, to.0),
        };
        if std::mem::take(&mut to_corner) {
            let (_, last) = areas.last_mut()?;
            *last = VisualRect::normalized(
                last.top_row.min(rect.top_row),
                last.left_col.min(rect.left_col),
                last.bottom_row.max(rect.bottom_row),
                last.right_col.max(rect.right_col),
            );
        } else {
            areas.push((on, rect));
        }
    }
    for (on, rect) in &mut areas {
        // Whole rows and columns end where the sheet does.
        let used = wb.sheets[*on].used_visual_bounds();
        if rect.bottom_row + 1 >= EXCEL_MAX_ROWS {
            rect.bottom_row = used.map_or(0, |u| u.bottom_row).max(rect.top_row);
        }
        if rect.right_col + 1 >= EXCEL_MAX_COLS {
            rect.right_col = used.map_or(0, |u| u.right_col).max(rect.left_col);
        }
    }
    let cells: usize = areas.iter().map(|(_, r)| r.row_span() as usize * r.col_span() as usize).sum();
    (!areas.is_empty() && cells <= MAX_CHART_CELLS).then_some(areas)
}

fn push_areas(out: &mut String, wb: &Workbook, spatials: &[ViewportSpatialIndex], areas: &[(usize, VisualRect)]) {
    let mut values: Vec<CellValue> = Vec::new();
    let mut hidden: Vec<(usize, usize)> = Vec::new();
    let mut format = None;
    for &(on, rect) in areas {
        let store: &SheetStore = &wb.sheets[on];
        let cols = rect.col_span() as usize;
        let first = values.len();
        values.resize(first + rect.row_span() as usize * cols, CellValue::Empty);
        store.for_each_cell_in_visual_rect(rect, |row, col, _, _, view| {
            if view.value == CellValue::Empty {
                return;
            }
            if format.is_none() {
                format = Some(effective_num_fmt_code(wb.styles.get(view.style)).unwrap_or("General"));
            }
            values[first + (row - rect.top_row) as usize * cols + (col - rect.left_col) as usize] = view.value;
        });
        let Some(spatial) = spatials.get(on) else {
            continue;
        };
        for at in first..values.len() {
            let (row, col) = ((at - first) / cols, (at - first) % cols);
            if spatial.is_row_hidden(rect.top_row + row as u32) || spatial.is_col_hidden(rect.left_col + col as u32) {
                match hidden.last_mut() {
                    Some((_, last)) if *last + 1 == at => *last = at,
                    _ => hidden.push((at, at)),
                }
            }
        }
    }
    let (rows, cols) = match areas {
        [(_, one)] => (one.row_span() as usize, one.col_span() as usize),
        _ => (values.len(), 1),
    };
    let _ = write!(out, ",\"rows\":{rows},\"cols\":{cols}");
    if let Some(format) = format {
        out.push_str(",\"fmt\":");
        push_json_str(out, format);
    }
    if !hidden.is_empty() {
        for (i, (first, last)) in hidden.into_iter().enumerate() {
            let _ = write!(out, "{}{first},{last}", if i == 0 { ",\"hidden\":[" } else { "," });
        }
        out.push(']');
    }
    out.push_str(",\"v\":[");
    for (i, value) in values.into_iter().enumerate() {
        if i > 0 {
            out.push(',');
        }
        match value {
            CellValue::Empty => out.push_str("null"),
            CellValue::Bool(b) => out.push_str(if b { "true" } else { "false" }),
            CellValue::Number(n) => push_json_f64(out, n),
            CellValue::Text(text) => push_json_str(out, wb.strings.get(text)),
            CellValue::Error(error) => {
                let _ = write!(out, "[\"{}\"]", error.as_str());
            }
        }
    }
    out.push(']');
}

#[cfg(test)]
mod tests {
    use super::*;
    use rspreadsheet_model::{DrawingAnchor, DrawingChart, DrawingPlacement, SheetDrawing};

    #[test]
    fn a_chart_reads_plain_references_and_leaves_the_rest_to_its_xml() {
        let mut wb = Workbook::new();
        wb.sheets[0].name = "Số liệu".into();
        let words = ["Jan", "Feb"].map(|w| wb.strings.intern(w));
        let sheet = &mut wb.sheets[0];
        for (row, word) in words.into_iter().enumerate() {
            sheet.set_value_at(row as u32, 0, CellValue::Text(word)).expect("cell");
            sheet.set_value_at(row as u32, 1, CellValue::Number(row as f64 + 0.5)).expect("cell");
        }
        let formulas = ["'số liệu'!$A$1:$A$2", "'Số liệu'!$B:$B", "('Số liệu'!$B$2,'Số liệu'!$B$1)", "Total", "Gone!$A$1", "SUM(A1)"];
        let chart = DrawingChart {
            part: None,
            xml: Some("<c:chart/>".into()),
            formulas: formulas.map(String::from).to_vec(),
        };
        let placement = DrawingPlacement::new(
            DrawingAnchor::Absolute {
                x_emu: 0,
                y_emu: 0,
                cx_emu: 9525,
                cy_emu: 9525,
            },
            sheet,
        );
        sheet.drawings.push(SheetDrawing::new_chart(7, placement, chart));
        let json = chart_json(&wb, &[], 0, 7);
        assert!(json.starts_with("{\"xml\":\"<c:chart/>\",\"theme\":[\"#FFFFFF\","), "{json}");
        assert!(json.contains("\"rows\":2,\"cols\":1,\"fmt\":\"General\",\"v\":[\"Jan\",\"Feb\"]"), "{json}");
        assert!(json.contains("$B:$B\",\"rows\":2,\"cols\":1,\"fmt\":\"General\",\"v\":[0.5,1.5]"), "{json}");
        assert!(json.contains("\"v\":[1.5,0.5]"), "{json}");
        assert!(json.ends_with("{\"f\":\"Total\"},{\"f\":\"Gone!$A$1\"},{\"f\":\"SUM(A1)\"}]}"), "{json}");
        assert_eq!(chart_json(&wb, &[], 0, 8), "");
    }
}
