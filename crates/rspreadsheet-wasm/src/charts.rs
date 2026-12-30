//! Charts for [`WorkbookEngine`]: hands the user interface the XML of a chart and the values its
//! formulas point at, and takes the XML of a new or edited one. Drawing and reading that XML is the
//! user interface's part.

use std::fmt::Write as _;
use std::sync::Arc;

use rspreadsheet_calc::{Array2D, EvalScalar, EvalValue, ResolvedArea, SheetTarget};
use rspreadsheet_locale::format_excel_value;
use rspreadsheet_model::{
    DrawingAnchor, DrawingChart, DrawingEdit, DrawingEditAs, DrawingPlacement, EXCEL_MAX_COLS, EXCEL_MAX_ROWS,
    SheetDrawing,
};
use rspreadsheet_xlsx::xlsx::ColorPalette;
use rspreadsheet_xlsx::xlsx::chart::{chart_formulas, chart_source};

use super::rules::CalcRuleFormulas;
use super::ui::{JsonFields, SheetEdit, effective_num_fmt_code, push_css_color, push_json_str};
use super::*;

#[wasm_bindgen]
impl WorkbookEngine {
    /// The chart `id` as `{xml, theme, refs}`, or nothing when that drawing is none. `theme` holds
    /// (The drawing 0, which no file has, stands for a chart still to be made.) `theme` holds
    /// the colours in the order of a cell colour's `theme` index, and `refs` what
    /// [`Self::chart_values`] tells of every formula in the XML, in document order.
    #[must_use]
    pub fn chart_json(&self, sheet: u16, id: u32) -> String {
        let mut out = String::new();
        let drawing = self.wb.sheets.get(sheet as usize).and_then(|s| s.drawings.iter().find(|d| d.id == id));
        let xml = drawing.and_then(|d| chart_source(d, &self.wb.unknown_parts));
        if xml.is_none() && id != 0 {
            return out;
        }
        let formulas = drawing.and_then(|d| d.chart.as_ref()).map_or(&[][..], |c| &c.formulas);
        let mut json = JsonFields::open(&mut out);
        push_json_str(json.key("xml"), xml.unwrap_or_default());
        let theme = self.wb.unknown_parts.raw_zip_entries.get("xl/theme/theme1.xml");
        let palette = theme.map_or_else(ColorPalette::default, |raw| ColorPalette::from_theme_xml(raw));
        for (i, argb) in palette.theme.into_iter().enumerate() {
            let list = if i == 0 { json.key("theme") } else { json.out() };
            list.push(if i == 0 { '[' } else { ',' });
            push_css_color(list, argb);
        }
        json.out().push(']');
        self.push_chart_values(json.key("refs"), sheet, formulas);
        json.close();
        out
    }

    /// What each of `formulas` points at: `{f, v, rows, cols, at, fmt, hidden}`. `v` lists the values
    /// row by row, an error as `[text]`; it is missing where the formula leads out of the workbook or
    /// nowhere. `at` is the sheet index and the first and last row and column of a single range,
    /// `fmt` the number format of the first filled cell and `hidden` the stretches of `v` in hidden
    /// rows or columns, each as first and last index.
    #[must_use]
    pub fn chart_values(&self, sheet: u16, formulas: Vec<String>) -> String {
        let mut out = String::new();
        self.push_chart_values(&mut out, sheet, &formulas);
        out
    }

    /// `values` in the number format `code`.
    #[must_use]
    pub fn format_values(&self, code: &str, values: &[f64]) -> Vec<String> {
        let date1904 = self.wb.date_system_1904;
        values.iter().map(|&v| format_excel_value(v, code, &self.culture, date1904).text).collect()
    }

    /// Makes the chart of the drawing `id` read `xml`, or puts a new one at `[x, y, w, h]` in sheet
    /// pixels when there is no such drawing. Returns the id of the drawing.
    pub fn set_chart(&mut self, sheet: u16, id: u32, rect: &[f64], xml: &str, now_ms: f64) -> Result<u32, JsValue> {
        self.set_chart_native(sheet, id, rect, xml, now_ms).map_err(|err| JsValue::from_str(&err.to_string()))
    }
}

impl WorkbookEngine {
    pub fn set_chart_native(
        &mut self,
        sheet: u16,
        id: u32,
        rect: &[f64],
        xml: &str,
        now_ms: f64,
    ) -> Result<u32, WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let chart = |part| DrawingChart {
            part,
            xml: Some(Arc::from(xml)),
            formulas: chart_formulas(xml),
        };
        let live = |d: &&SheetDrawing| d.id == id && d.chart.is_some() && d.edit != DrawingEdit::Deleted;
        let drawing = if let Some(old) = self.wb.sheets[sheet as usize].drawings.iter().find(live) {
            let mut drawing = old.clone();
            drawing.chart = Some(Box::new(chart(old.chart.as_ref().and_then(|c| c.part.clone()))));
            drawing
        } else {
            let &[x, y, w, h] = rect else {
                return Err(WasmEngineError::CellOutOfBounds { row: 0, col: 0 });
            };
            self.ensure_spatials_synced();
            let anchor = DrawingAnchor::TwoCell {
                from: self.anchor_point_at(sheet, x.max(0.0), y.max(0.0))?,
                to: self.anchor_point_at(sheet, (x + w).max(0.0), (y + h).max(0.0))?,
                edit_as: DrawingEditAs::TwoCell,
            };
            let placement = DrawingPlacement::new(anchor, &self.wb.sheets[sheet as usize]);
            SheetDrawing::new_chart(self.next_chart_id(sheet), placement, chart(None))
        };
        let id = drawing.id;
        self.apply_edits(vec![SheetEdit::Chart(sheet_id, Box::new(drawing))], now_ms)?;
        Ok(id)
    }

    /// Above the ids of an opened file, and unlike what someone else in a shared workbook takes at
    /// the same moment.
    fn next_chart_id(&self, sheet: u16) -> u32 {
        #[cfg(feature = "collab")]
        let own = if self.collab_bootstrapped {
            self.collab.peer_id() << 12 & 0x3FFF_F000
        } else {
            0
        };
        #[cfg(not(feature = "collab"))]
        let own = 0;
        let ids = self.wb.sheets[sheet as usize].drawings.iter().map(|d| d.id + 1);
        let first = 0x4000_0000 | own;
        ids.filter(|id| (first..first + 0x1000).contains(id)).max().unwrap_or(first)
    }

    fn push_chart_values(&self, out: &mut String, sheet: u16, formulas: &[String]) {
        out.push('[');
        for (i, formula) in formulas.iter().enumerate() {
            if i > 0 {
                out.push(',');
            }
            let mut json = JsonFields::open(out);
            push_json_str(json.key("f"), formula);
            if let Some(areas) = self.chart_areas(sheet, formula) {
                self.push_chart_areas(&mut json, &areas);
            }
            json.close();
        }
        out.push(']');
    }

    /// The values of `formula`, by area where it is a reference; nothing where it leads out of the
    /// workbook or nowhere.
    fn chart_areas(&self, sheet: u16, formula: &str) -> Option<Vec<(Option<ResolvedArea>, Array2D)>> {
        let store = self.wb.sheets.get(sheet as usize)?;
        let (row, col) = store.cell_ids_at(0, 0)?;
        let formulas = CalcRuleFormulas {
            wb: &self.wb,
            calc: &self.calc,
            verbatim_formulas: &self.verbatim_formulas,
            verbatim_fid_to_coord: &self.verbatim_fid_to_coord,
        };
        // A name of the workbook itself is written as one of the external workbook 0.
        let formula = formula.strip_prefix("[0]!").unwrap_or(formula);
        let at = (CellCoord::new(store.id, row, col), (0, 0));
        formulas.with_value(formula, (0, 0), at, &CoordHashMap::default(), |session, value| match value {
            EvalValue::Reference(reference) => {
                let mut parts = Vec::new();
                for mut area in reference.areas {
                    if !matches!(area.target, SheetTarget::Local(_)) {
                        return None;
                    }
                    // Whole columns end where the sheet does, also those written as `$A$1:$A$1048576`.
                    area.whole_row_span |= area.rect.bottom_row + 1 >= EXCEL_MAX_ROWS;
                    area.whole_col_span |= area.rect.right_col + 1 >= EXCEL_MAX_COLS;
                    area.rect = session.effective_materialized_rect(&area)?;
                    let values = session.materialize_area(&area).ok()?;
                    parts.push((Some(area), values));
                }
                Some(parts)
            }
            EvalValue::Array(array) => Some(vec![(None, array)]),
            _ => None,
        })?
    }

    fn push_chart_areas(&self, json: &mut JsonFields<'_>, areas: &[(Option<ResolvedArea>, Array2D)]) {
        let mut hidden: Vec<(usize, usize)> = Vec::new();
        let mut format = None;
        let mut first = 0;
        for (area, array) in areas {
            let Some(ResolvedArea { target: SheetTarget::Local(id), rect, .. }) = area else {
                continue;
            };
            let Some(index) = self.wb.sheets.iter().position(|s| s.id == *id) else {
                continue;
            };
            let store = &self.wb.sheets[index];
            for (i, value) in array.values.iter().enumerate() {
                let (row, col) = (rect.top_row + (i / array.cols) as u32, rect.left_col + (i % array.cols) as u32);
                if format.is_none() && !value.is_empty() {
                    let style = store.cell_ids_at(row, col).map(|(r, c)| self.wb.styles.get(store.get_style(r, c)));
                    format = style.map(|style| effective_num_fmt_code(style).unwrap_or("General"));
                }
                if self.is_row_hidden(index as u16, row) || self.is_col_hidden(index as u16, col) {
                    match hidden.last_mut() {
                        Some((_, last)) if *last + 1 == first + i => *last = first + i,
                        _ => hidden.push((first + i, first + i)),
                    }
                }
            }
            first += array.values.len();
            if areas.len() == 1 {
                let VisualRect { top_row, left_col, bottom_row, right_col } = rect;
                let _ = write!(json.key("at"), "[{index},{top_row},{left_col},{bottom_row},{right_col}]");
            }
        }
        let (rows, cols) = match areas {
            [(_, one)] => (one.rows, one.cols),
            _ => (first, 1),
        };
        let _ = write!(json.key("rows"), "{rows}");
        let _ = write!(json.key("cols"), "{cols}");
        if let Some(format) = format {
            push_json_str(json.key("fmt"), format);
        }
        if !hidden.is_empty() {
            push_list(json.key("hidden"), &hidden, |out, (first, last)| {
                let _ = write!(out, "{first},{last}");
            });
        }
        let values: Vec<_> = areas.iter().flat_map(|(_, array)| &array.values).collect();
        push_list(json.key("v"), &values, |out, value| match value {
            EvalScalar::Number(n) if n.is_finite() => {
                let _ = write!(out, "{n}");
            }
            EvalScalar::Bool(b) => out.push_str(if *b { "true" } else { "false" }),
            EvalScalar::Text(text) => push_json_str(out, text),
            EvalScalar::Error(error) => {
                let _ = write!(out, "[\"{error}\"]");
            }
            EvalScalar::Empty | EvalScalar::Number(_) => out.push_str("null"),
        });
    }
}

fn push_list<T>(out: &mut String, list: &[T], push: impl Fn(&mut String, &T)) {
    out.push('[');
    for (i, item) in list.iter().enumerate() {
        if i > 0 {
            out.push(',');
        }
        push(out, item);
    }
    out.push(']');
}
