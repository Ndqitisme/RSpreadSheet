//! Questions a dialog asks before it writes anything: what a formula would give, which tables the
//! workbook has and which formula fills a cell.

use std::fmt::Write as _;

use rspreadsheet_calc::{
    Array2D, EvalScalar, parse_formula_with_culture, resolve_table_visual_rect,
};
use rspreadsheet_model::resolve_table_column_names;

use super::ui::{JsonFields, flat_rect, push_json_str};
use super::*;

#[wasm_bindgen]
impl WorkbookEngine {
    /// JSON rows of what `formula`, typed in the language of the workbook, would give in the first cell
    /// of `sheet`: at most `max_rows` of them. An error is `{"error":"#N/A"}`. Changes nothing.
    pub fn evaluate(&self, sheet: u16, formula: &str, max_rows: u32) -> Result<String, JsValue> {
        self.evaluate_native(sheet, formula, max_rows)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// JSON array of the tables of the workbook that have a title row. Their range is without totals.
    #[must_use]
    pub fn tables(&self) -> String {
        let mut out = String::from("[");
        for (sheet, store) in self.wb.sheets.iter().enumerate() {
            for table in store.tables.iter().filter(|t| t.header_row_count == 1) {
                let Some((rect, totals)) = resolve_table_visual_rect(store, table) else {
                    continue;
                };
                if out.len() > 1 {
                    out.push(',');
                }
                let mut json = JsonFields::open(&mut out);
                push_json_str(json.key("name"), &table.name);
                let _ = write!(json.key("sheet"), "{sheet}");
                let [top, left, bottom, right] = flat_rect(rect);
                let _ = write!(
                    json.key("range"),
                    "{{\"startRow\":{top},\"startCol\":{left},\"endRow\":{},\"endCol\":{right}}}",
                    bottom.saturating_sub(totals)
                );
                let list = json.key("columns");
                list.push('[');
                let names =
                    resolve_table_column_names(&self.wb, store, table, rect, |n| n.to_string());
                for (i, (_, _, name)) in names.iter().enumerate() {
                    if i > 0 {
                        list.push(',');
                    }
                    push_json_str(list, name);
                }
                list.push(']');
                json.close();
            }
        }
        out.push(']');
        out
    }

    /// `[top, left, bottom, right]` of the cells filled by the formula that fills this one, which stands
    /// in the first of them. Empty when no formula does.
    #[must_use]
    pub fn formula_area(&self, sheet: u16, row: u32, col: u32) -> Vec<u32> {
        let area = || {
            let store = self.wb.sheets.get(sheet as usize)?;
            let (row_id, col_id) = store.cell_ids_at(row, col)?;
            let at = CellCoord::new(store.id, row_id, col_id);
            let owner = self
                .calc
                .is_spill_ghost((at.sheet, at.row, at.col))
                .or_else(|| self.pending_loaded_spill_owners.get(&at).copied())
                .unwrap_or(at);
            if let Some(rect) = self.calc.spill_rect_of(&self.wb, (owner.sheet, owner.row, owner.col)) {
                return Some(rect);
            }
            // A result read from a file is not calculated until something changes.
            let row = store.rows.index_of(owner.row)?;
            let col = store.cols.index_of(owner.col)?;
            self.get_cell_formula(sheet, row, col)?;
            let mut rect = VisualRect::normalized(row, col, row, col);
            for (cell, _) in self.pending_loaded_spill_owners.iter().filter(|(_, o)| **o == owner) {
                rect.bottom_row = rect.bottom_row.max(store.rows.index_of(cell.row)?);
                rect.right_col = rect.right_col.max(store.cols.index_of(cell.col)?);
            }
            Some(rect)
        };
        area().map_or_else(Vec::new, |rect| flat_rect(rect).to_vec())
    }

    /// `value` in an Excel number format, as a cell of this workbook would show it.
    #[must_use]
    pub fn format_number(&self, value: f64, code: &str) -> String {
        format_excel_value(value, code, &self.culture, self.wb.date_system_1904).text
    }
}

impl WorkbookEngine {
    pub fn evaluate_native(
        &self,
        sheet: u16,
        formula: &str,
        max_rows: u32,
    ) -> Result<String, WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let (row, col) = self.wb.sheets[sheet as usize]
            .cell_ids_at(0, 0)
            .ok_or(WasmEngineError::CellOutOfBounds { row: 0, col: 0 })?;
        let ast = parse_formula_with_culture(&self.wb, sheet_id, formula, &self.culture)?;
        let typed = CoordHashMap::default();
        let mut session = self.calc.session_at(&self.wb, CellCoord::new(sheet_id, row, col), &typed);
        let value = session.eval_expr(sheet_id, &ast, &Default::default());
        let result = match session.to_array(&value) {
            Ok(array) => array,
            Err(err) => Array2D::single(EvalScalar::Error(err)),
        };
        let mut out = String::from("[");
        for r in 0..result.rows.min(max_rows as usize) {
            out.push_str(if r > 0 { ",[" } else { "[" });
            for c in 0..result.cols {
                if c > 0 {
                    out.push(',');
                }
                match result.get(r, c) {
                    EvalScalar::Empty => out.push_str("null"),
                    EvalScalar::Number(n) => {
                        let _ = write!(out, "{n}");
                    }
                    EvalScalar::Bool(b) => out.push_str(if *b { "true" } else { "false" }),
                    EvalScalar::Text(text) => push_json_str(&mut out, text),
                    EvalScalar::Error(err) => {
                        out.push_str("{\"error\":");
                        push_json_str(&mut out, err.as_str());
                        out.push('}');
                    }
                }
            }
            out.push(']');
        }
        out.push(']');
        Ok(out)
    }
}
