//! Goal Seek: the input for which a formula gives a wanted result.

use super::*;

/// How close the result must come, as in Excel ("Maximum Change").
const MAX_CHANGE: f64 = 0.001;

#[wasm_bindgen]
impl WorkbookEngine {
    /// Reads a number typed in the language of the workbook view.
    pub fn parse_number(&self, text: &str) -> Option<f64> {
        try_parse_culture_number(text, &self.culture).map(|(value, _)| value)
    }

    /// Changes the input cell so that the formula cell shows `goal` and returns the new input.
    /// Without a solution nothing changes. Cells are `[row, col]`.
    pub fn goal_seek(
        &mut self,
        sheet: u16,
        formula: &[u32],
        goal: f64,
        input: &[u32],
        now_ms: f64,
    ) -> Result<Option<f64>, JsValue> {
        let (&[fr, fc], &[ir, ic]) = (formula, input) else {
            return Ok(None);
        };
        self.goal_seek_native(sheet, (fr, fc), goal, (ir, ic), now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }
}

impl WorkbookEngine {
    pub fn goal_seek_native(
        &mut self,
        sheet: u16,
        formula: (u32, u32),
        goal: f64,
        input: (u32, u32),
        now_ms: f64,
    ) -> Result<Option<f64>, WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        self.update_calc_clock(now_ms);
        let Some(store) = self.wb.sheet_mut(sheet_id) else {
            return Ok(None);
        };
        let (row, col) = store.ensure_cell_ids(input.0, input.1)?;
        let before = store.get_value(row, col);
        let seeds = [(sheet_id, row, col)];
        // Tried in the workbook alone, so that only the outcome is an edit others receive.
        let mut attempt = |value: CellValue| {
            self.wb.sheet_mut(sheet_id)?.set_value(row, col, value);
            let _ = self.calc.recalculate_dirty(&mut self.wb, &seeds);
            match self.wb.sheet(sheet_id)?.get_value_at(formula.0, formula.1) {
                CellValue::Number(n) => Some(n - goal),
                _ => None,
            }
        };
        let start = match before {
            CellValue::Number(n) => n,
            _ => 0.0,
        };
        let found = solve(start, |x| attempt(CellValue::Number(x)));
        attempt(before);

        if let Some(x) = found {
            let coord = CellCoord::new(sheet_id, row, col);
            self.begin_edit_group();
            let written =
                self.write_plain_cell_value(coord, CellValue::Number(x), None, sanitize_now_ms(now_ms));
            self.end_edit_group();
            written?;
            self.resync_formulas_and_recalc(&seeds);
        }
        Ok(found)
    }
}

/// A root of `off`, which is `None` where the formula gives no number.
fn solve(start: f64, mut off: impl FnMut(f64) -> Option<f64>) -> Option<f64> {
    let step = if start == 0.0 { 1.0 } else { start.abs() * 0.01 };
    let mut best = (start, f64::INFINITY);
    // The last points seen on either side of the goal.
    let (mut below, mut above) = (None, None);
    let mut probe = |x: f64, best: &mut (f64, f64)| -> Option<f64> {
        let y = off(x).filter(|y| y.is_finite())?;
        if y.abs() < best.1.abs() {
            *best = (x, y);
        }
        *(if y < 0.0 { &mut below } else { &mut above }) = Some(x);
        Some(y)
    };
    const EXACT: f64 = 1e-10;

    let (mut x0, mut y0) = (start, probe(start, &mut best));
    let mut x1 = start + step;
    for _ in 0..50 {
        let Some(a) = y0 else { break };
        let y1 = probe(x1, &mut best);
        let Some(b) = y1 else {
            // Past the edge of what the formula accepts, such as LN(0).
            x1 = x0 + (x1 - x0) / 2.0;
            continue;
        };
        if best.1.abs() < EXACT || a == b {
            break;
        }
        let next = x1 - b * (x1 - x0) / (b - a);
        if !next.is_finite() || next == x1 {
            break;
        }
        (x0, y0, x1) = (x1, y1, next);
    }
    if best.1.abs() >= EXACT {
        for k in 0..64 {
            let reach = step * 2f64.powi(k);
            for x in [start + reach, start - reach] {
                probe(x, &mut best);
            }
        }
        if let (Some(mut lo), Some(mut hi)) = (below, above) {
            for _ in 0..200 {
                let mid = lo + (hi - lo) / 2.0;
                if mid == lo || mid == hi || best.1.abs() < EXACT {
                    break;
                }
                match off(mid) {
                    Some(y) => {
                        if y.abs() < best.1.abs() {
                            best = (mid, y);
                        }
                        *(if y < 0.0 { &mut lo } else { &mut hi }) = mid;
                    }
                    None => break,
                }
            }
        }
    }
    if best.1.abs() > MAX_CHANGE {
        return None;
    }
    // 0.05 rather than 0.0499999999998, where that is as good.
    let short: f64 = format!("{:.9e}", best.0).parse().unwrap_or(best.0);
    match off(short) {
        Some(y) if y.abs() <= best.1.abs().max(1e-6) => Some(short),
        _ => Some(best.0),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn seek(formula: &str, start: &str, goal: f64) -> (Option<f64>, String) {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, start, 1.0).unwrap();
        e.set_cell_input_native(0, 0, 1, formula, 2.0).unwrap();
        let found = e.goal_seek_native(0, (0, 1), goal, (0, 0), 3.0).unwrap();
        let shown = e.get_cell_display(0, 0, 0);
        assert_eq!(found.is_some(), e.undo(4.0) && e.get_cell_formula(0, 0, 1).is_some());
        (found, shown)
    }

    #[test]
    fn finds_the_input_or_leaves_the_sheet_alone() {
        assert_eq!(seek("=A1*1.1", "100", 220.0), (Some(200.0), "200".into()));
        assert_eq!(seek("=A1*3+5", "", 5.0).0, Some(0.0));
        assert_eq!(seek("=A1^2", "-3", 16.0).0, Some(-4.0));
        assert_eq!(seek("=ROUND(A1,0)*10", "1", 70.0).0.map(f64::round), Some(7.0));
        assert_eq!(seek("=LN(A1)", "1", -2.0).0.map(|x| (x * 1e6).round()), Some(135_335.0));
        let rate = seek("=PMT(A1/12,360,-200000)", "0.01", 1073.64).0.unwrap();
        assert!((rate - 0.05).abs() < 1e-5, "{rate}");
        assert_eq!(seek("=A1^2", "3", -1.0), (None, "3".into()));
        assert_eq!(seek("=7", "3", 8.0), (None, "3".into()));
    }
}
