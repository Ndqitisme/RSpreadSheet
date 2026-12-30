//! Thousands of formulas that read one column share what a recalculation has learnt about it. Their
//! results must stay those of a plain scan, whatever the order of evaluation and after any edit.

use rspreadsheet_calc::CalcGraph;
use rspreadsheet_model::{CellError, CellValue, SheetId, Workbook};

const ROWS: u32 = 200;
/// `A` input keys, `B` input amounts, `C` a formula of `B`; the formulas under test start at `E`.
const FIRST: u32 = 4;

struct Sheet {
    wb: Workbook,
    calc: CalcGraph,
    keys: Vec<u32>,
    amounts: Vec<f64>,
}

impl Sheet {
    fn new() -> Self {
        let mut wb = Workbook::new();
        wb.sheets[0].ensure_grid_size(ROWS + 10, 20).unwrap();
        let mut sheet = Self {
            wb,
            calc: CalcGraph::new(),
            keys: (0..ROWS).map(|r| (r * 37) % 23).collect(),
            amounts: (0..ROWS).map(|r| f64::from((r * 7919) % 101) / 8.0).collect(),
        };
        for r in 0..ROWS {
            sheet.input(r, 0, sheet.keys[r as usize].into());
            sheet.input(r, 1, sheet.amounts[r as usize]);
            sheet.formula(r, 2, &format!("=B{}*2", r + 1));
        }
        sheet
    }

    fn input(&mut self, r: u32, c: u32, n: f64) {
        let (row, col) = self.wb.sheets[0].cell_ids_at(r, c).unwrap();
        self.wb.sheets[0].set_value(row, col, CellValue::Number(n));
    }

    fn formula(&mut self, r: u32, c: u32, text: &str) {
        let (row, col) = self.wb.sheets[0].cell_ids_at(r, c).unwrap();
        self.calc
            .set_cell_formula(&mut self.wb, (SheetId(0), row, col), text)
            .unwrap();
    }

    fn edit(&mut self, r: u32, key: u32, amount: f64) {
        self.keys[r as usize] = key;
        self.amounts[r as usize] = amount;
        self.input(r, 0, key.into());
        self.input(r, 1, amount);
        let at = |c| {
            let (row, col) = self.wb.sheets[0].cell_ids_at(r, c).unwrap();
            (SheetId(0), row, col)
        };
        let seeds = [at(0), at(1)];
        self.calc.recalculate_dirty(&mut self.wb, &seeds);
    }

    fn value(&self, r: u32, c: u32) -> CellValue {
        self.wb.sheets[0].get_value_at(r, c)
    }
}

/// Formula of row `k` (from 1) and what a scan of the inputs gives for it.
type Case = (fn(u32) -> String, fn(&Sheet, usize) -> Option<f64>);

fn cases() -> Vec<Case> {
    vec![
        (
            |k| format!("=SUM($B$1:B{k})"),
            |s, r| Some(s.amounts[..=r].iter().sum()),
        ),
        (
            |k| format!("=C{k}/SUM($C$1:$C$200)"),
            |s, r| Some(s.amounts[r] / s.amounts.iter().sum::<f64>()),
        ),
        (
            |k| format!("=IF(A{k}>5,MAX(C:C)-MIN($C$1:C{k}),AVERAGE($B$1:B{k}))"),
            |s, r| {
                Some(if s.keys[r] > 5 {
                    let max = s.amounts.iter().copied().fold(f64::MIN, f64::max);
                    let min = s.amounts[..=r].iter().copied().fold(f64::MAX, f64::min);
                    (max - min) * 2.0
                } else {
                    s.amounts[..=r].iter().sum::<f64>() / (r + 1) as f64
                })
            },
        ),
        (
            |k| format!("=COUNTIF($A$1:A{k},A{k})"),
            |s, r| Some(s.keys[..=r].iter().filter(|&&k| k == s.keys[r]).count() as f64),
        ),
        (
            |k| format!("=IFERROR(VLOOKUP(A{k}+1,$A$1:$C$200,3,FALSE),-1)"),
            |s, r| {
                let at = s.keys.iter().position(|&k| k == s.keys[r] + 1);
                Some(at.map_or(-1.0, |at| s.amounts[at] * 2.0))
            },
        ),
        (
            |k| format!("=XLOOKUP(A{k},A:A,C:C,,0,-1)"),
            |s, r| {
                let at = s.keys.iter().rposition(|&k| k == s.keys[r])?;
                Some(s.amounts[at] * 2.0)
            },
        ),
        (
            |k| format!("=MATCH(A{k},$A${k}:$A$200,0)+MATCH(A{k},$A$1:$A$200,0)"),
            |s, r| {
                let first = s.keys.iter().position(|&k| k == s.keys[r])?;
                Some((first + 2) as f64)
            },
        ),
        (
            |k| format!("=SUMIFS($C$1:$C$200,$A$1:$A$200,A{k},$B$1:$B$200,B{k})"),
            |s, r| {
                let same = |&at: &usize| s.keys[at] == s.keys[r] && s.amounts[at] == s.amounts[r];
                Some((0..ROWS as usize).filter(same).map(|at| s.amounts[at] * 2.0).sum())
            },
        ),
    ]
}

fn check(sheet: &Sheet, when: &str) {
    for (i, (formula, expected)) in cases().into_iter().enumerate() {
        for r in 0..ROWS {
            let got = sheet.value(r, FIRST + i as u32);
            let want = expected(sheet, r as usize);
            let same = match (&got, want) {
                (CellValue::Number(n), Some(want)) => (n - want).abs() < 1e-9,
                (CellValue::Error(CellError::NA), None) => true,
                _ => false,
            };
            assert!(same, "{when}: {} is {got:?}, a scan gives {want:?}", formula(r + 1));
        }
    }
}

#[test]
fn shared_column_results_equal_a_plain_scan_after_every_edit() {
    let mut sheet = Sheet::new();
    for (i, (formula, _)) in cases().into_iter().enumerate() {
        for r in 0..ROWS {
            sheet.formula(r, FIRST + i as u32, &formula(r + 1));
        }
    }
    sheet.calc.recalculate_all(&mut sheet.wb);
    check(&sheet, "at first");
    for step in 0..25u32 {
        let r = (step * 83) % ROWS;
        sheet.edit(r, (step * 5) % 27, f64::from(step * 3) / 4.0);
        check(&sheet, &format!("after edit {step}"));
    }
}

#[test]
fn an_error_in_a_running_total_shows_from_its_row_and_goes_away() {
    let mut sheet = Sheet::new();
    for r in 0..ROWS {
        sheet.formula(r, FIRST, &format!("=SUM($B$1:B{})", r + 1));
    }
    sheet.calc.recalculate_all(&mut sheet.wb);
    let (row, col) = sheet.wb.sheets[0].cell_ids_at(120, 1).unwrap();
    let seed = [(SheetId(0), row, col)];
    sheet.wb.sheets[0].set_value(row, col, CellValue::Error(CellError::Div0));
    sheet.calc.recalculate_dirty(&mut sheet.wb, &seed);
    assert!(matches!(sheet.value(119, FIRST), CellValue::Number(_)));
    assert_eq!(sheet.value(120, FIRST), CellValue::Error(CellError::Div0));
    assert_eq!(sheet.value(ROWS - 1, FIRST), CellValue::Error(CellError::Div0));

    sheet.wb.sheets[0].set_value(row, col, CellValue::Number(1.0));
    sheet.calc.recalculate_dirty(&mut sheet.wb, &seed);
    assert!(matches!(sheet.value(ROWS - 1, FIRST), CellValue::Number(_)));
}

#[test]
fn a_cycle_through_a_counted_range_stays_a_cycle_after_other_edits() {
    let mut sheet = Sheet::new();
    // E1 counts column D, and D50 reads E1.
    sheet.formula(0, 4, "=COUNTIF($D$1:$D$200,7)");
    sheet.formula(49, 3, "=E1");
    let report = sheet.calc.recalculate_all(&mut sheet.wb);
    assert_eq!(report.circular_cells.len(), 2);
    for r in [80, 3] {
        sheet.input(r, 3, 7.0);
        let (row, col) = sheet.wb.sheets[0].cell_ids_at(r, 3).unwrap();
        let report = sheet
            .calc
            .recalculate_dirty(&mut sheet.wb, &[(SheetId(0), row, col)]);
        assert_eq!(report.circular_cells.len(), 2);
        assert_eq!(sheet.value(0, 4), CellValue::Error(CellError::Calc));
    }
}

/// `D30` reads `E1`, and `E1` reads column `D` without ever looking at `D30`: a circle in Excel. It
/// stays one when only `E1` is calculated again, as when everything is.
#[test]
fn a_circle_through_a_cell_the_formula_never_looks_at_survives_an_edit() {
    for text in [
        "=SUMIFS(D1:D200,A1:A200,1)",
        "=SUMIF(A1:A200,1,D1:D200)",
        "=AVERAGEIFS(D1:D200,A1:A200,\"none\")",
        "=VLOOKUP(3,A1:D200,2,FALSE)",
        "=VLOOKUP(3,A1:D200,2,TRUE)",
        "=XLOOKUP(3,A1:A200,D1:D200)",
        "=INDEX(D1:D200,MATCH(3,A1:A200,0))",
    ] {
        let mut sheet = Sheet::new();
        for r in 0..ROWS {
            // Row 30 holds none of the keys that are looked for.
            sheet.input(r, 0, if r == 29 { 9.0 } else { f64::from(r % 5) });
            sheet.input(r, 3, 1.0);
        }
        sheet.formula(29, 3, "=E1");
        sheet.formula(0, FIRST, text);
        sheet.calc.recalculate_all(&mut sheet.wb);
        let circle = CellValue::Error(CellError::Calc);
        assert_eq!(sheet.value(0, FIRST), circle, "{text}");

        for (r, key) in [(5, 4), (6, 1), (29, 8)] {
            sheet.edit(r, key, 2.0);
            assert_eq!(sheet.value(0, FIRST), circle, "{text} after row {r}");
            assert_eq!(sheet.value(29, 3), circle, "{text} after row {r}");
        }
        // Breaking the circle gives a result again.
        sheet.input(29, 3, 1.0);
        let (row, col) = sheet.wb.sheets[0].cell_ids_at(29, 3).unwrap();
        let cell = (SheetId(0), row, col);
        sheet.calc.remove_formula(&mut sheet.wb, cell);
        sheet.input(29, 3, 1.0);
        sheet.calc.recalculate_dirty(&mut sheet.wb, &[cell]);
        assert_ne!(sheet.value(0, FIRST), circle, "{text}");
    }
}
