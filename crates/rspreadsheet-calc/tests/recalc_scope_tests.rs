//! Shortcuts of the calculation: simple formulas skip the general evaluator, and an inserted row
//! recalculates only what depends on positions. Neither may change a result.

use rspreadsheet_calc::CalcGraph;
use rspreadsheet_locale::LocaleId;
use rspreadsheet_model::{CellValue, SheetId, Workbook};

struct Book {
    wb: Workbook,
    calc: CalcGraph,
    id: SheetId,
}

impl Book {
    fn new() -> Self {
        let wb = Workbook::new();
        let id = wb.active_sheet;
        Self { wb, calc: CalcGraph::with_culture(LocaleId::EnUs.culture()), id }
    }

    fn put(&mut self, row: u32, col: u32, value: CellValue) {
        let (r, c) = self.wb.sheet_mut(self.id).unwrap().ensure_cell_ids(row, col).unwrap();
        self.wb.sheet_mut(self.id).unwrap().set_value(r, c, value);
    }

    fn formula(&mut self, row: u32, col: u32, formula: &str) {
        let (r, c) = self.wb.sheet_mut(self.id).unwrap().ensure_cell_ids(row, col).unwrap();
        self.calc.set_cell_formula(&mut self.wb, (self.id, r, c), formula).unwrap();
    }

    fn show(&self, row: u32, col: u32) -> String {
        match self.wb.sheet(self.id).unwrap().get_value_at(row, col) {
            CellValue::Text(id) => format!("{:?}", self.wb.strings.get(id)),
            other => format!("{other:?}"),
        }
    }

    fn all(&self) -> Vec<String> {
        let sheet = self.wb.sheet(self.id).unwrap();
        (0..sheet.rows.len())
            .flat_map(|r| (0..sheet.cols.len()).map(move |c| (r, c)))
            .map(|(r, c)| self.show(r, c))
            .collect()
    }
}

#[test]
fn simple_formulas_give_the_same_with_and_without_the_general_evaluator() {
    let mut book = Book::new();
    let hello = book.wb.strings.intern("Hello world");
    let digits = book.wb.strings.intern("12.5");
    let empty = book.wb.strings.intern("");
    let values = [
        CellValue::Empty,
        CellValue::Number(3.0),
        CellValue::Number(-2.75),
        CellValue::Number(0.0),
        CellValue::Bool(true),
        CellValue::Text(hello),
        CellValue::Text(digits),
        CellValue::Text(empty),
        CellValue::Error(rspreadsheet_model::CellError::NA),
        CellValue::Number(1e300),
    ];
    for (row, value) in values.iter().enumerate() {
        book.put(row as u32, 0, value.clone());
    }
    let shapes = [
        "#", "-#", "#+@", "#-@", "#*@", "#/@", "#^@", "#&@", "#=@", "#<@", "#>=@", "#<>@", "(#+@)*2-#/3",
        "IF(#>@,#,@)", "IF(#>@,#)", "IF(#,1,2)", "IF(#=@,\"x\",@&\"y\")", "ROUND(#,@)", "ROUNDUP(#*1.5,1)",
        "ROUNDDOWN(#/3,2)", "INT(#)", "ABS(#)", "MOD(#,@)", "SQRT(#)", "LEFT(#,@)", "RIGHT(#,2)", "MID(#,2,3)",
        "LEN(#)", "TRIM(#)", "UPPER(#)", "LOWER(#)", "SUBSTITUTE(#,\"l\",\"L\")", "FIND(\"o\",#)", "SEARCH(\"O\",#)",
        "TEXT(#,\"0.00\")", "VALUE(#)", "DATE(2024,#,@)", "YEAR(#)", "MONTH(#)", "DAY(#)", "AND(#>1,@<2)", "OR(#,@)",
        "AND(#=@,@=#)", "IF(AND(#>0,@>0),ROUND(#/@,2),\"-\")",
    ];
    let mut at = 0;
    let mut pairs = Vec::new();
    for shape in shapes {
        for a in 1..=values.len() {
            for b in 1..=values.len() {
                let formula = shape.replace('#', &format!("A{a}")).replace('@', &format!("A{b}"));
                // `LET` always goes through the general evaluator, and gives back what it is given.
                book.formula(at, 2, &format!("={formula}"));
                book.formula(at, 3, &format!("=LET(unused,0,{formula})"));
                pairs.push((at, formula));
                at += 1;
            }
        }
    }
    book.calc.recalculate_all(&mut book.wb);
    for (row, formula) in pairs {
        assert_eq!(book.show(row, 2), book.show(row, 3), "{formula}");
    }
}

#[test]
fn an_inserted_or_removed_row_leaves_what_a_full_calculation_gives() {
    let mut book = Book::new();
    for row in 0..30 {
        book.put(row, 0, CellValue::Number(f64::from(row) + 1.0));
        book.formula(row, 1, &format!("=A{}*2", row + 1));
        book.formula(row, 2, &format!("=B{}+IF(A{0}>5,1,0)", row + 1));
    }
    let readers = [
        "=SUM(A1:A30)", "=ROW()", "=ROW(A20)", "=ROWS(A1:A30)", "=INDEX(A:A,12)", "=OFFSET(A1,14,0)",
        "=INDIRECT(\"A15\")", "=COUNTBLANK(A1:A30)", "=A10+A11", "=MATCH(20,A1:A30,0)", "=ADDRESS(ROW(A9),1)",
        "=SUM(A1:A5,A12)", "=SUBTOTAL(9,A1:A30)", "=CELL(\"row\",A18)", "=VLOOKUP(21,A1:C30,3,FALSE)", "=A11",
        "=SUM(F11#)",
    ];
    for (row, formula) in readers.iter().enumerate() {
        book.formula(row as u32, 4, formula);
    }
    book.formula(10, 5, "=SEQUENCE(4)");
    book.calc.recalculate_all(&mut book.wb);

    for step in 0..6 {
        let id = book.id;
        let report = match step {
            0 | 1 | 4 => {
                let at = [10, 0, 0, 0, 12][step];
                book.wb.sheet_mut(id).unwrap().insert_rows_at(at, 2, 0).unwrap();
                book.calc.recalculate_after_shift(&mut book.wb, id)
            }
            _ => {
                let at = [0, 0, 1, 11, 0, 20][step];
                book.calc.remove_rows_at(&mut book.wb, id, at, 1);
                book.calc.recalculate_after_shift(&mut book.wb, id)
            }
        };
        assert!(report.evaluated_count < 35, "step {step}: {}", report.evaluated_count);
        let quick = book.all();
        book.calc.recalculate_all(&mut book.wb);
        assert_eq!(quick, book.all(), "step {step}");
    }
}

#[test]
fn a_ctrl_shift_enter_result_fills_its_area() {
    let mut book = Book::new();
    for row in 0..3 {
        book.put(row, 0, CellValue::Number(f64::from(row) + 1.0));
    }
    let mut enter = |row: u32, col: u32, formula: &str, rows: u32, cols: u32| {
        book.formula(row, col, formula);
        let sheet = book.wb.sheet_mut(book.id).unwrap();
        sheet.ensure_grid_size(row + rows, col + cols).unwrap();
        let (r, c) = sheet.cell_ids_at(row, col).unwrap();
        book.calc.set_array_area(rspreadsheet_model::CellCoord::new(book.id, r, c), rows, cols);
    };
    enter(0, 2, "=A1*10", 3, 1); // one value for every cell
    enter(0, 3, "=A1:A3*10", 2, 2); // a column repeated, its third value cut
    enter(0, 5, "=A1:A2*10", 3, 1); // too short
    enter(0, 6, "=A1:A3*10", 1, 1); // only the first value
    book.calc.recalculate_all(&mut book.wb);
    let column = |col: u32| (0..3).map(|row| book.show(row, col)).collect::<Vec<_>>();
    assert_eq!(column(2), ["Number(10.0)", "Number(10.0)", "Number(10.0)"]);
    assert_eq!(column(3), ["Number(10.0)", "Number(20.0)", "Empty"]);
    assert_eq!(column(4), ["Number(10.0)", "Number(20.0)", "Empty"]);
    assert_eq!(column(5), ["Number(10.0)", "Number(20.0)", "Error(NA)"]);
    assert_eq!(column(6), ["Number(10.0)", "Empty", "Empty"]);
}
