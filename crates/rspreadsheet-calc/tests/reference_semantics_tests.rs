//! What depends on what: references that are not read, cycles, and incremental recalculation.

use rspreadsheet_calc::CalcGraph;
use rspreadsheet_locale::LocaleId;
use rspreadsheet_model::{CellValue, SheetId, Workbook};

struct Sheet {
    wb: Workbook,
    calc: CalcGraph,
    id: SheetId,
}

impl Sheet {
    fn new() -> Self {
        let wb = Workbook::new();
        let id = wb.active_sheet;
        Self { wb, calc: CalcGraph::with_culture(LocaleId::EnUs.culture()), id }
    }

    fn at(address: &str) -> (u32, u32) {
        let col = u32::from(address.as_bytes()[0] - b'A');
        (address[1..].parse::<u32>().unwrap() - 1, col)
    }

    /// Enters a number or a formula and calculates what depends on it.
    fn set(&mut self, address: &str, input: &str) {
        let (row, col) = Self::at(address);
        let (rid, cid) = self.wb.sheet_mut(self.id).unwrap().ensure_cell_ids(row, col).unwrap();
        let cell = (self.id, rid, cid);
        if input.starts_with('=') {
            self.calc.set_cell_formula(&mut self.wb, cell, input).unwrap();
        } else {
            self.calc.remove_formula(&mut self.wb, cell);
            let value = CellValue::Number(input.parse().unwrap());
            self.wb.sheet_mut(self.id).unwrap().set_value(rid, cid, value);
        }
        self.calc.recalculate_dirty(&mut self.wb, &[cell]);
    }

    fn show(&self, address: &str) -> String {
        let (row, col) = Self::at(address);
        match self.wb.sheet(self.id).unwrap().get_value_at(row, col) {
            CellValue::Empty => String::new(),
            CellValue::Number(n) => n.to_string(),
            CellValue::Bool(b) => b.to_string(),
            CellValue::Text(id) => self.wb.strings.get(id).to_string(),
            CellValue::Error(e) => e.as_str().to_string(),
        }
    }

    fn assert_full_recalculation_agrees(&mut self, addresses: &[&str]) {
        let incremental: Vec<String> = addresses.iter().map(|a| self.show(a)).collect();
        self.calc.recalculate_all(&mut self.wb);
        let full: Vec<String> = addresses.iter().map(|a| self.show(a)).collect();
        assert_eq!(incremental, full);
    }
}

#[test]
fn a_reference_used_only_for_its_position_or_formula_is_not_circular() {
    let mut s = Sheet::new();
    s.set("B5", "=ROWS(A$1:A5)");
    for row in 1..=5 {
        s.set(&format!("A{row}"), &format!("=B5+{row}"));
    }
    assert_eq!(s.show("B5"), "5");
    assert_eq!(s.show("A5"), "10");

    // FORMULATEXT.xlsx: E1 shows the text of a formula that reads E1.
    s.set("E1", "=CONCATENATE(FORMULATEXT(F1),\" NOT CIRCULAR!\")");
    s.set("F1", "=E1");
    assert_eq!(s.show("E1"), "=E1 NOT CIRCULAR!");
    assert_eq!(s.show("F1"), "=E1 NOT CIRCULAR!");

    // ISREF_ISFORMULA_ISODD_ISEVEN.xlsx C9.
    s.set("C9", "=ISFORMULA(INDIRECT(\"C9\"))");
    assert_eq!(s.show("C9"), "true");
    s.assert_full_recalculation_agrees(&["B5", "A1", "A5", "E1", "F1", "C9"]);
}

#[test]
fn formulatext_follows_an_edited_formula() {
    let mut s = Sheet::new();
    s.set("A1", "=1+1");
    s.set("B1", "=FORMULATEXT(A1)");
    s.set("C1", "=ISFORMULA(A1)");
    s.set("A1", "=2+2");
    assert_eq!(s.show("B1"), "=2+2");
    s.set("A1", "7");
    assert_eq!(s.show("B1"), "#N/A");
    assert_eq!(s.show("C1"), "false");
}

#[test]
fn real_cycles_are_found_and_cleared() {
    let mut s = Sheet::new();
    s.set("A1", "=B1+1");
    s.set("B1", "=C1+1");
    s.set("C1", "=SUM(A1:B1)");
    for cell in ["A1", "B1", "C1"] {
        assert_eq!(s.show(cell), "#CALC!", "{cell}");
    }
    s.set("C1", "10");
    assert_eq!(s.show("A1"), "12");
    // An untaken branch does not close a cycle.
    s.set("C1", "=IF(TRUE,4,A1)");
    assert_eq!(s.show("A1"), "6");
    s.assert_full_recalculation_agrees(&["A1", "B1", "C1"]);
}

#[test]
fn a_changed_input_reaches_every_dependent() {
    let mut s = Sheet::new();
    for row in 1..=4 {
        s.set(&format!("A{row}"), &row.to_string());
    }
    s.set("B1", "=SUM(A1:A4)");
    s.set("C1", "=B1*2");
    s.set("D1", "=INDIRECT(\"A\"&A1)");
    s.set("E1", "=A1:A4*10");
    s.set("F1", "=SUM(E1#)");
    s.set("G1", "=COUNTIF(A1:A4,\">2\")");
    let all = ["B1", "C1", "D1", "E1", "E4", "F1", "G1"];
    assert_eq!(all.map(|c| s.show(c)), ["10", "20", "1", "10", "40", "100", "2"]);
    s.set("A1", "3");
    assert_eq!(all.map(|c| s.show(c)), ["12", "24", "3", "30", "40", "120", "3"]);
    s.set("A4", "=A1-3");
    assert_eq!(all.map(|c| s.show(c)), ["8", "16", "3", "30", "0", "80", "2"]);
    s.assert_full_recalculation_agrees(&all);
}

#[test]
fn an_old_style_formula_never_spills() {
    let mut s = Sheet::new();
    s.set("A1", "1");
    s.set("A2", "2");
    s.set("C1", "=TRANSPOSE(A1:A2)");
    assert_eq!(s.show("D1"), "2");
    let (rid, cid) = s.wb.sheet(s.id).unwrap().cell_ids_at(0, 2).unwrap();
    let fid = s.calc.formula_id_at((s.id, rid, cid)).unwrap();
    s.calc.set_legacy_implicit_intersection(fid, true);
    s.calc.recalculate_all(&mut s.wb);
    assert_eq!(s.show("C1"), "1");
    assert_eq!(s.show("D1"), "");
}
