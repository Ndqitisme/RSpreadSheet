//! Rules, links and names keep up with cells that are pasted, moved, filled, sorted or copied with
//! their sheet.

use rspreadsheet_wasm::WorkbookEngine;

const NOW: f64 = 1_800_000_000_000.0;

fn fields(pairs: &[(&str, &str)]) -> Vec<String> {
    pairs.iter().flat_map(|&(k, v)| [k.to_string(), v.to_string()]).collect()
}

/// B1:B3 must be greater than the cell to the left; A1:A3 is bold above C1; A1 has a link.
fn engine() -> WorkbookEngine {
    let mut e = WorkbookEngine::new("vi-VN");
    for (row, value) in ["10", "20", "30"].iter().enumerate() {
        e.set_cell_input_native(0, row as u32, 0, value, NOW).unwrap();
    }
    let rule = fields(&[("kind", "custom"), ("formula1", "=B1>A1"), ("showError", "true"), ("errorStyle", "stop")]);
    e.set_data_validation_native(0, &[0, 1, 2, 1], rule, (0, 1), NOW).unwrap();
    let bold = fields(&[("kind", "formula"), ("formula1", "=A1>$C$1"), ("style.bold", "true")]);
    e.set_conditional_format_native(0, "", &[0, 0, 2, 0], bold, (0, 0), NOW).unwrap();
    e.set_hyperlink_native(0, 0, 0, fields(&[("target", "https://example.com")]), NOW).unwrap();
    e
}

fn accepts(e: &WorkbookEngine, sheet: u16, row: u32, col: u32, input: &str) -> bool {
    e.validate_input(sheet, row, col, input).is_none()
}

fn ranges(json: &str) -> Vec<&str> {
    json.split("\"ranges\":")
        .skip(1)
        .map(|rest| &rest[..rest.find("}]").unwrap() + 2])
        .collect()
}

fn range(r: [u32; 4]) -> String {
    let [top, left, bottom, right] = r;
    format!("[{{\"startRow\":{top},\"startCol\":{left},\"endRow\":{bottom},\"endCol\":{right}}}]")
}

fn paste(e: &mut WorkbookEngine, from: [u32; 4], sheet: u16, to: [u32; 4], what: &str, transpose: bool) {
    e.copy_range(0, &from, false);
    e.paste_native(sheet, &to, what, "none", false, transpose, NOW).unwrap();
}

#[test]
fn a_paste_brings_the_rules_and_undo_takes_them_back() {
    let mut e = engine();
    paste(&mut e, [0, 0, 2, 1], 0, [3, 0, 3, 0], "all", false);
    // The same rules, over twice the cells.
    assert_eq!(ranges(&e.data_validations(0, 0, 0)), [range([0, 1, 5, 1])]);
    assert_eq!(ranges(&e.conditional_formats(0, 0, 0)), [range([0, 0, 5, 0])]);
    assert!(e.hyperlink_at(0, 3, 0).contains("https://example.com"));
    assert!(!accepts(&e, 0, 4, 1, "20") && accepts(&e, 0, 4, 1, "21"));
    assert!(e.undo(NOW));
    assert_eq!(ranges(&e.data_validations(0, 0, 0)), [range([0, 1, 2, 1])]);
    assert_eq!(e.hyperlink_at(0, 3, 0), "");
    assert_eq!(e.get_cell_display(0, 3, 0), "");

    paste(&mut e, [0, 0, 2, 1], 0, [3, 0, 3, 0], "values", false);
    assert_eq!(ranges(&e.data_validations(0, 0, 0)), [range([0, 1, 2, 1])]);
    paste(&mut e, [0, 0, 2, 1], 0, [3, 0, 3, 0], "formats", false);
    assert_eq!(ranges(&e.data_validations(0, 0, 0)), [range([0, 1, 2, 1])]);
    assert_eq!(ranges(&e.conditional_formats(0, 0, 0)), [range([0, 0, 5, 0])]);
    paste(&mut e, [0, 0, 2, 1], 0, [3, 0, 3, 0], "validation", false);
    assert_eq!(ranges(&e.data_validations(0, 0, 0)), [range([0, 1, 5, 1])]);
    // Cells without rules clear those of the target.
    paste(&mut e, [20, 5, 20, 5], 0, [1, 0, 1, 1], "all", false);
    assert!(accepts(&e, 0, 1, 1, "-1") && !accepts(&e, 0, 2, 1, "-1"));
}

#[test]
fn rules_reach_other_sheets_and_turn_with_a_transposed_paste() {
    let mut e = engine();
    e.add_sheet(Some("Hai".to_string()));
    for (col, value) in ["1", "2", "3"].iter().enumerate() {
        e.set_cell_input_native(1, 4, col as u32, value, NOW).unwrap();
    }
    paste(&mut e, [0, 0, 2, 1], 1, [4, 0, 4, 0], "all", true);
    // B1:B3 became A6:C6, compared with the row above.
    assert_eq!(ranges(&e.data_validations(1, 0, 0)), [range([5, 0, 5, 2])]);
    assert!(!accepts(&e, 1, 5, 2, "30") && accepts(&e, 1, 5, 2, "31"));
    assert_eq!(ranges(&e.conditional_formats(1, 0, 0)), [range([4, 0, 4, 2])]);
    assert_eq!(ranges(&e.data_validations(0, 0, 0)), [range([0, 1, 2, 1])]);
}

#[test]
fn moved_cells_take_rules_links_and_names_along() {
    let mut e = engine();
    e.set_defined_name_native(None, "Gốc", "='Trang tính 1'!$A$1:$A$3", "", NOW).unwrap();
    e.set_cell_input_native(0, 9, 5, "=SUM(Gốc)", NOW).unwrap();
    e.copy_range(0, &[0, 0, 2, 1], true);
    e.paste_native(0, &[1, 3, 1, 3], "all", "none", false, false, NOW).unwrap();
    assert_eq!(ranges(&e.data_validations(0, 0, 0)), [range([1, 4, 3, 4])]);
    assert_eq!(ranges(&e.conditional_formats(0, 0, 0)), [range([1, 3, 3, 3])]);
    assert_eq!(e.hyperlink_at(0, 0, 0), "");
    assert!(e.hyperlink_at(0, 1, 3).contains("example.com"));
    assert!(e.defined_names().contains("$D$2:$D$4"), "{}", e.defined_names());
    assert_eq!(e.get_cell_display(0, 9, 5), "60");
}

#[test]
fn filling_extends_the_rules() {
    let mut e = engine();
    e.fill_range_native(0, &[1, 0, 2, 1], &[1, 0, 8, 1], "copy", NOW).unwrap();
    assert_eq!(ranges(&e.data_validations(0, 0, 0)), [range([0, 1, 8, 1])]);
    assert_eq!(ranges(&e.conditional_formats(0, 0, 0)), [range([0, 0, 8, 0])]);
    assert_eq!(e.get_cell_display(0, 8, 0), "30");
    assert!(!accepts(&e, 0, 8, 1, "30") && accepts(&e, 0, 8, 1, "31"));
    assert!(e.undo(NOW));
    assert_eq!(ranges(&e.data_validations(0, 0, 0)), [range([0, 1, 2, 1])]);
}

#[test]
fn links_follow_sorting_and_clearing_and_come_from_formulas() {
    let mut e = engine();
    let descending = [0, 0, 1, 0];
    e.sort_range_native(0, &[0, 0, 2, 0], &descending, &[], NOW).unwrap();
    assert_eq!(e.get_cell_display(0, 2, 0), "10");
    assert!(e.hyperlink_at(0, 2, 0).contains("example.com"));
    assert_eq!(e.hyperlink_at(0, 0, 0), "");
    e.clear_range_native(0, &[0, 0, 2, 0], NOW).unwrap();
    assert_eq!(e.hyperlink_at(0, 2, 0), "");

    e.set_cell_input_native(0, 0, 5, "https://a.vn/", NOW).unwrap();
    e.set_cell_input_native(0, 1, 5, "=HYPERLINK(F1&\"x?a=1\";\"Mở\")", NOW).unwrap();
    e.set_cell_input_native(0, 2, 5, "=HYPERLINK(\"#A1\")", NOW).unwrap();
    assert_eq!(e.get_cell_display(0, 1, 5), "Mở");
    assert_eq!(e.hyperlink_at(0, 1, 5), r#"{"target":"https://a.vn/x?a=1"}"#);
    assert_eq!(e.hyperlink_at(0, 2, 5), r#"{"target":"","location":"A1"}"#);
}

#[test]
fn a_copied_sheet_has_its_rules_and_links() {
    let mut e = engine();
    let copy = e.duplicate_sheet_native(0, NOW).unwrap();
    assert_eq!(ranges(&e.data_validations(copy, 0, 0)), [range([0, 1, 2, 1])]);
    assert_eq!(ranges(&e.conditional_formats(copy, 0, 0)), [range([0, 0, 2, 0])]);
    assert!(e.hyperlink_at(copy, 0, 0).contains("example.com"));
    assert!(!accepts(&e, copy, 2, 1, "30") && accepts(&e, copy, 2, 1, "31"));
}
