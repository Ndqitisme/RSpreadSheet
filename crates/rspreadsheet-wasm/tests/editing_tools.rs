//! Paste options, moving cut cells, filling, hiding and sheet copies, checked on the workbook.

use rspreadsheet_wasm::WorkbookEngine;

const NOW: f64 = 1_800_000_000_000.0;

fn engine(rows: &[&[&str]]) -> WorkbookEngine {
    let mut e = WorkbookEngine::new("vi-VN");
    for (r, row) in rows.iter().enumerate() {
        for (c, v) in row.iter().enumerate().filter(|(_, v)| !v.is_empty()) {
            e.set_cell_input_native(0, r as u32, c as u32, v, NOW)
                .unwrap();
        }
    }
    e
}

fn shown(e: &WorkbookEngine, sheet: u16, r: [u32; 4]) -> Vec<Vec<String>> {
    (r[0]..=r[2])
        .map(|row| {
            (r[1]..=r[3])
                .map(|col| e.get_cell_display(sheet, row, col))
                .collect()
        })
        .collect()
}

fn formula(e: &WorkbookEngine, sheet: u16, row: u32, col: u32) -> String {
    e.get_cell_formula(sheet, row, col).unwrap_or_default()
}

fn paste(e: &mut WorkbookEngine, from: [u32; 4], to: [u32; 4], what: &str, op: &str) -> Vec<u32> {
    e.copy_range(0, &from, false);
    e.paste_native(0, &to, what, op, false, false, NOW).unwrap()
}

#[test]
fn paste_repeats_over_a_multiple_and_undoes_at_once() {
    let mut e = engine(&[&["1", "2"], &["3", "=A1*10"]]);
    assert_eq!(
        paste(&mut e, [0, 0, 1, 1], [2, 0, 5, 1], "all", "none"),
        [2, 0, 5, 1]
    );
    assert_eq!(formula(&e, 0, 5, 1), "=A5*10");
    assert_eq!(shown(&e, 0, [4, 0, 5, 1]), [["1", "2"], ["3", "10"]]);
    // Not a multiple: once.
    assert_eq!(
        paste(&mut e, [0, 0, 1, 1], [0, 3, 2, 4], "all", "none"),
        [0, 3, 1, 4]
    );
    // One row over a column of cells keeps its width.
    assert_eq!(
        paste(&mut e, [0, 0, 0, 1], [10, 0, 12, 0], "all", "none"),
        [10, 0, 12, 1]
    );
    for _ in 0..3 {
        assert!(e.undo(NOW));
    }
    assert_eq!(shown(&e, 0, [2, 0, 3, 1]), [["", ""], ["", ""]]);
    assert!(e.redo(NOW));
    assert_eq!(formula(&e, 0, 5, 1), "=A5*10");
}

#[test]
fn paste_parts_and_operations() {
    let mut e = engine(&[&["=1+1", "chữ", "", "5"], &["10", "20", "30", "=A1"]]);
    e.apply_styles_native(0, "0 0 0 0\tb=1\tfmt=number\tbt=thin:FF000000", NOW)
        .unwrap();
    paste(&mut e, [0, 0, 0, 0], [5, 0, 5, 0], "values", "none");
    assert_eq!(formula(&e, 0, 5, 0), "");
    assert_eq!(e.get_cell_display(0, 5, 0), "2");
    paste(
        &mut e,
        [0, 0, 0, 0],
        [5, 1, 5, 1],
        "values-number-formats",
        "none",
    );
    assert_eq!(e.get_cell_display(0, 5, 1), "2,00");
    assert!(!e.cell_snapshot(0, 5, 1).contains("bold"));
    paste(
        &mut e,
        [0, 0, 0, 0],
        [5, 2, 5, 2],
        "all-but-borders",
        "none",
    );
    let cell = e.cell_snapshot(0, 5, 2);
    assert!(cell.contains("bold") && !cell.contains("borders"), "{cell}");
    paste(&mut e, [0, 0, 0, 0], [5, 3, 5, 3], "formulas", "none");
    assert_eq!(formula(&e, 0, 5, 3), "=1+1");
    assert!(!e.cell_snapshot(0, 5, 3).contains("bold"));

    paste(&mut e, [0, 3, 0, 3], [1, 0, 1, 3], "values", "multiply");
    assert_eq!(shown(&e, 0, [1, 0, 1, 3]), [["50", "100", "150", "10"]]);
    assert_eq!(formula(&e, 0, 1, 3), "=A1*5");
    paste(&mut e, [0, 2, 0, 2], [1, 0, 1, 0], "all", "divide");
    assert_eq!(e.get_cell_display(0, 1, 0), "#DIV/0!");
    paste(&mut e, [0, 1, 0, 1], [1, 1, 1, 1], "values", "add");
    assert_eq!(e.get_cell_display(0, 1, 1), "100");
}

#[test]
fn skip_blanks_and_transpose() {
    let mut e = engine(&[
        &["1", "", "3"],
        &["x", "y", "z"],
        &["=A1+$A$1", "=SUM(A1:C1)", ""],
    ]);
    e.copy_range(0, &[0, 0, 0, 2], false);
    e.paste_native(0, &[1, 0, 1, 0], "all", "none", true, false, NOW)
        .unwrap();
    assert_eq!(shown(&e, 0, [1, 0, 1, 2]), [["1", "y", "3"]]);
    e.copy_range(0, &[2, 0, 2, 1], false);
    let area = e
        .paste_native(0, &[5, 5, 5, 5], "all", "none", false, true, NOW)
        .unwrap();
    assert_eq!(area, [5, 5, 6, 5]);
    // Two rows up becomes two columns to the left.
    assert_eq!(formula(&e, 0, 5, 5), "=D6+$A$1");
    assert_eq!(formula(&e, 0, 6, 5), "=SUM(D6:D8)");
}

#[test]
fn a_copied_array_spills_again() {
    let mut e = engine(&[&["3", "=SORT(A1:A3)"], &["1"], &["2"]]);
    paste(&mut e, [0, 1, 2, 1], [5, 1, 5, 1], "all", "none");
    assert_eq!(formula(&e, 0, 5, 1), "=SORT(A6:A8)");
    paste(&mut e, [0, 0, 2, 1], [5, 3, 5, 3], "all", "none");
    assert_eq!(shown(&e, 0, [5, 4, 7, 4]), [["1"], ["2"], ["3"]]);
    paste(&mut e, [0, 1, 2, 1], [5, 6, 5, 6], "values", "none");
    assert_eq!(shown(&e, 0, [5, 6, 7, 6]), [["1"], ["2"], ["3"]]);
    paste(&mut e, [1, 1, 2, 1], [5, 7, 5, 7], "all", "none");
    assert_eq!(shown(&e, 0, [5, 7, 6, 7]), [["2"], ["3"]]);
}

#[test]
fn references_follow_cut_cells() {
    let mut e = engine(&[
        &["1", "=A1*2"],
        &["2", "=SUM(A1:A2)"],
        &["=B1+1", "=SUM(A1:A9)"],
    ]);
    e.add_sheet(Some("Kho".into()));
    e.set_cell_input_native(1, 0, 0, "='Trang tính 1'!A1+1", NOW)
        .unwrap();
    let first = e.sheet_name(0).unwrap();
    e.set_cell_input_native(1, 0, 0, &format!("='{first}'!A1+1"), NOW)
        .unwrap();
    e.copy_range(0, &[0, 0, 1, 0], true);
    e.paste_native(0, &[10, 3, 10, 3], "all", "none", false, false, NOW)
        .unwrap();
    assert_eq!(
        shown(&e, 0, [0, 0, 2, 1]),
        [["", "2"], ["", "3"], ["3", "3"]]
    );
    assert_eq!(formula(&e, 0, 0, 1), "=D11*2");
    assert_eq!(formula(&e, 0, 1, 1), "=SUM(D11:D12)");
    assert!(
        formula(&e, 1, 0, 0).ends_with("!D11+1"),
        "{}",
        formula(&e, 1, 0, 0)
    );
    assert_eq!(e.get_cell_display(1, 0, 0), "2");
    // To another sheet: a moved formula still reads the cells left behind.
    e.copy_range(0, &[0, 1, 0, 1], true);
    e.paste_native(1, &[4, 4, 4, 4], "all", "none", false, false, NOW)
        .unwrap();
    assert_eq!(e.get_cell_display(1, 4, 4), "2");
    assert_eq!(e.get_cell_display(0, 2, 0), "3");
    assert!(
        formula(&e, 0, 2, 0).contains("Kho"),
        "{}",
        formula(&e, 0, 2, 0)
    );
    assert!(e.undo(NOW) && e.undo(NOW));
    assert_eq!(formula(&e, 0, 0, 1), "=A1*2");
    assert_eq!(
        shown(&e, 0, [0, 0, 2, 1]),
        [["1", "2"], ["2", "3"], ["3", "6"]]
    );
}

#[test]
fn filling_goes_in_all_directions_and_by_steps() {
    let mut e = engine(&[
        &[""],
        &["", "", "10", "20"],
        &["", "", "Mã 009"],
        &["", "", "=C2*2"],
    ]);
    e.fill_range_native(0, &[1, 2, 1, 3], &[1, 0, 1, 5], "auto", NOW)
        .unwrap();
    assert_eq!(
        shown(&e, 0, [1, 0, 1, 5]),
        [["-10", "0", "10", "20", "30", "40"]]
    );
    e.fill_range_native(0, &[2, 2, 3, 2], &[2, 2, 5, 2], "auto", NOW)
        .unwrap();
    assert_eq!(e.get_cell_display(0, 4, 2), "Mã 010");
    assert_eq!(formula(&e, 0, 5, 2), "=C4*2");
    e.fill_range_native(0, &[2, 2, 2, 2], &[0, 2, 2, 2], "auto", NOW)
        .unwrap();
    assert_eq!(shown(&e, 0, [0, 2, 1, 2]), [["Mã 007"], ["Mã 008"]]);

    let mut e = engine(&[&["1", "31/01/2024", "2", "05/01/2024"]]);
    let to = e
        .fill_steps_native(0, &[0, 0, 0, 0], false, "linear", "2,5", "10", NOW)
        .unwrap();
    assert_eq!(to, [0, 0, 3, 0]);
    assert_eq!(
        shown(&e, 0, [0, 0, 4, 0]),
        [["1"], ["3,5"], ["6"], ["8,5"], [""]]
    );
    e.fill_steps_native(0, &[0, 1, 2, 1], false, "month", "1", "", NOW)
        .unwrap();
    assert_eq!(shown(&e, 0, [1, 1, 2, 1]), [["29/02/2024"], ["31/03/2024"]]);
    e.fill_steps_native(0, &[0, 2, 3, 2], false, "growth", "3", "", NOW)
        .unwrap();
    assert_eq!(shown(&e, 0, [1, 2, 3, 2]), [["6"], ["18"], ["54"]]);
    // 05/01/2024 is a Friday.
    e.fill_steps_native(0, &[0, 3, 2, 3], false, "weekday", "1", "", NOW)
        .unwrap();
    assert_eq!(shown(&e, 0, [1, 3, 2, 3]), [["08/01/2024"], ["09/01/2024"]]);
    assert!(
        e.fill_steps_native(0, &[0, 0, 0, 0], false, "linear", "1", "", NOW)
            .is_err()
    );
    assert!(
        e.fill_steps_native(0, &[0, 0, 0, 0], false, "linear", "0", "9", NOW)
            .is_err()
    );
    assert!(
        e.fill_steps_native(0, &[8, 8, 9, 8], false, "linear", "1", "", NOW)
            .is_err()
    );
}

#[test]
fn rows_hidden_by_hand_outlive_the_filter() {
    let mut e = engine(&[&["Tên"], &["a"], &["b"], &["a"], &["b"]]);
    let hidden = |e: &WorkbookEngine| {
        (1..5)
            .filter(|&r| e.is_row_hidden(0, r))
            .collect::<Vec<_>>()
    };
    e.set_auto_filter_native(0, &[0, 0, 4, 0], NOW).unwrap();
    e.set_hidden_native(0, false, &[1, 2], true, NOW).unwrap();
    e.filter_column_native(0, 0, Some(vec!["a".into()]), NOW)
        .unwrap();
    assert_eq!(hidden(&e), [1, 2, 4]);
    // Unhiding does not show what the filter leaves out.
    e.set_hidden_native(0, false, &[4, 4], false, NOW).unwrap();
    assert_eq!(hidden(&e), [1, 2, 4]);
    let mut e = WorkbookEngine::load_bytes_native(&e.save_xlsx_native().unwrap(), false).unwrap();
    assert_eq!(hidden(&e), [1, 2, 4]);
    e.filter_column_native(0, 0, None, NOW).unwrap();
    // The file cannot say that row 2 was hidden by hand as well as by the filter.
    assert_eq!(hidden(&e), [1]);
    e.set_hidden_native(0, false, &[0, 4], false, NOW).unwrap();
    assert_eq!(hidden(&e), [0u32; 0]);

    // The first columns have no neighbour on the left to select together with them.
    e.set_hidden_native(0, true, &[0, 1], true, NOW).unwrap();
    e.set_hidden_native(0, true, &[2, 2], false, NOW).unwrap();
    assert!(!e.is_col_hidden(0, 0) && !e.is_col_hidden(0, 1));
}

#[test]
fn a_sheet_copy_stands_on_its_own() {
    let mut e = engine(&[&["1", "=A1+1", ""], &["x", "y", ""]]);
    let name = e.sheet_name(0).unwrap();
    e.set_cell_input_native(0, 0, 2, &format!("='{name}'!A1*3"), NOW)
        .unwrap();
    e.add_sheet(Some("Khác".into()));
    e.merge_native(0, &[1, 0, 1, 1], NOW).unwrap();
    e.set_axis_size_native(0, true, &[0, 0], 200.0, NOW)
        .unwrap();
    e.set_comment_native(0, 0, 0, Some("ghi chú".into()), Some("An".into()), NOW)
        .unwrap();
    e.begin_edit_group();
    assert_eq!(e.duplicate_sheet_native(0, NOW).unwrap(), 1);
    e.end_edit_group();
    assert_eq!(
        e.sheet_names(),
        [name.clone(), format!("{name} (2)"), "Khác".into()]
    );
    assert_eq!(shown(&e, 1, [0, 0, 0, 2]), [["1", "2", "3"]]);
    e.set_cell_input_native(1, 0, 0, "10", NOW).unwrap();
    assert_eq!(shown(&e, 1, [0, 0, 0, 2]), [["10", "11", "30"]]);
    assert_eq!(shown(&e, 0, [0, 0, 0, 2]), [["1", "2", "3"]]);
    assert_eq!(e.merges(1), [1, 0, 1, 1]);
    assert_eq!(e.col_width_px(1, 0), 200.0);
    assert!(
        e.cell_snapshot(1, 0, 0)
            .contains("\"commentAuthor\":\"An\"")
    );
    assert!(e.undo(NOW) && e.undo(NOW));
    assert_eq!(e.sheet_count(), 2);
    assert!(e.redo(NOW));
    assert_eq!(shown(&e, 1, [0, 0, 0, 2]), [["1", "2", "3"]]);
}

#[test]
fn moving_a_sheet_keeps_formulas() {
    let mut e = engine(&[&["5"]]);
    let name = e.sheet_name(0).unwrap();
    e.add_sheet(Some("B".into()));
    e.add_sheet(Some("C".into()));
    e.set_cell_input_native(1, 0, 0, &format!("='{name}'!A1+1"), NOW)
        .unwrap();
    e.move_sheet_native(0, 2, NOW).unwrap();
    assert_eq!(e.sheet_names(), ["B", "C", name.as_str()]);
    assert_eq!(e.get_cell_display(0, 0, 0), "6");
    e.set_cell_input_native(2, 0, 0, "7", NOW).unwrap();
    assert_eq!(e.get_cell_display(0, 0, 0), "8");
    e.set_sheet_hidden_native(2, true, NOW).unwrap();
    e.set_sheet_tab_color_native(0, Some(0xFF00_FF00), NOW)
        .unwrap();
    e.begin_edit_group();
    e.set_sheet_hidden_native(1, true, NOW).unwrap();
    assert_eq!(e.sheet_hidden_flags(), [0, 1, 1]);
    e.end_edit_group();
    assert!(e.set_sheet_hidden_native(0, true, NOW).is_err());
    let e = WorkbookEngine::load_bytes_native(&e.save_xlsx_native().unwrap(), false).unwrap();
    assert_eq!(e.sheet_hidden_flags(), [0, 1, 1]);
    assert_eq!(e.sheet_tab_colors(), [0xFF00_FF00, 0, 0]);
}

#[test]
fn a_typed_formula_brings_the_format_of_what_it_reads() {
    let mut e = engine(&[
        &["5/3/2026", "=A1+7", "=B1-A1", "=TODAY()"],
        &["10%", "=A2", "=A2*3", "=TIME(8,30,0)"],
    ]);
    assert_eq!(e.get_cell_display(0, 0, 1), "12/03/2026");
    assert_eq!(e.get_cell_display(0, 0, 2), "7");
    assert_eq!(e.get_cell_display(0, 0, 3), "15/01/2027");
    assert_eq!(e.get_cell_display(0, 1, 1), "10%");
    assert_eq!(e.get_cell_display(0, 1, 2), "0,3");
    // A format chosen before stays, and one undo takes back the formula with its format.
    e.apply_styles_native(0, "4 0 4 0\tfmt=number", NOW).unwrap();
    e.set_cell_input_native(0, 4, 0, "=A1", NOW).unwrap();
    assert!(e.get_cell_display(0, 4, 0).ends_with(",00"));
    e.set_cell_input_native(0, 5, 0, "=A1", NOW).unwrap();
    assert_eq!(e.get_cell_display(0, 5, 0), "05/03/2026");
    assert!(e.undo(NOW));
    e.set_cell_input_native(0, 5, 0, "46000", NOW).unwrap();
    assert_eq!(e.get_cell_display(0, 5, 0), "46000");
}

#[test]
fn rows_inserted_and_removed_keep_every_result_right() {
    let mut e = engine(&[&["1", "=A1*2", "=SUM(A1:A3)"], &["2", "=A2*2", "=ROW()"], &["3", "=A3*2", "=A3+B2"]]);
    let before = shown(&e, 0, [0, 0, 2, 2]);
    e.insert_rows(0, 1, 2, NOW);
    assert_eq!(shown(&e, 0, [3, 0, 4, 2]), [["2", "4", "4"], ["3", "6", "7"]]);
    e.set_cell_input_native(0, 1, 0, "10", NOW).unwrap();
    assert_eq!(e.get_cell_display(0, 0, 2), "16");
    e.delete_rows(0, 3, 1, NOW);
    assert_eq!(shown(&e, 0, [0, 0, 0, 2]), [["1", "2", "14"]]);
    assert_eq!(e.get_cell_display(0, 3, 2), "#REF!");
    for _ in 0..3 {
        assert!(e.undo(NOW));
    }
    assert_eq!(shown(&e, 0, [0, 0, 2, 2]), before);
    assert!(e.redo(NOW));
    assert_eq!(e.get_cell_display(0, 3, 2), "4");
}
