//! Structural edits on a workbook opened from a file (the offline undo path): names, rules, stored
//! formulas and spilled arrays follow them, and undo and redo restore exactly what was there.

use rspreadsheet_wasm::WorkbookEngine;

const NOW: f64 = 1_800_000_000_000.0;

fn reopen(eng: &WorkbookEngine) -> WorkbookEngine {
    let bytes = eng.save_xlsx_native().unwrap();
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    eng.set_locale("vi-VN");
    assert!(!eng.is_collab_bootstrapped());
    eng
}

fn opened(cells: &[(u32, u32, &str)]) -> WorkbookEngine {
    let mut eng = WorkbookEngine::new("vi-VN");
    for &(row, col, text) in cells {
        eng.set_cell_input_native(0, row, col, text, NOW).unwrap();
    }
    reopen(&eng)
}

/// Everything shown on the first sheet: `formula` or text and the value, cell by cell.
fn shown(eng: &WorkbookEngine) -> Vec<String> {
    (0..20)
        .flat_map(|row| (0..8).map(move |col| (row, col)))
        .map(|(row, col)| {
            let formula = eng.get_cell_formula(0, row, col).unwrap_or_default();
            format!("{formula}|{}", eng.get_cell_display(0, row, col))
        })
        .collect()
}

#[cfg(feature = "collab")]
#[test]
fn defined_names_follow_inserted_deleted_and_renamed_cells() {
    let mut eng = opened(&[
        (0, 0, "1000"),
        (1, 0, "2000"),
        (2, 0, "3000"),
        (5, 1, "2"),
        (0, 3, "x"),
    ]);
    eng.rename_sheet_native(0, "Sheet1").unwrap();
    let define = |eng: &mut WorkbookEngine, name: &str, formula: &str| {
        eng.set_defined_name_native(None, name, formula, "", NOW)
            .unwrap();
    };
    define(&mut eng, "DoanhThu", "=Sheet1!$A$1:$A$3");
    define(&mut eng, "HeSo", "=Sheet1!$B$6");
    eng.set_cell_input_native(0, 0, 3, "=SUM(DoanhThu)*HeSo", NOW)
        .unwrap();
    let mut eng = reopen(&eng);
    let before = shown(&eng);

    eng.insert_rows(0, 1, 2, NOW);
    assert_eq!(eng.get_cell_display(0, 0, 3), "12000");
    let inserted = eng.defined_names();
    assert!(
        inserted.contains("$A$1:$A$5") && inserted.contains("$B$8"),
        "{inserted}"
    );
    assert!(eng.undo(NOW));
    assert_eq!(shown(&eng), before);
    assert!(eng.redo(NOW));
    assert_eq!(eng.defined_names(), inserted);
    assert!(eng.undo(NOW));

    eng.delete_rows(0, 1, 1, NOW);
    assert_eq!(eng.get_cell_display(0, 0, 3), "8000");
    assert!(eng.undo(NOW));
    assert_eq!(shown(&eng), before);

    eng.rename_sheet_native(0, "Số liệu").unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 3), "12000");
    assert!(eng.defined_names().contains("'Số liệu'!$B$6"));
}

#[test]
fn vietnamese_formulas_survive_undo_and_sheet_copies() {
    for formula in [
        "=ROUND(A1;2)*1,1",
        "=MAX(2;3)*1,5",
        "=IF(A1>5;1;2)*0,5",
        "=VLOOKUP(1;{1\\2};2;0)",
    ] {
        let mut eng = opened(&[(0, 0, "7"), (3, 2, formula)]);
        let before = shown(&eng);
        assert_eq!(eng.get_cell_formula(0, 3, 2).as_deref(), Some(formula));

        eng.set_cell_input_native(0, 3, 2, "5", NOW).unwrap();
        assert!(eng.undo(NOW));
        assert_eq!(shown(&eng), before, "overwrite {formula}");
        eng.delete_rows(0, 3, 1, NOW);
        assert!(eng.undo(NOW));
        assert_eq!(shown(&eng), before, "delete row {formula}");
        eng.duplicate_sheet_native(0, NOW).unwrap();
        assert_eq!(eng.get_cell_formula(1, 3, 2).as_deref(), Some(formula));
    }
}

#[test]
fn references_to_deleted_rows_come_back_after_other_edits_are_undone() {
    let mut eng = opened(&[
        (2, 0, "3"),
        (3, 0, "4"),
        (0, 2, "=A4*2"),
        (1, 2, "=SUM(A1:A6)"),
    ]);
    let before = shown(&eng);
    eng.delete_rows(0, 3, 1, NOW);
    assert_eq!(eng.get_cell_display(0, 0, 2), "#REF!");
    eng.add_sheet(None);
    assert!(eng.undo(NOW) && eng.undo(NOW));
    assert_eq!(shown(&eng), before);
}

#[test]
fn separate_row_spans_go_in_one_step() {
    let cells: Vec<(u32, u32, String)> = (0..12)
        .map(|row| (row, 0, (row + 1).to_string()))
        .chain([(0, 3, "=SUM(A1:A12)".into()), (1, 3, "=A8".into())])
        .collect();
    let cells: Vec<_> = cells.iter().map(|(r, c, t)| (*r, *c, t.as_str())).collect();
    let mut eng = opened(&cells);
    let before = shown(&eng);
    #[cfg(feature = "collab")]
    let depth = eng.undo_depth();

    eng.delete_row_spans(0, &[2, 3, 5, 5, 8, 10], NOW);
    let left: Vec<String> = (0..7).map(|row| eng.get_cell_display(0, row, 0)).collect();
    assert_eq!(left, ["1", "2", "5", "7", "8", "12", ""]);
    assert_eq!(eng.get_cell_display(0, 0, 3), "35");
    assert_eq!(eng.get_cell_formula(0, 1, 3).as_deref(), Some("=A5"));
    #[cfg(feature = "collab")]
    assert_eq!(eng.undo_depth(), depth + 1);
    let after = shown(&eng);

    assert!(eng.undo(NOW));
    assert_eq!(shown(&eng), before);
    #[cfg(feature = "collab")]
    assert_eq!(eng.undo_depth(), depth);
    assert!(eng.redo(NOW));
    assert_eq!(shown(&eng), after);
}

#[test]
fn subtotals_are_redone_in_order() {
    let mut eng = opened(&[
        (0, 0, "Bắc"),
        (0, 1, "10"),
        (1, 0, "Bắc"),
        (1, 1, "20"),
        (2, 0, "Nam"),
        (2, 1, "30"),
        (3, 0, "Nam"),
        (3, 1, "40"),
    ]);
    let before = shown(&eng);
    let labels = ["{} Tổng".to_string(), "Tổng cộng".to_string()];
    eng.add_subtotals_native(0, &[0, 0, 3, 1], 0, 9, &[1], false, &labels, NOW)
        .unwrap();
    let after = shown(&eng);
    assert!(eng.undo(NOW));
    assert_eq!(shown(&eng), before);
    assert!(eng.redo(NOW));
    assert_eq!(shown(&eng), after);
}

#[cfg(feature = "collab")]
#[test]
fn arrays_from_a_file_keep_their_place_when_sheets_change() {
    let ops: [fn(&mut WorkbookEngine); 4] = [
        |eng| {
            eng.add_sheet(None);
        },
        |eng| eng.rename_sheet_native(0, "Khác").unwrap(),
        |eng| {
            eng.duplicate_sheet_native(0, NOW).unwrap();
        },
        |eng| eng.insert_rows(0, 10, 1, NOW),
    ];
    for op in ops {
        let mut eng = opened(&[(0, 4, "=SEQUENCE(3)")]);
        op(&mut eng);
        for sheet in 0..eng.sheet_count() {
            if eng.get_cell_formula(sheet, 0, 4).is_some() {
                let column: Vec<_> = (0..3).map(|r| eng.get_cell_display(sheet, r, 4)).collect();
                assert_eq!(column, ["1", "2", "3"]);
            }
        }
    }
}

#[test]
fn formulas_follow_a_name_again_after_undo() {
    let mut eng = opened(&[(0, 0, "10"), (1, 0, "20")]);
    eng.rename_sheet_native(0, "Data").unwrap();
    eng.set_defined_name_native(None, "VUNG", "=Data!$A$1:$A$2", "", NOW)
        .unwrap();
    eng.set_defined_name_native(None, "GIA", "=Data!$A$2", "", NOW)
        .unwrap();
    eng.set_cell_input_native(0, 0, 3, "=SUM(VUNG)", NOW)
        .unwrap();
    eng.set_cell_input_native(0, 0, 4, "=GIA*2", NOW).unwrap();
    let ops: [fn(&mut WorkbookEngine); 4] = [
        |eng| eng.insert_rows(0, 0, 1, NOW),
        |eng| eng.delete_rows(0, 1, 1, NOW),
        |eng| eng.insert_cols(0, 0, 1, NOW),
        |eng| eng.rename_sheet_native(0, "Moi").unwrap(),
    ];
    for op in ops {
        let mut eng = reopen(&eng);
        op(&mut eng);
        assert!(eng.undo(NOW));
        eng.set_cell_input_native(0, 0, 0, "1000", NOW).unwrap();
        eng.set_cell_input_native(0, 1, 0, "2000", NOW).unwrap();
        assert_eq!(eng.get_cell_display(0, 0, 3), "3000");
        assert_eq!(eng.get_cell_display(0, 0, 4), "4000");
    }
}

#[test]
fn a_restored_sheet_gets_its_references_back() {
    let mut eng = opened(&[(0, 0, "10")]);
    eng.rename_sheet_native(0, "Data").unwrap();
    eng.add_sheet(Some("Tong".into()));
    eng.set_cell_input_native(1, 0, 0, "=Data!A1*2", NOW)
        .unwrap();
    let mut eng = reopen(&eng);
    assert!(eng.delete_sheet(0));
    eng.set_cell_input_native(0, 0, 0, "1", NOW).unwrap();
    assert!(eng.undo(NOW) && eng.undo(NOW));
    assert_eq!(eng.get_cell_formula(1, 0, 0).as_deref(), Some("=Data!A1*2"));
    assert_eq!(eng.get_cell_display(1, 0, 0), "20");
}

#[test]
fn deleting_what_a_filter_hangs_on_shows_the_rows_it_hid() {
    let cells = [
        (0, 0, "Tên"),
        (1, 0, "x"),
        (2, 0, "y"),
        (3, 0, "x"),
        (0, 1, "SL"),
        (1, 1, "1"),
        (2, 1, "2"),
        (3, 1, "3"),
    ];
    let hidden = |eng: &WorkbookEngine| (0..4).map(|r| eng.is_row_hidden(0, r)).collect::<Vec<_>>();
    for delete_header in [true, false] {
        for shared in [true, false] {
            let mut eng = opened(&cells);
            if shared {
                eng = WorkbookEngine::new("vi-VN");
                for (row, col, text) in cells {
                    eng.set_cell_input_native(0, row, col, text, NOW).unwrap();
                }
            }
            eng.set_auto_filter_native(0, &[0, 0, 3, 1], NOW).unwrap();
            eng.filter_column_native(0, 0, Some(vec!["x".into()]), NOW)
                .unwrap();
            assert_eq!(hidden(&eng), [false, false, true, false]);
            if delete_header {
                eng.delete_rows(0, 0, 1, NOW);
            } else {
                eng.delete_cols(0, 0, 1, NOW);
            }
            assert_eq!(
                hidden(&eng),
                [false; 4],
                "header {delete_header}, shared {shared}"
            );
            assert!(eng.undo(NOW));
            assert_eq!(hidden(&eng), [false, false, true, false], "one step back");
        }
    }
}

#[test]
fn arrays_from_a_file_can_be_filled_over_and_replaced_in() {
    let cells = [(0, 0, "1"), (1, 0, "11"), (0, 2, "=TRANSPOSE(A1:A2)")];
    let mut eng = opened(&cells);
    eng.fill_range_native(0, &[0, 2, 0, 3], &[0, 2, 1, 3], "copy", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 1, 2), "11");
    let mut eng = opened(&cells);
    eng.replace_native(0, &[0, 0, 0, 3, 1, 0], "1", "2", false, NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 2), "2");
    assert_eq!(eng.get_cell_display(0, 0, 3), "22");
}

#[test]
fn a_copied_sheet_keeps_ranges_whose_ends_were_deleted() {
    let mut eng = WorkbookEngine::new("vi-VN");
    for row in 0..6 {
        eng.set_cell_input_native(0, row, 0, &(row + 1).to_string(), NOW)
            .unwrap();
    }
    eng.set_cell_input_native(0, 0, 2, "=SUM(A1:A6)", NOW)
        .unwrap();
    eng.set_cell_input_native(0, 1, 2, "=SUM(A2:A5)", NOW)
        .unwrap();
    eng.delete_rows(0, 5, 1, NOW);
    eng.delete_rows(0, 4, 1, NOW);
    let copy = eng.duplicate_sheet_native(0, NOW).unwrap();
    for (row, formula, value) in [(0, "=SUM(A1:A4)", "10"), (1, "=SUM(A2:A4)", "9")] {
        assert_eq!(eng.get_cell_formula(copy, row, 2).as_deref(), Some(formula));
        assert_eq!(eng.get_cell_display(copy, row, 2), value);
    }
}

/// The grid grows as the user scrolls, and Excel writes `<cols>` up to XFD.
#[test]
fn a_full_sheet_makes_room_from_its_blank_end() {
    for opened_from_file in [true, false] {
        let mut eng = WorkbookEngine::new("vi-VN");
        for (col, text) in [(0, "a"), (1, "b"), (3, "=B1")] {
            eng.set_cell_input_native(0, 0, col, text, NOW).unwrap();
        }
        if opened_from_file {
            eng = reopen(&eng);
        }
        eng.ensure_grid(0, 1_048_576, 16_384);
        let before = shown(&eng);
        eng.insert_cols(0, 1, 2, NOW);
        assert_eq!(eng.get_cell_display(0, 0, 3), "b", "{opened_from_file}");
        assert_eq!(eng.get_cell_formula(0, 0, 5).as_deref(), Some("=D1"));
        assert!(eng.undo(NOW));
        assert_eq!(shown(&eng), before);
        eng.insert_rows(0, 0, 1, NOW);
        assert_eq!(eng.get_cell_display(0, 1, 1), "b");
        assert!(eng.undo(NOW));
        assert_eq!(shown(&eng), before);

        eng.set_cell_input_native(0, 0, 16_383, "cuối", NOW).unwrap();
        assert!(eng.end_can_give_way(0, true, 1, 1).is_err());
        eng.insert_cols(0, 1, 1, NOW);
        assert_eq!(eng.get_cell_display(0, 0, 1), "b");
        assert_eq!(eng.get_cell_display(0, 0, 16_383), "cuối");
    }
}

#[test]
fn a_column_fits_chinese_and_capital_letters() {
    let mut eng = opened(&[(0, 0, "已审核"), (0, 1, "abc"), (0, 2, "ABC")]);
    eng.auto_fit_native(0, true, &[0, 2], NOW).unwrap();
    let width = |col| eng.col_width_px(0, col);
    assert!(width(0) >= 3.0 * 14.0 + 16.0, "{}", width(0));
    assert!(width(1) < width(2) && width(2) < width(0));
}
