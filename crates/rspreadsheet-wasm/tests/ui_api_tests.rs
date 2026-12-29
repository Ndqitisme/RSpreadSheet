//! Behavior of the UI-facing `WorkbookEngine` API: what the grid shows, what is written to the file
//! and what Undo restores must all come from the same workbook.

use rspreadsheet_wasm::WorkbookEngine;

const NOW: f64 = 1_800_000_000_000.0;

fn engine() -> WorkbookEngine {
    WorkbookEngine::new("vi-VN")
}

fn put(e: &mut WorkbookEngine, cells: &[(u32, u32, &str)]) {
    for &(r, c, v) in cells {
        e.set_cell_input_native(0, r, c, v, NOW).unwrap();
    }
}

fn style(e: &mut WorkbookEngine, patch: &str) {
    e.apply_styles_native(0, patch, NOW).unwrap();
}

fn reload(e: &WorkbookEngine) -> WorkbookEngine {
    WorkbookEngine::load_bytes_native(&e.save_xlsx_native().unwrap(), false).unwrap()
}

fn column(e: &WorkbookEngine, col: u32, rows: std::ops::Range<u32>) -> Vec<String> {
    rows.map(|r| e.get_cell_display(0, r, col)).collect()
}

fn has(json: &str, needle: &str) -> bool {
    json.contains(needle)
}

#[test]
fn formatting_survives_export_and_each_change_is_one_undo_step() {
    let mut e = engine();
    put(&mut e, &[(0, 0, "Tổng"), (1, 0, "=1+1")]);
    style(
        &mut e,
        "0 0 1 1\tb=1\tsize=18\tfont=Times New Roman\tfg=FFFF0000\tbt=thin:FF000000",
    );

    for wb in [&e, &reload(&e)] {
        let snap = wb.cell_snapshot(0, 0, 0);
        for part in [
            "\"bold\":true",
            "\"fontSizePt\":18",
            "\"fontFamily\":\"Times New Roman\"",
            "\"fgColor\":\"#FF0000\"",
            "\"top\":{\"style\":\"thin\"",
        ] {
            assert!(has(&snap, part), "{part} missing in {snap}");
        }
        assert_eq!(wb.get_cell_formula(0, 1, 0).as_deref(), Some("=1+1"));
        assert_eq!(wb.get_cell_display(0, 1, 0), "2");
        assert!(wb.row_height_px(0, 0) >= 34.0, "row grows with the font: {}", wb.row_height_px(0, 0));
    }

    assert!(e.undo(NOW));
    let snap = e.cell_snapshot(0, 0, 0);
    assert!(snap.ends_with("\"style\":{}}"), "{snap}");
    assert_eq!(e.get_cell_display(0, 0, 0), "Tổng", "undo must not touch the text");
    assert_eq!(e.get_cell_display(0, 1, 0), "2");
}

#[test]
fn merge_freeze_and_sizes_survive_export_and_undo() {
    let mut e = engine();
    put(&mut e, &[(0, 0, "A"), (4, 3, "=SUM(1;2)")]);
    assert!(e.merge_native(0, &[1, 1, 2, 3], NOW).unwrap());
    assert!(
        !e.merge_native(0, &[2, 3, 5, 5], NOW).unwrap(),
        "overlapping merges are refused"
    );
    assert!(!e.merge_native(0, &[9, 9, 9, 9], NOW).unwrap());
    e.set_freeze_native(0, 1, 2, NOW).unwrap();
    e.set_axis_size_native(0, true, &[1, 1], 200.0, NOW).unwrap();
    e.set_axis_size_native(0, false, &[2, 2], 50.0, NOW).unwrap();

    for wb in [&e, &reload(&e)] {
        assert_eq!(wb.merges(0), [1, 1, 2, 3]);
        let m = wb.sheet_metrics(0);
        assert_eq!((m[6], m[7]), (1.0, 2.0));
        assert!((wb.col_width_px(0, 1) - 200.0).abs() <= 1.0);
        assert!((wb.row_height_px(0, 2) - 50.0).abs() <= 1.0);
        assert_eq!(wb.get_cell_display(0, 4, 3), "3");
    }

    assert!(e.undo(NOW), "row height");
    assert!(e.row_height_px(0, 2) < 50.0);
    assert!(e.undo(NOW), "column width");
    assert!(e.undo(NOW), "merge; freezing panes is not an undo step");
    assert!(e.merges(0).is_empty());
    assert!(e.redo(NOW));
    assert_eq!(e.merges(0), [1, 1, 2, 3]);
    assert!(e.unmerge_native(0, &[1, 1, 1, 1], NOW).unwrap());
    assert!(e.merges(0).is_empty());
}

#[test]
fn hit_testing_uses_the_sizes_that_are_drawn() {
    let mut e = engine();
    e.set_axis_size_native(0, true, &[0, 0], 150.0, NOW).unwrap();
    let loaded = reload(&e);
    let b = loaded.col_offset_px(0, 1);
    assert_eq!(b, loaded.col_width_px(0, 0));
    assert_eq!(loaded.col_at(0, b - 1.0), 0);
    assert_eq!(loaded.col_at(0, b + 1.0), 1);
}

#[test]
fn resize_preview_is_not_recorded() {
    let mut e = engine();
    put(&mut e, &[(0, 0, "x")]);
    for px in 100..140 {
        e.preview_col_width(0, 0, f64::from(px));
    }
    assert_eq!(e.col_width_px(0, 0), 139.0);
    assert!(e.undo(NOW), "typing is still the last step");
    assert_eq!(e.get_cell_display(0, 0, 0), "");
    assert!(!e.undo(NOW));
}

#[test]
fn sort_moves_formats_notes_and_formulas_together() {
    let mut e = engine();
    e.apply_batch_tsv_native(0, 0, 0, "Tên\tSL\tNhân đôi\nC\t3\t=B2*2\nA\t1\t=B3*2\nB\t2\t=B4*2", NOW)
        .unwrap();
    style(&mut e, "1 0 1 0\tb=1");
    e.set_comment_native(0, 1, 0, Some("ghi chú".into()), None, NOW)
        .unwrap();
    e.set_auto_filter_native(0, &[0, 0, 3, 2], NOW).unwrap();
    let sort = |e: &mut WorkbookEngine, levels: &[u32]| {
        // Single ASCII letters: their code is their place in the alphabet.
        let ranks: Vec<u32> =
            e.sort_texts(0, &[1, 0, 3, 2], &[0]).iter().map(|t| u32::from(t.as_bytes()[0])).collect();
        e.sort_range_native(0, &[1, 0, 3, 2], levels, &ranks, NOW)
    };

    sort(&mut e, &[0, 0, 0, 0]).unwrap();
    for wb in [&e, &reload(&e)] {
        assert_eq!(column(wb, 0, 0..4), ["Tên", "A", "B", "C"]);
        assert_eq!(column(wb, 2, 1..4), ["2", "4", "6"]);
        assert_eq!(wb.get_cell_formula(0, 3, 2).as_deref(), Some("=B4*2"));
        let moved = wb.cell_snapshot(0, 3, 0);
        assert!(has(&moved, "\"bold\":true") && has(&moved, "ghi chú"), "{moved}");
        assert!(!has(&wb.cell_snapshot(0, 1, 0), "bold"));
    }
    assert_eq!(e.column_sort_order(0, 0), 1);

    assert!(e.undo(NOW));
    assert_eq!(column(&e, 0, 1..4), ["C", "A", "B"]);
    assert_eq!(column(&e, 2, 1..4), ["6", "2", "4"]);
    assert!(has(&e.cell_snapshot(0, 1, 0), "ghi chú"));

    e.merge_native(0, &[1, 0, 2, 0], NOW).unwrap();
    assert!(sort(&mut e, &[0, 0, 0, 0]).is_err());
}

#[test]
fn equally_merged_cells_sort_as_blocks() {
    let mut e = engine();
    e.apply_batch_tsv_native(0, 0, 0, "3\ta\n\tb\n1\tc\n\td", NOW).unwrap();
    e.merge_native(0, &[0, 0, 1, 0], NOW).unwrap();
    assert!(e.sort_range_native(0, &[0, 0, 3, 1], &[0, 0, 0, 0], &[], NOW).is_err());
    e.merge_native(0, &[2, 0, 3, 0], NOW).unwrap();
    e.sort_range_native(0, &[0, 0, 3, 1], &[0, 0, 0, 0], &[], NOW).unwrap();
    assert_eq!(column(&e, 0, 0..4), ["1", "", "3", ""]);
    assert_eq!(column(&e, 1, 0..4), ["c", "d", "a", "b"]);
}

#[test]
fn filter_conditions_survive_the_file() {
    let mut e = engine();
    e.apply_batch_tsv_native(0, 0, 0, "Ngày\tSố\n05/01/2026\t1\n20/02/2026\t2\n01/03/2026\t3", NOW)
        .unwrap();
    e.set_auto_filter_native(0, &[0, 0, 3, 1], NOW).unwrap();
    let hidden = |e: &WorkbookEngine| (1..4).map(|r| e.is_row_hidden(0, r)).collect::<Vec<_>>();
    let rule = |r: &str| vec![r.to_string()];
    let two = ["greaterThanOrEqual\t01/02/2026".to_string(), "lessThan\t01/03/2026".to_string()];
    e.set_filter_condition_native(0, 0, &two, false, NOW).unwrap();
    for (rules, col, expected) in [
        (two.to_vec(), 0, [true, false, true]),
        (rule("bottom\t2"), 1, [false, false, true]),
        (rule("aboveAverage"), 1, [true, true, false]),
    ] {
        e.refresh_filter_native(0, true, NOW).unwrap();
        e.set_filter_condition_native(0, col, &rules, false, NOW).unwrap();
        assert_eq!(hidden(&e), expected, "{rules:?}");
        let mut again = reload(&e);
        assert_eq!(again.filter_condition(0, col), e.filter_condition(0, col));
        again.refresh_filter_native(0, false, NOW).unwrap();
        assert_eq!(hidden(&again), expected, "{rules:?} after reopening");
    }
    assert!(e.set_filter_condition_native(0, 1, &rule("top\t0"), false, NOW).is_err());
}

#[test]
fn removing_duplicates_moves_formulas_and_formats_up() {
    let mut e = engine();
    e.apply_batch_tsv_native(0, 0, 0, "A\t1\t=B1*2\na\t1\t=B2*2\nB\t5\t=B3*2\n\t\t\ndưới", NOW).unwrap();
    style(&mut e, "2 0 2 0\tb=1");
    assert_eq!(e.remove_duplicates_native(0, &[0, 0, 2, 2], &[0, 1], NOW).unwrap(), 1);
    assert_eq!(column(&e, 0, 0..5), ["A", "B", "", "", "dưới"]);
    assert_eq!(e.get_cell_formula(0, 1, 2).as_deref(), Some("=B2*2"));
    assert_eq!(column(&e, 2, 0..3), ["2", "10", ""]);
    assert!(has(&e.cell_snapshot(0, 1, 0), "\"bold\":true") && !has(&e.cell_snapshot(0, 2, 0), "bold"));
    assert!(e.undo(NOW));
    assert_eq!(column(&e, 0, 0..5), ["A", "a", "B", "", "dưới"]);
}

#[test]
fn subtotals_push_rows_down_are_replaced_and_undone_in_one_step() {
    let mut e = engine();
    e.apply_batch_tsv_native(0, 0, 0, "Kho\tSL\nA\t1\nA\t2\nB\t5\n\n=SUM(B2:B4)", NOW).unwrap();
    let labels = ["Tổng {}".to_string(), "Tổng cộng".to_string()];
    let run = |e: &mut WorkbookEngine, bottom, function, replace| {
        e.add_subtotals_native(0, &[1, 0, bottom, 1], 0, function, &[1], replace, &labels, NOW).unwrap();
    };
    run(&mut e, 3, 9, true);
    let first = ["Kho", "A", "A", "Tổng A", "B", "Tổng B", "Tổng cộng", "", "11"];
    assert_eq!(column(&e, 0, 0..9), first, "the sum below still ends at the last data row");
    assert_eq!(column(&e, 1, 1..7), ["1", "2", "3", "5", "5", "8"]);
    assert_eq!(e.get_cell_formula(0, 6, 1).as_deref(), Some("=SUBTOTAL(9;B2:B6)"));

    run(&mut e, 6, 4, true);
    assert_eq!(column(&e, 1, 1..7), ["1", "2", "2", "5", "5", "5"]);
    assert_eq!(column(&e, 0, 0..8), first[..8]);
    assert!(e.undo(NOW));
    assert_eq!(column(&e, 1, 1..7), ["1", "2", "3", "5", "5", "8"]);
    assert!(e.undo(NOW));
    assert_eq!(column(&e, 0, 0..6), ["Kho", "A", "A", "B", "", "8"]);
    assert!(e.redo(NOW));
    assert_eq!(column(&e, 1, 1..7), ["1", "2", "3", "5", "5", "8"]);
}

#[test]
fn filter_hides_rows_and_clears_cleanly() {
    let mut e = engine();
    e.apply_batch_tsv_native(0, 0, 0, "Loại\tSố\nX\t1\nY\t2\nX\t3\n\t4", NOW)
        .unwrap();
    e.set_auto_filter_native(0, &[0, 0, 4, 1], NOW).unwrap();
    assert!(has(
        &e.column_values(0, 0),
        "{\"displayText\":\"X\",\"count\":2,\"selected\":true}"
    ));
    e.filter_column_native(0, 0, Some(vec!["X".into()]), NOW)
        .unwrap();
    let hidden = |e: &WorkbookEngine| (0..5).map(|r| e.is_row_hidden(0, r)).collect::<Vec<_>>();
    for wb in [&e, &reload(&e)] {
        assert_eq!(hidden(wb), [false, false, true, false, true]);
        assert!(wb.is_column_filtered(0, 0) && !wb.is_column_filtered(0, 1));
    }
    assert_eq!(e.find(0, "2", false), [] as [u32; 0], "hidden rows are not searched");
    assert!(e.undo(NOW));
    assert_eq!(hidden(&e), [false; 5]);
    assert!(e.redo(NOW));
    e.set_auto_filter_native(0, &[], NOW).unwrap();
    assert_eq!(hidden(&e), [false; 5], "turning the filter off shows every row");
    assert!(e.auto_filter_range(0).is_empty());
}

#[test]
fn find_and_replace_edits_values_but_not_formulas() {
    let mut e = engine();
    put(
        &mut e,
        &[(0, 0, "Hà Nội"), (1, 0, "hà nội mới"), (2, 0, "1234567"), (3, 0, "=\"Hà \"&\"Nội\"")],
    );
    style(&mut e, "2 0 2 0\tfmt=number");
    let hits = e.find(0, "HÀ NỘI", false);
    assert_eq!(hits, [0, 0, 1, 0, 3, 0]);
    assert_eq!(e.find(0, "Hà", true), [0, 0, 3, 0]);
    assert_eq!(e.replace_native(0, &hits, "hà nội", "Huế", false, NOW).unwrap(), 2);
    assert_eq!(column(&e, 0, 0..2), ["Huế", "Huế mới"]);
    assert_eq!(e.get_cell_display(0, 3, 0), "Hà Nội");
    assert_eq!(e.replace_native(0, &[2, 0], "567", "8", false, NOW).unwrap(), 1);
    assert_eq!(e.get_cell_display(0, 2, 0), "12.348,00");
    assert!(e.undo(NOW) && e.undo(NOW));
    assert_eq!(column(&e, 0, 0..2), ["Hà Nội", "hà nội mới"]);
}

#[test]
fn fill_shifts_relative_references_only() {
    let mut e = engine();
    put(&mut e, &[(0, 0, "10"), (1, 0, "20"), (2, 0, "30"), (0, 1, "=A1*$A$1")]);
    style(&mut e, "0 1 0 1\tb=1");
    e.fill_range_native(0, &[0, 1, 0, 1], &[0, 1, 2, 1], "copy", NOW)
        .unwrap();
    assert_eq!(column(&e, 1, 0..3), ["100", "200", "300"]);
    assert_eq!(e.get_cell_formula(0, 2, 1).as_deref(), Some("=A3*$A$1"));
    assert!(has(&e.cell_snapshot(0, 2, 1), "\"bold\":true"));
    assert!(e.undo(NOW));
    assert_eq!(column(&e, 1, 0..3), ["100", "", ""]);
}

/// Typing back exactly what the editor shows must not change the cell.
#[test]
fn edit_text_round_trips_every_kind_of_value() {
    for locale in ["vi-VN", "en-US"] {
        let mut e = WorkbookEngine::new(locale);
        let inputs = [
            "abc", "'0123", "'=1+1", "'123", "1234", "0.5", "5%", "12.5%", "TRUE", "#N/A",
            "2026-12-25", "2026-12-25 08:30", "=1+1", "''x", "-7", "123456789012345678",
        ];
        for (r, input) in inputs.iter().enumerate() {
            put(&mut e, &[(r as u32, 0, input)]);
        }
        for (r, input) in inputs.iter().enumerate() {
            let r = r as u32;
            let before = e.cell_snapshot(0, r, 0);
            let edit = before.split("\"editText\":\"").nth(1).unwrap();
            let edit = edit.split("\",\"displayText\"").next().unwrap().to_string();
            put(&mut e, &[(r, 0, &edit)]);
            assert_eq!(e.cell_snapshot(0, r, 0), before, "{locale} {input}");
        }
    }
}

#[test]
fn typed_dates_follow_the_locale() {
    let mut vi = engine();
    let mut en = WorkbookEngine::new("en-US");
    put(&mut vi, &[(0, 0, "05/03/2026"), (1, 0, "=A1+1"), (2, 0, "31/02/2026"), (3, 0, "1/2")]);
    put(&mut en, &[(0, 0, "03/05/2026"), (1, 0, "13/25/2026")]);
    assert_eq!(vi.get_cell_display(0, 0, 0), "05/03/2026");
    assert_eq!(en.get_cell_display(0, 0, 0), "03/05/2026");
    let raw = |e: &WorkbookEngine| {
        let s = e.cell_snapshot(0, 0, 0);
        s.split("\"rawValue\":").nth(1).unwrap().split(',').next().unwrap().to_string()
    };
    assert_eq!(raw(&vi), raw(&en), "both are 5 March 2026");
    assert!(has(&vi.cell_snapshot(0, 2, 0), "\"valueKind\":\"text\""));
    assert!(has(&vi.cell_snapshot(0, 3, 0), "\"valueKind\":\"text\""));
    assert!(has(&en.cell_snapshot(0, 1, 0), "\"valueKind\":\"text\""));
}

#[test]
fn blank_grid_is_scrollable_but_not_saved() {
    let mut e = engine();
    put(&mut e, &[(0, 0, "1")]);
    let before = e.save_xlsx_native().unwrap();
    e.ensure_grid(0, 1000, 52);
    let m = e.sheet_metrics(0);
    assert_eq!((m[0], m[1]), (1000.0, 52.0));
    assert_eq!(e.save_xlsx_native().unwrap().len(), before.len());
    e.insert_rows(0, 0, 1, NOW);
    e.merge_native(0, &[3, 3, 4, 4], NOW).unwrap();
    assert!(e.undo(NOW));
    assert!(e.sheet_metrics(0)[0] >= 1000.0, "edits must not shrink the grid");
    put(&mut e, &[(998, 50, "xa")]);
    assert_eq!(e.used_bounds(0), [1, 0, 998, 50]);
    assert_eq!(reload(&e).get_cell_display(0, 998, 50), "xa");
}

#[test]
fn undo_after_deleting_the_tail_restores_rows_in_place() {
    let mut e = engine();
    e.ensure_grid(0, 1000, 52);
    put(&mut e, &[(9, 0, "chín"), (10, 0, "mười")]);
    e.delete_rows(0, 10, 1, NOW);
    put(&mut e, &[(10, 0, "mới")]);
    assert!(e.undo(NOW) && e.undo(NOW));
    assert_eq!(column(&e, 0, 9..12), ["chín", "mười", ""]);
}

#[test]
fn grouped_edits_are_one_undo_step() {
    let mut e = engine();
    e.begin_edit_group();
    e.apply_batch_tsv_native(0, 0, 0, "1\t2\t=A1+B1", NOW).unwrap();
    style(&mut e, "0 0 0 2\tbg=FFFFFF00");
    e.merge_native(0, &[2, 0, 2, 2], NOW).unwrap();
    e.end_edit_group();
    assert_eq!(e.get_cell_display(0, 0, 2), "3");
    assert!(has(&e.cell_snapshot(0, 0, 2), "#FFFF00"));
    assert!(e.undo(NOW));
    assert!(e.used_bounds(0).is_empty() && e.merges(0).is_empty());
    assert!(!e.undo(NOW));
}

#[test]
fn editing_one_formula_recalculates_its_dependents() {
    let mut e = engine();
    put(&mut e, &[(0, 0, "2"), (0, 1, "=A1*10"), (0, 2, "=B1+1"), (0, 3, "=SEQUENCE(2)")]);
    put(&mut e, &[(0, 1, "=A1*100")]);
    assert_eq!(e.get_cell_display(0, 0, 2), "201");
    assert_eq!(e.get_cell_display(0, 1, 3), "2");
    put(&mut e, &[(0, 1, "5")]);
    assert_eq!(e.get_cell_display(0, 0, 2), "6");
    e.clear_range_native(0, &[0, 0, 0, 3], NOW).unwrap();
    assert!(e.used_bounds(0).is_empty());
    assert!(e.undo(NOW));
    assert_eq!(e.get_cell_display(0, 0, 2), "6");
    assert_eq!(e.get_cell_display(0, 1, 3), "2");
}

#[test]
fn aggregates_count_each_cell_once() {
    let mut e = engine();
    put(&mut e, &[(0, 0, "0.1"), (1, 0, "0.2"), (2, 0, "chữ")]);
    assert_eq!(
        e.aggregates(0, &[0, 0, 1, 0, 1, 0, 2, 0]),
        [3.0, 2.0, 0.3, 0.1, 0.2]
    );
}

#[test]
fn checkbox_format_writes_false_into_blank_cells_only() {
    let mut e = engine();
    put(&mut e, &[(0, 0, "TRUE")]);
    style(&mut e, "0 0 1 0\tcheck=1");
    assert_eq!(column(&e, 0, 0..2), ["TRUE", "FALSE"]);
    assert!(e.undo(NOW));
    assert_eq!(column(&e, 0, 0..2), ["TRUE", ""]);
}

#[test]
fn whole_column_format_is_limited_to_the_used_area() {
    let mut e = engine();
    put(&mut e, &[(5, 0, "x")]);
    style(&mut e, "0 0 1048575 0\tb=1");
    assert_eq!(e.used_bounds(0), [0, 0, 5, 0].map(|v: u32| v).to_vec());
    assert!(has(&e.cell_snapshot(0, 5, 0), "\"bold\":true"));
}

#[cfg(feature = "collab")]
#[test]
fn collaborators_see_formats_merges_filters_and_notes() {
    let mut a = engine();
    let mut b = engine();
    a.set_collab_peer_id(11);
    b.set_collab_peer_id(22);
    let sync = |from: &WorkbookEngine, to: &mut WorkbookEngine| {
        let delta = from.collab_export_delta_native(&to.collab_state_vector()).unwrap();
        to.collab_import_delta_native(&delta, NOW).unwrap();
    };
    put(&mut a, &[(0, 0, "H"), (1, 0, "1"), (2, 0, "2"), (3, 0, "=SUM(A2:A3)")]);
    style(&mut a, "0 0 0 0\tb=1");
    a.merge_native(0, &[5, 0, 5, 2], NOW).unwrap();
    a.set_freeze_native(0, 1, 0, NOW).unwrap();
    a.set_comment_native(0, 0, 0, Some("n".into()), None, NOW).unwrap();
    a.set_auto_filter_native(0, &[0, 0, 2, 0], NOW).unwrap();
    a.filter_column_native(0, 0, Some(vec!["2".into()]), NOW).unwrap();
    sync(&a, &mut b);

    assert_eq!(b.cell_snapshot(0, 0, 0), a.cell_snapshot(0, 0, 0));
    assert_eq!(b.merges(0), a.merges(0));
    assert_eq!(b.sheet_metrics(0)[6], 1.0);
    assert!(b.is_row_hidden(0, 1) && !b.is_row_hidden(0, 2));
    assert_eq!(b.get_cell_display(0, 3, 0), "3");
    assert_eq!(a.sheet_ids(), b.sheet_ids());

    // Undo on one side keeps what the other side did meanwhile.
    put(&mut b, &[(1, 0, "40")]);
    sync(&b, &mut a);
    assert_eq!(a.get_cell_display(0, 3, 0), "42");
    assert!(a.undo(NOW), "column filter");
    assert_eq!(a.get_cell_display(0, 1, 0), "40");
    sync(&a, &mut b);
    assert!(!b.is_row_hidden(0, 1));
}

#[test]
fn subtotals_leave_out_filtered_rows_and_follow_the_filter() {
    let mut e = WorkbookEngine::new("vi-VN");
    for (row, (kind, n)) in [("Loại", "Số"), ("a", "1"), ("b", "2"), ("a", "4"), ("a", "8")].iter().enumerate() {
        e.set_cell_input_native(0, row as u32, 0, kind, NOW).unwrap();
        e.set_cell_input_native(0, row as u32, 1, n, NOW).unwrap();
    }
    for (row, f) in ["=SUBTOTAL(9;B2:B5)", "=SUBTOTAL(109;B2:B5)", "=SUBTOTAL(3;B2:B5)"].iter().enumerate() {
        e.set_cell_input_native(0, row as u32, 3, f, NOW).unwrap();
    }
    let shown = |e: &WorkbookEngine| [0, 1, 2].map(|row| e.get_cell_display(0, row, 3));
    assert_eq!(shown(&e), ["15", "15", "4"]);
    // Hidden by hand: only the 100 series leaves the row out.
    e.set_hidden_native(0, false, &[3, 3], true, NOW).unwrap();
    assert_eq!(shown(&e), ["15", "11", "4"]);
    e.set_auto_filter_native(0, &[0, 0, 4, 1], NOW).unwrap();
    e.set_filter_condition_native(0, 0, &["equal\ta".to_string()], false, NOW).unwrap();
    assert_eq!(shown(&e), ["13", "9", "3"]);
    assert!(e.undo(NOW));
    assert_eq!(shown(&e), ["15", "11", "4"]);
    assert!(e.redo(NOW));
    let reloaded = WorkbookEngine::load_bytes_native(&e.save_xlsx_native().unwrap(), true).unwrap();
    assert_eq!(shown(&reloaded), ["13", "9", "3"]);
    e.set_hidden_native(0, false, &[3, 3], false, NOW).unwrap();
    assert_eq!(shown(&e), ["13", "13", "3"]);
}

#[test]
fn set_hidden_clamps_u32_max_without_wrapping_to_row_zero() {
    let mut e = engine();
    e.set_hidden_native(0, false, &[0, 0], true, NOW).unwrap();
    assert!(e.is_row_hidden(0, 0));

    // Passing u32::MAX as span end must not overflow `last + 1` or unhide row 0.
    e.set_hidden_native(0, false, &[5, u32::MAX], false, NOW)
        .unwrap();
    assert!(
        e.is_row_hidden(0, 0),
        "row 0 must stay hidden when unhiding an out-of-range span ending at u32::MAX"
    );

    // Completely out-of-bounds span [u32::MAX, u32::MAX] must also be a safe no-op.
    e.set_hidden_native(0, false, &[u32::MAX, u32::MAX], false, NOW)
        .unwrap();
    assert!(e.is_row_hidden(0, 0));
}

#[test]
fn aggregates_skip_rows_hidden_by_autofilter_or_manual_hide_matching_subtotal_109() {
    let mut e = engine();
    e.set_cell_input_native(0, 0, 0, "Brand", NOW).unwrap();
    e.set_cell_input_native(0, 0, 1, "Amount", NOW).unwrap();
    let rows = [("NIKE", "100"), ("ADIDAS", "250"), ("NIKE", "400"), ("PUMA", "50")];
    for (idx, (brand, amt)) in rows.iter().enumerate() {
        let r = (idx + 1) as u32;
        e.set_cell_input_native(0, r, 0, brand, NOW).unwrap();
        e.set_cell_input_native(0, r, 1, amt, NOW).unwrap();
    }

    // Unfiltered B2:B5: count=4, numeric=4, sum=800, min=50, max=400
    assert_eq!(e.aggregates(0, &[1, 1, 4, 1]), vec![4.0, 4.0, 800.0, 50.0, 400.0]);

    // Filter Brand == "NIKE" (hides ADIDAS=250 & PUMA=50) -> Status Bar must show count=2, sum=500!
    e.set_auto_filter_native(0, &[0, 0, 4, 1], NOW).unwrap();
    e.set_filter_condition_native(0, 0, &["equal\tNIKE".to_string()], false, NOW)
        .unwrap();
    assert_eq!(e.aggregates(0, &[1, 1, 4, 1]), vec![2.0, 2.0, 500.0, 100.0, 400.0]);

    // Also hide row 1 (NIKE=100) by hand -> Status Bar must show count=1, sum=400!
    e.set_hidden_native(0, false, &[1, 1], true, NOW).unwrap();
    assert_eq!(e.aggregates(0, &[1, 1, 4, 1]), vec![1.0, 1.0, 400.0, 400.0, 400.0]);
}
