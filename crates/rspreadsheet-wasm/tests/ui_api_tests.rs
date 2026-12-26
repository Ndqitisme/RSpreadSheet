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
    e.set_col_width_native(0, 1, 200.0, NOW).unwrap();
    e.set_row_height_native(0, 2, 50.0, NOW).unwrap();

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
    e.set_col_width_native(0, 0, 150.0, NOW).unwrap();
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
    e.set_comment_native(0, 1, 0, Some("ghi chú".into()), NOW)
        .unwrap();
    e.set_auto_filter_native(0, &[0, 0, 3, 2], NOW).unwrap();
    assert_eq!(e.data_row_span(0), [1, 3]);
    assert!(e.reorder_rows_native(0, &[1, 1, 2], 0, true, NOW).is_err());

    e.reorder_rows_native(0, &[2, 3, 1], 0, true, NOW).unwrap();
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
    assert!(e.reorder_rows_native(0, &[3, 1, 2], 0, true, NOW).is_err());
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
    e.fill_range_native(0, &[0, 1, 0, 1], &[0, 1, 2, 1], NOW)
        .unwrap();
    assert_eq!(column(&e, 1, 0..3), ["100", "200", "300"]);
    assert_eq!(e.get_cell_formula(0, 2, 1).as_deref(), Some("=A3*$A$1"));
    assert!(has(&e.cell_snapshot(0, 2, 1), "\"bold\":true"));
    assert!(e.undo(NOW));
    assert_eq!(column(&e, 1, 0..3), ["100", "", ""]);
    assert_eq!(WorkbookEngine::shift_formula("=A2+$B$1", -1, 2), "=C1+$B$1");
    assert_eq!(WorkbookEngine::shift_formula("=A1", -1, 0), "=#REF!");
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
    a.set_comment_native(0, 0, 0, Some("n".into()), NOW).unwrap();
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
