//! End-to-end regression and performance verification suite for:
//! 1. `[BUG-2]` `vi-VN` comma argument separator vs decimal comma disambiguation
//! 2. `[BUG-3]` `PageSetup` boundary shrinking & Undo/Redo preservation (Offline + Collab)
//! 3. `[1.6, 1.9]` Print default `"Không in"` (`None`), `even_*`/`first_*` preservation, `layout_geometry_epoch`
//! 4. `[4.1]` Offline `> 600,000` cell edits & structural/sheet ops without CRDT WASM32 OOM promotion
//! 5. `[P0-1, P0-3, 3.3, 4.2]` AutoFilter/FilterView Cut-Move guard, `merge_native` ghost-value elimination,
//!    `count_non_empty_in_range`, `aggregates`, `column_values`, and `BulkRowVisibility`.

use rspreadsheet_model::{CellCoord, CellValue, FormulaId, VisualRect, Workbook};
use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{FormulaExport, FormulaExportSource, write_xlsx_bytes};

const NOW: f64 = 1_800_000_000_000.0;

struct NoFormulas;
impl FormulaExportSource for NoFormulas {
    fn formula_for_cell(&self, _coord: CellCoord, _fid: FormulaId) -> Option<FormulaExport> {
        None
    }
}

fn load_unbootstrapped_engine(wb: &Workbook) -> WorkbookEngine {
    let bytes = write_xlsx_bytes(wb, &NoFormulas).expect("write_xlsx_bytes");
    let eng = WorkbookEngine::load_bytes_native(&bytes, false).expect("load_bytes_native");
    assert!(
        !eng.is_collab_bootstrapped(),
        "loaded workbook must start unbootstrapped"
    );
    eng
}

#[test]
fn bug2_vi_vn_engine_formulas_with_comma_and_semicolon_calculate_accurately() {
    let mut eng = WorkbookEngine::new("vi-VN");

    // Unsorted VLOOKUP table: [10 -> 100, 30 -> 300, 20 -> 200], A1 = 20
    eng.set_cell_input_native(0, 0, 0, "20", NOW).unwrap();
    for (r, (k, v)) in [(10, 100), (30, 300), (20, 200)].into_iter().enumerate() {
        eng.set_cell_input_native(0, r as u32, 1, &k.to_string(), NOW)
            .unwrap();
        eng.set_cell_input_native(0, r as u32, 2, &v.to_string(), NOW)
            .unwrap();
    }
    eng.set_cell_input_native(0, 0, 3, "NO", NOW).unwrap(); // D1 = "NO"
    eng.set_cell_input_native(0, 0, 4, "5", NOW).unwrap(); // E1 = 5
    eng.set_cell_input_native(0, 0, 5, "99", NOW).unwrap(); // F1 = 99

    eng.set_cell_input_native(0, 4, 0, "=VLOOKUP(A1,B1:C3,2,0)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 0), "200");

    eng.set_cell_input_native(0, 4, 1, "=IF(D1=\"OK\",1,0)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 1), "0");

    eng.set_cell_input_native(0, 4, 2, "=ROW(INDEX(1:10,2,1))", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 2), "2"); // INDEX(1:10,2,1) resolves to A2
    // One index does not say which cell of a two-dimensional range is meant.
    eng.set_cell_input_native(0, 4, 2, "=ROW(INDEX(1:10,2))", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 2), "#REF!");
    eng.set_cell_input_native(0, 4, 2, "=SUM(INDEX(1:10,2,0))", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 2), "330"); // col_num=0 selects whole row 2: B2(30) + C2(300) = 330

    eng.set_cell_input_native(0, 4, 2, "=IF(E1>0,10,F1)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 2), "10");

    eng.set_cell_input_native(0, 4, 3, "=SUM(10,20,E1)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 3), "35");
    // Digits on both sides of the only comma are one decimal number, as in Excel in Vietnamese.
    eng.set_cell_input_native(0, 4, 3, "=SUM(10,20)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 3), "10,2");

    eng.set_cell_input_native(0, 4, 4, "=ROUND(LOG(100;2);4)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 4), "6,6439");

    eng.set_cell_input_native(0, 4, 5, "=ROUND(3.14,2)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 5), "3,14");

    eng.set_cell_input_native(0, 4, 6, "=INDEX(1:10,2,2)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 6), "30"); // row 2, col 2 = B2 = 30
    eng.set_cell_input_native(0, 4, 7, "=INDEX(1:10,2,3)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 7), "300"); // row 2, col 3 = C2 = 300

    eng.set_cell_input_native(0, 10, 0, "=SEQUENCE(5;2)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 10, 0), "1");
    assert_eq!(eng.get_cell_display(0, 14, 1), "10");

    // Preserve 100% of vi-VN `;` + `,` decimal formulas and legacy spaced comma tests
    eng.set_cell_input_native(0, 5, 0, "=SUM(10,5; 2)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 5, 0), "12,5");

    eng.set_cell_input_native(0, 5, 1, "=IF(E1>0; 1,5; 0,5)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 5, 1), "1,5");

    eng.set_cell_input_native(0, 5, 2, "=,5+,5", NOW).unwrap();
    assert_eq!(eng.get_cell_display(0, 5, 2), "1");

    eng.set_cell_input_native(0, 5, 3, "=SUM(10,5, 2)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 5, 3), "12,5");
}

#[test]
fn bug3_page_setup_shrinks_and_undoes_in_both_offline_and_collab_modes() {
    let mut wb = Workbook::new();
    wb.sheets[0].ensure_grid_size(45, 10).unwrap();
    wb.sheets[0]
        .set_value_at(0, 0, CellValue::Number(1.0))
        .unwrap();
    wb.sheets[0].page_setup.print_area =
        wb.sheets[0].stable_range(VisualRect::normalized(0, 0, 39, 7));
    wb.sheets[0].page_setup.print_title_rows =
        Some((wb.sheets[0].rows.id_at(0).unwrap(), wb.sheets[0].rows.id_at(2).unwrap()));

    // 1. Offline unbootstrapped mode (`LocalDeltaUndo`)
    let mut offline = load_unbootstrapped_engine(&wb);
    offline.delete_rows(0, 39, 1, NOW);
    assert!(!offline.is_collab_bootstrapped());
    let ps_after_row40 = offline.get_sheet_page_setup_json(0);
    assert!(
        ps_after_row40.contains("\"printArea\":[0,0,38,7]"),
        "expected printArea [0,0,38,7], got {ps_after_row40}"
    );
    offline.delete_rows(0, 0, 1, NOW + 1.0);
    let ps_after_row1 = offline.get_sheet_page_setup_json(0);
    assert!(
        ps_after_row1.contains("\"repeatHeaderRows\":2"),
        "expected repeatHeaderRows 2, got {ps_after_row1}"
    );
    assert!(offline.undo(NOW + 2.0));
    assert!(
        offline
            .get_sheet_page_setup_json(0)
            .contains("\"repeatHeaderRows\":3")
    );
    assert!(offline.undo(NOW + 3.0));
    assert!(
        offline
            .get_sheet_page_setup_json(0)
            .contains("\"printArea\":[0,0,39,7]")
    );

    // 2. Collab-bootstrapped mode
    let mut booted = WorkbookEngine::new("vi-VN");
    booted
        .set_sheet_page_setup_native(
            0,
            r#"{"printArea":[0,0,39,7],"repeatHeaderRows":3}"#,
            NOW,
        )
        .unwrap();
    booted.delete_rows(0, 39, 1, NOW + 1.0);
    assert!(
        booted
            .get_sheet_page_setup_json(0)
            .contains("\"printArea\":[0,0,38,7]")
    );
    booted.delete_rows(0, 0, 1, NOW + 2.0);
    assert!(
        booted
            .get_sheet_page_setup_json(0)
            .contains("\"repeatHeaderRows\":2")
    );
    assert!(booted.undo(NOW + 3.0));
    assert!(
        booted
            .get_sheet_page_setup_json(0)
            .contains("\"repeatHeaderRows\":3")
    );
    assert!(booted.undo(NOW + 4.0));
    assert!(
        booted
            .get_sheet_page_setup_json(0)
            .contains("\"printArea\":[0,0,39,7]")
    );
}

#[test]
fn item_1_6_and_1_9_print_defaults_to_none_preserves_even_first_and_tracks_geometry_epoch() {
    let mut wb = Workbook::new();
    wb.sheets[0].ensure_grid_size(20, 6).unwrap();
    let sid = wb.strings.intern("Doanh thu Q4");
    wb.sheets[0]
        .set_value_at(0, 0, CellValue::Text(sid))
        .unwrap();
    wb.sheets[0].page_setup.header_footer.different_odd_even = true;
    wb.sheets[0].page_setup.header_footer.different_first = true;
    wb.sheets[0].page_setup.header_footer.even_header = Some("&CEvenHdr".to_string());
    wb.sheets[0].page_setup.header_footer.first_header = Some("&CFirstHdr".to_string());

    let mut eng = WorkbookEngine::new("vi-VN");
    eng.set_cell_input_native(0, 0, 0, "Doanh thu Q4", NOW)
        .unwrap();

    // Default print output must emit NO fabricated header (`&F — &A`) and NO fabricated footer (`Trang 1 / 1`)
    let html_default = eng.render_print_pages_html(0, 1, 1, "BaoCao", "{}");
    assert!(html_default.contains("Doanh thu Q4"));
    assert!(
        !html_default.contains("<header "),
        "default header must be None ('Không in'), got {html_default}"
    );
    assert!(
        !html_default.contains("<footer "),
        "default footer must be None ('Không in'), got {html_default}"
    );

    // Patching headerTemplate: "" on loaded .xlsx must normalize odd_header to None WITHOUT wiping even_header / first_header!
    let mut loaded = load_unbootstrapped_engine(&wb);
    loaded
        .set_sheet_page_setup_native(0, r#"{"headerTemplate":"","footerTemplate":""}"#, NOW)
        .unwrap();
    let saved_bytes = loaded.save_xlsx_native().unwrap();
    let (reloaded_wb, _) =
        rspreadsheet_xlsx::read_xlsx_bytes(&saved_bytes, &Default::default()).unwrap();
    assert_eq!(reloaded_wb.sheets[0].page_setup.header_footer.odd_header, None);
    assert_eq!(reloaded_wb.sheets[0].page_setup.header_footer.odd_footer, None);
    assert_eq!(
        reloaded_wb.sheets[0].page_setup.header_footer.even_header.as_deref(),
        Some("&CEvenHdr")
    );
    assert_eq!(
        reloaded_wb.sheets[0].page_setup.header_footer.first_header.as_deref(),
        Some("&CFirstHdr")
    );

    // layout_geometry_epoch: constant on interior cell value edits, increments on geometry/pageSetup/bounds changes
    eng.set_cell_input_native(0, 5, 5, "999", NOW + 1.0).unwrap();
    let ep0 = eng.layout_geometry_epoch(0);
    assert!(ep0 > 0);
    eng.set_cell_input_native(0, 2, 2, "12345", NOW + 2.0)
        .unwrap();
    eng.set_cell_input_native(0, 2, 3, "=C3*2", NOW + 3.0)
        .unwrap();
    assert_eq!(
        eng.layout_geometry_epoch(0),
        ep0,
        "interior cell edits inside used_visual_bounds must NOT bump layout_geometry_epoch"
    );

    // Expanding used_visual_bounds bumps epoch
    eng.set_cell_input_native(0, 25, 8, "Xa hơn", NOW + 4.0)
        .unwrap();
    let ep1 = eng.layout_geometry_epoch(0);
    assert!(ep1 > ep0);

    // Resizing row bumps epoch
    eng.set_axis_size_native(0, false, &[0, 0], 40.0, NOW + 5.0)
        .unwrap();
    let ep2 = eng.layout_geometry_epoch(0);
    assert!(ep2 > ep1);

    // Merging bumps epoch
    eng.merge_native(0, &[0, 0, 0, 1], NOW + 6.0).unwrap();
    let ep3 = eng.layout_geometry_epoch(0);
    assert!(ep3 > ep2);

    // PageSetup change bumps epoch
    eng.set_sheet_page_setup_native(0, r#"{"orientation":"landscape"}"#, NOW + 7.0)
        .unwrap();
    let ep4 = eng.layout_geometry_epoch(0);
    assert!(ep4 > ep3);
}

#[cfg(feature = "collab")]
#[test]
fn item_4_1_offline_600k_cell_edits_and_structural_sheet_ops_never_bootstrap_collab() {
    let mut wb = Workbook::new();
    wb.sheets[0].ensure_grid_size(20, 10).unwrap();
    for r in 0..10u32 {
        wb.sheets[0]
            .set_value_at(r, 0, CellValue::Number(f64::from(r + 1)))
            .unwrap();
    }
    let mut eng = load_unbootstrapped_engine(&wb);
    eng.set_cell_input_native(0, 0, 1, "=SUM(A1:A10)", NOW)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 1), "55");
    assert!(!eng.is_collab_bootstrapped());

    // Mutate > 600,000 distinct cell coordinates via clear/style/input batches to exceed old 500,000 threshold
    // Using 610,000 single-cell plain edits across a 6,100 x 100 block
    for r in 0..6_100u32 {
        let mut row_tsv = String::with_capacity(300);
        for c in 0..100u32 {
            if c > 0 {
                row_tsv.push('\t');
            }
            row_tsv.push('1');
        }
        eng.apply_batch_tsv_native(0, 20 + r, 0, &row_tsv, NOW + 1.0)
            .unwrap();
    }
    assert!(
        !eng.is_collab_bootstrapped(),
        "> 600,000 offline cell mutations MUST NEVER promote to CollabReplica"
    );

    // Offline structural & sheet ops + Undo/Redo must also keep `is_collab_bootstrapped() == false`!
    eng.insert_rows(0, 2, 2, NOW + 2.0);
    assert!(!eng.is_collab_bootstrapped());
    assert_eq!(eng.get_cell_display(0, 0, 1), "55");
    assert!(eng.undo(NOW + 3.0));
    assert!(eng.redo(NOW + 4.0));
    assert!(eng.undo(NOW + 5.0));

    eng.delete_rows(0, 9, 1, NOW + 6.0); // deletes A10=10 -> SUM(A1:A9)=45
    assert!(!eng.is_collab_bootstrapped());
    assert_eq!(eng.get_cell_display(0, 0, 1), "45");
    assert!(eng.undo(NOW + 7.0));
    assert_eq!(eng.get_cell_display(0, 0, 1), "55");

    eng.insert_cols(0, 0, 1, NOW + 8.0);
    assert!(!eng.is_collab_bootstrapped());
    assert_eq!(eng.get_cell_display(0, 0, 2), "55");
    assert!(eng.undo(NOW + 9.0));
    assert_eq!(eng.get_cell_display(0, 0, 1), "55");

    let s1 = eng.add_sheet(Some("PhuLuc".to_string()));
    assert!(!eng.is_collab_bootstrapped());
    assert_eq!(s1, 1);
    eng.rename_sheet_native(1, "PhuLucMoi").unwrap();
    eng.move_sheet_native(1, 0, NOW + 10.0).unwrap();
    eng.set_sheet_tab_color_native(0, Some(0xFFFF_0000), NOW + 11.0)
        .unwrap();
    eng.set_sheet_hidden_native(0, true, NOW + 12.0).unwrap();
    eng.set_sheet_hidden_native(0, false, NOW + 13.0).unwrap();
    let dup = eng.duplicate_sheet_native(0, NOW + 14.0).unwrap();
    assert!(eng.delete_sheet(dup));
    assert!(eng.undo(NOW + 15.0)); // Undo delete_sheet
    assert!(eng.redo(NOW + 16.0)); // Redo delete_sheet

    // sort_range, remove_duplicates, add_subtotals, delete_cols + Undo/Redo offline
    eng.sort_range_native(1, &[0, 0, 9, 0], &[0, 0, 1, 0], &[], NOW + 17.0)
        .unwrap();
    let _ = eng
        .remove_duplicates_native(1, &[0, 0, 9, 0], &[0], NOW + 18.0)
        .unwrap();
    eng.add_subtotals_native(
        1,
        &[0, 0, 4, 1],
        0,
        9,
        &[1],
        true,
        &["Tổng {}".to_string(), "Tổng cộng".to_string()],
        NOW + 19.0,
    )
    .unwrap();
    assert!(eng.undo(NOW + 20.0)); // Undo add_subtotals
    assert!(eng.redo(NOW + 21.0)); // Redo add_subtotals
    assert!(eng.undo(NOW + 22.0));
    eng.delete_cols(1, 3, 1, NOW + 23.0);
    assert!(eng.undo(NOW + 24.0));
    assert!(
        !eng.is_collab_bootstrapped(),
        "offline sheet/structural operations MUST NEVER bootstrap CollabReplica"
    );
}

#[test]
fn p0_1_and_p0_3_and_4_2_autofilter_cut_guard_merge_ghost_elimination_and_bulk_visibility() {
    let mut wb = Workbook::new();
    wb.sheets[0].ensure_grid_size(20, 10).unwrap();
    let h_code = wb.strings.intern("Ma");
    let h_st = wb.strings.intern("TrangThai");
    let s_open = wb.strings.intern("Mo");
    let s_closed = wb.strings.intern("Dong");
    wb.sheets[0].set_value_at(0, 0, CellValue::Text(h_code)).unwrap();
    wb.sheets[0].set_value_at(0, 1, CellValue::Text(h_st)).unwrap();
    for r in 1..=6u32 {
        let code = wb.strings.intern(&format!("DH-{r}"));
        wb.sheets[0].set_value_at(r, 0, CellValue::Text(code)).unwrap();
        let st = if r % 2 == 1 { s_open } else { s_closed };
        wb.sheets[0].set_value_at(r, 1, CellValue::Text(st)).unwrap();
    }

    let mut eng = load_unbootstrapped_engine(&wb);

    // Manually hide row 6 before filtering so we verify `hidden_by_hand` survives BulkRowVisibility + Undo
    eng.set_hidden_native(0, false, &[6, 6], true, NOW).unwrap();

    // Filter col 1 to only "Mo" -> hides rows 2, 4 (row 6 stays hidden by hand)
    eng.set_auto_filter_native(0, &[0, 0, 6, 1], NOW + 1.0)
        .unwrap();
    eng.filter_column_native(0, 1, Some(vec!["Mo".to_string()]), NOW + 2.0)
        .unwrap();
    assert!(!eng.is_row_hidden(0, 1));
    assert!(eng.is_row_hidden(0, 2));
    assert!(!eng.is_row_hidden(0, 3));
    assert!(eng.is_row_hidden(0, 6));

    // [P0-1] Cut-Move across filtered rows (rows 1..=3 straddles hidden row 2) MUST be rejected safely!
    eng.copy_range(0, &[1, 0, 3, 1], true);
    let cut_err = eng
        .paste_native(0, &[10, 0, 10, 0], "all", "none", false, false, NOW + 3.0)
        .expect_err("cut-move across AutoFilter-hidden row 2 must be rejected");
    assert_eq!(cut_err.code(), "WASM_CUT_FILTERED_ROWS");
    // Hidden row 2 ("DH-2") MUST remain intact!
    assert_eq!(eng.get_cell_display(0, 2, 0), "DH-2");

    // Undo filter restores row 2 & 4 visibility while keeping manually-hidden row 6 hidden!
    assert!(eng.undo(NOW + 4.0));
    assert!(!eng.is_row_hidden(0, 2));
    assert!(eng.is_row_hidden(0, 6));
    assert!(eng.redo(NOW + 5.0));
    assert!(eng.is_row_hidden(0, 2));
    eng.refresh_filter_native(0, true, NOW + 6.0).unwrap();

    // [P0-1] LocalFilterView cut-move guard
    let _ = eng.save_local_filter_view(
        0,
        "ChiMo",
        0,
        0,
        5,
        1,
        r#"[{"col":1,"values":["Mo"]}]"#,
    );
    assert!(eng.apply_local_filter_view(0, "fv-1"));
    eng.copy_range(0, &[1, 0, 3, 1], true);
    let lfv_err = eng
        .paste_native(0, &[10, 0, 10, 0], "all", "none", false, false, NOW + 7.0)
        .expect_err("cut-move across LocalFilterView-hidden row 2 must be rejected");
    assert_eq!(lfv_err.code(), "WASM_CUT_FILTERED_ROWS");
    eng.exit_local_filter_view(0);

    // [P0-3] Merge ghost-value elimination + top-left promotion + Undo restoration
    for (dr, dc, val) in [(0, 0, "100"), (0, 1, "200"), (1, 0, "300"), (1, 1, "400")] {
        eng.set_cell_input_native(0, 10 + dr, 4 + dc, val, NOW + 8.0)
            .unwrap();
    }
    eng.set_cell_input_native(0, 10, 6, "=SUM(E11:F12)", NOW + 8.0)
        .unwrap();
    eng.set_cell_input_native(0, 11, 6, "=COUNTA(E11:F12)", NOW + 8.0)
        .unwrap();
    assert_eq!(eng.count_non_empty_in_range(0, &[10, 4, 11, 5]), 4);
    assert_eq!(eng.get_cell_display(0, 10, 6), "1000");
    assert_eq!(eng.get_cell_display(0, 11, 6), "4");

    assert!(eng.merge_native(0, &[10, 4, 11, 5], NOW + 9.0).unwrap());
    assert_eq!(
        eng.get_cell_display(0, 10, 6),
        "100",
        "SUM over merged range must NOT sum subordinate ghost values"
    );
    assert_eq!(eng.get_cell_display(0, 11, 6), "1");
    let aggs = eng.aggregates(0, &[10, 4, 11, 5]);
    assert_eq!(aggs[0], 1.0, "aggregates filled count must be 1, got {aggs:?}");
    assert_eq!(aggs[2], 100.0, "aggregates sum must be 100, got {aggs:?}");

    // Ctrl+Z unmerges and restores all 4 original values 100%!
    assert!(eng.undo(NOW + 10.0));
    assert_eq!(eng.get_cell_display(0, 10, 6), "1000");
    assert_eq!(eng.get_cell_display(0, 11, 6), "4");

    // Top-left empty + subordinate non-empty -> promotes first non-empty to top-left!
    eng.set_cell_input_native(0, 10, 4, "", NOW + 11.0).unwrap(); // E11 empty, F11=200, E12=300, F12=400
    assert_eq!(eng.count_non_empty_in_range(0, &[10, 4, 11, 5]), 3);
    assert!(eng.merge_native(0, &[10, 4, 11, 5], NOW + 12.0).unwrap());
    assert_eq!(eng.get_cell_display(0, 10, 4), "200");
    assert_eq!(eng.get_cell_display(0, 10, 6), "200");
    assert_eq!(eng.get_cell_display(0, 11, 6), "1");
    assert!(eng.undo(NOW + 13.0));
    assert_eq!(eng.get_cell_display(0, 10, 4), "");
    assert_eq!(eng.get_cell_display(0, 10, 6), "900");
}
