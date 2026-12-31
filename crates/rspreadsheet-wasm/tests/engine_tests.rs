//! Comprehensive native integration tests for `rspreadsheet-wasm` (`WorkbookEngine`).

use rspreadsheet_layout::{
    OverlayKind, RSF1_MAGIC, ThemePalette, VIEWPORT_FLAG_DARK_MODE, decode_rsf1_frame,
};
use rspreadsheet_model::{EXCEL_MAX_COLS, EXCEL_MAX_ROWS, Workbook};
use rspreadsheet_wasm::{WasmEngineError, WorkbookEngine};
use rspreadsheet_xlsx::{EmptyFormulaSource, OLE2_MAGIC, OpcArchive, write_xlsx_bytes};

#[test]
fn supported_functions_and_locale_number_culture() {
    assert_eq!(WorkbookEngine::supported_function_count(), 506);

    let mut eng = WorkbookEngine::new("vi-VN");
    assert_eq!(eng.get_locale(), "vi-VN");
    assert_eq!(eng.sheet_count(), 1);
    assert_eq!(eng.sheet_name(0).as_deref(), Some("Trang tính 1"));
    assert_eq!(eng.sheet_name(99), None);

    // Pinned vi-VN number & percentage parsing, plus leading-zero preservation
    eng.set_cell_input_native(0, 0, 0, "1.234,5", 1000.0).unwrap();
    eng.set_cell_input_native(0, 1, 0, "12,5%", 1001.0).unwrap();
    eng.set_cell_input_native(0, 2, 0, "0518431563", 1002.0).unwrap();
    eng.set_cell_input_native(0, 3, 0, "'=1+1", 1003.0).unwrap();
    eng.set_cell_input_native(0, 4, 0, "=A1 * 2", 1004.0).unwrap();

    assert_eq!(eng.get_cell_display(0, 0, 0), "1234,5");
    assert_eq!(eng.get_cell_display(0, 1, 0), "12,50%");
    assert_eq!(eng.get_cell_display(0, 2, 0), "0518431563");
    assert_eq!(eng.get_cell_display(0, 3, 0), "=1+1");
    assert_eq!(eng.get_cell_formula(0, 3, 0), None);
    assert_eq!(eng.get_cell_display(0, 4, 0), "2469");
    assert_eq!(eng.get_cell_formula(0, 4, 0).as_deref(), Some("=A1*2"));

    // Switching to en-US flips decimal separator and enforces en-US grouping on new inputs
    eng.set_locale("en-US");
    assert_eq!(eng.get_cell_display(0, 0, 0), "1234.5");
    eng.set_cell_input_native(0, 5, 0, "1,234.75", 1005.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 5, 0), "1234.75");
}

#[test]
fn excel_365_formulas_dynamic_arrays_and_spill_obstruction() {
    let mut eng = WorkbookEngine::new("vi-VN");

    // Seed lookup & aggregation table in A1:D6:
    // Row 0: Header
    // Rows 1..=5: Code | Category | Region | Revenue
    let tsv = concat!(
        "Mã\tNhóm\tMiền\tDoanh thu\r\n",
        "SP01\tĐiện tử\tBắc\t100\r\n",
        "SP02\tGia dụng\tNam\t250\r\n",
        "SP03\tĐiện tử\tBắc\t300\r\n",
        "SP04\tGia dụng\tBắc\t150\r\n",
        "SP05\tĐiện tử\tNam\t200\r\n",
    );
    eng.apply_batch_tsv_native(0, 0, 0, tsv, 1000.0).unwrap();

    // 1. XLOOKUP (accepts both vi-VN ';' and invariant ',')
    eng.set_cell_input_native(0, 0, 5, "=XLOOKUP(\"SP03\"; A2:A6; D2:D6)", 1001.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 5), "300");

    // 2. FILTER -> dynamic array spill into F3:F5 (Điện tử revenues: 100, 300, 200)
    eng.set_cell_input_native(0, 2, 5, "=FILTER(D2:D6, B2:B6=\"Điện tử\")", 1002.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 2, 5), "100");
    assert_eq!(eng.get_cell_display(0, 3, 5), "300");
    assert_eq!(eng.get_cell_display(0, 4, 5), "200");

    // 3. SORT referencing spill operator F3# -> G3:G5 (100, 200, 300)
    eng.set_cell_input_native(0, 2, 6, "=SORT(F3#)", 1003.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 2, 6), "100");
    assert_eq!(eng.get_cell_display(0, 3, 6), "200");
    assert_eq!(eng.get_cell_display(0, 4, 6), "300");

    // 4. UNIQUE on B2:B6 -> H3:H4 ("Điện tử", "Gia dụng")
    eng.set_cell_input_native(0, 2, 7, "=UNIQUE(B2:B6)", 1004.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 2, 7), "Điện tử");
    assert_eq!(eng.get_cell_display(0, 3, 7), "Gia dụng");

    // 5. LET + LAMBDA
    eng.set_cell_input_native(
        0,
        0,
        8,
        "=LET(vat, LAMBDA(x, x * 1.1), vat(SUM(D2:D6)))",
        1005.0,
    )
    .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 8), "1100");

    // 6. GROUPBY (Category -> SUM of Revenue) at J2
    // In alphabetical order ('Đ' right after 'D'), as in Excel: Điện tử = 600, Gia dụng = 400, Total = 1000
    eng.set_cell_input_native(0, 1, 9, "=GROUPBY(B2:B6, D2:D6, SUM)", 1006.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 1, 9), "Điện tử");
    assert_eq!(eng.get_cell_display(0, 1, 10), "600");
    assert_eq!(eng.get_cell_display(0, 2, 9), "Gia dụng");
    assert_eq!(eng.get_cell_display(0, 2, 10), "400");

    // 7. PIVOTBY (Category × Region -> SUM of Revenue) at M2
    eng.set_cell_input_native(0, 1, 12, "=PIVOTBY(B2:B6, C2:C6, D2:D6, SUM)", 1007.0)
        .unwrap();
    // Header row M2..: Bắc / Nam; Row M3 = Điện tử (Bắc=400, Nam=200), Row M4 = Gia dụng (Bắc=150, Nam=250)
    assert_eq!(eng.get_cell_display(0, 1, 13), "Bắc");
    assert_eq!(eng.get_cell_display(0, 1, 14), "Nam");
    assert_eq!(eng.get_cell_display(0, 2, 12), "Điện tử");
    assert_eq!(eng.get_cell_display(0, 2, 13), "400");
    assert_eq!(eng.get_cell_display(0, 2, 14), "200");
    assert_eq!(eng.get_cell_display(0, 3, 12), "Gia dụng");
    assert_eq!(eng.get_cell_display(0, 3, 13), "150");
    assert_eq!(eng.get_cell_display(0, 3, 14), "250");

    // 8. REGEXTEST / REGEXEXTRACT / REGEXREPLACE
    eng.set_cell_input_native(0, 8, 0, "HD-2026-0089", 1008.0)
        .unwrap();
    eng.set_cell_input_native(0, 8, 1, "=REGEXTEST(A9, \"^HD-\\d{4}-\\d{4}$\")", 1009.0)
        .unwrap();
    eng.set_cell_input_native(0, 8, 2, "=REGEXEXTRACT(A9, \"\\d{4}$\")", 1010.0)
        .unwrap();
    eng.set_cell_input_native(0, 8, 3, "=REGEXREPLACE(A9, \"^HD-\", \"INV/\")", 1011.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 8, 1), "TRUE");
    assert_eq!(eng.get_cell_display(0, 8, 2), "0089");
    assert_eq!(eng.get_cell_display(0, 8, 3), "INV/2026-0089");

    // 9. #SPILL! obstruction when writing into ghost cell F4 (row 3, col 5) and recovery on clear
    eng.set_cell_input_native(0, 3, 5, "Vướng", 1012.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 2, 5), "#SPILL!");
    eng.set_cell_input_native(0, 3, 5, "", 1013.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 2, 5), "100");
    assert_eq!(eng.get_cell_display(0, 3, 5), "300");
}

#[test]
fn rsf1_zero_copy_viewport_and_dark_mode_wcag_ink_map() {
    let mut eng = WorkbookEngine::new("vi-VN");
    eng.set_cell_input_native(0, 0, 0, "Kế toán Đại Việt — ệộữẳ", 1000.0)
        .unwrap();
    eng.set_cell_input_native(0, 0, 1, "=SEQUENCE(3, 1, 10, 10)", 1001.0)
        .unwrap();

    // Light Mode frame
    let len_light = eng.render_viewport(0, 0.0, 0.0, 800.0, 400.0, 1.0);
    assert!(len_light > 32);
    assert!(!eng.render_buffer_ptr().is_null());

    let decoded_light = decode_rsf1_frame(&eng.render_buffer_slice()[..len_light]).unwrap();
    assert_eq!(decoded_light.header.magic, RSF1_MAGIC);
    assert!(!decoded_light.header.dark_mode());

    let cell_a1_light = decoded_light
        .cells
        .iter()
        .find(|c| c.text == "Kế toán Đại Việt — ệộữẳ")
        .expect("A1 Vietnamese text present in RSF1 frame");
    assert_eq!(cell_a1_light.cmd.fg_argb, ThemePalette::LIGHT.cell_text);

    // Spill ghost cell B2 ("20") carries spill_ghost flag and SpillBorder overlay
    let ghost_b2 = decoded_light
        .cells
        .iter()
        .find(|c| c.text == "20")
        .expect("B2 spill ghost present");
    assert!(ghost_b2.cmd.spill_ghost());
    assert!(
        decoded_light
            .overlays
            .iter()
            .any(|ov| ov.cmd.kind == OverlayKind::SpillBorder)
    );

    // Switch to Warm Stone Dark Mode -> fg_argb lifts to dark-mode WCAG 4.5:1 ink
    let dark = ThemePalette::DARK;
    eng.set_theme_tokens(true, dark.cell_back, dark.cell_text, dark.grid_line);
    let len_dark = eng.render_viewport(0, 0.0, 0.0, 800.0, 400.0, 1.0);
    let decoded_dark = decode_rsf1_frame(&eng.render_buffer_slice()[..len_dark]).unwrap();
    assert_ne!(
        decoded_dark.header.viewport_flags & VIEWPORT_FLAG_DARK_MODE,
        0
    );

    let cell_a1_dark = decoded_dark
        .cells
        .iter()
        .find(|c| c.text == "Kế toán Đại Việt — ệộữẳ")
        .expect("A1 present in Dark Mode RSF1 frame");
    assert_eq!(cell_a1_dark.cmd.fg_argb, ThemePalette::DARK.cell_text);
    assert_ne!(cell_a1_dark.cmd.fg_argb, cell_a1_light.cmd.fg_argb);
}

#[test]
fn xlsx_and_csv_roundtrip_preserve_unknown_parts_xlfn_xldapr_and_leading_zeros() {
    // Build a base workbook carrying Unknown Parts (chart + VBA binary)
    let mut base_wb = Workbook::new();
    base_wb.unknown_parts.raw_zip_entries.insert(
        "xl/charts/chart1.xml".to_string(),
        b"<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>"
            .to_vec()
            .into(),
    );
    base_wb.unknown_parts.raw_zip_entries.insert(
        "xl/vbaProject.bin".to_string(),
        vec![0xD0, 0xCF, 0x11, 0xE0, 0xDE, 0xAD, 0xBE, 0xEF].into(),
    );
    let seed_xlsx = write_xlsx_bytes(&base_wb, &EmptyFormulaSource).unwrap();

    let mut eng = WorkbookEngine::load_bytes_native(&seed_xlsx, true).unwrap();
    eng.set_cell_input_native(0, 0, 0, "0518431563", 1000.0).unwrap();
    eng.set_cell_input_native(0, 1, 0, "10", 1001.0).unwrap();
    eng.set_cell_input_native(0, 2, 0, "20", 1002.0).unwrap();
    eng.set_cell_input_native(0, 0, 1, "=LET(x, SUM(A2:A3), x * 3)", 1003.0)
        .unwrap();
    eng.set_cell_input_native(0, 0, 2, "=SEQUENCE(2, 1, 5, 5)", 1004.0)
        .unwrap();

    let saved_xlsx = eng.save_xlsx_native().unwrap();

    // Verify OPC archive preserves Unknown Parts + emits _xlfn./_xlpm. + xl/metadata.xml (XLDAPR)
    let archive = OpcArchive::read(&saved_xlsx).unwrap();
    assert_eq!(
        archive.get("xl/vbaProject.bin").unwrap(),
        &[0xD0, 0xCF, 0x11, 0xE0, 0xDE, 0xAD, 0xBE, 0xEF]
    );
    assert!(archive.get("xl/charts/chart1.xml").is_some());
    let meta_xml = std::str::from_utf8(archive.get("xl/metadata.xml").unwrap()).unwrap();
    assert!(meta_xml.contains("XLDAPR"));
    let sheet_xml =
        std::str::from_utf8(archive.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(sheet_xml.contains("_xlfn.LET"));
    assert!(sheet_xml.contains("_xlpm.x"));

    // Reload saved .xlsx and confirm values, clean formula strings (prefixes stripped), and spills
    let reloaded = WorkbookEngine::load_bytes_native(&saved_xlsx, true).unwrap();
    assert_eq!(reloaded.get_cell_display(0, 0, 0), "0518431563");
    assert_eq!(reloaded.get_cell_display(0, 0, 1), "90");
    assert_eq!(
        reloaded.get_cell_formula(0, 0, 1).as_deref(),
        Some("=LET(x;SUM(A2:A3);x*3)")
    );
    assert_eq!(reloaded.get_cell_display(0, 0, 2), "5");
    assert_eq!(reloaded.get_cell_display(0, 1, 2), "10");

    // Also verify load_bytes(..., false) preserves cached values and subsequently recalculates cleanly without false #SPILL!
    let mut cached_loaded = WorkbookEngine::load_bytes_native(&saved_xlsx, false).unwrap();
    assert_eq!(cached_loaded.get_cell_display(0, 0, 2), "5");
    assert_eq!(cached_loaded.get_cell_display(0, 1, 2), "10");
    cached_loaded
        .set_cell_input_native(0, 1, 0, "100", 2000.0)
        .unwrap();
    assert_eq!(cached_loaded.get_cell_display(0, 0, 1), "360");
    assert_eq!(cached_loaded.get_cell_display(0, 0, 2), "5");
    assert_eq!(cached_loaded.get_cell_display(0, 1, 2), "10");

    // CSV export with UTF-8 BOM + round-trip reload
    let csv_bom = reloaded.save_csv(0, b',', true);
    assert!(csv_bom.starts_with(&[0xEF, 0xBB, 0xBF]));
    let from_csv = WorkbookEngine::load_bytes_native(&csv_bom, false).unwrap();
    assert_eq!(from_csv.get_cell_display(0, 0, 0), "0518431563");
    assert_eq!(from_csv.get_cell_display(0, 0, 1), "90");
}

#[test]
fn undo_redo_batch_tsv_and_row_col_insert_delete_shift_formulas() {
    let mut eng = WorkbookEngine::new("vi-VN");
    assert!(!eng.undo(1000.0));
    assert!(!eng.redo(1000.0));

    // Batch TSV paste = 1 single Undo transaction
    eng.apply_batch_tsv_native(0, 0, 0, "10\r\n20\r\n30\r\n", 1001.0)
        .unwrap();
    eng.set_cell_input_native(0, 3, 0, "=SUM(A1:A3)", 1002.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 3, 0), "60");

    // Insert 2 rows at row 1 -> formula shifts to A5 =SUM(A1:A5)
    eng.insert_rows(0, 1, 2, 1003.0);
    assert_eq!(eng.get_cell_display(0, 5, 0), "60");
    assert_eq!(
        eng.get_cell_formula(0, 5, 0).as_deref(),
        Some("=SUM(A1:A5)")
    );
    eng.set_cell_input_native(0, 1, 0, "5", 1004.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 5, 0), "65");

    // Delete row 1 -> back to 60 and =SUM(A1:A4)
    eng.delete_rows(0, 1, 1, 1005.0);
    assert_eq!(eng.get_cell_display(0, 4, 0), "60");
    assert_eq!(
        eng.get_cell_formula(0, 4, 0).as_deref(),
        Some("=SUM(A1:A4)")
    );

    // Overwrite formula cell with constant, then Undo restores formula & DAG value!
    eng.set_cell_input_native(0, 4, 0, "999", 1006.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 0), "999");
    assert_eq!(eng.get_cell_formula(0, 4, 0), None);

    assert!(eng.undo(1007.0));
    assert_eq!(eng.get_cell_display(0, 4, 0), "60");
    assert_eq!(
        eng.get_cell_formula(0, 4, 0).as_deref(),
        Some("=SUM(A1:A4)")
    );

    assert!(eng.redo(1008.0));
    assert_eq!(eng.get_cell_display(0, 4, 0), "999");
}

#[cfg(feature = "collab")]
#[test]
fn two_engine_crdt_delta_convergence_and_per_peer_undo() {
    let mut peer_a = WorkbookEngine::new("vi-VN");
    let mut peer_b = WorkbookEngine::new("vi-VN");
    assert_ne!(peer_a.collab_peer_id(), peer_b.collab_peer_id());

    // Concurrent edits on separate cells + formula depending on peer_b's cell
    peer_a
        .set_cell_input_native(0, 0, 0, "150", 2000.0)
        .unwrap();
    peer_a
        .set_cell_input_native(0, 2, 0, "=A1 + A2", 2001.0)
        .unwrap();

    peer_b
        .set_cell_input_native(0, 1, 0, "250", 2002.0)
        .unwrap();

    let sv_a = peer_a.collab_state_vector();
    let sv_b = peer_b.collab_state_vector();
    let delta_from_a = peer_a.collab_export_delta_native(&sv_b).unwrap();
    let delta_from_b = peer_b.collab_export_delta_native(&sv_a).unwrap();

    let applied_on_b = peer_b
        .collab_import_delta_native(&delta_from_a, 2003.0)
        .unwrap();
    let applied_on_a = peer_a
        .collab_import_delta_native(&delta_from_b, 2003.0)
        .unwrap();
    assert!(applied_on_a > 0);
    assert!(applied_on_b > 0);

    // Idempotent duplicate replay returns 0
    assert_eq!(
        peer_b
            .collab_import_delta_native(&delta_from_a, 2004.0)
            .unwrap(),
        0
    );

    // Both replicas converged to A1=150, A2=250, A3=400
    assert_eq!(peer_a.get_cell_display(0, 2, 0), "400");
    assert_eq!(peer_b.get_cell_display(0, 2, 0), "400");
    assert_eq!(
        peer_b.get_cell_formula(0, 2, 0).as_deref(),
        Some("=A1+A2")
    );

    // Peer B overwrites A1 (originally edited by Peer A) at t=2010; Peer A's local Undo MUST NOT
    // clobber Peer B's newer write on A1!
    peer_b
        .set_cell_input_native(0, 0, 0, "500", 2010.0)
        .unwrap();
    let delta_b2 = peer_b
        .collab_export_delta_native(&peer_a.collab_state_vector())
        .unwrap();
    peer_a.collab_import_delta_native(&delta_b2, 2011.0).unwrap();
    assert_eq!(peer_a.get_cell_display(0, 0, 0), "500");
    assert_eq!(peer_a.get_cell_display(0, 2, 0), "750");

    // First undo on Peer A undoes A3 (=A1+A2 -> empty)
    assert!(peer_a.undo(2012.0));
    assert_eq!(peer_a.get_cell_display(0, 2, 0), "");
    // Second undo on Peer A attempts to undo A1=150, which is safely skipped because Peer B owns A1=500!
    let _ = peer_a.undo(2013.0);
    assert_eq!(peer_a.get_cell_display(0, 0, 0), "500");
}

#[test]
fn sheet_lifecycle_and_guard_errors() {
    // Reject empty bytes
    assert!(matches!(
        WorkbookEngine::load_bytes_native(&[], false),
        Err(WasmEngineError::EmptyInput)
    ));

    // Reject OLE2 .xls magic with LegacyXlsDetected so WasmBackendAdapter delegates to @rspreadsheet/wasm-xls
    let mut fake_ole2 = Vec::from(OLE2_MAGIC);
    fake_ole2.resize(512, 0);
    let err = WorkbookEngine::load_bytes_native(&fake_ole2, false).err().unwrap();
    assert_eq!(err, WasmEngineError::LegacyXlsDetected);
    assert!(err.to_string().contains("[WASM_LEGACY_XLS]"));

    let mut eng = WorkbookEngine::new("vi-VN");
    // Cannot delete the last visible sheet
    assert!(!eng.delete_sheet(0));

    let s2 = eng.add_sheet(Some("Báo cáo Quý 4".to_string()));
    assert_eq!(s2, 1);
    assert_eq!(eng.sheet_names(), vec!["Trang tính 1", "Báo cáo Quý 4"]);

    eng.rename_sheet_native(1, "Tổng kết 2026").unwrap();
    assert_eq!(eng.sheet_name(1).as_deref(), Some("Tổng kết 2026"));

    // Duplicate sheet name rejected
    assert!(eng.rename_sheet_native(1, "trang tính 1").is_err());

    assert!(eng.delete_sheet(1));
    assert_eq!(eng.sheet_count(), 1);

    // Out-of-bounds guards
    assert!(matches!(
        eng.set_cell_input_native(5, 0, 0, "1", 0.0),
        Err(WasmEngineError::SheetOutOfRange { .. })
    ));
    assert!(matches!(
        eng.set_cell_input_native(0, EXCEL_MAX_ROWS, 0, "1", 0.0),
        Err(WasmEngineError::CellOutOfBounds { .. })
    ));
    assert!(matches!(
        eng.set_cell_input_native(0, 0, EXCEL_MAX_COLS, "1", 0.0),
        Err(WasmEngineError::CellOutOfBounds { .. })
    ));
    assert!(matches!(
        eng.set_cell_input_native(0, 0, 0, "=SUM(((", 0.0),
        Err(WasmEngineError::FormulaParse(_))
    ));
}

#[test]
fn adversarial_edge_cases_cols_cross_sheet_cycles_multiline_tsv_and_viewport() {
    let mut eng = WorkbookEngine::new("vi-VN");

    // 1. Multiline RFC-quoted TSV with embedded tabs, quotes, and Vietnamese text
    eng.apply_batch_tsv_native(
        0,
        0,
        0,
        "\"Dòng 1\nDòng \"\"2\"\"\tCó tab\"\t10\t20\t30\r\n",
        100.0,
    )
    .unwrap();
    assert_eq!(
        eng.get_cell_display(0, 0, 0),
        "Dòng 1\nDòng \"2\"\tCó tab"
    );

    // 2. Horizontal formula + insert_cols / delete_cols reference shifting
    eng.set_cell_input_native(0, 0, 4, "=SUM(B1:D1)", 101.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 4), "60");
    eng.insert_cols(0, 2, 2, 102.0);
    assert_eq!(eng.get_cell_display(0, 0, 6), "60");
    assert_eq!(
        eng.get_cell_formula(0, 0, 6).as_deref(),
        Some("=SUM(B1:F1)")
    );
    eng.delete_cols(0, 2, 1, 103.0);
    assert_eq!(eng.get_cell_display(0, 0, 5), "60");
    assert_eq!(
        eng.get_cell_formula(0, 0, 5).as_deref(),
        Some("=SUM(B1:E1)")
    );

    // 3. Cross-sheet formula, rename sheet updates reference, delete sheet -> #REF!
    let s1 = eng.add_sheet(Some("Chi phí".to_string()));
    assert_eq!(s1, 1);
    eng.set_cell_input_native(1, 0, 0, "450", 104.0).unwrap();
    eng.set_cell_input_native(0, 2, 0, "='Chi phí'!A1 * 2", 105.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 2, 0), "900");
    eng.rename_sheet_native(1, "Chi phí Q4").unwrap();
    assert_eq!(
        eng.get_cell_formula(0, 2, 0).as_deref(),
        Some("='Chi phí Q4'!A1*2")
    );
    assert!(eng.delete_sheet(1));
    assert_eq!(eng.get_cell_display(0, 2, 0), "#REF!");

    // 4. Circular reference #CALC! and clean recovery
    eng.set_cell_input_native(0, 10, 0, "=B11 + 1", 106.0)
        .unwrap();
    eng.set_cell_input_native(0, 10, 1, "=A11 + 1", 107.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 10, 0), "#CALC!");
    assert_eq!(eng.get_cell_display(0, 10, 1), "#CALC!");
    eng.set_cell_input_native(0, 10, 1, "41", 108.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 10, 0), "42");

    // 5. Deleting all materialized rows preserves minimum viewport grid and undoes in 1 step
    eng.delete_rows(0, 0, 200, 109.0);
    let len_after_wipe = eng.render_viewport(0, 0.0, 0.0, 640.0, 360.0, 1.0);
    let decoded = decode_rsf1_frame(&eng.render_buffer_slice()[..len_after_wipe]).unwrap();
    assert!(!decoded.cells.is_empty());
    assert!(eng.undo(110.0));
    assert_eq!(eng.get_cell_display(0, 10, 0), "42");

    // 6. Adversarial viewport inputs (NaN, negative, invalid sheet) never panic
    for &(sh, sx, sy, vw, vh, dpr) in &[
        (0u16, f64::NAN, -50.0, 0.0f32, 0.0f32, f32::NAN),
        (0u16, 1.0e9, 1.0e9, -100.0, -100.0, 0.0),
        (99u16, 0.0, 0.0, 800.0, 600.0, 2.0),
    ] {
        let n = eng.render_viewport(sh, sx, sy, vw, vh, dpr);
        assert!(n >= 32);
        let frame = decode_rsf1_frame(&eng.render_buffer_slice()[..n]).unwrap();
        assert_eq!(frame.header.magic, RSF1_MAGIC);
    }
}

#[cfg(feature = "collab")]
#[test]
fn l1_crdt_formula_plus_concurrent_and_sequential_insert_delete_rows_converge() {
    // (1) Concurrent: Peer1 & Peer2 both start with A2..A5 = 10, 20, 30, 40.
    // Peer1 sets B1 = "=SUM(A2:A5)" + A2 = 100; concurrently Peer2 calls insert_rows(0, 2, 2) + A3(new) = 7.
    let mut peer1 = WorkbookEngine::new("vi-VN");
    let mut peer2 = WorkbookEngine::new("vi-VN");

    peer1
        .apply_batch_tsv_native(0, 1, 0, "10\r\n20\r\n30\r\n40\r\n", 1000.0)
        .unwrap();
    let init_delta = peer1
        .collab_export_delta_native(&peer2.collab_state_vector())
        .unwrap();
    peer2.collab_import_delta_native(&init_delta, 1001.0).unwrap();

    // Concurrent divergent edits
    peer1
        .set_cell_input_native(0, 0, 1, "=SUM(A2:A5)", 2000.0)
        .unwrap();
    peer1
        .set_cell_input_native(0, 1, 0, "100", 2001.0)
        .unwrap();

    peer2.insert_rows(0, 2, 2, 2002.0);
    peer2
        .set_cell_input_native(0, 2, 0, "7", 2003.0)
        .unwrap();

    let sv1 = peer1.collab_state_vector();
    let sv2 = peer2.collab_state_vector();
    let d1_to_2 = peer1.collab_export_delta_native(&sv2).unwrap();
    let d2_to_1 = peer2.collab_export_delta_native(&sv1).unwrap();

    peer2.collab_import_delta_native(&d1_to_2, 2010.0).unwrap();
    peer1.collab_import_delta_native(&d2_to_1, 2010.0).unwrap();

    assert_eq!(
        peer1.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A2:A7)")
    );
    assert_eq!(
        peer2.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A2:A7)")
    );
    assert_eq!(peer1.get_cell_display(0, 0, 1), "197");
    assert_eq!(peer2.get_cell_display(0, 0, 1), "197");

    // Verify save_xlsx exports clean OpenXML A1 formula (never internal CRDT prefix)
    let saved = peer1.save_xlsx_native().unwrap();
    let archive = OpcArchive::read(&saved).unwrap();
    let sheet_xml =
        std::str::from_utf8(archive.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(sheet_xml.contains("SUM(A2:A7)"));
    assert!(!sheet_xml.contains("RSF1:"));

    // (2) Sequential on PeerA then 1 single delta packet to PeerB:
    // A2..A5 = 10..40 -> PeerA sets B1 = "=SUM(A2:A5)" -> insert_rows(0, 2, 1) -> A3(new) = 5 -> sync to PeerB
    let mut peer_a = WorkbookEngine::new("vi-VN");
    let mut peer_b = WorkbookEngine::new("vi-VN");

    peer_a
        .apply_batch_tsv_native(0, 1, 0, "10\r\n20\r\n30\r\n40\r\n", 3000.0)
        .unwrap();
    let base_delta = peer_a
        .collab_export_delta_native(&peer_b.collab_state_vector())
        .unwrap();
    peer_b.collab_import_delta_native(&base_delta, 3001.0).unwrap();

    let sv_b_before = peer_b.collab_state_vector();
    peer_a
        .set_cell_input_native(0, 0, 1, "=SUM(A2:A5)", 3010.0)
        .unwrap();
    peer_a.insert_rows(0, 2, 1, 3011.0);
    peer_a
        .set_cell_input_native(0, 2, 0, "5", 3012.0)
        .unwrap();
    assert_eq!(
        peer_a.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A2:A6)")
    );
    assert_eq!(peer_a.get_cell_display(0, 0, 1), "105");

    let one_packet = peer_a.collab_export_delta_native(&sv_b_before).unwrap();
    peer_b
        .collab_import_delta_native(&one_packet, 3020.0)
        .unwrap();
    assert_eq!(
        peer_b.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A2:A6)")
    );
    assert_eq!(peer_b.get_cell_display(0, 0, 1), "105");

    // (3) Concurrent formula on PeerA + boundary delete_rows(0, 5, 1) on PeerB + undo sync
    let sv_a3 = peer_a.collab_state_vector();
    let sv_b3 = peer_b.collab_state_vector();
    peer_a
        .set_cell_input_native(0, 0, 2, "=SUM(A2:A6)", 3030.0)
        .unwrap();
    peer_b.delete_rows(0, 5, 1, 3031.0); // deletes A6 (40)

    let da = peer_a.collab_export_delta_native(&sv_b3).unwrap();
    let db = peer_b.collab_export_delta_native(&sv_a3).unwrap();
    peer_b.collab_import_delta_native(&da, 3032.0).unwrap();
    peer_a.collab_import_delta_native(&db, 3032.0).unwrap();

    assert_eq!(
        peer_a.get_cell_formula(0, 0, 2).as_deref(),
        Some("=SUM(A2:A5)")
    );
    assert_eq!(
        peer_b.get_cell_formula(0, 0, 2).as_deref(),
        Some("=SUM(A2:A5)")
    );
    assert_eq!(peer_a.get_cell_display(0, 0, 2), "65");
    assert_eq!(peer_b.get_cell_display(0, 0, 2), "65");

    // (4) Cross-compatibility fallback: external CRDT peer sending plain A1 formula (no internal prefix)
    let mut ext_wb = Workbook::empty();
    let ext_sheet = rspreadsheet_model::SheetStore::with_dimensions(
        rspreadsheet_model::SheetId(0),
        "Trang tính 1",
        100,
        26,
    );
    let (r_b1, c_b1) = ext_sheet.cell_ids_at(0, 3).unwrap();
    let _ = ext_wb.push_sheet(ext_sheet);
    let mut ext_rep = rspreadsheet_collab::CollabReplica::new(777);
    ext_rep.bootstrap_from_workbook(&ext_wb, 0);
    let sv_before_plain = ext_rep.encode_state_vector();
    ext_rep
        .try_apply_local_mutation(
            &mut ext_wb,
            rspreadsheet_collab::LocalMutation::SetCell {
                sheet: rspreadsheet_model::SheetId(0),
                row: r_b1,
                col: c_b1,
                value: rspreadsheet_collab::CrdtValue::Empty,
                formula: Some("=SUM(A2:A5)".to_string()),
            },
            4000,
        )
        .unwrap();
    let plain_a1_delta = ext_rep.export_delta_since(&sv_before_plain).unwrap();
    peer_a
        .collab_import_delta_native(&plain_a1_delta, 4001.0)
        .unwrap();
    assert_eq!(
        peer_a.get_cell_formula(0, 0, 3).as_deref(),
        Some("=SUM(A2:A5)")
    );
    assert_eq!(peer_a.get_cell_display(0, 0, 3), "65");
}

#[test]
fn l2_delete_rows_and_cols_then_undo_redo_restore_shrunk_and_ref_formulas() {
    // Case 1 & 2: Vertical range A2:A5 = 10, 20, 30, 40; B1 = "=SUM(A2:A5)" (100)
    let mut eng = WorkbookEngine::new("vi-VN");
    eng.apply_batch_tsv_native(0, 1, 0, "10\r\n20\r\n30\r\n40\r\n", 1000.0)
        .unwrap();
    eng.set_cell_input_native(0, 0, 1, "=SUM(A2:A5)", 1001.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 1), "100");

    // (1) Delete boundary row A5 -> shrinks to =SUM(A2:A4) = 60 -> undo() restores =SUM(A2:A5) = 100
    eng.delete_rows(0, 4, 1, 1002.0);
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A2:A4)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "60");

    assert!(eng.undo(1003.0));
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A2:A5)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "100");

    assert!(eng.redo(1004.0));
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A2:A4)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "60");

    assert!(eng.undo(1005.0));
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A2:A5)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "100");

    // (2) Delete entire span A2:A5 -> =SUM(#REF!) = #REF! -> undo() restores =SUM(A2:A5) = 100
    eng.delete_rows(0, 1, 4, 1006.0);
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(#REF!)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");

    assert!(eng.undo(1007.0));
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A2:A5)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "100");

    assert!(eng.redo(1008.0));
    assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");
    assert!(eng.undo(1009.0));
    assert_eq!(eng.get_cell_display(0, 0, 1), "100");

    // (3) Horizontal range B1:E1 = 10, 20, 30, 40; A2 = "=SUM(B1:E1)" (100) -> delete_cols(0, 4, 1) -> undo()
    let mut eng_cols = WorkbookEngine::new("vi-VN");
    eng_cols
        .apply_batch_tsv_native(0, 0, 1, "10\t20\t30\t40\r\n", 2000.0)
        .unwrap();
    eng_cols
        .set_cell_input_native(0, 1, 0, "=SUM(B1:E1)", 2001.0)
        .unwrap();
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "100");

    eng_cols.delete_cols(0, 4, 1, 2002.0);
    assert_eq!(
        eng_cols.get_cell_formula(0, 1, 0).as_deref(),
        Some("=SUM(B1:D1)")
    );
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "60");

    assert!(eng_cols.undo(2003.0));
    assert_eq!(
        eng_cols.get_cell_formula(0, 1, 0).as_deref(),
        Some("=SUM(B1:E1)")
    );
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "100");

    // Delete all columns B1:E1 -> #REF! -> undo() restores =SUM(B1:E1) = 100
    eng_cols.delete_cols(0, 1, 4, 2004.0);
    assert_eq!(
        eng_cols.get_cell_formula(0, 1, 0).as_deref(),
        Some("=SUM(#REF!)")
    );
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "#REF!");

    assert!(eng_cols.undo(2005.0));
    assert_eq!(
        eng_cols.get_cell_formula(0, 1, 0).as_deref(),
        Some("=SUM(B1:E1)")
    );
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "100");
}

#[test]
fn l3_dynamic_array_spill_survives_unrelated_edit_undo_redo_without_false_spill() {
    let mut eng = WorkbookEngine::new("vi-VN");
    eng.set_cell_input_native(0, 0, 1, "=SEQUENCE(3, 1, 10, 10)", 1000.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 1), "10");
    assert_eq!(eng.get_cell_display(0, 1, 1), "20");
    assert_eq!(eng.get_cell_display(0, 2, 1), "30");

    // Edit unrelated cell A1 = "99", then undo() & redo(): B1..B3 must stay 10, 20, 30 (never #SPILL!)
    eng.set_cell_input_native(0, 0, 0, "99", 1001.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 0), "99");
    assert_eq!(eng.get_cell_display(0, 0, 1), "10");

    assert!(eng.undo(1002.0));
    assert_eq!(eng.get_cell_display(0, 0, 0), "");
    assert_eq!(eng.get_cell_display(0, 0, 1), "10");
    assert_eq!(eng.get_cell_display(0, 1, 1), "20");
    assert_eq!(eng.get_cell_display(0, 2, 1), "30");

    assert!(eng.redo(1003.0));
    assert_eq!(eng.get_cell_display(0, 0, 0), "99");
    assert_eq!(eng.get_cell_display(0, 0, 1), "10");
    assert_eq!(eng.get_cell_display(0, 1, 1), "20");
    assert_eq!(eng.get_cell_display(0, 2, 1), "30");
}

#[test]
fn formula_codec_roundtrips_complex_excel365_asts_and_rejects_corrupted_inputs() {
    use rspreadsheet_calc::parse_formula;
    use rspreadsheet_model::{SheetId, SheetStore};
    use rspreadsheet_wasm::formula_codec::{
        decode_anchored_formula, detach_ast_strings, encode_anchored_formula,
        is_encoded_crdt_formula,
    };

    let mut wb = Workbook::empty();
    let s0 = SheetStore::with_dimensions(SheetId(0), "Trang 1", 20, 10);
    let s1 = SheetStore::with_dimensions(SheetId(1), "Kho hàng", 20, 10);
    let _ = wb.push_sheet(s0);
    let _ = wb.push_sheet(s1);

    let formulas = [
        "=SUM(A2:A15)",
        "=LET(thue, LAMBDA(x, x * 1.08), thue('Kho hàng'!$B$2:$D$100))",
        "=IF(A1<>0, {1, 2.5; \"Báo \"\"cáo\"\"\", TRUE; #N/A, FALSE}, B2#)",
        "=(A1:B2, C3:D4) + SUM(D:D) + SUM(5:5) + @A1:A10 + 50%",
        "='Chưa tạo'!Z500 + #REF!",
    ];

    for src in formulas {
        let ast = parse_formula(&wb, SheetId(0), src).unwrap();
        let detached = detach_ast_strings(&wb, &ast);
        let encoded = encode_anchored_formula(&wb, &detached);
        assert!(is_encoded_crdt_formula(&encoded));
        let decoded = decode_anchored_formula(&encoded).unwrap();
        assert_eq!(decoded, detached, "AST mismatch for {src}");
    }

    // Corrupted / adversarial payloads return None without panicking
    assert!(decode_anchored_formula("=SUM(A1:A5)").is_none());
    assert!(decode_anchored_formula("\x1fRSF1:").is_none());
    assert!(decode_anchored_formula("\x1fRSF1:F3:SUM99999999;").is_none());
    assert!(decode_anchored_formula("\x1fRSF1:A99999,99999;").is_none());
    assert!(decode_anchored_formula("\x1fRSF1:S999:abc").is_none());
}

#[test]
fn r2_l1_adversarial_crdt_formula_payloads_never_amplify_memory_or_trap() {
    use rspreadsheet_wasm::formula_codec::decode_anchored_formula;

    // 1. Zero-dimension array literals (`isize::MAX` & multi-GiB Vec::with_capacity vectors)
    let p_400m = "\x1fRSF1:A400000000,0;";
    let p_150m = "\x1fRSF1:A150000000,0;";
    let p_zero_rows = "\x1fRSF1:A0,400000000;";
    let p_zero_both = "\x1fRSF1:A0,0;";
    let p_overflow = "\x1fRSF1:A18446744073709551615,2;";

    // 2. Oversized non-zero array exceeding unified budget
    let mut p_huge_array = String::from("\x1fRSF1:A65536,1;");
    p_huge_array.push_str(&"E".repeat(65_536));

    // 3. Quadratic O(K * arity) task stack amplification via Named (`b'F'`) and Callee (`b'L'`)
    let mut p_quad_named = String::from("\x1fRSF1:");
    for _ in 0..4_000 {
        p_quad_named.push_str("F1:X20000;");
    }
    p_quad_named.push_str(&"E".repeat(20_000));

    let mut p_quad_callee = String::from("\x1fRSF1:");
    for _ in 0..4_000 {
        p_quad_callee.push_str("L20000;");
    }
    p_quad_callee.push_str(&"E".repeat(20_001));

    // 4. Deep unary / binary chains & oversized payload (> 1 MiB) & string budget exhaustion
    let mut p_deep_unary = String::from("\x1fRSF1:");
    p_deep_unary.push_str(&"U+".repeat(70_000));
    p_deep_unary.push('E');

    let mut p_deep_binary = String::from("\x1fRSF1:");
    p_deep_binary.push_str(&"K+".repeat(35_000));
    p_deep_binary.push_str(&"E".repeat(35_001));

    let mut p_oversized_formula = String::from("\x1fRSF1:S1050000:");
    p_oversized_formula.push_str(&"a".repeat(1_050_000));

    for malicious in [
        p_400m,
        p_150m,
        p_zero_rows,
        p_zero_both,
        p_overflow,
        p_huge_array.as_str(),
        p_quad_named.as_str(),
        p_quad_callee.as_str(),
        p_deep_unary.as_str(),
        p_deep_binary.as_str(),
        p_oversized_formula.as_str(),
    ] {
        assert!(
            decode_anchored_formula(malicious).is_none(),
            "Malicious payload (len={}) must be rejected cleanly",
            malicious.len()
        );
    }

    // End-to-end verification via `collab_import_delta_native` with crafted RSOP v1 packets
    #[cfg(feature = "collab")]
    {
        use rspreadsheet_collab::{
            CellContent, CrdtOp, CrdtValue, Hlc, OpId, OpPayload, encode_rsop_delta,
        };
        use rspreadsheet_model::{CellCoord, ColId, RowId, SheetId};

        let mut victim = WorkbookEngine::new("vi-VN");
        victim
            .set_cell_input_native(0, 0, 1, "=10+20", 100.0)
            .unwrap();
        assert_eq!(victim.get_cell_display(0, 0, 1), "30");

        let target_coord = CellCoord::new(SheetId(0), RowId::new(0, 1), ColId::new(0, 1));

        let payloads = [
            p_400m,
            p_150m,
            p_zero_rows,
            p_huge_array.as_str(),
            p_quad_named.as_str(),
            p_quad_callee.as_str(),
            p_deep_unary.as_str(),
        ];

        for (i, payload) in payloads.iter().enumerate() {
            let seq = (i as u64) + 1;
            let op = CrdtOp {
                id: OpId::new(9001, seq),
                hlc: Hlc::new(5000 + seq, 0, 9001),
                payload: OpPayload::SetCellContent {
                    coord: target_coord,
                    content: CellContent {
                        value: CrdtValue::Empty,
                        formula: Some((*payload).to_string()),
                        is_cse_array: false,
                    },
                },
            };
            let delta = encode_rsop_delta(&[op]);
            let applied = victim
                .collab_import_delta_native(&delta, (5000 + seq) as f64)
                .unwrap();
            assert_eq!(applied, 1);
            assert_eq!(victim.get_cell_formula(0, 0, 0), None);
        }

        // Engine remains 100% operational after rejecting all malicious CRDT payloads
        assert_eq!(victim.get_cell_display(0, 0, 1), "30");
        victim
            .set_cell_input_native(0, 0, 0, "=B1 * 3", 6000.0)
            .unwrap();
        assert_eq!(victim.get_cell_display(0, 0, 0), "90");
    }
}

#[test]
fn r2_l2_pending_tail_rows_and_cols_upgrade_to_live_for_delete_and_undo() {
    // 1. Exact reproduction from #195:
    // WorkbookEngine::new("vi-VN") (100 initial rows 0..99) -> B1 = "=SUM(A120:A125)" FIRST ->
    // then fill A120..A125 = 10..60 (sum = 210) and A126 = 999.
    let mut eng = WorkbookEngine::new("vi-VN");
    eng.set_cell_input_native(0, 0, 1, "=SUM(A120:A125)", 1000.0)
        .unwrap();
    eng.apply_batch_tsv_native(0, 119, 0, "10\r\n20\r\n30\r\n40\r\n50\r\n60\r\n999\r\n", 1001.0)
        .unwrap();
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A120:A125)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "210");

    // (a) Delete boundary row 124 (A125 = 60) -> shrinks to =SUM(A120:A124) => 150 (never swallows A126=999!)
    eng.delete_rows(0, 124, 1, 1002.0);
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A120:A124)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "150");

    // undo() -> restores =SUM(A120:A125) => 210; redo() => 150; undo() => 210
    assert!(eng.undo(1003.0));
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A120:A125)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "210");
    assert!(eng.redo(1004.0));
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A120:A124)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "150");
    assert!(eng.undo(1005.0));
    assert_eq!(eng.get_cell_display(0, 0, 1), "210");

    // (b) Delete entire referenced span rows 119..125 (6 rows A120:A125) -> =SUM(#REF!) => #REF!
    eng.delete_rows(0, 119, 6, 1006.0);
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(#REF!)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");

    // undo() -> restores =SUM(A120:A125) => 210
    assert!(eng.undo(1007.0));
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A120:A125)")
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "210");

    // 2. Column tail case (`>= 26` initial columns):
    // Set A2 = "=SUM(AD1:AG1)" (cols 29..=32) BEFORE filling AD1..AG1 = 10..40 (100) & AH1 = 999 (col 33).
    let mut eng_cols = WorkbookEngine::new("vi-VN");
    eng_cols
        .set_cell_input_native(0, 1, 0, "=SUM(AD1:AG1)", 2000.0)
        .unwrap();
    eng_cols
        .apply_batch_tsv_native(0, 0, 29, "10\t20\t30\t40\t999\r\n", 2001.0)
        .unwrap();
    assert_eq!(
        eng_cols.get_cell_formula(0, 1, 0).as_deref(),
        Some("=SUM(AD1:AG1)")
    );
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "100");

    // Delete boundary col 32 (AG) -> shrinks to =SUM(AD1:AF1) => 60 (does not swallow AH1 = 999!)
    eng_cols.delete_cols(0, 32, 1, 2002.0);
    assert_eq!(
        eng_cols.get_cell_formula(0, 1, 0).as_deref(),
        Some("=SUM(AD1:AF1)")
    );
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "60");

    assert!(eng_cols.undo(2003.0));
    assert_eq!(
        eng_cols.get_cell_formula(0, 1, 0).as_deref(),
        Some("=SUM(AD1:AG1)")
    );
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "100");

    // Delete all 4 cols 29..33 (AD..AG) -> =SUM(#REF!) => #REF! -> undo() restores =SUM(AD1:AG1) => 100
    eng_cols.delete_cols(0, 29, 4, 2004.0);
    assert_eq!(
        eng_cols.get_cell_formula(0, 1, 0).as_deref(),
        Some("=SUM(#REF!)")
    );
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "#REF!");

    assert!(eng_cols.undo(2005.0));
    assert_eq!(
        eng_cols.get_cell_formula(0, 1, 0).as_deref(),
        Some("=SUM(AD1:AG1)")
    );
    assert_eq!(eng_cols.get_cell_display(0, 1, 0), "100");

    // 3. Far-tail (> MAX_EAGER_FORMULA_TAIL_ROWS = 2,048) lazy PendingTail upgrade once grid expands + overwrite + 2-step undo
    let mut eng_far = WorkbookEngine::new("vi-VN");
    eng_far
        .set_cell_input_native(0, 0, 1, "=SUM(A3000:A3002)", 3000.0)
        .unwrap();
    eng_far
        .apply_batch_tsv_native(0, 2_999, 0, "100\r\n200\r\n300\r\n999\r\n", 3001.0)
        .unwrap();
    assert_eq!(eng_far.get_cell_display(0, 0, 1), "600");

    eng_far.delete_rows(0, 3_001, 1, 3002.0);
    assert_eq!(
        eng_far.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A3000:A3001)")
    );
    assert_eq!(eng_far.get_cell_display(0, 0, 1), "300");

    // Overwrite B1 with "777", undo overwrite -> =SUM(A3000:A3001) (300), undo delete -> =SUM(A3000:A3002) (600)
    eng_far
        .set_cell_input_native(0, 0, 1, "777", 3003.0)
        .unwrap();
    assert_eq!(eng_far.get_cell_display(0, 0, 1), "777");
    assert!(eng_far.undo(3004.0));
    assert_eq!(
        eng_far.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A3000:A3001)")
    );
    assert_eq!(eng_far.get_cell_display(0, 0, 1), "300");
    assert!(eng_far.undo(3005.0));
    assert_eq!(
        eng_far.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A3000:A3002)")
    );
    assert_eq!(eng_far.get_cell_display(0, 0, 1), "600");

    // 4. Forward-referenced sheet `=SUM(Kho!A120:A125)` BEFORE `add_sheet("Kho")` + fill + delete_rows + undo
    let mut eng_fwd = WorkbookEngine::new("vi-VN");
    eng_fwd
        .set_cell_input_native(0, 0, 1, "=SUM(Kho!A120:A125)", 4000.0)
        .unwrap();
    assert_eq!(eng_fwd.get_cell_display(0, 0, 1), "#REF!");
    let kho_idx = eng_fwd.add_sheet(Some("Kho".to_string()));
    assert_eq!(kho_idx, 1);
    eng_fwd
        .apply_batch_tsv_native(1, 119, 0, "10\r\n20\r\n30\r\n40\r\n50\r\n60\r\n999\r\n", 4001.0)
        .unwrap();
    assert_eq!(
        eng_fwd.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(Kho!A120:A125)")
    );
    assert_eq!(eng_fwd.get_cell_display(0, 0, 1), "210");
    eng_fwd.delete_rows(1, 124, 1, 4002.0);
    assert_eq!(
        eng_fwd.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(Kho!A120:A124)")
    );
    assert_eq!(eng_fwd.get_cell_display(0, 0, 1), "150");
    assert!(eng_fwd.undo(4003.0));
    assert_eq!(
        eng_fwd.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(Kho!A120:A125)")
    );
    assert_eq!(eng_fwd.get_cell_display(0, 0, 1), "210");

    // 5. `load_bytes_native(..., false)` (recalculate=false) with tail formula + subsequent delete_rows + undo
    let mut eng_src = WorkbookEngine::new("vi-VN");
    eng_src
        .set_cell_input_native(0, 0, 1, "=SUM(A120:A125)", 5000.0)
        .unwrap();
    let saved_bytes = eng_src.save_xlsx_native().unwrap();
    let mut eng_loaded = WorkbookEngine::load_bytes_native(&saved_bytes, false).unwrap();
    eng_loaded
        .apply_batch_tsv_native(0, 119, 0, "10\r\n20\r\n30\r\n40\r\n50\r\n60\r\n999\r\n", 5001.0)
        .unwrap();
    assert_eq!(eng_loaded.get_cell_display(0, 0, 1), "210");
    eng_loaded.delete_rows(0, 124, 1, 5002.0);
    assert_eq!(
        eng_loaded.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A120:A124)")
    );
    assert_eq!(eng_loaded.get_cell_display(0, 0, 1), "150");
    assert!(eng_loaded.undo(5003.0));
    assert_eq!(
        eng_loaded.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A120:A125)")
    );
    assert_eq!(eng_loaded.get_cell_display(0, 0, 1), "210");
}

#[cfg(feature = "collab")]
#[test]
fn r2_l2_two_peer_crdt_tail_rows_and_cols_converge_across_inserts_deletes_and_undo() {
    let mut peer1 = WorkbookEngine::new("vi-VN");
    let mut peer2 = WorkbookEngine::new("vi-VN");

    // Peer 1 sets formula referencing unmaterialized rows >= 100 FIRST;
    // Concurrently Peer 2 populates rows 119..=125 AND sets another tail formula + mid-grid insert!
    peer1
        .set_cell_input_native(0, 0, 1, "=SUM(A120:A125)", 1000.0)
        .unwrap();
    peer1
        .set_cell_input_native(0, 0, 2, "=SUM(AD1:AG1)", 1001.0)
        .unwrap();

    peer2
        .apply_batch_tsv_native(0, 119, 0, "10\r\n20\r\n30\r\n40\r\n50\r\n60\r\n999\r\n", 1002.0)
        .unwrap();
    peer2
        .apply_batch_tsv_native(0, 0, 29, "10\t20\t30\t40\t999\r\n", 1003.0)
        .unwrap();
    peer2.insert_rows(0, 2, 2, 1004.0); // shifts A120:A125 -> A122:A127!

    let sv1 = peer1.collab_state_vector();
    let sv2 = peer2.collab_state_vector();
    let d12 = peer1.collab_export_delta_native(&sv2).unwrap();
    let d21 = peer2.collab_export_delta_native(&sv1).unwrap();

    peer2.collab_import_delta_native(&d12, 1010.0).unwrap();
    peer1.collab_import_delta_native(&d21, 1010.0).unwrap();

    assert_eq!(
        peer1.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A122:A127)")
    );
    assert_eq!(
        peer2.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A122:A127)")
    );
    assert_eq!(peer1.get_cell_display(0, 0, 1), "210");
    assert_eq!(peer2.get_cell_display(0, 0, 1), "210");
    assert_eq!(peer1.get_cell_display(0, 0, 2), "100");
    assert_eq!(peer2.get_cell_display(0, 0, 2), "100");

    // Peer 2 deletes boundary row 126 (A127 = 60) and boundary col 32 (AG = 40) -> syncs to Peer 1
    let sv1_before_del = peer1.collab_state_vector();
    peer2.delete_rows(0, 126, 1, 1020.0);
    peer2.delete_cols(0, 32, 1, 1021.0);
    let del_delta = peer2.collab_export_delta_native(&sv1_before_del).unwrap();
    peer1
        .collab_import_delta_native(&del_delta, 1022.0)
        .unwrap();

    assert_eq!(
        peer1.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A122:A126)")
    );
    assert_eq!(
        peer2.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A122:A126)")
    );
    assert_eq!(peer1.get_cell_display(0, 0, 1), "150");
    assert_eq!(peer2.get_cell_display(0, 0, 1), "150");

    assert_eq!(
        peer1.get_cell_formula(0, 0, 2).as_deref(),
        Some("=SUM(AD1:AF1)")
    );
    assert_eq!(
        peer2.get_cell_formula(0, 0, 2).as_deref(),
        Some("=SUM(AD1:AF1)")
    );
    assert_eq!(peer1.get_cell_display(0, 0, 2), "60");
    assert_eq!(peer2.get_cell_display(0, 0, 2), "60");

    // Peer 2 undoes both deletions -> syncs back to Peer 1 -> both converge back to 210 & 100
    let sv1_before_undo = peer1.collab_state_vector();
    assert!(peer2.undo(1030.0));
    assert!(peer2.undo(1031.0));
    let undo_delta = peer2.collab_export_delta_native(&sv1_before_undo).unwrap();
    peer1
        .collab_import_delta_native(&undo_delta, 1032.0)
        .unwrap();

    assert_eq!(
        peer1.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A122:A127)")
    );
    assert_eq!(peer1.get_cell_display(0, 0, 1), "210");
    assert_eq!(peer2.get_cell_display(0, 0, 1), "210");
    assert_eq!(
        peer1.get_cell_formula(0, 0, 2).as_deref(),
        Some("=SUM(AD1:AG1)")
    );
    assert_eq!(peer1.get_cell_display(0, 0, 2), "100");
    assert_eq!(peer2.get_cell_display(0, 0, 2), "100");
}

#[cfg(feature = "collab")]
#[allow(clippy::too_many_arguments)]
fn assert_four_way_convergence(
    peer_a: &WorkbookEngine,
    peer_b: &WorkbookEngine,
    delta_a_log: &[Vec<u8>],
    delta_b_log: &[Vec<u8>],
    sheet: u16,
    row: u32,
    col: u32,
    expected_formula: Option<&str>,
    expected_display: &str,
) {
    // 0 remaining ops in both directions (`RSOP\x01\x00` == 6 bytes)
    let rem_a_to_b = peer_a
        .collab_export_delta_native(&peer_b.collab_state_vector())
        .unwrap();
    let rem_b_to_a = peer_b
        .collab_export_delta_native(&peer_a.collab_state_vector())
        .unwrap();
    assert_eq!(rem_a_to_b.len(), 6, "Expected 0 pending ops A -> B");
    assert_eq!(rem_b_to_a.len(), 6, "Expected 0 pending ops B -> A");

    // Late-joiner obsAB applies all A deltas first, then all B deltas
    let mut obs_ab = WorkbookEngine::new("vi-VN");
    for d in delta_a_log {
        let _ = obs_ab.collab_import_delta_native(d, 90_000.0).unwrap();
    }
    for d in delta_b_log {
        let _ = obs_ab.collab_import_delta_native(d, 90_001.0).unwrap();
    }

    // Late-joiner obsBA applies all B deltas first, then all A deltas
    let mut obs_ba = WorkbookEngine::new("vi-VN");
    for d in delta_b_log {
        let _ = obs_ba.collab_import_delta_native(d, 90_000.0).unwrap();
    }
    for d in delta_a_log {
        let _ = obs_ba.collab_import_delta_native(d, 90_001.0).unwrap();
    }

    assert_eq!(
        peer_a
            .collab_export_delta_native(&obs_ab.collab_state_vector())
            .unwrap()
            .len(),
        6
    );
    assert_eq!(
        peer_a
            .collab_export_delta_native(&obs_ba.collab_state_vector())
            .unwrap()
            .len(),
        6
    );

    for (label, rep) in [
        ("peerA", peer_a),
        ("peerB", peer_b),
        ("obsAB", &obs_ab),
        ("obsBA", &obs_ba),
    ] {
        assert_eq!(
            rep.get_cell_formula(sheet, row, col).as_deref(),
            expected_formula,
            "{label} formula mismatch at ({sheet}, {row}, {col})"
        );
        assert_eq!(
            rep.get_cell_display(sheet, row, col),
            expected_display,
            "{label} display mismatch at ({sheet}, {row}, {col})"
        );
    }
}

#[cfg(feature = "collab")]
#[test]
fn r3_l1_pure_crdt_projection_converges_across_all_six_far_tail_and_named_sheet_cases() {
    // =========================================================================
    // Case 1 (#200): 2-peer 1 delta packet, far-tail rows > 2,048 + undo/redo + overwrite/2-step undo
    // =========================================================================
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A3000:A3002)", 1000.0)
            .unwrap();
        peer_a
            .apply_batch_tsv_native(0, 2999, 0, "100\r\n200\r\n300\r\n999\r\n", 1001.0)
            .unwrap();
        peer_a.delete_rows(0, 3001, 1, 1002.0);

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 1003.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(A3000:A3001)"),
            "300",
        );

        // Undo delete_rows -> 4/4 replicas restore =SUM(A3000:A3002) => 600
        let sv_before_undo = peer_b.collab_state_vector();
        assert!(peer_a.undo(1004.0));
        let d_undo = peer_a.collab_export_delta_native(&sv_before_undo).unwrap();
        peer_b.collab_import_delta_native(&d_undo, 1005.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_undo.clone()],
            &[],
            0,
            0,
            1,
            Some("=SUM(A3000:A3002)"),
            "600",
        );

        // Redo delete_rows -> 4/4 replicas shrink back to =SUM(A3000:A3001) => 300
        let sv_before_redo = peer_b.collab_state_vector();
        assert!(peer_a.redo(1006.0));
        let d_redo = peer_a.collab_export_delta_native(&sv_before_redo).unwrap();
        peer_b.collab_import_delta_native(&d_redo, 1007.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_undo.clone(), d_redo.clone()],
            &[],
            0,
            0,
            1,
            Some("=SUM(A3000:A3001)"),
            "300",
        );

        // Overwrite B1 with "777", undo overwrite (-> 300 across 4/4!), undo delete (-> 600 across 4/4!)
        let sv_ow = peer_b.collab_state_vector();
        peer_a
            .set_cell_input_native(0, 0, 1, "777", 1008.0)
            .unwrap();
        assert!(peer_a.undo(1009.0));
        let d_ow_undo = peer_a.collab_export_delta_native(&sv_ow).unwrap();
        peer_b.collab_import_delta_native(&d_ow_undo, 1010.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_undo.clone(), d_redo.clone(), d_ow_undo.clone()],
            &[],
            0,
            0,
            1,
            Some("=SUM(A3000:A3001)"),
            "300",
        );

        let sv_u2 = peer_b.collab_state_vector();
        assert!(peer_a.undo(1011.0));
        let d_u2 = peer_a.collab_export_delta_native(&sv_u2).unwrap();
        peer_b.collab_import_delta_native(&d_u2, 1012.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_undo, d_redo, d_ow_undo, d_u2],
            &[],
            0,
            0,
            1,
            Some("=SUM(A3000:A3002)"),
            "600",
        );
    }

    // =========================================================================
    // Case 2 (#200): 2-peer asynchronous bidirectional A <-> B, far-tail > 2,048
    // =========================================================================
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_a.collab_state_vector();

        // peerA sets formula first (not yet synced to peerB)
        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A3000:A3002)", 2000.0)
            .unwrap();
        let d_a1 = peer_a.collab_export_delta_native(&sv0).unwrap();

        // peerB fills A3000..A3003
        peer_b
            .apply_batch_tsv_native(0, 2999, 0, "100\r\n200\r\n300\r\n999\r\n", 2001.0)
            .unwrap();
        let sv_b_after_fill = peer_b.collab_state_vector();
        let d_b1 = peer_b.collab_export_delta_native(&sv0).unwrap();

        // peerA pulls fill BEFORE peerB deletes; peerB deletes BEFORE pulling peerA's formula!
        peer_a.collab_import_delta_native(&d_b1, 2002.0).unwrap();
        assert_eq!(peer_a.get_cell_display(0, 0, 1), "600");

        peer_b.delete_rows(0, 3001, 1, 2003.0);
        let d_b2 = peer_b.collab_export_delta_native(&sv_b_after_fill).unwrap();

        // Now exchange remaining deltas
        peer_b.collab_import_delta_native(&d_a1, 2004.0).unwrap();
        peer_a.collab_import_delta_native(&d_b2, 2004.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d_a1),
            &[d_b1.clone(), d_b2.clone()],
            0,
            0,
            1,
            Some("=SUM(A3000:A3001)"),
            "300",
        );

        // peerB undoes delete_rows -> 4/4 replicas converge to =SUM(A3000:A3002) => 600
        let sv_a_pre = peer_a.collab_state_vector();
        assert!(peer_b.undo(2005.0));
        let d_b3 = peer_b.collab_export_delta_native(&sv_a_pre).unwrap();
        peer_a.collab_import_delta_native(&d_b3, 2006.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d_a1),
            &[d_b1.clone(), d_b2.clone(), d_b3.clone()],
            0,
            0,
            1,
            Some("=SUM(A3000:A3002)"),
            "600",
        );

        // peerB redoes delete_rows -> 4/4 replicas converge back to =SUM(A3000:A3001) => 300
        let sv_a_pre_redo = peer_a.collab_state_vector();
        assert!(peer_b.redo(2007.0));
        let d_b4 = peer_b.collab_export_delta_native(&sv_a_pre_redo).unwrap();
        peer_a.collab_import_delta_native(&d_b4, 2008.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d_a1],
            &[d_b1, d_b2, d_b3, d_b4],
            0,
            0,
            1,
            Some("=SUM(A3000:A3001)"),
            "300",
        );
    }

    // =========================================================================
    // Case 3 (#200): 2-peer 1 delta packet & undo/redo, far-tail cols > 512 (=SUM(UA1:UC1))
    // =========================================================================
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        // UA = col 546, UB = col 547, UC = col 548, UD = col 549
        peer_a
            .set_cell_input_native(0, 1, 0, "=SUM(UA1:UC1)", 3000.0)
            .unwrap();
        peer_a
            .apply_batch_tsv_native(0, 0, 546, "10\t20\t30\t999\r\n", 3001.0)
            .unwrap();
        peer_a.delete_cols(0, 548, 1, 3002.0);

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 3003.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            1,
            0,
            Some("=SUM(UA1:UB1)"),
            "30",
        );

        let sv_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(3004.0));
        let d_u = peer_a.collab_export_delta_native(&sv_u).unwrap();
        peer_b.collab_import_delta_native(&d_u, 3005.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_u.clone()],
            &[],
            0,
            1,
            0,
            Some("=SUM(UA1:UC1)"),
            "60",
        );

        let sv_r = peer_b.collab_state_vector();
        assert!(peer_a.redo(3006.0));
        let d_r = peer_a.collab_export_delta_native(&sv_r).unwrap();
        peer_b.collab_import_delta_native(&d_r, 3007.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_u, d_r],
            &[],
            0,
            1,
            0,
            Some("=SUM(UA1:UB1)"),
            "30",
        );
    }

    // =========================================================================
    // Case 4 (#200): Forward BoundSheet::Named `=SUM(Kho!A120:A125)` before `add_sheet("Kho")`
    //               + delete_rows + undo/redo + mid-insert_rows + initial-grid ref `Kho!A2:B3`
    // =========================================================================
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(Kho!A120:A125)", 4000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 2, "=SUM(Kho!A2:B3)", 4001.0)
            .unwrap();
        assert_eq!(peer_a.add_sheet(Some("Kho".to_string())), 1);
        peer_a
            .apply_batch_tsv_native(1, 1, 0, "1\t2\r\n3\t4\r\n500\t600\r\n", 4002.0)
            .unwrap();
        peer_a
            .apply_batch_tsv_native(1, 119, 0, "10\r\n20\r\n30\r\n40\r\n50\r\n60\r\n999\r\n", 4003.0)
            .unwrap();
        peer_a.delete_rows(1, 124, 1, 4004.0);

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 4005.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(Kho!A120:A124)"),
            "150",
        );
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            2,
            Some("=SUM(Kho!A2:B3)"),
            "10",
        );

        // Undo delete_rows(1, 124, 1) -> restores =SUM(Kho!A120:A125) => 210 across 4/4
        let sv_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(4006.0));
        let d_u = peer_a.collab_export_delta_native(&sv_u).unwrap();
        peer_b.collab_import_delta_native(&d_u, 4007.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_u.clone()],
            &[],
            0,
            0,
            1,
            Some("=SUM(Kho!A120:A125)"),
            "210",
        );

        // Insert 2 rows on "Kho" at index 2 + delete boundary row on both initial grid & tail!
        let sv_ins = peer_b.collab_state_vector();
        peer_b.insert_rows(1, 2, 2, 4008.0);
        peer_b.delete_rows(1, 126, 1, 4009.0); // deletes shifted Kho!A127 (=60)
        peer_b.delete_rows(1, 4, 1, 4010.0); // deletes shifted Kho!row5 (=3, 4), leaving 1, 2
        let d_b = peer_b.collab_export_delta_native(&sv_ins).unwrap();
        peer_a.collab_import_delta_native(&d_b, 4011.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_u.clone()],
            std::slice::from_ref(&d_b),
            0,
            0,
            1,
            Some("=SUM(Kho!A121:A125)"),
            "150",
        );
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_u],
            &[d_b],
            0,
            0,
            2,
            Some("=SUM(Kho!A2:B4)"),
            "3",
        );
    }

    // =========================================================================
    // Case 5 (#200): Single CellRef far-tail `=A3000` -> delete_rows(0, 2999, 1) -> #REF! + undo/redo
    // =========================================================================
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .set_cell_input_native(0, 0, 1, "=A3000", 5000.0)
            .unwrap();
        peer_a
            .apply_batch_tsv_native(0, 2999, 0, "100\r\n999\r\n", 5001.0)
            .unwrap();
        peer_a.delete_rows(0, 2999, 1, 5002.0);

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 5003.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=#REF!"),
            "#REF!",
        );

        let sv_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(5004.0));
        let d_u = peer_a.collab_export_delta_native(&sv_u).unwrap();
        peer_b.collab_import_delta_native(&d_u, 5005.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_u.clone()],
            &[],
            0,
            0,
            1,
            Some("=A3000"),
            "100",
        );

        let sv_r = peer_b.collab_state_vector();
        assert!(peer_a.redo(5006.0));
        let d_r = peer_a.collab_export_delta_native(&sv_r).unwrap();
        peer_b.collab_import_delta_native(&d_r, 5007.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_u, d_r],
            &[],
            0,
            0,
            1,
            Some("=#REF!"),
            "#REF!",
        );
    }

    // =========================================================================
    // Case 6 (#200): Full far-tail range deletion `=SUM(A3000:A3002)` -> delete_rows(0, 2999, 3) -> #REF! + undo/redo
    // =========================================================================
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A3000:A3002)", 6000.0)
            .unwrap();
        peer_a
            .apply_batch_tsv_native(0, 2999, 0, "100\r\n200\r\n300\r\n999\r\n", 6001.0)
            .unwrap();
        peer_a.delete_rows(0, 2999, 3, 6002.0);

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 6003.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(#REF!)"),
            "#REF!",
        );

        let sv_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(6004.0));
        let d_u = peer_a.collab_export_delta_native(&sv_u).unwrap();
        peer_b.collab_import_delta_native(&d_u, 6005.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_u.clone()],
            &[],
            0,
            0,
            1,
            Some("=SUM(A3000:A3002)"),
            "600",
        );

        let sv_r = peer_b.collab_state_vector();
        assert!(peer_a.redo(6006.0));
        let d_r = peer_a.collab_export_delta_native(&sv_r).unwrap();
        peer_b.collab_import_delta_native(&d_r, 6007.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_u, d_r],
            &[],
            0,
            0,
            1,
            Some("=SUM(#REF!)"),
            "#REF!",
        );
    }

    // =========================================================================
    // Adversarial Case 7: Interleaved insert_rows/cols BEFORE PendingTail materialization +
    // trailing tombstone watermark guard (writing new cell at deleted tail index never reuses dead ID)
    // =========================================================================
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_a.collab_state_vector();

        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A3000:A3002)", 7000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 2, "=SUM(UA1:UC1)", 7001.0)
            .unwrap();
        let d_a1 = peer_a.collab_export_delta_native(&sv0).unwrap();

        // Concurrently peerB inserts 2 rows at row 2 and 2 cols at col 3 BEFORE far-tail exists
        peer_b.insert_rows(0, 2, 2, 7002.0);
        peer_b.insert_cols(0, 3, 2, 7003.0);
        let d_b1 = peer_b.collab_export_delta_native(&sv0).unwrap();

        peer_a.collab_import_delta_native(&d_b1, 7004.0).unwrap();
        peer_b.collab_import_delta_native(&d_a1, 7004.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d_a1),
            std::slice::from_ref(&d_b1),
            0,
            0,
            1,
            Some("=SUM(A3002:A3004)"),
            "0",
        );
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d_a1),
            std::slice::from_ref(&d_b1),
            0,
            0,
            2,
            Some("=SUM(UC1:UE1)"),
            "0",
        );

        // Now fill ONLY A3002..A3004 (rows 3001..=3003, no A3005!), delete trailing row 3003,
        // and write "999" into row 3003 (must mint fresh RowId, NOT tombstoned RowId(0, 3002)!)
        let sv_b_pre = peer_b.collab_state_vector();
        peer_a
            .apply_batch_tsv_native(0, 3001, 0, "100\r\n200\r\n300\r\n", 7005.0)
            .unwrap();
        peer_a.delete_rows(0, 3003, 1, 7006.0);
        peer_a
            .set_cell_input_native(0, 3003, 0, "999", 7007.0)
            .unwrap();
        let d_a2 = peer_a.collab_export_delta_native(&sv_b_pre).unwrap();
        peer_b.collab_import_delta_native(&d_a2, 7008.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d_a1.clone(), d_a2.clone()],
            std::slice::from_ref(&d_b1),
            0,
            0,
            1,
            Some("=SUM(A3002:A3003)"),
            "300",
        );
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d_a1, d_a2],
            &[d_b1],
            0,
            3003,
            0,
            None,
            "999",
        );
    }
}

#[test]
fn r4_l1_single_engine_tail_and_mid_delete_never_swallow_new_rows_or_cols_and_restore_on_undo() {
    // 1. Delete all 3 tail rows of 100-row initial grid: B1 = "=SUM(A98:A100)" -> =SUM(#REF!) => #REF!
    {
        let mut eng = WorkbookEngine::new("vi-VN");
        eng.apply_batch_tsv_native(0, 97, 0, "10\r\n20\r\n30\r\n", 1000.0)
            .unwrap();
        eng.set_cell_input_native(0, 0, 1, "=SUM(A98:A100)", 1001.0)
            .unwrap();
        assert_eq!(eng.get_cell_display(0, 0, 1), "60");

        eng.delete_rows(0, 97, 3, 1002.0);
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");

        // Immediate undo/redo check
        assert!(eng.undo(1003.0));
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A98:A100)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "60");
        assert!(eng.redo(1004.0));
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");

        // Writing A99 = 888 into the padded row must keep =SUM(#REF!) => #REF!
        eng.set_cell_input_native(0, 98, 0, "888", 1005.0).unwrap();
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");

        assert!(eng.undo(1006.0)); // undoes A99=888
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");
        assert!(eng.undo(1007.0)); // undoes delete_rows(0, 97, 3)
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A98:A100)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "60");
    }

    // 2. Delete all 3 tail columns of 26-col initial grid: A2 = "=SUM(X1:Z1)" -> =SUM(#REF!) => #REF!
    {
        let mut eng = WorkbookEngine::new("vi-VN");
        eng.apply_batch_tsv_native(0, 0, 23, "10\t20\t30\r\n", 2000.0)
            .unwrap();
        eng.set_cell_input_native(0, 1, 0, "=SUM(X1:Z1)", 2001.0)
            .unwrap();
        assert_eq!(eng.get_cell_display(0, 1, 0), "60");

        eng.delete_cols(0, 23, 3, 2002.0);
        assert_eq!(
            eng.get_cell_formula(0, 1, 0).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 1, 0), "#REF!");

        assert!(eng.undo(2003.0));
        assert_eq!(
            eng.get_cell_formula(0, 1, 0).as_deref(),
            Some("=SUM(X1:Z1)")
        );
        assert_eq!(eng.get_cell_display(0, 1, 0), "60");
        assert!(eng.redo(2004.0));
        assert_eq!(eng.get_cell_display(0, 1, 0), "#REF!");

        // Writing X1=100, Y1=200 into padded cols must keep =SUM(#REF!) => #REF!
        eng.apply_batch_tsv_native(0, 0, 23, "100\t200\r\n", 2005.0)
            .unwrap();
        assert_eq!(
            eng.get_cell_formula(0, 1, 0).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 1, 0), "#REF!");

        assert!(eng.undo(2006.0));
        assert_eq!(eng.get_cell_display(0, 1, 0), "#REF!");
        assert!(eng.undo(2007.0));
        assert_eq!(
            eng.get_cell_formula(0, 1, 0).as_deref(),
            Some("=SUM(X1:Z1)")
        );
        assert_eq!(eng.get_cell_display(0, 1, 0), "60");
    }

    // 3. Far-tail =SUM(A3000:A3002) deleted -> new writes at A3000..A3002 NEVER revive #REF! -> undo() restores
    {
        let mut eng = WorkbookEngine::new("vi-VN");
        eng.set_cell_input_native(0, 0, 1, "=SUM(A3000:A3002)", 3000.0)
            .unwrap();
        eng.apply_batch_tsv_native(0, 2999, 0, "100\r\n200\r\n300\r\n", 3001.0)
            .unwrap();
        assert_eq!(eng.get_cell_display(0, 0, 1), "600");

        eng.delete_rows(0, 2999, 3, 3002.0);
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");

        eng.apply_batch_tsv_native(0, 2999, 0, "777\r\n888\r\n999\r\n", 3003.0)
            .unwrap();
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");

        assert!(eng.undo(3004.0));
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");
        assert!(eng.undo(3005.0));
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A3000:A3002)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "600");
        assert_eq!(eng.get_cell_display(0, 2999, 0), "100");
        assert_eq!(eng.get_cell_display(0, 3000, 0), "200");
        assert_eq!(eng.get_cell_display(0, 3001, 0), "300");
    }

    // 4. Mid-grid =SUM(A10:A12) deleted -> insert_rows(0, 9, 3) + writes NEVER revive #REF!
    {
        let mut eng = WorkbookEngine::new("vi-VN");
        eng.apply_batch_tsv_native(0, 9, 0, "10\r\n20\r\n30\r\n", 4000.0)
            .unwrap();
        eng.set_cell_input_native(0, 0, 1, "=SUM(A10:A12)", 4001.0)
            .unwrap();
        assert_eq!(eng.get_cell_display(0, 0, 1), "60");

        eng.delete_rows(0, 9, 3, 4002.0);
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");

        eng.insert_rows(0, 9, 3, 4003.0);
        eng.apply_batch_tsv_native(0, 9, 0, "777\r\n888\r\n999\r\n", 4004.0)
            .unwrap();
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");

        assert!(eng.undo(4005.0));
        assert!(eng.undo(4006.0));
        assert!(eng.undo(4007.0));
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A10:A12)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "60");
    }

    // 5. Partial top-boundary delete =SUM(A10:A12) -> delete_rows(0, 9, 2) -> insert_rows(0, 9, 3) => =SUM(A13:A13) = 30
    {
        let mut eng = WorkbookEngine::new("vi-VN");
        eng.apply_batch_tsv_native(0, 9, 0, "10\r\n20\r\n30\r\n", 5000.0)
            .unwrap();
        eng.set_cell_input_native(0, 0, 1, "=SUM(A10:A12)", 5001.0)
            .unwrap();
        eng.delete_rows(0, 9, 2, 5002.0);
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A10:A10)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "30");

        eng.insert_rows(0, 9, 3, 5003.0);
        eng.apply_batch_tsv_native(0, 9, 0, "1000\r\n2000\r\n3000\r\n", 5004.0)
            .unwrap();
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A13:A13)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "30");
    }
}

#[cfg(feature = "collab")]
#[test]
fn r4_l1_and_r4_l2_four_replica_crdt_convergence_witness_purity_and_row_metric_rebalance() {
    use rspreadsheet_calc::{ExprAst, parse_formula};
    use rspreadsheet_collab::{
        CrdtOp, Hlc, OpId, OpPayload, encode_rsop_delta,
    };
    use rspreadsheet_model::{AxisMetric, ColId, RowId, SheetId, SheetStore};
    use rspreadsheet_wasm::formula_codec::{
        decode_anchored_formula, detach_ast_for_collab, encode_anchored_formula,
    };

    // 0. Invariant check for R4-L2: `detach_ast_for_collab` strips `row_witness` & `col_witness`
    //    so `anchored_ast` matches `decode_anchored_formula(&collab_src)` down to empty witnesses.
    {
        let mut wb = Workbook::empty();
        let _ = wb.push_sheet(SheetStore::with_dimensions(SheetId(0), "Trang 1", 100, 26));
        let parsed = parse_formula(&wb, SheetId(0), "=SUM(A10:A3002)").unwrap();
        let detached = detach_ast_for_collab(&wb, &parsed);
        let encoded = encode_anchored_formula(&wb, &detached);
        let decoded = decode_anchored_formula(&encoded).unwrap();
        match (&detached, &decoded) {
            (
                ExprAst::FuncCall { args: a1, .. },
                ExprAst::FuncCall { args: a2, .. },
            ) => match (&a1[0], &a2[0]) {
                (ExprAst::RangeRef(r1), ExprAst::RangeRef(r2)) => {
                    assert!(r1.row_witness.is_empty() && r1.col_witness.is_empty());
                    assert!(r2.row_witness.is_empty() && r2.col_witness.is_empty());
                }
                _ => panic!("expected RangeRef"),
            },
            _ => panic!("expected FuncCall"),
        }
    }

    // 1. R4-L1 Case 1 (4/4 replicas): B1 = "=SUM(A98:A100)" -> delete_rows(0, 97, 3) -> write A99=888 -> undo
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .apply_batch_tsv_native(0, 97, 0, "10\r\n20\r\n30\r\n", 1000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A98:A100)", 1001.0)
            .unwrap();
        peer_a.delete_rows(0, 97, 3, 1002.0);
        peer_a
            .set_cell_input_native(0, 98, 0, "888", 1003.0)
            .unwrap();

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 1004.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(#REF!)"),
            "#REF!",
        );

        let sv_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(1005.0));
        assert!(peer_a.undo(1006.0));
        let d_u = peer_a.collab_export_delta_native(&sv_u).unwrap();
        peer_b.collab_import_delta_native(&d_u, 1007.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_u],
            &[],
            0,
            0,
            1,
            Some("=SUM(A98:A100)"),
            "60",
        );
    }

    // 2. R4-L1 Case 2 (4/4 replicas): A2 = "=SUM(X1:Z1)" -> delete_cols(0, 23, 3) -> write X1=100,Y1=200 -> undo
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .apply_batch_tsv_native(0, 0, 23, "10\t20\t30\r\n", 2000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 1, 0, "=SUM(X1:Z1)", 2001.0)
            .unwrap();
        peer_a.delete_cols(0, 23, 3, 2002.0);
        peer_a
            .apply_batch_tsv_native(0, 0, 23, "100\t200\r\n", 2003.0)
            .unwrap();

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 2004.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            1,
            0,
            Some("=SUM(#REF!)"),
            "#REF!",
        );

        let sv_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(2005.0));
        assert!(peer_a.undo(2006.0));
        let d_u = peer_a.collab_export_delta_native(&sv_u).unwrap();
        peer_b.collab_import_delta_native(&d_u, 2007.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_u],
            &[],
            0,
            1,
            0,
            Some("=SUM(X1:Z1)"),
            "60",
        );
    }

    // 3. R4-L1 Case 3 (4/4 replicas): Far-tail =SUM(A3000:A3002) & added sheet Data!A150:A152
    //    + raw CollabReplica peer emitting wrapped FracKey inside tombstoned [k_3000, k_3002]
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A3000:A3002)", 3000.0)
            .unwrap();
        peer_a
            .apply_batch_tsv_native(0, 2999, 0, "100\r\n200\r\n300\r\n", 3001.0)
            .unwrap();
        peer_a.delete_rows(0, 2999, 3, 3002.0);
        peer_a
            .apply_batch_tsv_native(0, 2999, 0, "777\r\n888\r\n999\r\n", 3003.0)
            .unwrap();

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 3004.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(#REF!)"),
            "#REF!",
        );

        let sv_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(3005.0));
        assert!(peer_a.undo(3006.0));
        let d_u = peer_a.collab_export_delta_native(&sv_u).unwrap();
        peer_b.collab_import_delta_native(&d_u, 3007.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_u.clone()],
            &[],
            0,
            0,
            1,
            Some("=SUM(A3000:A3002)"),
            "600",
        );

        // Added-sheet Data!A150:A152 variant: delete all 52 peer0 rows on Data, then write Data!A150=777
        let sv_data0 = peer_b.collab_state_vector();
        assert_eq!(peer_a.add_sheet(Some("Data".to_string())), 1);
        peer_a
            .apply_batch_tsv_native(1, 149, 0, "100\r\n200\r\n300\r\n", 3010.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 2, "=SUM(Data!A150:A152)", 3011.0)
            .unwrap();
        assert_eq!(peer_a.get_cell_display(0, 0, 2), "600");
        peer_a.delete_rows(1, 100, 52, 3012.0);
        peer_a
            .apply_batch_tsv_native(1, 149, 0, "777\r\n888\r\n", 3013.0)
            .unwrap();
        let d_data = peer_a.collab_export_delta_native(&sv_data0).unwrap();
        peer_b.collab_import_delta_native(&d_data, 3014.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_u.clone(), d_data.clone()],
            &[],
            0,
            0,
            2,
            Some("=SUM(#REF!)"),
            "#REF!",
        );

        let sv_data_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(3015.0));
        assert!(peer_a.undo(3016.0));
        let d_data_u = peer_a.collab_export_delta_native(&sv_data_u).unwrap();
        peer_b
            .collab_import_delta_native(&d_data_u, 3017.0)
            .unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_u, d_data, d_data_u],
            &[],
            0,
            0,
            2,
            Some("=SUM(Data!A150:A152)"),
            "600",
        );

        // Raw external CollabReplica peer wrapping RowId(0, 3003)'s FracKey straight into [k_3000, k_3002]
        let mut raw_peer_a = WorkbookEngine::new("vi-VN");
        raw_peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A3000:A3002)", 3100.0)
            .unwrap();
        raw_peer_a
            .apply_batch_tsv_native(0, 2999, 0, "100\r\n200\r\n300\r\n", 3101.0)
            .unwrap();
        raw_peer_a.delete_rows(0, 2999, 3, 3102.0);
        let mut raw_wb = Workbook::empty();
        let mut raw_rep = rspreadsheet_collab::CollabReplica::new(808);
        raw_rep
            .import_remote_delta(
                &mut raw_wb,
                &raw_peer_a.collab_export_delta_native(&[]).unwrap(),
                3103,
            )
            .unwrap();
        let sv_raw_before = raw_rep.encode_state_vector();
        let (r_new, c_a) = raw_wb.sheets[0].ensure_cell_ids(2999, 0).unwrap();
        raw_rep
            .try_apply_local_mutation(
                &mut raw_wb,
                rspreadsheet_collab::LocalMutation::SetCell {
                    sheet: SheetId(0),
                    row: r_new,
                    col: c_a,
                    value: rspreadsheet_collab::CrdtValue::from(777),
                    formula: None,
                },
                3104,
            )
            .unwrap();
        let raw_delta = raw_rep.export_delta_since(&sv_raw_before).unwrap();
        raw_peer_a
            .collab_import_delta_native(&raw_delta, 3105.0)
            .unwrap();
        assert_eq!(
            raw_peer_a.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(raw_peer_a.get_cell_display(0, 0, 1), "#REF!");
    }

    // 4. R4-L1 Case 4 (4/4 replicas): B1 = "=SUM(A10:A12)" -> delete_rows(0, 9, 3) -> insert_rows(0, 9, 3) + writes
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .apply_batch_tsv_native(0, 9, 0, "10\r\n20\r\n30\r\n", 4000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A10:A12)", 4001.0)
            .unwrap();
        peer_a.delete_rows(0, 9, 3, 4002.0);
        peer_a.insert_rows(0, 9, 3, 4003.0);
        peer_a
            .apply_batch_tsv_native(0, 9, 0, "777\r\n888\r\n999\r\n", 4004.0)
            .unwrap();

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 4005.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(#REF!)"),
            "#REF!",
        );

        // Full 3-step undo -> restores =SUM(A10:A12) => 60; then 3-step redo -> stays =SUM(#REF!) => #REF!
        let sv_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(4006.0));
        assert!(peer_a.undo(4007.0));
        assert!(peer_a.undo(4008.0));
        let d_u = peer_a.collab_export_delta_native(&sv_u).unwrap();
        peer_b.collab_import_delta_native(&d_u, 4009.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_u.clone()],
            &[],
            0,
            0,
            1,
            Some("=SUM(A10:A12)"),
            "60",
        );

        let sv_r = peer_b.collab_state_vector();
        assert!(peer_a.redo(4010.0));
        assert!(peer_a.redo(4011.0));
        assert!(peer_a.redo(4012.0));
        let d_r = peer_a.collab_export_delta_native(&sv_r).unwrap();
        peer_b.collab_import_delta_native(&d_r, 4013.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_u, d_r],
            &[],
            0,
            0,
            1,
            Some("=SUM(#REF!)"),
            "#REF!",
        );
        // Also survives compacted snapshot transition (`set_collab_peer_id`) after undo+redo
        peer_a.set_collab_peer_id(4242);
        assert_eq!(
            peer_a.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(peer_a.get_cell_display(0, 0, 1), "#REF!");
    }

    // 5. R4-L1 Case 5 (4/4 replicas): B1 = "=SUM(A10:A12)" -> delete_rows(0, 9, 2) -> insert_rows(0, 9, 3) + 1000..3000 => =SUM(A13:A13) = 30
    //    Plus bottom-boundary delete + insert => =SUM(A10:A10) = 10, and column variant => =SUM(M1:M1) = 30
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .apply_batch_tsv_native(0, 9, 0, "10\r\n20\r\n30\r\n", 5000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A10:A12)", 5001.0)
            .unwrap();
        peer_a.delete_rows(0, 9, 2, 5002.0);
        peer_a.insert_rows(0, 9, 3, 5003.0);
        peer_a
            .apply_batch_tsv_native(0, 9, 0, "1000\r\n2000\r\n3000\r\n", 5004.0)
            .unwrap();

        // Bottom-boundary variant on rows 20..=22 (A21:A23)
        peer_a
            .apply_batch_tsv_native(0, 20, 0, "10\r\n20\r\n30\r\n", 5005.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 2, "=SUM(A21:A23)", 5006.0)
            .unwrap();
        peer_a.delete_rows(0, 21, 2, 5007.0);
        peer_a.insert_rows(0, 21, 3, 5008.0);
        peer_a
            .apply_batch_tsv_native(0, 21, 0, "1000\r\n2000\r\n3000\r\n", 5009.0)
            .unwrap();

        // Column top-boundary variant J1:L1 (cols 9..=11)
        peer_a
            .apply_batch_tsv_native(0, 1, 9, "10\t20\t30\r\n", 5010.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 2, 0, "=SUM(J2:L2)", 5011.0)
            .unwrap();
        peer_a.delete_cols(0, 9, 2, 5012.0);
        peer_a.insert_cols(0, 9, 3, 5013.0);
        peer_a
            .apply_batch_tsv_native(0, 1, 9, "1000\t2000\t3000\r\n", 5014.0)
            .unwrap();

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 5015.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(A13:A13)"),
            "30",
        );
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            2,
            Some("=SUM(A21:A21)"),
            "10",
        );
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1],
            &[],
            0,
            2,
            0,
            Some("=SUM(M2:M2)"),
            "30",
        );
    }

    // 6. R4-L2 Case 6 (4/4 replicas): peerA sets B1 = "=SUM(A10:A3002)", A12 = 30,
    //    delete_rows(0, 9, 2), insert_rows(0, 9, 3) -> 4/4 replicas = "=SUM(A13:A3005)" => "30"
    //    Plus lazy peer0 materialization after tail boundary delete (=SUM(A98:A3002) -> delete_rows(0, 97, 3) -> write A3002=50)
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A10:A3002)", 6000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 11, 0, "30", 6001.0)
            .unwrap();
        peer_a.delete_rows(0, 9, 2, 6002.0);
        peer_a.insert_rows(0, 9, 3, 6003.0);
        peer_a
            .apply_batch_tsv_native(0, 9, 0, "1000\r\n2000\r\n3000\r\n", 6004.0)
            .unwrap();

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 6005.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(A13:A3005)"),
            "30",
        );

        // Undo writes + insert_rows + delete_rows -> 4/4 replicas restore =SUM(A10:A3002) => 30
        let sv_u = peer_b.collab_state_vector();
        assert!(peer_a.undo(6006.0));
        assert!(peer_a.undo(6007.0));
        assert!(peer_a.undo(6008.0));
        let d_u = peer_a.collab_export_delta_native(&sv_u).unwrap();
        peer_b.collab_import_delta_native(&d_u, 6009.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_u],
            &[],
            0,
            0,
            1,
            Some("=SUM(A10:A3002)"),
            "30",
        );

        // Lazy peer_id == 0 materialization after lower boundary deletion:
        // B1 = "=SUM(A98:A3002)" -> delete_rows(0, 97, 3) (=SUM(A101:A3002)) -> write A3002=50 -> stays =SUM(A101:A3002) => 50
        let mut p_lazy_a = WorkbookEngine::new("vi-VN");
        let mut p_lazy_b = WorkbookEngine::new("vi-VN");
        let sv_l0 = p_lazy_b.collab_state_vector();
        p_lazy_a
            .set_cell_input_native(0, 0, 1, "=SUM(A98:A3002)", 6100.0)
            .unwrap();
        p_lazy_a.delete_rows(0, 97, 3, 6101.0);
        p_lazy_a
            .set_cell_input_native(0, 3001, 0, "50", 6102.0)
            .unwrap();
        let d_lazy = p_lazy_a.collab_export_delta_native(&sv_l0).unwrap();
        p_lazy_b
            .collab_import_delta_native(&d_lazy, 6103.0)
            .unwrap();
        assert_four_way_convergence(
            &p_lazy_a,
            &p_lazy_b,
            &[d_lazy],
            &[],
            0,
            0,
            1,
            Some("=SUM(A101:A3002)"),
            "50",
        );
    }

    // 7. Requirement 3.7: Delete top & bottom boundary rows/cols, THEN update interior surviving
    //    row height (`SetRowMetric`) & col width (`SetColMetric`), trigger `FracKey` rebalancing
    //    (30 consecutive 1-row insertions), AND test multi-step partial deletion + 1-step `undo()`
    //    revival of an interior row while the outer boundary remains tombstoned!
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        // A10..A13 = 10, 20, 30, 40 (sum = 100); B1 = "=SUM(A10:A13)"
        // J2..M2 = 5, 15, 25, 35 (sum = 80); A2 = "=SUM(J2:M2)"
        peer_a
            .apply_batch_tsv_native(0, 9, 0, "10\r\n20\r\n30\r\n40\r\n", 7000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A10:A13)", 7001.0)
            .unwrap();
        peer_a
            .apply_batch_tsv_native(0, 1, 9, "5\t15\t25\t35\r\n", 7002.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 1, 0, "=SUM(J2:M2)", 7003.0)
            .unwrap();

        // Delete top row A10 (RowId(0, 10)) and bottom row A13 (RowId(0, 13)), leaving A11 & A12 (20 + 30 = 50)
        peer_a.delete_rows(0, 9, 1, 7004.0);
        peer_a.delete_rows(0, 11, 1, 7005.0);
        // Delete left col J (ColId(0, 10)) and right col M (ColId(0, 13)), leaving K & L (15 + 25 = 40)
        peer_a.delete_cols(0, 9, 1, 7006.0);
        peer_a.delete_cols(0, 11, 1, 7007.0);

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 7008.0).unwrap();

        // Emit SetRowMetric (`set_row_height` = 48px) on BOTH surviving interior rows RowId(0, 11) & RowId(0, 12)
        // and SetColMetric (`set_col_width` = 140px) on BOTH surviving interior cols ColId(0, 11) & ColId(0, 12)
        // at HLC > deletion timestamps!
        let metric_ops = vec![
            CrdtOp {
                id: OpId::new(9002, 1),
                hlc: Hlc::new(7100, 0, 9002),
                payload: OpPayload::SetRowMetric {
                    sheet: SheetId(0),
                    row: RowId::new(0, 11),
                    metric: AxisMetric {
                        size_px: 48,
                        explicitly_sized: true,
                        hidden: false,
                        hidden_by_hand: false,
                        hidden_by_filter: false,
                        outline_level: 0,
                        collapsed: false,
                    },
                },
            },
            CrdtOp {
                id: OpId::new(9002, 2),
                hlc: Hlc::new(7101, 0, 9002),
                payload: OpPayload::SetRowMetric {
                    sheet: SheetId(0),
                    row: RowId::new(0, 12),
                    metric: AxisMetric {
                        size_px: 52,
                        explicitly_sized: true,
                        hidden: false,
                        hidden_by_hand: false,
                        hidden_by_filter: false,
                        outline_level: 0,
                        collapsed: false,
                    },
                },
            },
            CrdtOp {
                id: OpId::new(9002, 3),
                hlc: Hlc::new(7102, 0, 9002),
                payload: OpPayload::SetColMetric {
                    sheet: SheetId(0),
                    col: ColId::new(0, 11),
                    metric: AxisMetric {
                        size_px: 140,
                        explicitly_sized: true,
                        hidden: false,
                        hidden_by_hand: false,
                        hidden_by_filter: false,
                        outline_level: 0,
                        collapsed: false,
                    },
                },
            },
            CrdtOp {
                id: OpId::new(9002, 4),
                hlc: Hlc::new(7103, 0, 9002),
                payload: OpPayload::SetColMetric {
                    sheet: SheetId(0),
                    col: ColId::new(0, 12),
                    metric: AxisMetric {
                        size_px: 150,
                        explicitly_sized: true,
                        hidden: false,
                        hidden_by_hand: false,
                        hidden_by_filter: false,
                        outline_level: 0,
                        collapsed: false,
                    },
                },
            },
        ];
        let d_metric = encode_rsop_delta(&metric_ops);
        peer_a.collab_import_delta_native(&d_metric, 7105.0).unwrap();
        peer_b.collab_import_delta_native(&d_metric, 7105.0).unwrap();

        // Also perform 30 consecutive 1-row insertions right before the surviving range to trigger
        // `FracKey` rebalancing (> MAX_FRACKEY_LEN = 24 bytes)!
        let sv_b_before_reb = peer_b.collab_state_vector();
        for step in 0..30u32 {
            peer_a.insert_rows(0, 9, 1, 7200.0 + f64::from(step));
        }
        let d_reb = peer_a.collab_export_delta_native(&sv_b_before_reb).unwrap();
        peer_b.collab_import_delta_native(&d_reb, 7300.0).unwrap();

        // Surviving interior rows (shifted from A10:A11 by +30 to A40:A41 => 50) & cols (J2:K2 => 40)
        // MUST NOT be excluded!
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1.clone(), d_reb.clone()],
            std::slice::from_ref(&d_metric),
            0,
            0,
            1,
            Some("=SUM(A40:A41)"),
            "50",
        );
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d1, d_reb],
            &[d_metric],
            0,
            1,
            0,
            Some("=SUM(J2:K2)"),
            "40",
        );

        // Multi-step partial deletion + 1-step undo revival of an old interior row while outer boundary stays dead:
        let mut p_u1 = WorkbookEngine::new("vi-VN");
        let mut p_u2 = WorkbookEngine::new("vi-VN");
        let sv_u0 = p_u2.collab_state_vector();
        p_u1.apply_batch_tsv_native(0, 9, 0, "10\r\n20\r\n30\r\n40\r\n", 7500.0)
            .unwrap();
        p_u1.set_cell_input_native(0, 0, 1, "=SUM(A10:A13)", 7501.0)
            .unwrap();
        p_u1.delete_rows(0, 9, 1, 7502.0); // deletes r10 (10) -> =SUM(A10:A12) = 90
        p_u1.delete_rows(0, 9, 1, 7503.0); // deletes r11 (20) -> =SUM(A10:A11) = 70
        assert!(p_u1.undo(7504.0)); // revives r11 (20) at HLC=7504 > r10.alive.hlc=7502!
        let d_pu = p_u1.collab_export_delta_native(&sv_u0).unwrap();
        p_u2.collab_import_delta_native(&d_pu, 7505.0).unwrap();
        assert_four_way_convergence(
            &p_u1,
            &p_u2,
            &[d_pu],
            &[],
            0,
            0,
            1,
            Some("=SUM(A10:A12)"),
            "90",
        );
        // Compaction (`set_collab_peer_id`) must remain 100% invariant with uncompacted `p_u2`
        p_u1.set_collab_peer_id(7555);
        assert_eq!(
            p_u1.get_cell_formula(0, 0, 1),
            p_u2.get_cell_formula(0, 0, 1)
        );
        assert_eq!(
            p_u1.get_cell_display(0, 0, 1),
            p_u2.get_cell_display(0, 0, 1)
        );
    }

    // 8. Additional adversarial shapes: full-row `=SUM(98:100)`, full-col `=SUM(X:Z)`,
    //    2D tail corner `=SUM(X98:Z100)`, reversed `=SUM(A12:A10)`, and `.xlsx` `load_bytes_native(..., false)` R4-L2 parity
    {
        let mut eng = WorkbookEngine::new("vi-VN");
        eng.set_cell_input_native(0, 98, 24, "42", 8000.0).unwrap(); // Y99 = 42
        eng.set_cell_input_native(0, 0, 1, "=SUM(98:100)", 8001.0)
            .unwrap();
        eng.set_cell_input_native(0, 0, 2, "=SUM(X98:Z100)", 8002.0)
            .unwrap();
        assert_eq!(eng.get_cell_display(0, 0, 1), "42");
        assert_eq!(eng.get_cell_display(0, 0, 2), "42");

        eng.delete_rows(0, 97, 3, 8003.0);
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "#REF!");
        assert_eq!(
            eng.get_cell_formula(0, 0, 2).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 2), "#REF!");
        assert!(eng.undo(8004.0));
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(98:100)")
        );
        assert_eq!(eng.get_cell_display(0, 0, 1), "42");
        assert_eq!(
            eng.get_cell_formula(0, 0, 2).as_deref(),
            Some("=SUM(X98:Z100)")
        );

        let mut eng_c = WorkbookEngine::new("vi-VN");
        eng_c
            .set_cell_input_native(0, 5, 24, "75", 8100.0)
            .unwrap(); // Y6 = 75
        eng_c
            .set_cell_input_native(0, 0, 0, "=SUM(X:Z)", 8101.0)
            .unwrap();
        assert_eq!(eng_c.get_cell_display(0, 0, 0), "75");
        eng_c.delete_cols(0, 23, 3, 8102.0);
        assert_eq!(
            eng_c.get_cell_formula(0, 0, 0).as_deref(),
            Some("=SUM(#REF!)")
        );
        assert_eq!(eng_c.get_cell_display(0, 0, 0), "#REF!");
        assert!(eng_c.undo(8103.0));
        assert_eq!(
            eng_c.get_cell_formula(0, 0, 0).as_deref(),
            Some("=SUM(X:Z)")
        );
        assert_eq!(eng_c.get_cell_display(0, 0, 0), "75");

        // Reversed range `=SUM(A12:A10)` + partial top delete + insert before
        let mut eng_rev = WorkbookEngine::new("vi-VN");
        eng_rev
            .apply_batch_tsv_native(0, 9, 0, "10\r\n20\r\n30\r\n", 8200.0)
            .unwrap();
        eng_rev
            .set_cell_input_native(0, 0, 1, "=SUM(A12:A10)", 8201.0)
            .unwrap();
        eng_rev.delete_rows(0, 9, 2, 8202.0);
        eng_rev.insert_rows(0, 9, 3, 8203.0);
        eng_rev
            .apply_batch_tsv_native(0, 9, 0, "1000\r\n2000\r\n3000\r\n", 8204.0)
            .unwrap();
        assert_eq!(
            eng_rev.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A13:A13)")
        );
        assert_eq!(eng_rev.get_cell_display(0, 0, 1), "30");

        // `.xlsx` `load_bytes_native(..., false)` R4-L2 witness-free parity across 2 loaded peers
        let mut seed = WorkbookEngine::new("vi-VN");
        seed.set_cell_input_native(0, 0, 1, "=SUM(A10:A3002)", 8300.0)
            .unwrap();
        seed.set_cell_input_native(0, 11, 0, "30", 8301.0).unwrap();
        let xlsx = seed.save_xlsx_native().unwrap();
        let mut la = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
        let mut lb = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
        let sv_lb0 = lb.collab_state_vector();
        la.delete_rows(0, 9, 2, 8302.0);
        la.insert_rows(0, 9, 3, 8303.0);
        let d_xlsx = la.collab_export_delta_native(&sv_lb0).unwrap();
        lb.collab_import_delta_native(&d_xlsx, 8304.0).unwrap();
        assert_eq!(
            la.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A13:A3005)")
        );
        assert_eq!(
            lb.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A13:A3005)")
        );
        assert_eq!(la.get_cell_display(0, 0, 1), "30");
        assert_eq!(lb.get_cell_display(0, 0, 1), "30");
    }
}

#[cfg(feature = "collab")]
#[test]
fn r5_l1_compacted_state_purity_s1a_s1b_s1c_invariant_across_compaction() {
    // --- S1a: 2-peer standard peer0 rows A10:A13 = 10,20,30,40, B1 = "=SUM(A10:A13)" ---
    // peerA deletes A11 (t=2000, sync) -> peerB deletes A10 (t=3000, sync) -> peerA undo(4000) revives A11 (sync).
    // Compacting peerA via set_collab_peer_id(7777) MUST NOT diverge from uncompacted peerB/obsAB/obsBA.
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .apply_batch_tsv_native(0, 9, 0, "10\r\n20\r\n30\r\n40\r\n", 1000.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A10:A13)", 1001.0)
            .unwrap();
        let d_a0 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d_a0, 1002.0).unwrap();

        let sv_b1 = peer_b.collab_state_vector();
        peer_a.delete_rows(0, 10, 1, 2000.0); // deletes A11 (20)
        let d_a1 = peer_a.collab_export_delta_native(&sv_b1).unwrap();
        peer_b.collab_import_delta_native(&d_a1, 2001.0).unwrap();

        let sv_a2 = peer_a.collab_state_vector();
        peer_b.delete_rows(0, 9, 1, 3000.0); // deletes boundary A10 (10)
        let d_b1 = peer_b.collab_export_delta_native(&sv_a2).unwrap();
        peer_a.collab_import_delta_native(&d_b1, 3001.0).unwrap();

        let sv_b3 = peer_b.collab_state_vector();
        assert!(peer_a.undo(4000.0)); // revives A11 (20)
        let d_a2 = peer_a.collab_export_delta_native(&sv_b3).unwrap();
        peer_b.collab_import_delta_native(&d_a2, 4001.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            &[d_a0.clone(), d_a1.clone(), d_a2.clone()],
            std::slice::from_ref(&d_b1),
            0,
            0,
            1,
            Some("=SUM(A10:A12)"),
            "90",
        );

        peer_a.set_collab_peer_id(7777);
        assert_eq!(peer_a.get_cell_formula(0, 0, 1), peer_b.get_cell_formula(0, 0, 1));
        assert_eq!(peer_a.get_cell_display(0, 0, 1), peer_b.get_cell_display(0, 0, 1));
        assert_eq!(
            peer_a.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A10:A12)")
        );
        assert_eq!(peer_a.get_cell_display(0, 0, 1), "90");

        // Undoing peerB's boundary deletion restores original =SUM(A10:A13) => 100 on compacted & uncompacted peers
        let sv_a_post = peer_a.collab_state_vector();
        assert!(peer_b.undo(5000.0));
        let d_b2 = peer_b.collab_export_delta_native(&sv_a_post).unwrap();
        peer_a.collab_import_delta_native(&d_b2, 5001.0).unwrap();
        assert_eq!(
            peer_a.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A10:A13)")
        );
        assert_eq!(
            peer_b.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A10:A13)")
        );
        assert_eq!(peer_a.get_cell_display(0, 0, 1), "100");
        assert_eq!(peer_b.get_cell_display(0, 0, 1), "100");
    }

    // --- S1b: peer0 boundary A10 + interior inserted row Y (t=1500) -> delete A10 -> delete Y -> undo(Y) ---
    // Must converge 100% identically before and after compaction (`set_collab_peer_id(8888)`),
    // and 2-step undo (reviving A10) must restore the entire original range `=SUM(A10:A12)` => 60.
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .apply_batch_tsv_native(0, 9, 0, "10\r\n30\r\n", 1000.0)
            .unwrap();
        peer_a.insert_rows(0, 10, 1, 1500.0);
        peer_a
            .set_cell_input_native(0, 10, 0, "20", 1501.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A10:A12)", 1600.0)
            .unwrap();
        assert_eq!(peer_a.get_cell_display(0, 0, 1), "60");

        peer_a.delete_rows(0, 9, 1, 2000.0); // deletes peer0 boundary A10
        peer_a.delete_rows(0, 9, 1, 2500.0); // deletes interior inserted row Y
        assert!(peer_a.undo(3000.0)); // revives Y (alive.hlc = 3000 > t_lo = 2000)

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 3001.0).unwrap();
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(A11:A11)"),
            "30",
        );

        // Compact peerB and verify 100% invariance against uncompacted peerA
        peer_b.set_collab_peer_id(8888);
        assert_eq!(peer_a.get_cell_formula(0, 0, 1), peer_b.get_cell_formula(0, 0, 1));
        assert_eq!(peer_a.get_cell_display(0, 0, 1), peer_b.get_cell_display(0, 0, 1));
        assert_eq!(
            peer_b.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A11:A11)")
        );
        assert_eq!(peer_b.get_cell_display(0, 0, 1), "30");

        // 2nd undo on peerA restores boundary A10 -> full original range =SUM(A10:A12) => 60 on both!
        let sv_b_post = peer_b.collab_state_vector();
        assert!(peer_a.undo(3500.0));
        let d2 = peer_a.collab_export_delta_native(&sv_b_post).unwrap();
        peer_b.collab_import_delta_native(&d2, 3501.0).unwrap();
        assert_eq!(
            peer_a.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A10:A12)")
        );
        assert_eq!(
            peer_b.get_cell_formula(0, 0, 1).as_deref(),
            Some("=SUM(A10:A12)")
        );
        assert_eq!(peer_a.get_cell_display(0, 0, 1), "60");
        assert_eq!(peer_b.get_cell_display(0, 0, 1), "60");
    }

    // --- S1c: both boundary lo (X) and interior Y are inserted rows + symmetric col & upper-boundary hi ---
    {
        let mut peer_a = WorkbookEngine::new("vi-VN");
        let mut peer_b = WorkbookEngine::new("vi-VN");
        let sv0 = peer_b.collab_state_vector();

        peer_a
            .set_cell_input_native(0, 9, 0, "30", 1000.0)
            .unwrap();
        peer_a.insert_rows(0, 9, 2, 1500.0); // inserts X, Y before A10 (now A12=30)
        peer_a
            .apply_batch_tsv_native(0, 9, 0, "10\r\n20\r\n", 1501.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 1, "=SUM(A10:A12)", 1600.0)
            .unwrap();
        assert_eq!(peer_a.get_cell_display(0, 0, 1), "60");

        peer_a.delete_rows(0, 9, 1, 2000.0); // deletes inserted boundary X
        peer_a.delete_rows(0, 9, 1, 2500.0); // deletes inserted interior Y
        assert!(peer_a.undo(3000.0)); // revives Y

        // Symmetric column S1c on cols J..L (row 1): insert 2 cols X,Y before J, delete X, delete Y, undo(Y)
        peer_a
            .set_cell_input_native(0, 1, 9, "30", 3100.0)
            .unwrap();
        peer_a.insert_cols(0, 9, 2, 3200.0);
        peer_a
            .apply_batch_tsv_native(0, 1, 9, "10\t20\r\n", 3201.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 2, 0, "=SUM(J2:L2)", 3300.0)
            .unwrap();
        assert_eq!(peer_a.get_cell_display(0, 2, 0), "60");
        peer_a.delete_cols(0, 9, 1, 3400.0);
        peer_a.delete_cols(0, 9, 1, 3500.0);
        assert!(peer_a.undo(3600.0));

        // Upper-boundary hi dead variant on rows 20..=22 (A21:A23)
        peer_a
            .set_cell_input_native(0, 20, 0, "10", 4000.0)
            .unwrap();
        peer_a.insert_rows(0, 21, 2, 4100.0); // inserts Y, Z after A21
        peer_a
            .apply_batch_tsv_native(0, 21, 0, "20\r\n30\r\n", 4101.0)
            .unwrap();
        peer_a
            .set_cell_input_native(0, 0, 2, "=SUM(A21:A23)", 4200.0)
            .unwrap();
        assert_eq!(peer_a.get_cell_display(0, 0, 2), "60");
        peer_a.delete_rows(0, 22, 1, 4300.0); // deletes upper boundary Z
        peer_a.delete_rows(0, 21, 1, 4400.0); // deletes interior Y
        assert!(peer_a.undo(4500.0)); // revives Y

        let d1 = peer_a.collab_export_delta_native(&sv0).unwrap();
        peer_b.collab_import_delta_native(&d1, 4501.0).unwrap();

        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            1,
            Some("=SUM(A11:A11)"),
            "30",
        );
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            2,
            0,
            Some("=SUM(K2:K2)"),
            "30",
        );
        assert_four_way_convergence(
            &peer_a,
            &peer_b,
            std::slice::from_ref(&d1),
            &[],
            0,
            0,
            2,
            Some("=SUM(A21:A21)"),
            "10",
        );

        // Compact peerA via set_collab_peer_id(9999): every single formula & display MUST match uncompacted peerB!
        peer_a.set_collab_peer_id(9999);
        for (r, c, exp_f, exp_v) in [
            (0, 1, Some("=SUM(A11:A11)"), "30"),
            (2, 0, Some("=SUM(K2:K2)"), "30"),
            (0, 2, Some("=SUM(A21:A21)"), "10"),
        ] {
            assert_eq!(peer_a.get_cell_formula(0, r, c).as_deref(), exp_f);
            assert_eq!(peer_b.get_cell_formula(0, r, c).as_deref(), exp_f);
            assert_eq!(peer_a.get_cell_display(0, r, c), exp_v);
            assert_eq!(peer_b.get_cell_display(0, r, c), exp_v);
        }
    }
}

#[test]
fn r5_l2_failed_edit_and_oob_insert_after_tail_delete_preserve_formulas_and_xlsx_export() {
    // --- S2 / S2c: syntax error `=SUM(` after far-tail delete_rows(0, 2999, 1) ---
    {
        let mut eng = WorkbookEngine::new("vi-VN");
        eng.set_cell_input_native(0, 0, 0, "42", 1000.0).unwrap();
        eng.set_cell_input_native(0, 0, 1, "=A1*2", 1001.0).unwrap();
        assert_eq!(eng.get_cell_formula(0, 0, 1).as_deref(), Some("=A1*2"));
        assert_eq!(eng.get_cell_display(0, 0, 1), "84");

        eng.set_cell_input_native(0, 2999, 0, "100", 1002.0)
            .unwrap();
        eng.delete_rows(0, 2999, 1, 1003.0);

        let err = eng
            .set_cell_input_native(0, 2999, 0, "=SUM(", 1004.0)
            .unwrap_err();
        assert!(matches!(err, WasmEngineError::FormulaParse(_)));

        // Existing formulas, display values, and save_xlsx() MUST remain 100% intact!
        assert_eq!(eng.get_cell_formula(0, 0, 1).as_deref(), Some("=A1*2"));
        assert_eq!(eng.get_cell_display(0, 0, 1), "84");

        let xlsx = eng.save_xlsx_native().unwrap();
        let reloaded_cached = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
        assert_eq!(
            reloaded_cached.get_cell_formula(0, 0, 1).as_deref(),
            Some("=A1*2")
        );
        assert_eq!(reloaded_cached.get_cell_display(0, 0, 1), "84");

        let reloaded_calc = WorkbookEngine::load_bytes_native(&xlsx, true).unwrap();
        assert_eq!(
            reloaded_calc.get_cell_formula(0, 0, 1).as_deref(),
            Some("=A1*2")
        );
        assert_eq!(reloaded_calc.get_cell_display(0, 0, 1), "84");

        // Subsequent dependency update must still trigger live recalculation
        eng.set_cell_input_native(0, 0, 0, "50", 1005.0).unwrap();
        assert_eq!(eng.get_cell_display(0, 0, 1), "100");
    }

    // --- S2b (rows): insert_rows exceeding EXCEL_MAX_ROWS after tail delete ---
    {
        let mut eng = WorkbookEngine::new("vi-VN");
        eng.set_cell_input_native(0, 0, 0, "42", 2000.0).unwrap();
        eng.set_cell_input_native(0, 0, 1, "=A1*2", 2001.0).unwrap();
        eng.set_cell_input_native(0, 2999, 0, "100", 2002.0)
            .unwrap();
        eng.delete_rows(0, 2999, 1, 2003.0);

        eng.insert_rows(0, 3000, 1_048_570, 2004.0);
        eng.insert_rows(0, 1_048_577, 1, 2005.0);

        assert_eq!(eng.get_cell_formula(0, 0, 1).as_deref(), Some("=A1*2"));
        assert_eq!(eng.get_cell_display(0, 0, 1), "84");

        let xlsx = eng.save_xlsx_native().unwrap();
        let reloaded = WorkbookEngine::load_bytes_native(&xlsx, true).unwrap();
        assert_eq!(reloaded.get_cell_formula(0, 0, 1).as_deref(), Some("=A1*2"));
        assert_eq!(reloaded.get_cell_display(0, 0, 1), "84");
    }

    // --- S2b & S2c (cols): failed formula edit and OOB insert_cols after tail column delete ---
    {
        let mut eng = WorkbookEngine::new("vi-VN");
        eng.set_cell_input_native(0, 0, 0, "42", 3000.0).unwrap();
        eng.set_cell_input_native(0, 0, 1, "=A1*2", 3001.0).unwrap();
        eng.set_cell_input_native(0, 0, 549, "100", 3002.0).unwrap();
        eng.delete_cols(0, 549, 1, 3003.0);

        eng.insert_cols(0, 550, 16_380, 3004.0);
        eng.insert_cols(0, 16_385, 1, 3005.0);
        assert_eq!(eng.get_cell_formula(0, 0, 1).as_deref(), Some("=A1*2"));
        assert_eq!(eng.get_cell_display(0, 0, 1), "84");

        let err = eng
            .set_cell_input_native(0, 0, 549, "=SUM(", 3006.0)
            .unwrap_err();
        assert!(matches!(err, WasmEngineError::FormulaParse(_)));
        assert_eq!(eng.get_cell_formula(0, 0, 1).as_deref(), Some("=A1*2"));
        assert_eq!(eng.get_cell_display(0, 0, 1), "84");

        let xlsx = eng.save_xlsx_native().unwrap();
        let reloaded = WorkbookEngine::load_bytes_native(&xlsx, true).unwrap();
        assert_eq!(reloaded.get_cell_formula(0, 0, 1).as_deref(), Some("=A1*2"));
        assert_eq!(reloaded.get_cell_display(0, 0, 1), "84");
    }
}

#[test]
fn round2_visible_axis_layout_frozen_hidden_and_scroll() {
    let mut eng = WorkbookEngine::new("en-US");
    eng.set_freeze_native(0, 2, 2, 100.0).unwrap();
    // Hide one frozen col (1) and one scrollable col (3), plus one frozen row (0) and one scrollable row (4).
    eng.set_hidden_native(0, true, &[1, 1], true, 101.0).unwrap();
    eng.set_hidden_native(0, true, &[3, 3], true, 102.0).unwrap();
    eng.set_hidden_native(0, false, &[0, 0], true, 103.0).unwrap();
    eng.set_hidden_native(0, false, &[4, 4], true, 104.0).unwrap();
    eng.set_axis_size_native(0, true, &[0, 0], 90.0, 105.0).unwrap();
    eng.set_axis_size_native(0, false, &[1, 1], 40.0, 106.0).unwrap();

    let layout = eng.visible_axis_layout(0, 240.0, 90.0, 600.0, 300.0);
    assert!(layout.len() >= 4);
    let frozen_c = layout[0] as usize;
    let scroll_c = layout[1] as usize;
    let frozen_r = layout[2] as usize;
    let scroll_r = layout[3] as usize;
    assert_eq!(layout.len(), 4 + 3 * (frozen_c + scroll_c + frozen_r + scroll_r));
    assert_eq!(frozen_c, 1, "col 1 is hidden so only col 0 is visible frozen");
    assert_eq!(frozen_r, 1, "row 0 is hidden so only row 1 is visible frozen");
    assert!(scroll_c > 0 && scroll_r > 0);

    let mut p = 4usize;
    let check_col = |p: &mut usize| {
        let idx = layout[*p] as u32;
        let off = layout[*p + 1];
        let sz = layout[*p + 2];
        *p += 3;
        assert!(!eng.is_col_hidden(0, idx));
        assert_eq!(off, eng.col_offset_px(0, idx));
        assert_eq!(sz, eng.col_width_px(0, idx));
    };
    for _ in 0..frozen_c {
        check_col(&mut p);
    }
    for _ in 0..scroll_c {
        check_col(&mut p);
    }
    let check_row = |p: &mut usize| {
        let idx = layout[*p] as u32;
        let off = layout[*p + 1];
        let sz = layout[*p + 2];
        *p += 3;
        assert!(!eng.is_row_hidden(0, idx));
        assert_eq!(off, eng.row_offset_px(0, idx));
        assert_eq!(sz, eng.row_height_px(0, idx));
    };
    for _ in 0..frozen_r {
        check_row(&mut p);
    }
    for _ in 0..scroll_r {
        check_row(&mut p);
    }
    assert_eq!(p, layout.len());
}

#[test]
fn round2_find_replace_hidden_unicode_and_pending_tail_upgrade() {
    let mut eng = WorkbookEngine::new("vi-VN");
    eng.set_cell_input_native(0, 0, 0, "Hà Nội", 10.0).unwrap();
    eng.set_cell_input_native(0, 1, 0, "HÀ NỘI", 11.0).unwrap();
    eng.set_cell_input_native(0, 2, 0, "Đà Nẵng", 12.0).unwrap();
    eng.set_cell_input_native(0, 3, 0, "Hello World", 13.0).unwrap();
    eng.set_cell_input_native(0, 4, 0, "Hidden Hà Nội", 14.0).unwrap();
    eng.set_hidden_native(0, false, &[4, 4], true, 15.0).unwrap();

    // Hidden row 4 MUST be skipped; case-insensitive Vietnamese matches both rows 0 and 1.
    assert_eq!(eng.find(0, "hà nội", false), vec![0, 0, 1, 0]);
    assert_eq!(eng.find(0, "HÀ NỘI", true), vec![1, 0]);
    assert_eq!(eng.find(0, "đà nẵng", false), vec![2, 0]);
    assert_eq!(eng.find(0, "hello", false), vec![3, 0]);
    assert!(eng.find(0, "", false).is_empty());

    let replaced = eng
        .replace_native(0, &[0, 0, 1, 0], "hà nội", "Sài Gòn", false, 16.0)
        .unwrap();
    assert_eq!(replaced, 2);
    assert_eq!(eng.get_cell_display(0, 0, 0), "Sài Gòn");
    assert_eq!(eng.get_cell_display(0, 1, 0), "Sài Gòn");

    // PendingTail upgrade after pure tail `ensure_grid_size` (critical under `--no-default-features`!).
    let mut tail_eng = WorkbookEngine::new("en-US");
    tail_eng
        .set_cell_input_native(0, 0, 1, "=A200", 100.0)
        .unwrap();
    // Editing A200 expands the default 100-row grid via pure tail `ensure_grid_size`.
    tail_eng
        .set_cell_input_native(0, 199, 0, "42", 101.0)
        .unwrap();
    assert_eq!(tail_eng.get_cell_display(0, 0, 1), "42");
    // Inserting a row at row 0 must shift `=A200` -> `=A201` (because PendingTail upgraded to live RowId!).
    tail_eng.insert_rows(0, 0, 1, 102.0);
    assert_eq!(
        tail_eng.get_cell_formula(0, 1, 1).as_deref(),
        Some("=A201")
    );
    assert_eq!(tail_eng.get_cell_display(0, 1, 1), "42");
}

#[cfg(feature = "collab")]
#[test]
fn round2_incremental_undo_redo_and_remote_delta_5k_formulas() {
    use rspreadsheet_model::{CellValue, Workbook};
    use rspreadsheet_xlsx::{EmptyFormulaSource, write_xlsx_bytes};

    // Build a 5,000-formula workbook quickly via `.xlsx` load.
    let mut wb = Workbook::new();
    wb.sheets[0].ensure_grid_size(5_010, 4).unwrap();
    for r in 0..5_000u32 {
        let (rid, c0) = wb.sheets[0].cell_ids_at(r, 0).unwrap();
        wb.sheets[0].set_value(rid, c0, CellValue::Number((r + 1) as f64));
    }
    let bytes = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let mut eng_a = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    eng_a.set_collab_peer_id(1);
    let mut tsv = String::with_capacity(5_000 * 10);
    for r in 1..=5_000u32 {
        tsv.push_str(&format!("=A{r}*2\n"));
    }
    eng_a.apply_batch_tsv_native(0, 0, 1, &tsv, 100.0).unwrap();
    assert_eq!(eng_a.get_cell_display(0, 0, 1), "2");
    assert_eq!(eng_a.get_cell_display(0, 4_999, 1), "10000");

    // Sync baseline to peer B via `join_room_native` (proper CRDT room join from snapshot/delta).
    let init_delta = eng_a.collab_export_delta_native(&[]).unwrap();
    let mut eng_b = WorkbookEngine::join_room_native("en-US", 2, &init_delta, 110.0).unwrap();
    assert_eq!(eng_b.get_cell_display(0, 4_999, 1), "10000");

    // Single-cell value edit on A1 -> undo -> redo -> remote delta to peer B.
    let sv_b = eng_b.collab_state_vector();
    eng_a.set_cell_input_native(0, 0, 0, "50", 200.0).unwrap();
    assert_eq!(eng_a.get_cell_display(0, 0, 1), "100");
    assert_eq!(eng_a.get_cell_display(0, 4_999, 1), "10000");

    let d1 = eng_a.collab_export_delta_native(&sv_b).unwrap();
    eng_b.collab_import_delta_native(&d1, 205.0).unwrap();
    assert_eq!(eng_b.get_cell_display(0, 0, 1), "100");

    let sv_b2 = eng_b.collab_state_vector();
    assert!(eng_a.undo(210.0));
    assert_eq!(eng_a.get_cell_display(0, 0, 1), "2");
    let d_undo = eng_a.collab_export_delta_native(&sv_b2).unwrap();
    eng_b.collab_import_delta_native(&d_undo, 215.0).unwrap();
    assert_eq!(eng_b.get_cell_display(0, 0, 1), "2");

    assert!(eng_a.redo(220.0));
    assert_eq!(eng_a.get_cell_display(0, 0, 1), "100");
}

#[cfg(feature = "collab")]
#[test]
fn round3_out_of_order_losing_delta_preserves_formula_and_spill_ghost() {
    let mut peer_a = WorkbookEngine::new("en-US");
    peer_a.set_collab_peer_id(1);
    let mut peer_b = WorkbookEngine::new("en-US");
    peer_b.set_collab_peer_id(2);
    let mut peer_c = WorkbookEngine::new("en-US");
    peer_c.set_collab_peer_id(3);

    // Sync identical initial room baseline (same peer-0 bootstrap state).
    let sv0 = peer_a.collab_state_vector();

    // Peer A authors a live formula `A1 = =1+2` at t=200 and a dynamic-array spill
    // `C1 = =SEQUENCE(3)` whose ghost cell `C2` had a prior edit cleared at t=220.
    peer_a.set_cell_input_native(0, 0, 0, "=1+2", 200.0).unwrap();
    peer_a
        .set_cell_input_native(0, 0, 2, "=SEQUENCE(3)", 205.0)
        .unwrap();
    peer_a.set_cell_input_native(0, 1, 2, "temp", 210.0).unwrap();
    assert_eq!(peer_a.get_cell_display(0, 0, 2), "#SPILL!");
    peer_a.set_cell_input_native(0, 1, 2, "", 220.0).unwrap();
    assert_eq!(peer_a.get_cell_display(0, 0, 0), "3");
    assert_eq!(peer_a.get_cell_formula(0, 0, 0).as_deref(), Some("=1+2"));
    assert_eq!(peer_a.get_cell_display(0, 0, 2), "1");
    assert_eq!(peer_a.get_cell_display(0, 1, 2), "2");
    assert_eq!(peer_a.get_cell_display(0, 2, 2), "3");

    // Peer B (offline at older timestamps t=150..151) edits A1 and C2 -> both ops lose LWW!
    peer_b.set_cell_input_native(0, 0, 0, "999", 150.0).unwrap();
    peer_b.set_cell_input_native(0, 1, 2, "888", 151.0).unwrap();
    let stale_delta = peer_b.collab_export_delta_native(&sv0).unwrap();

    peer_a.collab_import_delta_native(&stale_delta, 250.0).unwrap();
    assert_eq!(
        peer_a.get_cell_formula(0, 0, 0).as_deref(),
        Some("=1+2"),
        "LWW-losing SetCellContent must not clear live FormulaId"
    );
    assert_eq!(peer_a.get_cell_display(0, 0, 0), "3");
    assert_eq!(
        peer_a.get_cell_display(0, 1, 2),
        "2",
        "LWW-losing SetCellContent must not clear live dynamic-array spill ghost"
    );
    assert_eq!(peer_a.get_cell_display(0, 2, 2), "3");

    // Peer C sends a mixed delta: older losing op on A1 (t=160) + newer winning op on B1 (t=260).
    peer_c.set_cell_input_native(0, 0, 0, "777", 160.0).unwrap();
    peer_c.set_cell_input_native(0, 0, 1, "42", 260.0).unwrap();
    let mixed_delta = peer_c.collab_export_delta_native(&sv0).unwrap();

    peer_a.collab_import_delta_native(&mixed_delta, 270.0).unwrap();
    assert_eq!(peer_a.get_cell_formula(0, 0, 0).as_deref(), Some("=1+2"));
    assert_eq!(peer_a.get_cell_display(0, 0, 0), "3");
    assert_eq!(peer_a.get_cell_display(0, 0, 1), "42");
    assert_eq!(peer_a.get_cell_display(0, 1, 2), "2");

    // Subsequent unrelated edit on D1 must NOT cause CalcGraph to delete A1 via formula_clear_epoch!
    peer_a.set_cell_input_native(0, 0, 3, "7", 280.0).unwrap();
    assert_eq!(peer_a.get_cell_formula(0, 0, 0).as_deref(), Some("=1+2"));
    assert_eq!(peer_a.get_cell_display(0, 0, 0), "3");

    // Exported .xlsx must still preserve `=1+2`!
    let saved = peer_a.save_xlsx_native().unwrap();
    let mut reloaded = WorkbookEngine::load_bytes_native(&saved, true).unwrap();
    reloaded.set_locale("en-US");
    assert_eq!(reloaded.get_cell_formula(0, 0, 0).as_deref(), Some("=1+2"));
    assert_eq!(reloaded.get_cell_display(0, 0, 0), "3");
}

#[cfg(feature = "collab")]
#[test]
fn round3_recalculate_false_xlsx_spill_ghost_preserves_remote_edit_and_triggers_spill() {
    let mut author = WorkbookEngine::new("en-US");
    author
        .set_cell_input_native(0, 0, 0, "=SEQUENCE(3)", 100.0)
        .unwrap();
    assert_eq!(author.get_cell_display(0, 0, 0), "1");
    assert_eq!(author.get_cell_display(0, 1, 0), "2");
    assert_eq!(author.get_cell_display(0, 2, 0), "3");
    let xlsx = author.save_xlsx_native().unwrap();

    // Load two replicas from the saved `.xlsx` with `recalculate = false`
    // (leaving `pending_loaded_spill_ghosts = {A2, A3}` intact — do NOT call `set_collab_peer_id`
    // because `load_bytes_native` already assigns distinct peer IDs without flushing ghosts).
    let mut peer_a = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
    let mut peer_b = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
    assert_ne!(peer_a.collab_peer_id(), peer_b.collab_peer_id());
    assert_eq!(peer_b.get_cell_display(0, 0, 0), "1");
    assert_eq!(peer_b.get_cell_display(0, 1, 0), "2");
    assert_eq!(peer_b.get_cell_display(0, 2, 0), "3");

    // Peer A sets A2 = "blocker" -> exports delta -> Peer B imports via incremental collab path.
    let sv_b = peer_b.collab_state_vector();
    peer_a
        .set_cell_input_native(0, 1, 0, "blocker", 200.0)
        .unwrap();
    let delta = peer_a.collab_export_delta_native(&sv_b).unwrap();
    peer_b.collab_import_delta_native(&delta, 205.0).unwrap();

    assert_eq!(
        peer_b.get_cell_display(0, 1, 0),
        "blocker",
        "remote edit on cached loaded spill ghost must not be erased"
    );
    assert_eq!(
        peer_b.get_cell_display(0, 0, 0),
        "#SPILL!",
        "remote blocker on A2 must produce #SPILL! on A1"
    );
    assert_eq!(peer_b.get_cell_display(0, 2, 0), "");

    // Style-only remote edit on A2 on both a `recalculate = false` (pending ghost) load AND
    // a `recalculate = true` (live ghost) load must NOT false-trigger `#SPILL!`.
    for recalc in [false, true] {
        let mut peer_s1 = WorkbookEngine::load_bytes_native(&xlsx, recalc).unwrap();
        let mut peer_s2 = WorkbookEngine::load_bytes_native(&xlsx, recalc).unwrap();
        let sv_s2 = peer_s2.collab_state_vector();
        peer_s1
            .apply_styles_native(0, "1 0 1 0\tb=1", 300.0)
            .unwrap();
        let style_delta = peer_s1.collab_export_delta_native(&sv_s2).unwrap();
        peer_s2
            .collab_import_delta_native(&style_delta, 305.0)
            .unwrap();
        assert_eq!(peer_s2.get_cell_display(0, 0, 0), "1");
        assert_eq!(peer_s2.get_cell_display(0, 1, 0), "2");
        assert_eq!(peer_s2.get_cell_display(0, 2, 0), "3");
        assert!(peer_s2.cell_snapshot(0, 1, 0).contains("\"bold\":true"));
    }
}

#[test]
fn round3_peer_overlays_strict_sheet_id_after_move_sheet() {
    let mut eng = WorkbookEngine::new("en-US");
    let sheet2_idx = eng.add_sheet(Some("Sheet2".to_string()));
    assert_eq!(sheet2_idx, 1);
    let ids_before = eng.sheet_ids();
    assert_eq!(ids_before.len(), 2);
    let sheet1_id = ids_before[0];
    let sheet2_id = ids_before[1];
    assert_eq!(sheet1_id, 0);
    assert_ne!(sheet1_id, sheet2_id);

    // Move Sheet2 (index 1) to index 0: tab 0 is now `sheet2_id`, tab 1 is now `sheet1_id == 0`.
    eng.move_sheet_native(1, 0, 1_000.0).unwrap();
    assert_eq!(eng.sheet_ids(), vec![sheet2_id, sheet1_id]);

    // Place Alice on Sheet1 (`sheet1_id == 0`) and Bob on Sheet2 (`sheet2_id`).
    eng.set_peers(
        &[
            101,
            2,
            u32::from(sheet1_id),
            0,
            0,
            0,
            0,
            202,
            5,
            u32::from(sheet2_id),
            1,
            1,
            1,
            1,
        ],
        vec!["Alice".to_string(), "Bob".to_string()],
    );

    // Render tab 0 (`Sheet2`, `idx == 0` != `sheet2_id`): MUST show Bob and NEVER ghost Alice!
    let len0 = eng.render_viewport(0, 0.0, 0.0, 800.0, 600.0, 1.0);
    let frame0 = rspreadsheet_layout::decode_rsf1_frame(&eng.render_buffer_slice()[..len0]).unwrap();
    let labels0: Vec<&str> = frame0
        .overlays
        .iter()
        .filter(|o| !o.label.is_empty())
        .map(|o| o.label.as_str())
        .collect();
    assert!(
        labels0.contains(&"Bob"),
        "expected Bob overlay on tab 0 (Sheet2), got {labels0:?}"
    );
    assert!(
        !labels0.contains(&"Alice"),
        "ghost peer Alice (SheetId(0)) must not match tab idx 0 after move_sheet(1, 0): {labels0:?}"
    );

    // Render tab 1 (`Sheet1`, `sheet1_id == 0`): MUST show Alice and NOT Bob!
    let len1 = eng.render_viewport(1, 0.0, 0.0, 800.0, 600.0, 1.0);
    let frame1 = rspreadsheet_layout::decode_rsf1_frame(&eng.render_buffer_slice()[..len1]).unwrap();
    let labels1: Vec<&str> = frame1
        .overlays
        .iter()
        .filter(|o| !o.label.is_empty())
        .map(|o| o.label.as_str())
        .collect();
    assert!(
        labels1.contains(&"Alice"),
        "expected Alice overlay on tab 1 (Sheet1), got {labels1:?}"
    );
    assert!(
        !labels1.contains(&"Bob"),
        "Bob overlay must not appear on tab 1 (Sheet1): {labels1:?}"
    );
}

#[cfg(feature = "collab")]
#[test]
fn round3_mixed_sheet_incremental_rule_cache_invalidation() {
    const WHITE: u32 = 0xFFFF_FFFF;
    const RED: u32 = 0xFFFF_0000;

    let drawn_fill = |e: &mut WorkbookEngine, sheet: u16, row: u32, col: u32| -> u32 {
        let len = e.render_viewport(sheet, 0.0, 0.0, 1200.0, 800.0, 1.0);
        let frame =
            rspreadsheet_layout::decode_rsf1_frame(&e.render_buffer_slice()[..len]).unwrap();
        let x = e.col_offset_px(sheet, col) as f32 + 44.0;
        let y = e.row_offset_px(sheet, row) as f32 + 28.0;
        frame
            .cells
            .iter()
            .find(|c| c.cmd.x_px == x && c.cmd.y_px == y)
            .map_or(0, |c| c.cmd.bg_argb)
    };
    let cf_rule = || -> Vec<String> {
        [
            ("kind", "cellValue"),
            ("operator", "greaterThan"),
            ("formula1", "5"),
            ("style.bgColor", "#FF0000"),
        ]
        .iter()
        .flat_map(|&(k, v)| [k.to_string(), v.to_string()])
        .collect()
    };

    let mut peer_a = WorkbookEngine::new("en-US");
    peer_a.set_collab_peer_id(1);
    assert_eq!(peer_a.add_sheet(Some("Sheet2".to_string())), 1);
    peer_a.set_cell_input_native(1, 0, 0, "10", 100.0).unwrap();

    let init_delta = peer_a.collab_export_delta_native(&[]).unwrap();
    let mut peer_b = WorkbookEngine::join_room_native("en-US", 2, &init_delta, 110.0).unwrap();

    // Warm peer_b's `rule_cache` on Sheet 1 (currently no CF -> white background).
    assert_eq!(drawn_fill(&mut peer_b, 1, 0, 0), WHITE);

    // Build ONE mixed delta combining a Sheet 0 cell edit (`dirty = [Sheet0!A1]`) AND
    // a Sheet 1 conditional format rule (`SetRecord` with no dirty cell coords).
    let sv_b1 = peer_b.collab_state_vector();
    peer_a.begin_edit_group();
    peer_a
        .set_cell_input_native(0, 0, 0, "touched", 200.0)
        .unwrap();
    let rule_id = peer_a
        .set_conditional_format_native(1, "", &[0, 0, 0, 0], cf_rule(), (0, 0), 201.0)
        .unwrap();
    peer_a.end_edit_group();
    assert_eq!(drawn_fill(&mut peer_a, 1, 0, 0), RED);

    let mixed_add = peer_a.collab_export_delta_native(&sv_b1).unwrap();
    peer_b.collab_import_delta_native(&mixed_add, 205.0).unwrap();
    assert_eq!(peer_b.get_cell_display(0, 0, 0), "touched");
    assert_eq!(
        drawn_fill(&mut peer_b, 1, 0, 0),
        RED,
        "Sheet 1 CF rule_cache must be invalidated when SetRecord arrives with Sheet 0 cell edit"
    );

    // Mixed-sheet incremental undo on peer_a (reverts both Sheet 0 cell + Sheet 1 CF in one batch)
    // must also invalidate Sheet 1's warm rule_cache!
    let sv_b2 = peer_b.collab_state_vector();
    assert!(peer_a.undo(210.0));
    assert_eq!(
        drawn_fill(&mut peer_a, 1, 0, 0),
        WHITE,
        "mixed-sheet incremental undo must invalidate Sheet 1 rule_cache"
    );
    let mixed_undo = peer_a.collab_export_delta_native(&sv_b2).unwrap();
    peer_b.collab_import_delta_native(&mixed_undo, 215.0).unwrap();
    assert_eq!(
        drawn_fill(&mut peer_b, 1, 0, 0),
        WHITE,
        "Sheet 1 CF rule_cache must clear when CF removal arrives with Sheet 0 cell edit"
    );

    // Mixed-sheet redo restores Sheet 1 red fill cleanly.
    assert!(peer_a.redo(220.0));
    assert_eq!(drawn_fill(&mut peer_a, 1, 0, 0), RED);
    assert!(!rule_id.is_empty());
}

#[test]
fn drawings_wasm_json_spatial_hidden_shift_undo_lazy_media_and_zh_cn() {
    use rspreadsheet_xlsx::{OpcWriter, ZipCompression};

    let png = b"\x89PNG\r\n\x1a\nWASM_TEST_PNG";
    let mut big_bmp = vec![0u8; 512 * 1024];
    big_bmp[0] = b'B';
    big_bmp[1] = b'M';
    let mut emf = vec![0u8; 48];
    emf[0..4].copy_from_slice(&[0x01, 0x00, 0x00, 0x00]);
    emf[40..44].copy_from_slice(b" EMF");

    let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="bmp" ContentType="image/bmp"/>
  <Default Extension="emf" ContentType="image/x-emf"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let sheet_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#;
    let sheet_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>10</v></c></row></sheetData>
  <drawing r:id="rId1"/>
</worksheet>"#;
    let drawing_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/img1.png"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/big_bmp"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/vec1"/>
</Relationships>"#;
    let drawing_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="Img1"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/><a:srcRect l="20000" t="0" r="10000" b="0"/></xdr:blipFill>
      <xdr:spPr><a:xfrm rot="2700000"/></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="1905000" cy="952500"/>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="3" name="BigBmp"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId2"/></xdr:blipFill>
      <xdr:spPr/>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
  <xdr:oneCellAnchor>
    <xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="952500" cy="476250"/>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="4" name="VectorDiagram"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId3"/></xdr:blipFill>
      <xdr:spPr/>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:oneCellAnchor>
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:sp>
      <xdr:nvSpPr><xdr:cNvPr id="5" name="LabelBox"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr>
      <xdr:spPr><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="EEEEEE"/></a:solidFill></xdr:spPr>
      <xdr:txBody><a:p><a:r><a:t>Nhãn 标签</a:t></a:r></a:p></xdr:txBody>
    </xdr:sp>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#.as_bytes();

    let mut opc = OpcWriter::new();
    opc.add_auto("[Content_Types].xml", content_types).unwrap();
    opc.add_auto("_rels/.rels", root_rels).unwrap();
    opc.add_auto("xl/workbook.xml", wb_xml).unwrap();
    opc.add_auto("xl/_rels/workbook.xml.rels", wb_rels).unwrap();
    opc.add_auto("xl/worksheets/sheet1.xml", sheet_xml).unwrap();
    opc.add_auto("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels)
        .unwrap();
    opc.add_auto("xl/drawings/drawing1.xml", drawing_xml)
        .unwrap();
    opc.add_auto("xl/drawings/_rels/drawing1.xml.rels", drawing_rels)
        .unwrap();
    opc.add_entry("xl/media/img1.png", png, ZipCompression::Stored)
        .unwrap();
    opc.add_entry("xl/media/big_bmp", &big_bmp, ZipCompression::Deflate)
        .unwrap();
    opc.add_entry("xl/media/vec1", &emf, ZipCompression::Deflate)
        .unwrap();
    let xlsx = opc.finish();

    let mut eng = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
    assert!(!eng.has_uncached_formulas());

    // Initial JSON coordinates: default row height 30px, col width 120px.
    // Drawing 0: row 1..3 => yPx=30, hPx=60; col 1..3 => xPx=120, wPx=240.
    let json0 = eng.get_sheet_drawings_json(0);
    assert!(json0.contains("\"kind\":\"picture\""));
    assert!(json0.contains("\"xPx\":120,\"yPx\":30,\"wPx\":240,\"hPx\":60,\"hidden\":false"));
    assert!(json0.contains("\"rotDeg\":45"));
    assert!(json0.contains("\"crop\":{\"left\":0.2,\"top\":0,\"right\":0.1,\"bottom\":0}"));
    assert!(json0.contains("\"mime\":\"image/png\""));
    assert!(json0.contains("\"mime\":\"image/bmp\""));
    assert!(json0.contains("\"mime\":\"image/x-emf\""));
    assert!(json0.contains("\"label\":\"EMF: VectorDiagram\""));
    assert!(json0.contains("\"text\":\"Nhãn 标签\""));

    // Custom row height updates drawing bounds dynamically!
    eng.set_axis_size_native(0, false, &[1, 1], 60.0, 990.0)
        .unwrap();
    let json_resized = eng.get_sheet_drawings_json(0);
    assert!(json_resized.contains("\"xPx\":120,\"yPx\":30,\"wPx\":240,\"hPx\":90,\"hidden\":false"));
    assert!(eng.undo(991.0));

    // On-demand lazy DEFLATE inflation for mediaId 1 (`big_bmp`) returns exact 512 KiB BMP!
    assert_eq!(eng.get_media_mime(0).as_deref(), Some("image/png"));
    assert_eq!(eng.get_media_bytes(0).unwrap(), png);
    assert_eq!(eng.get_media_mime(1).as_deref(), Some("image/bmp"));
    assert_eq!(eng.get_media_bytes(1).unwrap(), big_bmp);
    assert_eq!(eng.get_media_mime(2).as_deref(), Some("image/x-emf"));

    // Hide rows 1..=2 => TwoCell drawing 0 collapses to hPx=0 and hidden=true!
    eng.set_hidden_native(0, false, &[1, 2], true, 1000.0)
        .unwrap();
    let json_hidden = eng.get_sheet_drawings_json(0);
    assert!(json_hidden.contains("\"wPx\":240,\"hPx\":0,\"hidden\":true"));

    // Hide row 5 => OneCell drawing 1 marks hidden=true!
    eng.set_hidden_native(0, false, &[5, 5], true, 1001.0)
        .unwrap();
    let json_onecell_hidden = eng.get_sheet_drawings_json(0);
    assert!(json_onecell_hidden.contains("\"fromRow\":5,\"fromCol\":2"));
    assert!(json_onecell_hidden.contains("\"wPx\":200,\"hPx\":100,\"hidden\":true"));

    // Undo both hides, then insert 2 rows at row 0 => drawing 0 shifts fromRow=3, toRow=5!
    assert!(eng.undo(1002.0));
    assert!(eng.undo(1003.0));
    eng.insert_rows(0, 0, 2, 1004.0);
    let json_shifted = eng.get_sheet_drawings_json(0);
    assert!(json_shifted.contains("\"fromRow\":3,\"fromCol\":1,\"toRow\":5,\"toCol\":3"));
    assert!(json_shifted.contains("\"yPx\":90,\"wPx\":240,\"hPx\":60,\"hidden\":false"));

    // Save `.xlsx` and reload -> shifted drawing + lazy BMP both survive cleanly!
    let saved = eng.save_xlsx_native().unwrap();
    let reloaded = WorkbookEngine::load_bytes_native(&saved, false).unwrap();
    let json_reloaded = reloaded.get_sheet_drawings_json(0);
    assert!(json_reloaded.contains("\"fromRow\":3,\"fromCol\":1,\"toRow\":5,\"toCol\":3"));
    assert_eq!(reloaded.get_media_bytes(1).unwrap(), big_bmp);

    // Undo insert_rows -> restores original row 1..3!
    assert!(eng.undo(1005.0));
    let json_undone = eng.get_sheet_drawings_json(0);
    assert!(json_undone.contains("\"fromRow\":1,\"fromCol\":1,\"toRow\":3,\"toCol\":3"));

    // Verify zh-CN sheet naming and number formatting in WorkbookEngine.
    let mut zh_eng = WorkbookEngine::new("zh-CN");
    assert_eq!(zh_eng.sheet_name(0).as_deref(), Some("工作表1"));
    zh_eng.add_sheet(None);
    assert_eq!(zh_eng.sheet_name(1).as_deref(), Some("工作表2"));
    zh_eng.set_cell_input_native(0, 0, 0, "1234.5", 2000.0).unwrap();
    zh_eng
        .apply_styles_native(0, "0 0 0 0\tfmt=currency", 2001.0)
        .unwrap();
    assert!(zh_eng.get_cell_display(0, 0, 0).contains('¥'));
}

#[test]
fn bug6_wasm_engine_exposes_unsupported_content_json_and_clear_across_eager_and_session_loads() {
    let mut opc = rspreadsheet_xlsx::OpcWriter::with_deflate_level(1);
    opc.add_auto(
        "[Content_Types].xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
    )
    .unwrap();
    opc.add_auto(
        "_rels/.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
    )
    .unwrap();
    opc.add_auto(
        "xl/workbook.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="LockedSheet" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
    )
    .unwrap();
    opc.add_auto(
        "xl/_rels/workbook.xml.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#,
    )
    .unwrap();
    opc.add_auto(
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1"><f>[1]Source!A1</f><v>99</v></c>
      <c r="B1"><f>"[1]Source!A1"</f><v>[1]Source!A1</v></c>
    </row>
  </sheetData>
  <sheetProtection sheet="1"/>
  <controls><control shapeId="1" r:id="rId1" name="Check1"/></controls>
  <oleObjects><oleObject progId="Package" shapeId="2" r:id="rId2"/></oleObjects>
</worksheet>"#,
    )
    .unwrap();
    let bytes = opc.finish();

    let mut eager = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    let eager_json = eager.unsupported_content_json();
    assert_eq!(
        eager_json,
        r#"{"hasUnsupported":true,"protectedSheets":[],"externalFormulaCount":0,"externalFormulaSheets":[],"controlCount":1,"controlSheets":["LockedSheet"],"oleObjectCount":1,"oleObjectSheets":["LockedSheet"],"unshiftedFormulaCount":0,"unshiftedFormulaSheets":[]}"#
    );

    let mut session =
        rspreadsheet_wasm::WorkbookLoadSession::start_native(&bytes, false).unwrap();
    while !session.step_native(32).unwrap() {}
    let streamed = session.finish_native().unwrap();
    assert_eq!(streamed.unsupported_content_json(), eager_json);

    eager.clear_unsupported_content();
    assert_eq!(
        eager.unsupported_content_json(),
        r#"{"hasUnsupported":false,"protectedSheets":[],"externalFormulaCount":0,"externalFormulaSheets":[],"controlCount":0,"controlSheets":[],"oleObjectCount":0,"oleObjectSheets":[],"unshiftedFormulaCount":0,"unshiftedFormulaSheets":[]}"#
    );
}

#[test]
fn bug3_default_1000x26_grid_and_elastic_ensure_grid_emit_zero_trailing_blank_rows() {
    let mut eng = WorkbookEngine::new("vi-VN");
    // WasmBackendAdapter applies the Google Sheets `1,000 × 26` (`A..Z`) virtual viewport floor via `ensure_grid`:
    eng.ensure_grid(0, 1_000, 26);
    let metrics = eng.sheet_metrics(0);
    assert_eq!(metrics[0], 1000.0, "ensure_grid(0, 1000, 26) must materialize 1,000 virtual rows like Google Sheets");
    assert_eq!(metrics[1], 26.0, "blank WorkbookEngine must materialize 26 cols (A..Z)");

    eng.set_cell_input_native(0, 1, 0, "Thành phẩm ệộữẳ", 1000.0)
        .unwrap();
    // Elastic scroll expansion to 2,500 x 40
    eng.ensure_grid(0, 2_500, 40);
    let expanded_metrics = eng.sheet_metrics(0);
    assert_eq!(expanded_metrics[0], 2500.0);
    assert_eq!(expanded_metrics[1], 40.0);

    // 1. CSV export must emit ONLY rows 1..2 (0 trailing blank rows out of 2,500!)
    let csv_bytes = eng.save_csv(0, b',', false);
    let csv_str = std::str::from_utf8(&csv_bytes).unwrap();
    assert_eq!(csv_str, "\r\nThành phẩm ệộữẳ\r\n");

    // 2. XLSX export must NOT materialize trailing blank rows `<row r="1000"` or `<row r="2500"`!
    let xlsx_bytes = eng.save_xlsx_native().unwrap();
    let archive = OpcArchive::read(&xlsx_bytes).unwrap();
    let sheet_xml = std::str::from_utf8(archive.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(sheet_xml.contains(r#"<row r="2""#));
    assert!(!sheet_xml.contains(r#"<row r="3""#));
    assert!(!sheet_xml.contains(r#"<row r="1000""#));
    assert!(!sheet_xml.contains(r#"<row r="2500""#));
}



