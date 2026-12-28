//! Comprehensive Round-1 Bugfix Regression Suite covering every WASM-level defect from `#31` and `#32`.

use std::time::Instant;

use rspreadsheet_wasm::{WasmEngineError, WorkbookEngine};
use rspreadsheet_xlsx::{LoadOptions, OpcArchive, OpcWriter, read_xlsx_bytes};

const NOW: f64 = 1_800_000_000_000.0;

fn fields(pairs: &[(&str, &str)]) -> Vec<String> {
    pairs
        .iter()
        .flat_map(|&(k, v)| [k.to_string(), v.to_string()])
        .collect()
}

fn drawn_fill(e: &mut WorkbookEngine, row: u32, col: u32) -> u32 {
    let len = e.render_viewport(0, 0.0, 0.0, 1200.0, 800.0, 1.0);
    let frame = unsafe { std::slice::from_raw_parts(e.render_buffer_ptr(), len) }.to_vec();
    let frame = rspreadsheet_layout::decode_rsf1_frame(&frame).unwrap();
    let (x, y) = (
        e.col_offset_px(0, col) as f32 + 44.0,
        e.row_offset_px(0, row) as f32 + 28.0,
    );
    frame
        .cells
        .iter()
        .find(|c| c.cmd.x_px == x && c.cmd.y_px == y)
        .map_or(0, |c| c.cmd.bg_argb)
}

fn build_minimal_xlsx(sheet_xml: &[u8], styles_xml: Option<&[u8]>) -> Vec<u8> {
    let mut opc = OpcWriter::new();
    let mut ct = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#,
    );
    if styles_xml.is_some() {
        ct.push_str(
            r#"<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>"#,
        );
    }
    ct.push_str("</Types>");
    opc.add_auto("[Content_Types].xml", ct.as_bytes()).unwrap();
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
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
    )
    .unwrap();
    let mut rels = String::from(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>"#,
    );
    if styles_xml.is_some() {
        rels.push_str(
            r#"<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>"#,
        );
    }
    rels.push_str("</Relationships>");
    opc.add_auto("xl/_rels/workbook.xml.rels", rels.as_bytes())
        .unwrap();
    if let Some(st) = styles_xml {
        opc.add_auto("xl/styles.xml", st).unwrap();
    }
    opc.add_auto("xl/worksheets/sheet1.xml", sheet_xml).unwrap();
    opc.finish()
}

/// #32 #4: `xf0StyleId` must NOT corrupt `cellXfs[0]` with Row 1's Bold+Blue header style after CRDT rematerialization.
#[test]
fn regression_32_4_xf0_style_not_corrupted_after_crdt_rematerialization() {
    let styles = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><name val="Times New Roman"/></font>
    <font><b/><sz val="11"/><name val="Times New Roman"/></font>
  </fonts>
  <fills count="3">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCE6F2"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="1"><border/></borders>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" applyFont="1" applyFill="1"/>
  </cellXfs>
</styleSheet>"#;
    let sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" s="1" t="str"><v>Header</v></c></row>
    <row r="2"><c r="A2" s="0"><v>42</v></c></row>
  </sheetData>
</worksheet>"#;
    let input = build_minimal_xlsx(sheet, Some(styles));

    let mut engine = WorkbookEngine::load_bytes_native(&input, false).unwrap();
    // Force CRDT rematerialization (insert + undo rebuilds `wb.styles` from scratch!)
    engine.insert_rows(0, 5, 1, NOW);
    assert!(engine.undo(NOW + 10.0));

    let saved = engine.save_xlsx_native().unwrap();
    let (wb, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
    // Default cell A2 (s="0") must stay Times New Roman, NOT Bold and NO #DCE6F2 fill!
    let (r1, c0) = wb.sheets[0].cell_ids_at(1, 0).unwrap();
    let st_a2 = wb.styles.get(wb.sheets[0].get_style(r1, c0));
    assert_eq!(st_a2.font_family.as_deref(), Some("Times New Roman"));
    assert!(!st_a2.bold, "xf[0] must not inherit Bold from A1");
    assert_eq!(st_a2.bg_argb, None, "xf[0] must not inherit #DCE6F2 fill from A1");

    // Header A1 must still be Bold + #DCE6F2!
    let (r0, c0) = wb.sheets[0].cell_ids_at(0, 0).unwrap();
    let st_a1 = wb.styles.get(wb.sheets[0].get_style(r0, c0));
    assert!(st_a1.bold);
    assert_eq!(st_a1.bg_argb, Some(0xFFDC_E6F2));
}

/// #32 #5: Single-cell CSE `{=SUM(A1:A3*B1:B3)}` keeps `<f t="array" ref="C1">` without `cm="1"`.
#[test]
fn regression_32_5_single_cell_cse_array_preserved_on_save() {
    let sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>10</v></c><c r="C1"><f t="array" ref="C1">SUM(A1:A3*B1:B3)</f><v>140</v></c></row>
    <row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>20</v></c></row>
    <row r="3"><c r="A3"><v>4</v></c><c r="B3"><v>15</v></c></row>
  </sheetData>
</worksheet>"#;
    let input = build_minimal_xlsx(sheet, None);
    let engine = WorkbookEngine::load_bytes_native(&input, true).unwrap();
    assert_eq!(engine.get_cell_display(0, 0, 2), "140");

    let saved = engine.save_xlsx_native().unwrap();
    let zip = OpcArchive::read(&saved).unwrap();
    let sh = std::str::from_utf8(zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(
        sh.contains(r#"<f t="array" ref="C1">SUM(A1:A3*B1:B3)</f>"#),
        "single-cell CSE must keep t=\"array\" ref=\"C1\": {sh}"
    );
    assert!(
        !sh.contains(r#"cm="1""#),
        "single-cell CSE must not add XLDAPR cm=\"1\": {sh}"
    );
}

/// #32 #8: Typing time `'09:30'` stores numeric fraction + Excel time format (valid under DV `time` and Excel).
#[test]
fn regression_32_8_time_input_stored_as_numeric_fraction_and_format() {
    let mut e = WorkbookEngine::new("en-US");
    e.set_data_validation_native(
        0,
        &[0, 0, 0, 0],
        fields(&[
            ("kind", "time"),
            ("operator", "between"),
            ("formula1", "08:00"),
            ("formula2", "18:00"),
            ("showError", "true"),
            ("errorStyle", "stop"),
        ]),
        (0, 0),
        NOW,
    )
    .unwrap();
    assert!(e.validate_input(0, 0, 0, "09:30").is_none());
    assert!(e.validate_input(0, 0, 0, "19:00").is_some());

    e.set_cell_input_native(0, 0, 0, "09:30", NOW).unwrap();
    e.set_cell_input_native(0, 1, 0, "17:45:30", NOW).unwrap();
    e.set_cell_input_native(0, 2, 0, "2:15 PM", NOW).unwrap();
    // Aspect ratio "16:9" (1-digit right side, no AM/PM) must stay plain text!
    e.set_cell_input_native(0, 3, 0, "16:9", NOW).unwrap();

    let saved = e.save_xlsx_native().unwrap();
    let (wb, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
    match wb.sheets[0].get_value_at(0, 0) {
        rspreadsheet_model::CellValue::Number(v) => assert!((v - 9.5 / 24.0).abs() < 1e-12),
        other => panic!("09:30 must be stored as numeric time fraction, got {other:?}"),
    }
    match wb.sheets[0].get_value_at(1, 0) {
        rspreadsheet_model::CellValue::Number(v) => {
            assert!((v - (17.0 * 3600.0 + 45.0 * 60.0 + 30.0) / 86_400.0).abs() < 1e-12)
        }
        other => panic!("17:45:30 must be stored as numeric time fraction, got {other:?}"),
    }
    match wb.sheets[0].get_value_at(2, 0) {
        rspreadsheet_model::CellValue::Number(v) => assert!((v - 14.25 / 24.0).abs() < 1e-12),
        other => panic!("2:15 PM must be stored as numeric time fraction, got {other:?}"),
    }
    assert!(
        wb.sheets[0].get_value_at(3, 0).as_text().is_some(),
        "16:9 ratio must remain text"
    );
    // Edit text round-trips cleanly as "09:30"
    let info = e.cell_snapshot(0, 0, 0);
    assert!(info.contains("\"editText\":\"09:30\""), "got {info}");
}

/// #32 #9 & #31 #21: `add_subtotals` writes `outlineLevel` (2 detail, 1 group, 0 grand), validates bounds, and keeps group label.
#[test]
fn regression_32_9_and_31_21_subtotals_outline_level_bounds_and_label() {
    let mut e = WorkbookEngine::new("en-US");
    for (r, (g, v)) in [("Grp", "Amt"), ("a", "10"), ("a", "20"), ("b", "30")]
        .iter()
        .enumerate()
    {
        e.set_cell_input_native(0, r as u32, 0, g, NOW).unwrap();
        e.set_cell_input_native(0, r as u32, 1, v, NOW).unwrap();
    }
    let labels = vec!["{} Count".to_string(), "Grand".to_string()];

    // Out-of-bounds group_col / cols must error without inserting rows!
    assert!(
        e.add_subtotals_native(0, &[1, 0, 3, 1], 5, 9, &[7], true, &labels, NOW)
            .is_err()
    );
    assert_eq!(e.get_cell_display(0, 3, 0), "b");

    // Passing group_col inside `cols` (`[0, 1]`) must NOT overwrite the "a Count" / "Grand" label!
    e.add_subtotals_native(0, &[1, 0, 3, 1], 0, 3, &[0, 1], true, &labels, NOW)
        .unwrap();
    assert_eq!(e.get_cell_display(0, 3, 0), "a Count");
    assert_eq!(e.get_cell_display(0, 3, 1), "2");
    assert!(e.get_cell_display(0, 6, 0).contains("Grand"));

    // Check outlineLevel in exported .xlsx: detail rows = 2, group subtotals = 1, grand total = 0 (omitted)
    let saved = e.save_xlsx_native().unwrap();
    let (wb, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
    let level = |r: u32| {
        let rid = wb.sheets[0].rows.id_at(r).unwrap();
        wb.sheets[0].rows.metric_of(rid).outline_level
    };
    assert_eq!(level(0), 0); // header
    assert_eq!(level(1), 2); // detail a
    assert_eq!(level(2), 2); // detail a
    assert_eq!(level(3), 1); // a Count
    assert_eq!(level(4), 2); // detail b
    assert_eq!(level(5), 1); // b Count
    assert_eq!(level(6), 0); // Grand Count
}

/// #31 #1: Color Filter (`column_colors`, `set_filter_color`, fill/font/no-fill + xlsx round-trip).
#[test]
fn regression_31_1_color_filter_end_to_end() {
    let mut e = WorkbookEngine::new("en-US");
    e.set_cell_input_native(0, 0, 0, "Item", NOW).unwrap();
    e.set_cell_input_native(0, 1, 0, "RedFill", NOW).unwrap();
    e.set_cell_input_native(0, 2, 0, "Plain", NOW).unwrap();
    e.set_cell_input_native(0, 3, 0, "BlueFont", NOW).unwrap();
    e.apply_styles_native(0, "1 0 1 0\tbg=FFFF0000", NOW).unwrap();
    e.apply_styles_native(0, "3 0 3 0\tfg=FF0000FF", NOW).unwrap();
    e.set_auto_filter_native(0, &[0, 0, 3, 0], NOW).unwrap();

    let colors_json = e.column_colors(0, 0);
    assert!(colors_json.contains("\"#ff0000\"") || colors_json.contains("\"#FF0000\""), "got {colors_json}");
    assert!(colors_json.contains("\"hasNoFill\":true"), "got {colors_json}");
    assert!(colors_json.contains("\"#0000ff\"") || colors_json.contains("\"#0000FF\""), "got {colors_json}");
    assert!(colors_json.contains("\"hasAutoFont\":true"), "got {colors_json}");

    // Filter by red fill -> only row 1 visible
    e.set_filter_color_native(0, 0, true, Some(0xFFFF_0000), NOW)
        .unwrap();
    assert!(!e.is_row_hidden(0, 1));
    assert!(e.is_row_hidden(0, 2));
    assert!(e.is_row_hidden(0, 3));

    // Round-trip through .xlsx preserves color filter!
    let saved = e.save_xlsx_native().unwrap();
    let reloaded = WorkbookEngine::load_bytes_native(&saved, false).unwrap();
    let rel_colors = reloaded.column_colors(0, 0).to_ascii_lowercase();
    assert!(rel_colors.contains("\"color\":\"#ff0000\""), "got {rel_colors}");
    assert!(!reloaded.is_row_hidden(0, 1));
    assert!(reloaded.is_row_hidden(0, 2));

    // Filter by no fill -> rows 2 and 3 visible, row 1 hidden
    e.set_filter_color_native(0, 0, true, None, NOW).unwrap();
    assert!(e.is_row_hidden(0, 1));
    assert!(!e.is_row_hidden(0, 2));
    assert!(!e.is_row_hidden(0, 3));

    // Filter by blue font -> only row 3 visible
    e.set_filter_color_native(0, 0, false, Some(0xFF00_00FF), NOW)
        .unwrap();
    assert!(e.is_row_hidden(0, 1));
    assert!(e.is_row_hidden(0, 2));
    assert!(!e.is_row_hidden(0, 3));
}

/// #31 #2, #3, #4, #9, #10: `fill_range` merged up/left no panic, `i64` series no panic,
/// `fill_steps` growth negative/0/cap, weekday 5M O(1), merged cells error.
#[test]
fn regression_31_2_3_4_9_10_fill_range_and_fill_steps() {
    // #2: Merged cells filled UP and LEFT without underflow panic
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 2, 0, "M", NOW).unwrap();
        e.merge_native(0, &[2, 0, 2, 1], NOW).unwrap(); // A3:B3 merged
        e.fill_range_native(0, &[1, 0, 2, 1], &[0, 0, 2, 1], "auto", NOW)
            .unwrap();
        assert_eq!(e.get_cell_display(0, 0, 0), "M");

        // Left fill with merged C1:C2
        let mut e_left = WorkbookEngine::new("en-US");
        e_left.set_cell_input_native(0, 0, 2, "L", NOW).unwrap();
        e_left.merge_native(0, &[0, 2, 1, 2], NOW).unwrap();
        e_left
            .fill_range_native(0, &[0, 1, 1, 2], &[0, 0, 1, 2], "auto", NOW)
            .unwrap();
        assert_eq!(e_left.get_cell_display(0, 0, 0), "L");
    }

    // #3: Text ending in huge integer must not panic on i64 multiply overflow
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "A0", NOW).unwrap();
        e.set_cell_input_native(0, 1, 0, "A999999999999999", NOW)
            .unwrap();
        e.fill_range_native(0, &[0, 0, 1, 0], &[0, 0, 1000, 0], "auto", NOW)
            .unwrap();
    }

    // #4: growth with negative start, negative/fractional step, zero stagnation, and huge open-ended linear cap
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "-1", NOW).unwrap();
        let rect = e
            .fill_steps_native(0, &[0, 0, 0, 0], false, "growth", "2", "-100", NOW)
            .unwrap();
        assert_eq!(rect, [0, 0, 6, 0]);
        let got: Vec<String> = (0..=6).map(|r| e.get_cell_display(0, r, 0)).collect();
        assert_eq!(got, ["-1", "-2", "-4", "-8", "-16", "-32", "-64"]);

        // (-100, 0.5, -1)
        let mut e2 = WorkbookEngine::new("en-US");
        e2.set_cell_input_native(0, 0, 0, "-100", NOW).unwrap();
        let r2 = e2
            .fill_steps_native(0, &[0, 0, 0, 0], false, "growth", "0.5", "-1", NOW)
            .unwrap();
        assert_eq!(r2[2], 6);

        // Alternating (1, -2, 100)
        let mut e3 = WorkbookEngine::new("en-US");
        e3.set_cell_input_native(0, 0, 0, "1", NOW).unwrap();
        let r3 = e3
            .fill_steps_native(0, &[0, 0, 0, 0], false, "growth", "-2", "100", NOW)
            .unwrap();
        assert_eq!(r3[2], 6);

        // Degenerate zero / asymptotic stop must fail fast with SeriesNeedsStop
        let mut e4 = WorkbookEngine::new("en-US");
        e4.set_cell_input_native(0, 0, 0, "10", NOW).unwrap();
        assert_eq!(
            e4.fill_steps_native(0, &[0, 0, 0, 0], false, "growth", "0", "-5", NOW),
            Err(WasmEngineError::SeriesNeedsStop)
        );
        e4.set_cell_input_native(0, 0, 0, "100", NOW).unwrap();
        assert_eq!(
            e4.fill_steps_native(0, &[0, 0, 0, 0], false, "growth", "0.5", "0", NOW),
            Err(WasmEngineError::SeriesNeedsStop)
        );

        // Open-ended huge linear series (1..1e9) must fail fast (< 500ms) instead of filling 1M rows
        let mut e5 = WorkbookEngine::new("en-US");
        e5.set_cell_input_native(0, 0, 0, "1", NOW).unwrap();
        let t0 = Instant::now();
        assert_eq!(
            e5.fill_steps_native(0, &[0, 0, 0, 0], false, "linear", "1", "1000000000", NOW),
            Err(WasmEngineError::SeriesNeedsStop)
        );
        assert!(t0.elapsed().as_millis() < 500);
    }

    // #9: O(1) weekday step = 5,000,000 finishes in < 100ms
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "2026-01-05", NOW).unwrap();
        let t0 = Instant::now();
        let _ = e.fill_steps_native(0, &[0, 0, 1, 0], false, "weekday", "5000000", "", NOW);
        assert!(t0.elapsed().as_millis() < 100);
    }

    // #10: fill_steps intersecting merged cells returns MergedCellsInRange
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "1", NOW).unwrap();
        e.merge_native(0, &[1, 0, 2, 0], NOW).unwrap();
        assert_eq!(
            e.fill_steps_native(0, &[0, 0, 3, 0], false, "linear", "1", "", NOW),
            Err(WasmEngineError::MergedCellsInRange)
        );
    }
}

/// #31 #7, #8, #11, #12, #13, #14, #15, #22/#32 #10: SUBTOTAL manual+filter, Goal Seek poles,
/// split_text strict dmy, Sort+AutoFilter, Sort by color unallocated rows, cascading column_values,
/// AutoFilter whitespace, invalid filter operator / inf top.
#[test]
fn regression_31_7_8_11_12_13_14_15_22_data_and_filter_tools() {
    // #7: SUBTOTAL(9, B2:B4) excludes row hidden BOTH manually AND by filter
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "K", NOW).unwrap();
        e.set_cell_input_native(0, 0, 1, "V", NOW).unwrap();
        for (r, (k, v)) in [("a", "10"), ("b", "20"), ("a", "30")].iter().enumerate() {
            e.set_cell_input_native(0, (r + 1) as u32, 0, k, NOW)
                .unwrap();
            e.set_cell_input_native(0, (r + 1) as u32, 1, v, NOW)
                .unwrap();
        }
        e.set_cell_input_native(0, 4, 1, "=SUBTOTAL(9,B2:B4)", NOW)
            .unwrap();
        e.set_hidden_native(0, false, &[2, 2], true, NOW).unwrap(); // hide row "b" manually
        assert_eq!(e.get_cell_display(0, 4, 1), "60"); // SUBTOTAL(9) includes manually hidden
        e.set_auto_filter_native(0, &[0, 0, 3, 1], NOW).unwrap();
        e.filter_column_native(0, 0, Some(vec!["a".to_string()]), NOW)
            .unwrap();
        assert_eq!(e.get_cell_display(0, 4, 1), "40"); // now ALSO filtered out -> MUST exclude!
        e.filter_column_native(0, 0, None, NOW).unwrap();
        assert!(e.is_row_hidden(0, 2)); // manual hide preserved!
        assert_eq!(e.get_cell_display(0, 4, 1), "60");
    }

    // #8: Goal Seek crosses pole on =1/(A1-10) -> 20 and =1/A1 -> 1000
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "0", NOW).unwrap();
        e.set_cell_input_native(0, 0, 1, "=1/(A1-10)", NOW).unwrap();
        let res = e.goal_seek_native(0, (0, 1), 0.1, (0, 0), NOW).unwrap();
        let v = res.expect("goal seek must find root across pole for 1/(A1-10)");
        assert!((v - 20.0).abs() < 1e-4, "expected 20.0, got {v}");

        let mut e2 = WorkbookEngine::new("en-US");
        e2.set_cell_input_native(0, 0, 0, "0", NOW).unwrap();
        e2.set_cell_input_native(0, 0, 1, "=1/A1", NOW).unwrap();
        let res2 = e2.goal_seek_native(0, (0, 1), 0.001, (0, 0), NOW).unwrap();
        let v2 = res2.expect("goal seek must find root across pole for 1/A1");
        assert!((v2 - 1000.0).abs() < 1e-2, "expected 1000.0, got {v2}");
    }

    // #11: split_text strict dmy keeps "12/25/2026" as text in en-US
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "'12/25/2026", NOW).unwrap();
        e.split_text_with_options_native(
            0,
            &[0, 0, 0, 0],
            ",",
            false,
            None,
            None,
            &["dmy".to_string()],
            &[0, 0],
            NOW,
        )
        .unwrap();
        assert_eq!(e.get_cell_display(0, 0, 0), "12/25/2026");
        // Verify stored as Text (not date serial!)
        let snap = e.cell_snapshot(0, 0, 0);
        assert!(snap.contains("\"editText\":\"12/25/2026\"") || snap.contains("\"editText\":\"'12/25/2026\""), "got {snap}");
        let saved = e.save_xlsx_native().unwrap();
        let (wb, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
        assert!(wb.sheets[0].get_value_at(0, 0).as_text().is_some(), "unparseable dmy date must remain text");
    }

    // #12: Sort with active AutoFilter sorts hidden filtered-out rows too
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "N", NOW).unwrap();
        for (i, v) in ["5", "9", "1", "7"].iter().enumerate() {
            e.set_cell_input_native(0, (i + 1) as u32, 0, v, NOW)
                .unwrap();
        }
        e.set_auto_filter_native(0, &[0, 0, 4, 0], NOW).unwrap();
        e.set_filter_condition_native(0, 0, &["greaterThan\t5".to_string()], false, NOW)
            .unwrap();
        // Sort data rows 1..=4 ascending by value (col=0, by=0, desc=0, color=0)
        e.sort_range_native(0, &[1, 0, 4, 0], &[0, 0, 0, 0], &[], NOW)
            .unwrap();
        e.filter_column_native(0, 0, None, NOW).unwrap();
        let vals: Vec<String> = (1..=4).map(|r| e.get_cell_display(0, r, 0)).collect();
        assert_eq!(vals, ["1", "5", "7", "9"]);
    }

    // #13: Sort by Fill color across unallocated trailing rows (rows 98..=101)
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 101, 0, "Red", NOW).unwrap();
        e.apply_styles_native(0, "101 0 101 0\tbg=FFFF0000", NOW)
            .unwrap();
        // Sort by Fill color = 0xFFFF0000 (encoded as color + 1? No, check SortBy::Fill: color_idx = color.checked_sub(1);
        // color = 0 means no-fill on top! Let's sort no-fill to bottom (desc=1, color=0) or fill on top!
        // SortBy::Fill(None) matches no-fill; desc=1 puts no-fill at BOTTOM -> Red moves to row 98!
        e.sort_range_native(0, &[98, 0, 101, 0], &[0, 1, 1, 0], &[], NOW)
            .unwrap();
        assert_eq!(e.get_cell_display(0, 98, 0), "Red");
    }

    // #14: Cascading column_values excludes values hidden by other column filters
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "Region", NOW).unwrap();
        e.set_cell_input_native(0, 0, 1, "City", NOW).unwrap();
        e.set_cell_input_native(0, 1, 0, "N", NOW).unwrap();
        e.set_cell_input_native(0, 1, 1, "Hanoi", NOW).unwrap();
        e.set_cell_input_native(0, 2, 0, "S", NOW).unwrap();
        e.set_cell_input_native(0, 2, 1, "HCMC", NOW).unwrap();
        e.set_auto_filter_native(0, &[0, 0, 2, 1], NOW).unwrap();
        e.filter_column_native(0, 0, Some(vec!["N".to_string()]), NOW)
            .unwrap();
        let city_vals = e.column_values(0, 1);
        assert!(city_vals.contains("Hanoi"), "got {city_vals}");
        assert!(
            !city_vals.contains("HCMC"),
            "cascading filter must hide HCMC: {city_vals}"
        );
    }

    // #15 & #22/#32 #10: AutoFilter whitespace preservation & invalid operator/inf rejection
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "S", NOW).unwrap();
        e.set_cell_input_native(0, 1, 0, " ", NOW).unwrap();
        e.set_cell_input_native(0, 2, 0, "", NOW).unwrap();
        e.set_cell_input_native(0, 3, 0, "x", NOW).unwrap();
        e.set_auto_filter_native(0, &[0, 0, 3, 0], NOW).unwrap();
        e.set_filter_condition_native(0, 0, &["equal\t ".to_string()], false, NOW)
            .unwrap();
        assert!(!e.is_row_hidden(0, 1));
        assert!(e.is_row_hidden(0, 2));
        assert!(e.is_row_hidden(0, 3));

        assert!(
            e.set_filter_condition_native(0, 0, &["bogusOp\t2".to_string()], false, NOW)
                .is_err()
        );
        assert!(
            e.set_filter_condition_native(0, 0, &["top\tinf".to_string()], false, NOW)
                .is_err()
        );
        assert!(
            e.set_filter_condition_native(0, 0, &["topPercent\t150".to_string()], false, NOW)
                .is_err()
        );
    }
}

/// #31 #16, #17, #23, #24, #25: Custom DV dependent recalc, CF Text wildcard escape,
/// CF top rank=0/percent>100, Cut+Paste error restores clip, duplicate_sheet copies DefinedName.
#[test]
fn regression_31_16_17_23_24_25_rules_clip_and_duplicate_sheet() {
    // #16: Custom DV on A1 (`=B1<=50` where B1=`=A1*2`)
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "10", NOW).unwrap();
        e.set_cell_input_native(0, 0, 1, "=A1*2", NOW).unwrap();
        e.set_data_validation_native(
            0,
            &[0, 0, 0, 0],
            fields(&[
                ("kind", "custom"),
                ("formula1", "=B1<=50"),
                ("showError", "true"),
                ("errorStyle", "stop"),
            ]),
            (0, 0),
            NOW,
        )
        .unwrap();
        assert!(e.validate_input(0, 0, 0, "20").is_none());
        assert!(e.validate_input(0, 0, 0, "30").is_some());
    }

    // #17: CF Text contains "*" only highlights "a*b", not "hello"
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "hello", NOW).unwrap();
        e.set_cell_input_native(0, 1, 0, "a*b", NOW).unwrap();
        e.set_conditional_format_native(
            0,
            "",
            &[0, 0, 1, 0],
            fields(&[
                ("kind", "text"),
                ("operator", "contains"),
                ("text", "*"),
                ("style.bgColor", "#FF0000"),
            ]),
            (0, 0),
            NOW,
        )
        .unwrap();
        assert_eq!(drawn_fill(&mut e, 0, 0), 0xFFFF_FFFF);
        assert_eq!(drawn_fill(&mut e, 1, 0), 0xFFFF_0000);
    }

    // #23: CF top rejects rank=0 and percent=true with rank=150
    {
        let mut e = WorkbookEngine::new("en-US");
        assert!(
            e.set_conditional_format_native(
                0,
                "",
                &[0, 0, 2, 0],
                fields(&[("kind", "top"), ("rank", "0"), ("style.bgColor", "#FF0000")]),
                (0, 0),
                NOW,
            )
            .is_err()
        );
        assert!(
            e.set_conditional_format_native(
                0,
                "",
                &[0, 0, 2, 0],
                fields(&[
                    ("kind", "top"),
                    ("rank", "150"),
                    ("percent", "true"),
                    ("style.bgColor", "#FF0000"),
                ]),
                (0, 0),
                NOW,
            )
            .is_err()
        );
    }

    // #24: Cut + failed Paste (PasteDoesNotFit at XFD1) preserves clipboard for subsequent paste
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "X", NOW).unwrap();
        e.set_cell_input_native(0, 0, 1, "Y", NOW).unwrap();
        e.copy_range(0, &[0, 0, 0, 1], true);
        assert_eq!(
            e.paste_native(0, &[0, 16_383, 0, 16_383], "all", "none", false, false, NOW),
            Err(WasmEngineError::PasteDoesNotFit)
        );
        let pasted = e
            .paste_native(0, &[1, 0, 1, 0], "all", "none", false, false, NOW)
            .unwrap();
        assert_eq!(pasted, [1, 0, 1, 1]);
        assert_eq!(e.get_cell_display(0, 1, 0), "X");
        assert_eq!(e.get_cell_display(0, 1, 1), "Y");
        assert_eq!(e.get_cell_display(0, 0, 0), "");
    }

    // #25: duplicate_sheet copies sheet-scoped DefinedName onto duplicated sheet
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_defined_name_native(Some(0), "LocalN", "=Sheet1!$A$1:$A$5", "", NOW)
            .unwrap();
        let dup_idx = e.duplicate_sheet_native(0, NOW).unwrap();
        assert_eq!(dup_idx, 1);
        let names = e.defined_names();
        assert!(names.contains("\"sheet\":0"), "got {names}");
        assert!(
            names.contains("\"sheet\":1"),
            "duplicate_sheet must copy sheet-scoped DefinedName: {names}"
        );
    }
}

/// #31 #19: Concurrent 2-peer CF creation emits strictly unique positive `<cfRule priority>` in `.xlsx`.
#[cfg(feature = "collab")]
#[test]
fn regression_31_19_concurrent_two_peer_cf_unique_positive_priorities() {
    let mut p1 = WorkbookEngine::new("en-US");
    let full = p1.collab_export_delta_native(&[]).unwrap();
    // Auto-allocated peer IDs start at 1; use a distinct peer ID far from parallel tests.
    let mut p2 = WorkbookEngine::join_room_native("en-US", 7_002, &full, NOW).unwrap();

    let cf_fields = |color: &str| fields(&[("kind", "blanks"), ("style.bgColor", color)]);
    p1.set_conditional_format_native(
        0,
        "",
        &[0, 0, 2, 0],
        cf_fields("#FF0000"),
        (0, 0),
        NOW + 1.0,
    )
    .unwrap();
    p2.set_conditional_format_native(
        0,
        "",
        &[0, 0, 2, 0],
        cf_fields("#00FF00"),
        (0, 0),
        NOW + 2.0,
    )
    .unwrap();

    let d1 = p1
        .collab_export_delta_native(&p2.collab_state_vector())
        .unwrap();
    let d2 = p2
        .collab_export_delta_native(&p1.collab_state_vector())
        .unwrap();
    p1.collab_import_delta_native(&d2, NOW + 10.0).unwrap();
    p2.collab_import_delta_native(&d1, NOW + 10.0).unwrap();

    let saved = p1.save_xlsx_native().unwrap();
    let zip = OpcArchive::read(&saved).unwrap();
    let sh = std::str::from_utf8(zip.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(
        sh.contains(r#"priority="1""#) && sh.contains(r#"priority="2""#),
        "concurrent CF rules must export unique positive priorities 1 and 2: {sh}"
    );
    assert_eq!(sh.matches(r#"priority="1""#).count(), 1);
}

#[test]
fn regression_r2_utf8_time_midnight_weekday_overflow_sort_filter_hex_and_dv_spill() {
    // 1. #49 #1: UTF-8 inputs containing ':' must NEVER panic in try_parse_time / DV / cell_snapshot.
    {
        let mut e = WorkbookEngine::new("vi-VN");
        e.set_data_validation_native(
            0,
            &[1, 0, 1, 0],
            fields(&[
                ("kind", "time"),
                ("operator", "between"),
                ("formula1", "08:00"),
                ("formula2", "18:00"),
                ("showError", "true"),
                ("errorStyle", "stop"),
            ]),
            (1, 0),
            NOW,
        )
        .unwrap();

        for raw in ["1:00 chiều", "1:00 giờ", "1:00 tối", "9:30 €", "1:✅"] {
            e.set_cell_input_native(0, 0, 0, raw, NOW).unwrap();
            assert_eq!(e.get_cell_display(0, 0, 0), raw);
            let snap = e.cell_snapshot(0, 0, 0);
            assert!(snap.contains(raw), "snapshot failed for {raw}: {snap}");
            assert!(
                e.validate_input(0, 1, 0, raw).is_some(),
                "time DV must reject non-time UTF-8 string {raw} without panicking"
            );
        }
    }

    // 2. #49 #11: Midnight boundary & fractional seconds in try_parse_time / time_edit_text.
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "23:59:59.99999999999999", NOW)
            .unwrap();
        let snap1 = e.cell_snapshot(0, 0, 0);
        assert!(
            !snap1.contains("01/01/1900"),
            "sub-midnight time must never round to 1.0 (01/01/1900): {snap1}"
        );
        assert!(
            snap1.contains(r#""editText":"23:59:59.999""#),
            "expected time editText for near-midnight: {snap1}"
        );

        e.set_cell_input_native(0, 1, 0, "23:59:59.6", NOW).unwrap();
        let snap2 = e.cell_snapshot(0, 1, 0);
        assert!(
            snap2.contains(r#""editText":"23:59:59.6""#),
            "23:59:59.6 must keep time editText instead of raw float: {snap2}"
        );

        e.set_cell_input_native(0, 2, 0, "09:30:15.5", NOW).unwrap();
        let snap3 = e.cell_snapshot(0, 2, 0);
        assert!(
            snap3.contains(r#""editText":"09:30:15.5""#),
            "09:30:15.5 must preserve fractional second in editText: {snap3}"
        );
    }

    // 3. #49 #2: fill_steps weekday on huge numbers (1e20 / -1e20) must not panic on i64 overflow.
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "1e20", NOW).unwrap();
        let _ = e.fill_steps_native(0, &[0, 0, 2, 0], false, "weekday", "1", "", NOW);
        e.set_cell_input_native(0, 0, 1, "-1e20", NOW).unwrap();
        let _ = e.fill_steps_native(0, &[0, 1, 2, 1], false, "weekday", "-1", "", NOW);
    }

    // 4. #49 #7: sort_range on AutoFilter keeps a row hidden BOTH by hand and by filter fixed in place.
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "Val", NOW).unwrap();
        for (i, v) in ["5", "9", "1", "7"].into_iter().enumerate() {
            e.set_cell_input_native(0, (i + 1) as u32, 0, v, NOW).unwrap();
        }
        e.set_auto_filter_native(0, &[0, 0, 4, 0], NOW).unwrap();
        // Manually hide row 3 (0-based row 3 -> value "1")
        e.set_hidden_native(0, false, &[3, 3], true, NOW).unwrap();
        // Filter > 5 (hides row 1="5" and row 3="1" by filter too)
        e.set_filter_condition_native(0, 0, &["greaterThan\t5".to_string()], false, NOW)
            .unwrap();
        // Sort A2:A5 ascending
        e.sort_range_native(0, &[1, 0, 4, 0], &[0, 0, 0, 0], &[], NOW)
            .unwrap();
        // Clear filter -> row 3 must STILL hold "1" and STILL be hidden by hand!
        e.refresh_filter_native(0, true, NOW).unwrap();
        assert_eq!(e.get_cell_display(0, 3, 0), "1");
        assert!(e.is_row_hidden(0, 3));
        assert!(!e.is_row_hidden(0, 1));
        assert!(!e.is_row_hidden(0, 2));
        assert!(!e.is_row_hidden(0, 4));
    }

    // 5. #49 #10: Custom DV depending on dynamic array spill cells (B5:B6 -> C5=SUM(B5:B6)).
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 4, 0, "10", NOW).unwrap();
        e.set_cell_input_native(0, 5, 0, "20", NOW).unwrap();
        e.set_cell_input_native(0, 4, 1, "=A5:A6*2", NOW).unwrap();
        e.set_cell_input_native(0, 4, 2, "=SUM(B5:B6)", NOW).unwrap();
        assert_eq!(e.get_cell_display(0, 4, 2), "60");
        e.set_data_validation_native(
            0,
            &[5, 0, 5, 0],
            fields(&[
                ("kind", "custom"),
                ("formula1", "=C5<=100"),
                ("showError", "true"),
                ("errorStyle", "stop"),
            ]),
            (5, 0),
            NOW,
        )
        .unwrap();
        assert!(
            e.validate_input(0, 5, 0, "50").is_some(),
            "A6=50 makes B6=100 and C5=120 > 100 so Custom DV must reject"
        );
        assert!(
            e.validate_input(0, 5, 0, "30").is_none(),
            "A6=30 makes B6=60 and C5=80 <= 100 so Custom DV must accept"
        );
    }
}

#[cfg(feature = "collab")]
#[test]
fn regression_r2_xlsx_auto_font_subtotal_outside_af_cse_undo_and_join_room_xf0() {
    use rspreadsheet_xlsx::OpcWriter;

    let wrap_xlsx = |sheet_xml: &[u8], styles_xml: &[u8]| -> Vec<u8> {
        let mut opc = OpcWriter::new();
        opc.add_auto(
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"#,
        )
        .unwrap();
        opc.add_auto(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/workbook.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        )
        .unwrap();
        opc.add_auto(
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"#,
        )
        .unwrap();
        opc.add_auto("xl/styles.xml", styles_xml).unwrap();
        opc.add_auto("xl/worksheets/sheet1.xml", sheet_xml).unwrap();
        opc.finish()
    };

    // 1. #50 #3: Excel <font><color theme="1"/></font> -> hasAutoFont=true, AutoFont filter keeps normal rows.
    {
        let styles = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><color theme="1"/><name val="Calibri"/></font>
    <font><sz val="11"/><color rgb="FFFF0000"/><name val="Calibri"/></font>
  </fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>
  </cellXfs>
</styleSheet>"#;
        let sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c></row>
    <row r="2"><c r="A2" s="0" t="inlineStr"><is><t>Normal1</t></is></c></row>
    <row r="3"><c r="A3" s="0" t="inlineStr"><is><t>Normal2</t></is></c></row>
    <row r="4"><c r="A4" s="1" t="inlineStr"><is><t>Red</t></is></c></row>
  </sheetData>
  <autoFilter ref="A1:A4"/>
</worksheet>"#;
        let bytes = wrap_xlsx(sheet, styles);
        let mut e = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
        let colors_json = e.column_colors(0, 0);
        assert!(
            colors_json.contains(r#""hasAutoFont":true"#),
            "Excel theme=1 font must report hasAutoFont:true: {colors_json}"
        );
        assert!(
            !colors_json.contains(r##""#000000""##),
            "Excel theme=1 font must not appear as explicit #000000: {colors_json}"
        );
        e.set_filter_color_native(0, 0, false, None, NOW).unwrap();
        assert!(!e.is_row_hidden(0, 1));
        assert!(!e.is_row_hidden(0, 2));
        assert!(e.is_row_hidden(0, 3));
    }

    // 2. #49 #5 + #50 #6: SUBTOTAL(9, B2:B6) retains manually hidden row 6 outside AutoFilter A1:B4.
    {
        let styles = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;
        let sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>K</t></is></c><c r="B1" t="inlineStr"><is><t>V</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>a</t></is></c><c r="B2"><v>10</v></c></row>
    <row r="3" hidden="1"><c r="A3" t="inlineStr"><is><t>b</t></is></c><c r="B3"><v>20</v></c></row>
    <row r="4"><c r="A4" t="inlineStr"><is><t>a</t></is></c><c r="B4"><v>30</v></c></row>
    <row r="6" hidden="1"><c r="A6" t="inlineStr"><is><t>z</t></is></c><c r="B6"><v>100</v></c></row>
    <row r="8"><c r="B8"><f>SUBTOTAL(9,B2:B6)</f></c><c r="C8"><f>SUBTOTAL(109,B2:B6)</f></c></row>
  </sheetData>
  <autoFilter ref="A1:B4">
    <filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn>
  </autoFilter>
</worksheet>"#;
        let bytes = wrap_xlsx(sheet, styles);
        let e = WorkbookEngine::load_bytes_native(&bytes, true).unwrap();
        assert_eq!(e.get_cell_display(0, 7, 1), "140");
        assert_eq!(e.get_cell_display(0, 7, 2), "40");
    }

    // 3. #49 #8 + #9 + #50 #5 + #7: Single-cell CSE <f t="array" ref="C1"> survives edit+undo AND join_room;
    //    Times New Roman 12pt Normal font (xf0_style) survives join_room + edit + save_xlsx.
    {
        let styles = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="12"/><name val="Times New Roman"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;
        let sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>10</v></c><c r="C1"><f t="array" ref="C1">SUM(A1:A3*B1:B3)</f><v>140</v></c></row>
    <row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>20</v></c></row>
    <row r="3"><c r="A3"><v>4</v></c><c r="B3"><v>15</v></c></row>
  </sheetData>
</worksheet>"#;
        let bytes = wrap_xlsx(sheet, styles);
        let mut p1 = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();

        // (a) Edit C1 -> Undo -> Save must preserve `<f t="array" ref="C1">` without `cm=`.
        p1.set_cell_input_native(0, 0, 2, "999", NOW).unwrap();
        assert!(p1.undo(NOW + 1.0));
        let saved_undo = p1.save_xlsx_native().unwrap();
        let zip_undo = OpcArchive::read(&saved_undo).unwrap();
        let sh_undo =
            std::str::from_utf8(zip_undo.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(
            sh_undo.contains(r#"<f t="array" ref="C1">"#),
            "CSE array attribute lost after edit+undo: {sh_undo}"
        );
        assert!(
            !sh_undo.contains(r#"cm=""#),
            "legacy single-cell CSE must not emit XLDAPR cm=: {sh_undo}"
        );

        // (b) Peer 2 join_room -> edit B5 -> Save must preserve BOTH CSE array AND Times New Roman 12pt at font[0].
        let delta = p1.collab_export_delta_native(&[]).unwrap();
        let mut p2 = WorkbookEngine::join_room_native("en-US", 7_003, &delta, NOW + 10.0).unwrap();
        p2.set_cell_input_native(0, 4, 1, "hello", NOW + 20.0).unwrap();
        let saved_p2 = p2.save_xlsx_native().unwrap();
        let zip_p2 = OpcArchive::read(&saved_p2).unwrap();
        let sh_p2 = std::str::from_utf8(zip_p2.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        let st_p2 = std::str::from_utf8(zip_p2.get("xl/styles.xml").unwrap()).unwrap();
        assert!(
            sh_p2.contains(r#"<f t="array" ref="C1">"#),
            "CSE array attribute lost after join_room: {sh_p2}"
        );
        assert!(
            st_p2.contains(r#"<font><sz val="12"/><name val="Times New Roman"/></font>"#),
            "xf0_style (Times New Roman 12pt) lost after join_room: {st_p2}"
        );
    }
}

/// #62 #1: `reconcile_formulas_from_collab` must preserve formulas when `is_cse_array` toggles on
/// identical `collab_src`, both across local `undo()` and across 2-peer `collab_import_delta`.
#[test]
fn regression_62_1_reconcile_preserves_formula_when_cse_flag_toggles_same_src() {
    let sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>10</v></c><c r="C1"><f t="array" ref="C1">SUM(A1:A3*B1:B3)</f><v>200</v></c></row>
    <row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>20</v></c></row>
    <row r="3"><c r="A3"><v>4</v></c><c r="B3"><v>30</v></c></row>
  </sheetData>
</worksheet>"#;
    let input = build_minimal_xlsx(sheet, None);

    // 1. Local: re-enter the exact same formula text at C1 (`is_cse_array: true -> false` with
    //    identical `collab_src`), then `undo()` -> formula & `t="array"` must remain intact!
    let mut local = WorkbookEngine::load_bytes_native(&input, true).unwrap();
    assert_eq!(local.get_cell_display(0, 0, 2), "200");
    local
        .set_cell_input_native(0, 0, 2, "=SUM(A1:A3*B1:B3)", NOW)
        .unwrap();
    assert!(local.undo(NOW + 10.0));
    assert_eq!(
        local.get_cell_formula(0, 0, 2).as_deref(),
        Some("=SUM(A1:A3*B1:B3)"),
        "local undo after toggling is_cse_array on same formula must not drop formula"
    );
    let saved_local = local.save_xlsx_native().unwrap();
    let zip_local = OpcArchive::read(&saved_local).unwrap();
    let sh_local =
        std::str::from_utf8(zip_local.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(
        sh_local.contains(r#"<f t="array" ref="C1">SUM(A1:A3*B1:B3)</f>"#),
        "local undo must restore CSE array tag on C1: {sh_local}"
    );

    // 2. Two-peer sync: Peer 1 & Peer 2 start synced with the CSE workbook -> Peer 1 re-enters
    //    `=SUM(A1:A3*B1:B3)` (non-CSE, same `collab_src`) -> Peer 2 imports delta -> Peer 2 keeps
    //    the formula (as non-CSE), and when Peer 1 undoes & syncs, Peer 2 restores `t="array"`!
    #[cfg(feature = "collab")]
    {
        let mut p1 = WorkbookEngine::load_bytes_native(&input, true).unwrap();
        let init_delta = p1.collab_export_delta_native(&[]).unwrap();
        let mut p2 = WorkbookEngine::join_room_native("en-US", 8_102, &init_delta, NOW + 1.0).unwrap();
        assert_eq!(
            p2.get_cell_formula(0, 0, 2).as_deref(),
            Some("=SUM(A1:A3*B1:B3)")
        );

        let p2_sv_before = p2.collab_state_vector();
        p1.set_cell_input_native(0, 0, 2, "=SUM(A1:A3*B1:B3)", NOW + 20.0)
            .unwrap();
        let delta_non_cse = p1.collab_export_delta_native(&p2_sv_before).unwrap();
        p2.collab_import_delta_native(&delta_non_cse, NOW + 25.0)
            .unwrap();

        assert_eq!(
            p2.get_cell_formula(0, 0, 2).as_deref(),
            Some("=SUM(A1:A3*B1:B3)"),
            "peer 2 must not lose formula when remote op clears is_cse_array on same collab_src"
        );
        let saved_p2_plain = p2.save_xlsx_native().unwrap();
        let zip_p2_plain = OpcArchive::read(&saved_p2_plain).unwrap();
        let sh_p2_plain =
            std::str::from_utf8(zip_p2_plain.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(
            sh_p2_plain.contains("<f>SUM(A1:A3*B1:B3)</f>"),
            "peer 2 must export non-CSE <f> formula after remote re-entry: {sh_p2_plain}"
        );

        let p2_sv_mid = p2.collab_state_vector();
        assert!(p1.undo(NOW + 30.0));
        let delta_undo = p1.collab_export_delta_native(&p2_sv_mid).unwrap();
        p2.collab_import_delta_native(&delta_undo, NOW + 35.0)
            .unwrap();
        assert_eq!(
            p2.get_cell_formula(0, 0, 2).as_deref(),
            Some("=SUM(A1:A3*B1:B3)")
        );
        let saved_p2_cse = p2.save_xlsx_native().unwrap();
        let zip_p2_cse = OpcArchive::read(&saved_p2_cse).unwrap();
        let sh_p2_cse =
            std::str::from_utf8(zip_p2_cse.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(
            sh_p2_cse.contains(r#"<f t="array" ref="C1">SUM(A1:A3*B1:B3)</f>"#),
            "peer 2 must restore CSE <f t=\"array\" ref=\"C1\"> after remote undo: {sh_p2_cse}"
        );
    }
}

/// #62 #4: `duplicate_sheet` in collab mode must keep `is_cse_array` on CSE formulas whose sheet
/// references are rewritten by `follow_sheet_copy` (both locally and across 2-peer sync).
#[cfg(feature = "collab")]
#[test]
fn regression_62_4_duplicate_sheet_collab_preserves_cse_array_with_self_sheet_ref() {
    let sheet = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>2</v></c><c r="B1"><v>10</v></c><c r="C1"><f t="array" ref="C1">SUM(Sheet1!A1:A3*Sheet1!B1:B3)</f><v>140</v></c></row>
    <row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>20</v></c></row>
    <row r="3"><c r="A3"><v>4</v></c><c r="B3"><v>15</v></c></row>
  </sheetData>
</worksheet>"#;
    let input = build_minimal_xlsx(sheet, None);
    let mut e = WorkbookEngine::load_bytes_native(&input, true).unwrap();
    let dup_idx = e.duplicate_sheet_native(0, NOW).unwrap();
    assert_eq!(dup_idx, 1);
    assert_eq!(e.get_cell_display(1, 0, 2), "140");

    let saved = e.save_xlsx_native().unwrap();
    let zip = OpcArchive::read(&saved).unwrap();
    let sh2 = std::str::from_utf8(zip.get("xl/worksheets/sheet2.xml").unwrap()).unwrap();
    assert!(
        sh2.contains(r#"<f t="array" ref="C1">SUM(A1:A3*B1:B3)</f>"#),
        "duplicated sheet must preserve CSE t=\"array\" ref=\"C1\" after follow_sheet_copy: {sh2}"
    );
    assert!(
        !sh2.contains(r#"cm=""#),
        "duplicated CSE cell must not emit XLDAPR cm=: {sh2}"
    );

    // Syncing duplicated sheet to a joining peer must also preserve CSE array flag in CRDT!
    #[cfg(feature = "collab")]
    {
        let delta = e.collab_export_delta_native(&[]).unwrap();
        let p2 = WorkbookEngine::join_room_native("en-US", 8_204, &delta, NOW + 10.0).unwrap();
        let saved_p2 = p2.save_xlsx_native().unwrap();
        let zip_p2 = OpcArchive::read(&saved_p2).unwrap();
        let sh2_p2 = std::str::from_utf8(zip_p2.get("xl/worksheets/sheet2.xml").unwrap()).unwrap();
        assert!(
            sh2_p2.contains(r#"<f t="array" ref="C1">SUM(A1:A3*B1:B3)</f>"#),
            "peer 2 must receive CSE t=\"array\" ref=\"C1\" on duplicated sheet: {sh2_p2}"
        );
    }
}

/// #62 #3 (end-to-end Custom Data Validation via `validate_input` for cases a, b, c + direct `B1#`).
#[test]
fn regression_62_3_custom_dv_validate_input_spill_cases_a_b_c() {
    // (a) Newly expanded spill pushes new dependent `D1 = B2*10` into `order`.
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "1", NOW).unwrap(); // A1 = 1
        e.set_cell_input_native(0, 0, 1, "=SEQUENCE(A1)", NOW).unwrap(); // B1 = 1 (1x1, no ghost yet)
        e.set_cell_input_native(0, 0, 3, "=B2*10", NOW).unwrap(); // D1 = B2*10 (initially 0)
        e.set_data_validation_native(
            0,
            &[0, 0, 0, 0],
            fields(&[
                ("kind", "custom"),
                ("formula1", "=D1<=10"),
                ("showError", "true"),
                ("errorStyle", "stop"),
            ]),
            (0, 0),
            NOW,
        )
        .unwrap();
        assert!(e.validate_input(0, 0, 0, "1").is_none());
        assert!(
            e.validate_input(0, 0, 0, "3").is_some(),
            "case (a): A1=3 spills B2=2 -> D1=20 > 10 must be rejected"
        );
    }

    // (b) Typing into an active spill ghost `B6` causes `B5` to `#SPILL!`, rejecting DV `=NOT(ISERROR(B5))`.
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 4, 0, "10", NOW).unwrap(); // A5 = 10
        e.set_cell_input_native(0, 5, 0, "20", NOW).unwrap(); // A6 = 20
        e.set_cell_input_native(0, 4, 1, "=A5:A6*2", NOW).unwrap(); // B5 spills B5:B6
        e.set_data_validation_native(
            0,
            &[5, 1, 5, 1],
            fields(&[
                ("kind", "custom"),
                ("formula1", "=NOT(ISERROR(B5))"),
                ("showError", "true"),
                ("errorStyle", "stop"),
            ]),
            (5, 1),
            NOW,
        )
        .unwrap();
        assert!(
            e.validate_input(0, 5, 1, "99").is_some(),
            "case (b): typing 99 into ghost B6 must trigger #SPILL! on B5 and reject DV"
        );
    }

    // (c) `SpillRef` (`B1#`) reflects overlay spill bounds both in dependent `C1=SUM(B1#)` and directly in DV `=SUM(B1#)<=5`.
    {
        let mut e = WorkbookEngine::new("en-US");
        e.set_cell_input_native(0, 0, 0, "2", NOW).unwrap(); // A1 = 2
        e.set_cell_input_native(0, 0, 1, "=SEQUENCE(A1)", NOW).unwrap(); // B1 spills B1:B2
        e.set_cell_input_native(0, 0, 2, "=SUM(B1#)", NOW).unwrap(); // C1 = 3
        e.set_data_validation_native(
            0,
            &[0, 0, 0, 0],
            fields(&[
                ("kind", "custom"),
                ("formula1", "=C1<=5"),
                ("showError", "true"),
                ("errorStyle", "stop"),
            ]),
            (0, 0),
            NOW,
        )
        .unwrap();
        assert!(e.validate_input(0, 0, 0, "2").is_none());
        assert!(
            e.validate_input(0, 0, 0, "4").is_some(),
            "case (c): A1=4 -> B1# = B1:B4 -> C1=SUM(B1#)=10 > 5 must be rejected"
        );

        // Direct `B1#` inside Custom DV formula itself:
        e.set_data_validation_native(
            0,
            &[0, 0, 0, 0],
            fields(&[
                ("kind", "custom"),
                ("formula1", "=SUM(B1#)<=5"),
                ("showError", "true"),
                ("errorStyle", "stop"),
            ]),
            (0, 0),
            NOW,
        )
        .unwrap();
        assert!(e.validate_input(0, 0, 0, "2").is_none());
        assert!(
            e.validate_input(0, 0, 0, "4").is_some(),
            "case (c-direct): direct =SUM(B1#)<=5 must evaluate against overlay B1:B4 (=10 > 5)"
        );
    }
}
