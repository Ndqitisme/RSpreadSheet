//! RED-FIRST regression tests for Loop 3 audit findings (`L3-3` and `L3-8`).

#![forbid(unsafe_code)]

use rspreadsheet_locale::ymd_to_serial;
use rspreadsheet_wasm::{WorkbookEngine, WorkbookLoadSession};
use rspreadsheet_xlsx::OpcWriter;

fn build_xlsx(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, xml) in parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    opc.finish()
}

fn minimal_styles_xml() -> &'static str {
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#
}

fn utc_ymdhms_ms(year: i32, month: u32, day: u32, hour: u32, min: u32, sec: u32) -> f64 {
    let serial = ymd_to_serial(year, month, day, false).unwrap() as i64;
    let unix_days = serial - 25_569;
    let total_secs = unix_days * 86_400 + i64::from(hour * 3600 + min * 60 + sec);
    (total_secs as f64) * 1000.0
}

fn load_via_session(bytes: &[u8], recalculate: bool) -> WorkbookEngine {
    let mut session = WorkbookLoadSession::start_native(bytes, recalculate).unwrap();
    while !session.step_native(4096).unwrap() {}
    let mut eng = session.finish_native().unwrap();
    eng.set_locale("en-US");
    eng
}

fn build_uncached_volatile_xlsx() -> Vec<u8> {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    // Library-generated workbook: `<f>TODAY()</f>` and `<f>NOW()</f>` WITHOUT cached `<v>`.
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="5">
      <c r="A5"><f>TODAY()</f></c>
      <c r="B5"><f>YEAR(A5)*10000+MONTH(A5)*100+DAY(A5)</f></c>
      <c r="C5"><f>NOW()</f></c>
      <c r="D5"><f>HOUR(C5)</f></c>
    </row>
  </sheetData>
</worksheet>"#;
    build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", sheet1),
    ])
}

// ============================================================================
// L3-3: Uncached `TODAY()` / `NOW()` on load must update when timezone & clock
//       are configured in either order (or overridden after initial finish),
//       while preserving file-cached `<v>` volatile cells when `recalculate=false`.
// ============================================================================
#[test]
fn l3_3_uncached_today_now_recalculates_across_timezones_and_orders_while_preserving_cached() {
    let bytes = build_uncached_volatile_xlsx();

    let cases: &[(i32, f64, &str, &str, &str)] = &[
        // Asia/Ho_Chi_Minh (+420): 2026-12-27T22:00:00Z -> 2026-12-28 05:00 local
        (
            420,
            utc_ymdhms_ms(2026, 12, 27, 22, 0, 0),
            "20261228",
            "5",
            "Asia/Ho_Chi_Minh +420",
        ),
        // Asia/Shanghai (+480): 2026-12-27T22:00:00Z -> 2026-12-28 06:00 local
        (
            480,
            utc_ymdhms_ms(2026, 12, 27, 22, 0, 0),
            "20261228",
            "6",
            "Asia/Shanghai +480",
        ),
        // UTC (0): 2026-12-27T22:00:00Z -> 2026-12-27 22:00 UTC
        (
            0,
            utc_ymdhms_ms(2026, 12, 27, 22, 0, 0),
            "20261227",
            "22",
            "UTC 0",
        ),
        // America/New_York EST (-300): 2026-12-29T02:00:00Z -> 2026-12-28 21:00 local
        (
            -300,
            utc_ymdhms_ms(2026, 12, 29, 2, 0, 0),
            "20261228",
            "21",
            "America/New_York EST -300",
        ),
        // America/New_York EDT (-240): 2026-07-15T02:00:00Z -> 2026-07-14 22:00 local
        (
            -240,
            utc_ymdhms_ms(2026, 7, 15, 2, 0, 0),
            "20260714",
            "22",
            "America/New_York EDT -240",
        ),
    ];

    for &(tz, clock_ms, exp_ymd, exp_hour, label) in cases {
        // Order A: `set_timezone_offset_minutes` -> `set_clock_unix_ms` (`recalculate = false`)
        let mut eng_a = load_via_session(&bytes, false);
        eng_a.set_timezone_offset_minutes(tz);
        eng_a.set_clock_unix_ms(clock_ms);
        assert_eq!(
            eng_a.get_cell_display(0, 4, 1),
            exp_ymd,
            "Order A (tz->clock) B5 mismatch for {label}"
        );
        assert_eq!(
            eng_a.get_cell_display(0, 4, 3),
            exp_hour,
            "Order A (tz->clock) D5 mismatch for {label}"
        );

        // Order B: `set_clock_unix_ms` -> `set_timezone_offset_minutes` (`recalculate = false`)
        let mut eng_b = load_via_session(&bytes, false);
        eng_b.set_clock_unix_ms(clock_ms);
        eng_b.set_timezone_offset_minutes(tz);
        assert_eq!(
            eng_b.get_cell_display(0, 4, 1),
            exp_ymd,
            "Order B (clock->tz) B5 mismatch for {label}"
        );
        assert_eq!(
            eng_b.get_cell_display(0, 4, 3),
            exp_hour,
            "Order B (clock->tz) D5 mismatch for {label}"
        );

        // Order C: `WorkbookLoadSession.finish()` seeds host tz + future `Date.now()`, then
        // `WasmBackendAdapter` / caller overrides with `(tz, clock_ms)` where `clock_ms < Date.now()`.
        let mut eng_c = load_via_session(&bytes, false);
        eng_c.set_timezone_offset_minutes(420);
        eng_c.set_clock_unix_ms(utc_ymdhms_ms(2027, 6, 1, 12, 0, 0));
        eng_c.set_timezone_offset_minutes(tz);
        eng_c.set_clock_unix_ms(clock_ms);
        assert_eq!(
            eng_c.get_cell_display(0, 4, 1),
            exp_ymd,
            "Order C (override after finish) B5 mismatch for {label}"
        );
        assert_eq!(
            eng_c.get_cell_display(0, 4, 3),
            exp_hour,
            "Order C (override after finish) D5 mismatch for {label}"
        );
    }

    // Preservation check: file-cached `<f>TODAY()</f><v>45000</v>` (`2023-03-15`) MUST NOT be
    // clobbered when `recalculate = false`, even alongside an uncached non-volatile formula!
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let mixed_sheet = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>TODAY()</f><v>45000</v></c>
      <c r="B1"><f>YEAR(A1)</f></c>
      <c r="C1"><f>1+1</f></c>
    </row>
  </sheetData>
</worksheet>"#;
    let mixed_bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", mixed_sheet),
    ]);
    let mut mixed_eng = load_via_session(&mixed_bytes, false);
    mixed_eng.set_timezone_offset_minutes(420);
    mixed_eng.set_clock_unix_ms(utc_ymdhms_ms(2026, 12, 27, 22, 0, 0));
    mixed_eng.set_timezone_offset_minutes(-300);
    assert_eq!(
        mixed_eng.get_cell_display(0, 0, 0),
        "45000",
        "file-cached TODAY() <v>45000</v> must remain intact on recalculate=false"
    );
    assert_eq!(
        mixed_eng.get_cell_display(0, 0, 1),
        "2023",
        "uncached YEAR(A1) must read A1's preserved cached <v>45000</v> (2023)"
    );
    assert_eq!(mixed_eng.get_cell_display(0, 0, 2), "2");
}

// ============================================================================
// L3-8: Same-workbook paste fallback after `Ctrl+X` + `Ctrl+V` consumes
//       `self.clip` preserves valid `[1..=N]` external formulas with 0 notice,
//       while rejecting out-of-range `[9]` and keeping cross-workbook paste guards.
// ============================================================================
#[test]
fn l3_8_same_workbook_paste_preserves_valid_external_formulas_after_cut_consumes_clip() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#;
    let ext_link = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
    <sheetDataSet>
      <sheetData sheetId="0">
        <row r="1"><cell r="A1"><v>42</v></cell></row>
        <row r="2"><cell r="A2"><v>99</v></cell></row>
      </sheetData>
    </sheetDataSet>
  </externalBook>
</externalLink>"#;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Price.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="2">
      <c r="A2"><f>[1]Sheet1!$A$1</f><v>42</v></c>
      <c r="B2"><f>[1]Sheet1!A1</f><v>42</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/externalLinks/externalLink1.xml", ext_link),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ]);

    let mut eng = load_via_session(&bytes, false);
    assert_eq!(eng.external_link_count(), 1);

    // 1. `Ctrl+X` on A2:B2 -> first `Ctrl+V` (`paste_native`) moves to C2:D2 and consumes `self.clip`.
    eng.copy_range(0, &[1, 0, 1, 1], true);
    let moved = eng
        .paste_native(0, &[1, 2, 1, 3], "all", "none", false, false, 1000.0)
        .unwrap();
    assert_eq!(moved, vec![1, 2, 1, 3]);
    assert_eq!(eng.get_cell_formula(0, 1, 2).as_deref(), Some("=[1]Sheet1!$A$1"));
    assert_eq!(eng.get_cell_display(0, 1, 2), "42");
    assert_eq!(eng.get_cell_formula(0, 1, 3).as_deref(), Some("=[1]Sheet1!A1"));
    assert_eq!(eng.get_cell_display(0, 1, 3), "42");

    // `self.clip` is now empty: a second `paste_native` returns `[]`.
    let empty_second = eng
        .paste_native(0, &[2, 2, 2, 3], "all", "none", false, false, 1500.0)
        .unwrap();
    assert!(empty_second.is_empty());

    // 2. Second `Ctrl+V` inside the SAME workbook (`paste_cells_same_workbook_native`, origin C2=[1,2]
    //    pasted 1 row down to C3:D3=[2,2,2,3]) preserves `[1]` external formulas live with 0 notice!
    eng.paste_cells_same_workbook_native(
        0,
        &[2, 2, 2, 3],
        &[1, 2],
        "=[1]Sheet1!$A$1\t=[1]Sheet1!A1",
        "",
        &[],
        "all",
        "none",
        false,
        false,
        2000.0,
    )
    .unwrap();
    assert_eq!(
        eng.take_last_paste_notice_json(),
        "",
        "same-workbook paste must NOT emit EXTERNAL_FORMULA_PASTED_AS_VALUES"
    );
    assert_eq!(
        eng.get_cell_formula(0, 2, 2).as_deref(),
        Some("=[1]Sheet1!$A$1")
    );
    assert_eq!(eng.get_cell_display(0, 2, 2), "42");
    assert_eq!(
        eng.get_cell_formula(0, 2, 3).as_deref(),
        Some("=[1]Sheet1!A2"),
        "relative external reference must shift 1 row down to A2"
    );
    assert_eq!(eng.get_cell_display(0, 2, 3), "99");

    // 3. Unparseable same-workbook formula with valid `[1]` external ref remains a verbatim formula.
    eng.paste_cells_same_workbook_native(
        0,
        &[4, 2, 4, 2],
        &[4, 2],
        "=SUM([1]!Bang[Gia])",
        "",
        &[],
        "all",
        "none",
        false,
        false,
        2500.0,
    )
    .unwrap();
    assert_eq!(
        eng.get_cell_formula(0, 4, 2).as_deref(),
        Some("=SUM([1]!Bang[Gia])")
    );
    assert_eq!(eng.take_last_paste_notice_json(), "");

    // 4. Out-of-range `[9]`, `[0]`, and non-numeric `[Book.xlsx]` MUST STILL fail with
    //    `[WASM_INVALID_EXTERNAL_LINK]` even on `paste_cells_same_workbook_native`!
    for bad in [
        "=[9]Sheet1!A1",
        "=[0]Sheet1!A1",
        "='[Book.xlsx]Sheet1'!A1",
        "=SUM('[9]Sales'!Bang[Gia])",
    ] {
        let err = eng
            .paste_cells_same_workbook_native(
                0,
                &[6, 0, 6, 0],
                &[0, 0],
                bad,
                "",
                &[],
                "all",
                "none",
                false,
                false,
                3000.0,
            )
            .expect_err("invalid external link must be rejected");
        assert!(
            err.to_string().contains("WASM_INVALID_EXTERNAL_LINK"),
            "input {bad} expected WASM_INVALID_EXTERNAL_LINK, got: {err}"
        );
    }

    // 5. Cross-workbook `paste_cells_native` (`same_workbook == false`) contracts remain intact:
    //    - `values_tsv = None` rejects `=[1]Sheet1!A1`
    //    - `values_tsv = Some("42")` downgrades to static `"42"` + emits notice!
    let cross_no_vals = eng
        .paste_cells_native(
            0,
            &[7, 0, 7, 0],
            &[0, 0],
            "=[1]Sheet1!A1",
            None,
            "",
            &[],
            "all",
            "none",
            false,
            false,
            3500.0,
        )
        .expect_err("cross-workbook paste without values must reject foreign [1]");
    assert!(cross_no_vals.to_string().contains("WASM_INVALID_EXTERNAL_LINK"));

    eng.paste_cells_native(
        0,
        &[7, 0, 7, 0],
        &[0, 0],
        "=[1]Sheet1!A1",
        Some("42"),
        "",
        &[],
        "all",
        "none",
        false,
        false,
        4000.0,
    )
    .unwrap();
    assert_eq!(eng.get_cell_formula(0, 7, 0), None);
    assert_eq!(eng.get_cell_display(0, 7, 0), "42");
    assert_eq!(
        eng.take_last_paste_notice_json(),
        r#"{"code":"EXTERNAL_FORMULA_PASTED_AS_VALUES","count":1}"#
    );
}

#[test]
fn l3_3_cached_dynamic_array_spill_ghosts_survive_uncached_load_tz_clock_and_first_edit() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>
</Relationships>"#;
    let metadata_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
  <metadataTypes count="1">
    <metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>
  </metadataTypes>
  <futureMetadata name="XLDAPR" count="1">
    <bk><extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>
  </futureMetadata>
  <cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>
</metadata>"#;

    // Case (a) + (c): uncached `A1 = TODAY()` + cached `C1:C2 = SEQUENCE(2,1)` (`1, 2`)
    // + cached volatile-dependent `D1:D2 = SEQUENCE(2,1,DAY(A1))` (`25, 26`)
    let sheet_a = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>TODAY()</f></c>
      <c r="B1"><f>DAY(A1)</f></c>
      <c r="C1" cm="1"><f t="array" ref="C1:C2">_xlfn.SEQUENCE(2,1)</f><v>1</v></c>
      <c r="D1" cm="1"><f t="array" ref="D1:D2">_xlfn.SEQUENCE(2,1,DAY(A1))</f><v>25</v></c>
    </row>
    <row r="2">
      <c r="C2"><v>2</v></c>
      <c r="D2"><v>26</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let bytes_a = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/metadata.xml", metadata_xml),
        ("xl/worksheets/sheet1.xml", sheet_a),
    ]);

    let mut eng_a = load_via_session(&bytes_a, false);
    eng_a.set_timezone_offset_minutes(420);
    eng_a.set_clock_unix_ms(utc_ymdhms_ms(2026, 12, 27, 22, 0, 0));
    assert_eq!(eng_a.get_cell_display(0, 0, 1), "28");
    assert_eq!(eng_a.get_cell_display(0, 0, 2), "1", "C1 anchor on open");
    assert_eq!(
        eng_a.get_cell_display(0, 1, 2),
        "2",
        "Case (a): C2 cached spill ghost must NOT be wiped blank on TZ/clock seeding!"
    );
    assert_eq!(eng_a.get_cell_display(0, 0, 3), "28", "D1 volatile spill");
    assert_eq!(eng_a.get_cell_display(0, 1, 3), "29", "D2 volatile spill");

    // Unrelated edit Z1 = 99 must also keep C1:C2 spilled (`1, 2`)!
    eng_a.set_cell_input_native(0, 0, 25, "99", 5000.0).unwrap();
    assert_eq!(eng_a.get_cell_display(0, 0, 2), "1");
    assert_eq!(
        eng_a.get_cell_display(0, 1, 2),
        "2",
        "Case (a) after edit: C2 must stay 2"
    );

    // Case (b): uncached non-volatile `A1 = 1+1` + cached `C1:C2 = SEQUENCE(2,1)` (`1, 2`)
    let sheet_b = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>1+1</f></c>
      <c r="C1" cm="1"><f t="array" ref="C1:C2">_xlfn.SEQUENCE(2,1)</f><v>1</v></c>
    </row>
    <row r="2">
      <c r="C2"><v>2</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let bytes_b = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/metadata.xml", metadata_xml),
        ("xl/worksheets/sheet1.xml", sheet_b),
    ]);

    let mut eng_b = load_via_session(&bytes_b, false);
    assert_eq!(eng_b.get_cell_display(0, 0, 0), "2");
    assert_eq!(eng_b.get_cell_display(0, 0, 2), "1");
    assert_eq!(eng_b.get_cell_display(0, 1, 2), "2");

    // First unrelated edit `Z1 = 99` must re-spill `C1:C2` instead of wiping `C2` blank!
    eng_b.set_cell_input_native(0, 0, 25, "99", 5000.0).unwrap();
    assert_eq!(eng_b.get_cell_display(0, 0, 2), "1");
    assert_eq!(
        eng_b.get_cell_display(0, 1, 2),
        "2",
        "Case (b): C2 spill ghost must NOT become permanently blank on first unrelated edit!"
    );

    // Editing `C2` directly (`C2 = 777`) on a fresh load must trigger `#SPILL!` on `C1`!
    let mut eng_b2 = load_via_session(&bytes_b, false);
    eng_b2.set_cell_input_native(0, 1, 2, "777", 5000.0).unwrap();
    assert_eq!(eng_b2.get_cell_display(0, 1, 2), "777");
    assert_eq!(eng_b2.get_cell_display(0, 0, 2), "#SPILL!");
}

#[test]
fn l3_8_paste_values_with_leading_equals_preserves_literal_text() {
    let mut eng = WorkbookEngine::new("en-US");
    eng.paste_cells_same_workbook_native(
        0,
        &[0, 0, 0, 4],
        &[0, 0],
        "=abc\t=1+1\t=[9]Sheet1!A1\t'007\t''007",
        "",
        &[],
        "values",
        "none",
        false,
        false,
        1000.0,
    )
    .unwrap();
    assert_eq!(eng.get_cell_formula(0, 0, 0), None);
    assert_eq!(eng.get_cell_display(0, 0, 0), "=abc");
    assert_eq!(eng.get_cell_formula(0, 0, 1), None);
    assert_eq!(eng.get_cell_display(0, 0, 1), "=1+1");
    assert_eq!(eng.get_cell_formula(0, 0, 2), None);
    assert_eq!(eng.get_cell_display(0, 0, 2), "=[9]Sheet1!A1");
    assert_eq!(eng.get_cell_formula(0, 0, 3), None);
    assert_eq!(eng.get_cell_display(0, 0, 3), "007");
    assert_eq!(eng.get_cell_formula(0, 0, 4), None);
    assert_eq!(eng.get_cell_display(0, 0, 4), "'007");

    eng.paste_cells_native(
        0,
        &[1, 0, 1, 3],
        &[0, 0],
        "=abc\t=1+1\t=[9]Sheet1!A1\t'007",
        None,
        "",
        &[],
        "values",
        "none",
        false,
        false,
        2000.0,
    )
    .unwrap();
    assert_eq!(eng.get_cell_formula(0, 1, 0), None);
    assert_eq!(eng.get_cell_display(0, 1, 0), "=abc");
    assert_eq!(eng.get_cell_formula(0, 1, 1), None);
    assert_eq!(eng.get_cell_display(0, 1, 1), "=1+1");
    assert_eq!(eng.get_cell_formula(0, 1, 2), None);
    assert_eq!(eng.get_cell_display(0, 1, 2), "=[9]Sheet1!A1");
    assert_eq!(eng.get_cell_formula(0, 1, 3), None);
    assert_eq!(eng.get_cell_display(0, 1, 3), "007");
}
