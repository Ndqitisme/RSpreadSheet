//! Regression tests for Loop 3 `L3-4` in `rspreadsheet-viewer-wasm`:
//! OpenXML `<cfRule type="timePeriod" ...>` highlights local date cells in the zero-calc viewer.

#![forbid(unsafe_code)]

use rspreadsheet_layout::decode_rsf1_frame;
use rspreadsheet_locale::ymd_to_serial;
use rspreadsheet_viewer_wasm::ViewerEngine;
use rspreadsheet_xlsx::OpcWriter;

fn build_xlsx(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, xml) in parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    opc.finish()
}

fn utc_ymdhms_ms(year: i32, month: u32, day: u32, hour: u32, min: u32, sec: u32) -> f64 {
    let serial = ymd_to_serial(year, month, day, false).unwrap() as i64;
    let unix_days = serial - 25_569;
    let total_secs = unix_days * 86_400 + i64::from(hour * 3600 + min * 60 + sec);
    (total_secs as f64) * 1000.0
}

fn build_time_period_viewer_xlsx(date1904: bool) -> Vec<u8> {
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
    let wb_pr = if date1904 {
        "<workbookPr date1904=\"1\"/>"
    } else {
        ""
    };
    let wb_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  {wb_pr}
  <sheets><sheet name="Schedule" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#
    );
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
  <dxfs count="1">
    <dxf><fill><patternFill patternType="solid"><bgColor rgb="FFFFCC00"/><fgColor rgb="FFFFCC00"/></patternFill></fill></dxf>
  </dxfs>
</styleSheet>"#;
    let d27 = ymd_to_serial(2026, 12, 27, date1904).unwrap() as i64;
    let d28 = ymd_to_serial(2026, 12, 28, date1904).unwrap() as i64;
    let d29 = ymd_to_serial(2026, 12, 29, date1904).unwrap() as i64;
    let sheet1 = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" s="1"><v>{d27}</v></c><c r="B1" t="inlineStr"><is><t>D27</t></is></c></row>
    <row r="2"><c r="A2" s="1"><v>{d28}</v></c><c r="B2" t="inlineStr"><is><t>D28</t></is></c></row>
    <row r="3"><c r="A3" s="1"><v>{d29}</v></c><c r="B3" t="inlineStr"><is><t>D29</t></is></c></row>
  </sheetData>
  <conditionalFormatting sqref="A1:A3">
    <cfRule type="timePeriod" timePeriod="today" dxfId="0" priority="1">
      <formula>FLOOR(A1,1)=TODAY()</formula>
    </cfRule>
  </conditionalFormatting>
</worksheet>"#
    );
    build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", &wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles_xml),
        ("xl/worksheets/sheet1.xml", &sheet1),
    ])
}

/// Returns the sorted Y coordinates of cells rendered with `#FFCC00` (`0xFFFFCC00`) fill, along
/// with the Y coordinates of label cells `"D27"`, `"D28"`, `"D29"` in the same rows.
fn highlighted_date_labels(viewer: &mut ViewerEngine) -> Vec<String> {
    let len = viewer.render_viewport(0, 0.0, 0.0, 600.0, 300.0, 1.0, 1.0);
    assert!(len >= 32);
    let decoded = decode_rsf1_frame(&viewer.render_buffer_slice()[..len]).unwrap();
    let highlighted_ys: Vec<i32> = decoded
        .cells
        .iter()
        .filter(|c| c.cmd.bg_argb == 0xFFFF_CC00)
        .map(|c| c.cmd.y_px.round() as i32)
        .collect();
    let mut labels: Vec<String> = decoded
        .cells
        .iter()
        .filter(|c| {
            matches!(c.text.as_str(), "D27" | "D28" | "D29")
                && highlighted_ys.contains(&(c.cmd.y_px.round() as i32))
        })
        .map(|c| c.text.clone())
        .collect();
    labels.sort();
    labels
}

#[test]
fn l3_4_viewer_engine_renders_time_period_cf_across_timezones_and_date_systems() {
    for date1904 in [false, true] {
        let xlsx = build_time_period_viewer_xlsx(date1904);
        let mut viewer = ViewerEngine::new("en-US");
        viewer.load_xlsx_native(&xlsx).unwrap();

        // 1. 2026-12-27T22:00:00Z in Asia/Ho_Chi_Minh (+420 -> 2026-12-28 05:00 local) -> D28
        viewer.set_timezone_offset_minutes(420);
        viewer.set_clock_unix_ms(utc_ymdhms_ms(2026, 12, 27, 22, 0, 0));
        assert_eq!(
            highlighted_date_labels(&mut viewer),
            vec!["D28".to_string()],
            "Asia/Ho_Chi_Minh (+420) date1904={date1904}"
        );

        // 2. Switch to Asia/Shanghai (+480 -> 2026-12-28 06:00 local) -> D28
        viewer.set_timezone_offset_minutes(480);
        assert_eq!(
            highlighted_date_labels(&mut viewer),
            vec!["D28".to_string()],
            "Asia/Shanghai (+480) date1904={date1904}"
        );

        // 3. Switch to UTC (0 -> 2026-12-27 22:00) -> rule_cache invalidates & highlights D27!
        viewer.set_timezone_offset_minutes(0);
        assert_eq!(
            highlighted_date_labels(&mut viewer),
            vec!["D27".to_string()],
            "UTC (0) date1904={date1904}"
        );

        // 4. 2026-12-29T02:00:00Z in America/New_York EST (-300 -> 2026-12-28 21:00 local,
        //    while UTC is already 2026-12-29!) -> highlights D28!
        viewer.set_clock_unix_ms(utc_ymdhms_ms(2026, 12, 29, 2, 0, 0));
        viewer.set_timezone_offset_minutes(-300);
        assert_eq!(
            highlighted_date_labels(&mut viewer),
            vec!["D28".to_string()],
            "America/New_York EST (-300) date1904={date1904}"
        );
    }
}
