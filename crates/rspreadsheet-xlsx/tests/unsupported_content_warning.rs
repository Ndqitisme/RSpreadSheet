//! Regression tests for unsupported `.xlsx` content detection on open:
//! `<controls>` and `<oleObjects>` trigger `UnsupportedContentReport::has_unsupported() == true`,
//! while `<sheetProtection>` and external workbook formulas (`[n]...`) are now preserved losslessly
//! on `.xlsx` save and no longer trigger save warnings.

use rspreadsheet_xlsx::{
    EmptyFormulaSource, LoadOptions, OpcArchive, OpcWriter, UnsupportedContentReport,
    XlsxStreamLoader, clear_unsupported_content, extract_unsupported_content, extract_xf0_style,
    read_xlsx_bytes, write_xlsx_bytes,
};

fn build_multi_sheet_xlsx(sheets: &[(&str, &str)]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);

    let mut overrides = String::new();
    let mut sheet_decls = String::new();
    let mut wb_rels = String::new();
    for (idx, (name, _xml)) in sheets.iter().enumerate() {
        let n = idx + 1;
        overrides.push_str(&format!(
            r#"<Override PartName="/xl/worksheets/sheet{n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>"#
        ));
        sheet_decls.push_str(&format!(
            r#"<sheet name="{name}" sheetId="{n}" r:id="rId{n}"/>"#
        ));
        wb_rels.push_str(&format!(
            r#"<Relationship Id="rId{n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{n}.xml"/>"#
        ));
    }

    let ct = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  {overrides}
</Types>"#
    );
    opc.add_auto("[Content_Types].xml", ct.as_bytes()).unwrap();
    opc.add_auto(
        "_rels/.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
    )
    .unwrap();
    let wb_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>{sheet_decls}</sheets>
</workbook>"#
    );
    opc.add_auto("xl/workbook.xml", wb_xml.as_bytes()).unwrap();
    let rels_xml = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  {wb_rels}
</Relationships>"#
    );
    opc.add_auto("xl/_rels/workbook.xml.rels", rels_xml.as_bytes())
        .unwrap();

    for (idx, (_name, xml)) in sheets.iter().enumerate() {
        let path = format!("xl/worksheets/sheet{}.xml", idx + 1);
        opc.add_auto(&path, xml.as_bytes()).unwrap();
    }

    opc.finish()
}

fn load_via_stream_loader(bytes: Vec<u8>) -> rspreadsheet_model::Workbook {
    let mut loader = XlsxStreamLoader::start(bytes, LoadOptions::default()).unwrap();
    while !loader.step(64).unwrap() {}
    let (wb, _formulas) = loader.finish().unwrap();
    wb
}

#[test]
fn bug6_detects_sheet_protection_start_and_empty_tags() {
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Locked</t></is></c></row></sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1"/>
</worksheet>"#;
    let sheet2 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>
  <sheetProtection sheet="1"></sheetProtection>
</worksheet>"#;
    let sheet3 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>
</worksheet>"#;

    let bytes = build_multi_sheet_xlsx(&[
        ("Orders", sheet1),
        ("Summary", sheet2),
        ("Notes", sheet3),
    ]);

    let (wb_eager, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let rep_eager = extract_unsupported_content(&wb_eager);
    let wb_stream = load_via_stream_loader(bytes);
    let rep_stream = extract_unsupported_content(&wb_stream);

    assert_eq!(rep_eager, rep_stream);
    assert!(!rep_eager.has_unsupported());
    assert!(rep_eager.protected_sheets.is_empty());
    assert_eq!(rep_eager.external_formula_count, 0);
    assert_eq!(rep_eager.control_count, 0);
    assert_eq!(rep_eager.ole_object_count, 0);
}

#[test]
fn bug6_detects_external_formulas_including_shared_and_ignores_string_literals() {
    let ext_sheet = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>[1]Sheet1!A:A</f><v>10</v></c>
      <c r="B1"><f>'[2]Sheet 1'!B2</f><v>20</v></c>
      <c r="C1"><f>SUM([1]Sheet1!A1:A10)+'[3]My ''Q1'' Sheet'!C5</f><v>30</v></c>
    </row>
    <row r="2">
      <c r="A2"><v>100</v></c>
      <c r="B2"><f t="shared" ref="B2:B4" si="0">VLOOKUP(A2,[1]Prices!A:B,2,0)</f><v>5</v></c>
    </row>
    <row r="3">
      <c r="A3"><v>200</v></c>
      <c r="B3"><f t="shared" si="0"/><v>6</v></c>
    </row>
    <row r="4">
      <c r="A4"><v>300</v></c>
      <c r="B4"><f t="shared" si="0"/><v>7</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let clean_sheet = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>"[1]Sheet1!A:A"</f><v>[1]Sheet1!A:A</v></c>
      <c r="B1"><f>IF(1=1,"'[2]Sheet 1'!B2","ok")</f><v>'[2]Sheet 1'!B2</v></c>
      <c r="C1"><f>SUM(Table1[1])</f><v>0</v></c>
      <c r="D1"><f>SUM(A2:A10)</f><v>0</v></c>
      <c r="E1"><f>"quoted ""[1]Sheet1!A1"" text"</f><v>x</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let bytes = build_multi_sheet_xlsx(&[
        ("ExternalData", ext_sheet),
        ("CleanFormulas", clean_sheet),
    ]);

    let (wb_eager, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let rep_eager = extract_unsupported_content(&wb_eager);
    let wb_stream = load_via_stream_loader(bytes);
    let rep_stream = extract_unsupported_content(&wb_stream);

    assert_eq!(rep_eager, rep_stream);
    assert!(!rep_eager.has_unsupported());
    assert_eq!(rep_eager.external_formula_count, 0);
    assert!(rep_eager.external_formula_sheets.is_empty());
    assert!(rep_eager.protected_sheets.is_empty());
    assert_eq!(rep_eager.control_count, 0);
    assert_eq!(rep_eager.ole_object_count, 0);
}

#[test]
fn bug6_detects_controls_and_ole_objects_direct_and_alternate_content_without_double_counting() {
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet
  xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
  xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
  <sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>
  <controls>
    <control shapeId="1025" r:id="rId1" name="CheckBox1"/>
    <mc:AlternateContent>
      <mc:Choice Requires="x14">
        <control shapeId="1026" r:id="rId2" name="Button1">
          <controlPr defaultSize="0"/>
        </control>
      </mc:Choice>
      <mc:Fallback>
        <control shapeId="1026" r:id="rId2" name="Button1"/>
      </mc:Fallback>
    </mc:AlternateContent>
  </controls>
  <mc:AlternateContent>
    <mc:Choice Requires="x14">
      <oleObjects>
        <oleObject progId="Package" shapeId="2001" r:id="rId3">
          <objectPr defaultSize="0"/>
        </oleObject>
      </oleObjects>
    </mc:Choice>
    <mc:Fallback>
      <oleObjects>
        <oleObject progId="Package" shapeId="2001" r:id="rId3"/>
      </oleObjects>
    </mc:Fallback>
  </mc:AlternateContent>
</worksheet>"#;

    let sheet2 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet
  xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><v>2</v></c></row></sheetData>
  <oleObjects>
    <oleObject progId="Word.Document.12" shapeId="3001" r:id="rId1"/>
    <oleObject progId="AcroExch.Document" shapeId="3002" r:id="rId2"/>
  </oleObjects>
</worksheet>"#;

    let bytes = build_multi_sheet_xlsx(&[
        ("ControlsSheet", sheet1),
        ("Attachments", sheet2),
    ]);

    let (wb_eager, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let rep_eager = extract_unsupported_content(&wb_eager);
    let wb_stream = load_via_stream_loader(bytes);
    let rep_stream = extract_unsupported_content(&wb_stream);

    assert_eq!(rep_eager, rep_stream);
    assert!(rep_eager.has_unsupported());
    assert_eq!(rep_eager.control_count, 2);
    assert_eq!(rep_eager.control_sheets, vec!["ControlsSheet".to_string()]);
    assert_eq!(rep_eager.ole_object_count, 3);
    assert_eq!(
        rep_eager.ole_object_sheets,
        vec!["ControlsSheet".to_string(), "Attachments".to_string()]
    );
}

#[test]
fn bug6_clean_xlsx_has_no_warning_and_export_strips_sidecar_and_clear_works() {
    let clean = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>123</v></c></row></sheetData>
</worksheet>"#;
    let clean_bytes = build_multi_sheet_xlsx(&[("Clean", clean)]);
    let (wb_clean, _) = read_xlsx_bytes(&clean_bytes, &LoadOptions::default()).unwrap();
    let rep_clean = extract_unsupported_content(&wb_clean);
    assert_eq!(rep_clean, UnsupportedContentReport::default());
    assert!(!rep_clean.has_unsupported());

    // Now verify round-trip export strips internal sidecar and clear_unsupported_content works
    let with_ctrl = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><f>[1]Other!A1</f><v>9</v></c></row></sheetData>
  <sheetProtection sheet="1"/>
  <controls><control shapeId="1" r:id="rId1" name="Check1"/></controls>
</worksheet>"#;
    let ctrl_bytes = build_multi_sheet_xlsx(&[("Locked", with_ctrl)]);
    let (mut wb, _) = read_xlsx_bytes(&ctrl_bytes, &LoadOptions::default()).unwrap();
    let rep = extract_unsupported_content(&wb);
    assert!(rep.has_unsupported());
    assert_eq!(rep.control_count, 1);
    assert!(rep.protected_sheets.is_empty());
    assert_eq!(rep.external_formula_count, 0);
    let xf0_before = extract_xf0_style(&wb);

    let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let archive = OpcArchive::read(&saved).unwrap();
    assert!(archive.get("__rspreadsheet_internal__/roundtrip_meta.xml").is_none());

    let (reopened, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
    assert!(!extract_unsupported_content(&reopened).has_unsupported());

    clear_unsupported_content(&mut wb);
    assert!(!extract_unsupported_content(&wb).has_unsupported());
    assert_eq!(extract_xf0_style(&wb), xf0_before);
}
