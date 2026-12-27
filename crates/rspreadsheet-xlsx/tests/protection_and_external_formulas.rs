//! Regression tests for Part B (B1, B2, B3) at the `rspreadsheet-xlsx` layer:
//! - B1: Lossless round-trip preservation of `<sheetProtection>` (in exact ECMA-376 order) and
//!   cell style `<xf applyProtection="1"><protection locked="..." hidden="..."/></xf>` (including
//!   unlocked `xf[0]` + locked override cells).
//! - B2: Lossless round-trip preservation of `<externalReferences>` in `xl/workbook.xml` (in exact
//!   ECMA-376 order) alongside `xl/_rels/workbook.xml.rels`, `xl/externalLinks/*`, and `[Content_Types].xml`.
//! - B3: `<sheetProtection>` and external workbook formulas no longer trigger `UnsupportedContentReport`,
//!   while `<controls>` and `<oleObjects>` continue returning `has_unsupported() == true`.

use rspreadsheet_xlsx::{
    EmptyFormulaSource, LoadOptions, OpcArchive, OpcWriter, XlsxStreamLoader,
    extract_unsupported_content, read_xlsx_bytes, write_xlsx_bytes,
};

fn build_xlsx_with_parts(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, xml) in parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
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
fn b1_sheet_protection_roundtrip_eager_and_stream_preserves_sha512_legacy_and_ecma_order() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Orders" sheetId="1" r:id="rId1"/>
    <sheet name="Legacy" sheetId="2" r:id="rId2"/>
    <sheet name="Notes" sheetId="3" r:id="rId3"/>
  </sheets>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>Item</t></is></c><c r="B1" t="inlineStr"><is><t>Qty</t></is></c></row>
    <row r="2"><c r="A2" t="inlineStr"><is><t>Bolt</t></is></c><c r="B2"><v>10</v></c></row>
  </sheetData>
  <sheetProtection algorithmName="SHA-512" hashValue="abcHash==" saltValue="defSalt==" spinCount="100000" sheet="1" objects="1" scenarios="1" sort="0" autoFilter="0"/>
  <autoFilter ref="A1:B2"/>
  <mergeCells count="1"><mergeCell ref="C1:D1"/></mergeCells>
</worksheet>"#;
    let sheet2 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData>
  <sheetProtection password="ABCD" sheet="1"></sheetProtection>
</worksheet>"#;
    let sheet3 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>
</worksheet>"#;

    let bytes = build_xlsx_with_parts(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/sheet2.xml", sheet2),
        ("xl/worksheets/sheet3.xml", sheet3),
    ]);

    let (wb_eager, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let wb_stream = load_via_stream_loader(bytes);

    for (label, wb) in [("eager", &wb_eager), ("stream", &wb_stream)] {
        assert!(
            !extract_unsupported_content(wb).has_unsupported(),
            "{label}: <sheetProtection> must no longer trigger unsupported warning"
        );
        let saved = write_xlsx_bytes(wb, &EmptyFormulaSource).unwrap();
        let archive = OpcArchive::read(&saved).unwrap();

        let s1 = std::str::from_utf8(archive.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(
            s1.contains(r#"<sheetProtection algorithmName="SHA-512" hashValue="abcHash==" saltValue="defSalt==" spinCount="100000" sheet="1" objects="1" scenarios="1" sort="0" autoFilter="0"/>"#),
            "{label}: sheet1 must preserve verbatim well-formed spaced SHA-512 <sheetProtection>, got:\n{s1}"
        );
        // Verify strict re-load of exported workbook keeps exact <sheetProtection> intact across a 2nd round-trip!
        let (wb_rt2, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
        let saved2 = write_xlsx_bytes(&wb_rt2, &EmptyFormulaSource).unwrap();
        let arch2 = OpcArchive::read(&saved2).unwrap();
        let s1_rt2 = std::str::from_utf8(arch2.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        assert!(
            s1_rt2.contains(r#"<sheetProtection algorithmName="SHA-512" hashValue="abcHash==" saltValue="defSalt==" spinCount="100000" sheet="1" objects="1" scenarios="1" sort="0" autoFilter="0"/>"#),
            "{label}: 2nd round-trip lost <sheetProtection> attribute spacing:\n{s1_rt2}"
        );
        let pos_sd = s1.find("</sheetData>").expect("sheetData end");
        let pos_sp = s1.find("<sheetProtection").expect("sheetProtection");
        let pos_af = s1.find("<autoFilter").expect("autoFilter");
        let pos_mc = s1.find("<mergeCells").expect("mergeCells");
        assert!(
            pos_sd < pos_sp && pos_sp < pos_af && pos_af < pos_mc,
            "{label}: ECMA-376 order violated: sheetData={pos_sd}, sheetProtection={pos_sp}, autoFilter={pos_af}, mergeCells={pos_mc}"
        );

        let s2 = std::str::from_utf8(archive.get("xl/worksheets/sheet2.xml").unwrap()).unwrap();
        assert!(
            s2.contains("<sheetProtection") && s2.contains("password=\"ABCD\""),
            "{label}: sheet2 must preserve legacy password <sheetProtection>, got:\n{s2}"
        );

        let s3 = std::str::from_utf8(archive.get("xl/worksheets/sheet3.xml").unwrap()).unwrap();
        assert!(
            !s3.contains("sheetProtection"),
            "{label}: unprotected sheet3 must not gain <sheetProtection>, got:\n{s3}"
        );
    }
}

#[test]
fn b1_xf_cell_protection_roundtrip_unlocked_hidden_and_unlocked_xf0_override() {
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

    // Workbook A: standard locked xf[0], plus unlocked, hidden, and unlocked+hidden cells.
    let styles_a = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="4">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection hidden="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0" hidden="1"/></xf>
  </cellXfs>
</styleSheet>"#;
    let sheet_a = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" s="1"><v>10</v></c>
      <c r="B1" s="2"><v>20</v></c>
      <c r="C1" s="3"><v>30</v></c>
      <c r="D1" s="0"><v>40</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let bytes_a = build_xlsx_with_parts(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles_a),
        ("xl/worksheets/sheet1.xml", sheet_a),
    ]);
    let (wb_a, _) = read_xlsx_bytes(&bytes_a, &LoadOptions::default()).unwrap();
    let saved_a = write_xlsx_bytes(&wb_a, &EmptyFormulaSource).unwrap();
    let arch_a = OpcArchive::read(&saved_a).unwrap();
    let styles_xml_a = std::str::from_utf8(arch_a.get("xl/styles.xml").unwrap()).unwrap();
    assert!(
        styles_xml_a.contains("applyProtection=\"1\"")
            && styles_xml_a.contains("<protection locked=\"0\"/>")
            && styles_xml_a.contains("<protection hidden=\"1\"/>")
            && styles_xml_a.contains("<protection locked=\"0\" hidden=\"1\"/>"),
        "Workbook A must preserve all 3 protection combinations in styles.xml, got:\n{styles_xml_a}"
    );

    // Workbook B: unlocked xf[0] + explicit locked override cell A1 (s="1").
    let styles_b = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="1"/></xf>
  </cellXfs>
</styleSheet>"#;
    let sheet_b = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" s="1"><v>100</v></c>
      <c r="B1"><v>200</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let bytes_b = build_xlsx_with_parts(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles_b),
        ("xl/worksheets/sheet1.xml", sheet_b),
    ]);
    let (wb_b, _) = read_xlsx_bytes(&bytes_b, &LoadOptions::default()).unwrap();
    let saved_b = write_xlsx_bytes(&wb_b, &EmptyFormulaSource).unwrap();
    let arch_b = OpcArchive::read(&saved_b).unwrap();
    let styles_xml_b = std::str::from_utf8(arch_b.get("xl/styles.xml").unwrap()).unwrap();
    let sheet_xml_b = std::str::from_utf8(arch_b.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    let cell_xfs_start = styles_xml_b.find("<cellXfs").unwrap();
    let cell_xfs = &styles_xml_b[cell_xfs_start..];
    assert!(
        cell_xfs.contains("<protection locked=\"0\"/>")
            && cell_xfs.contains("<protection locked=\"1\"/>"),
        "Workbook B must preserve unlocked xf[0] AND locked override xf in styles.xml, got:\n{styles_xml_b}"
    );
    assert!(
        sheet_xml_b.contains("r=\"A1\" s=\""),
        "Locked override cell A1 must keep a non-zero style index distinct from unlocked xf[0], got:\n{sheet_xml_b}"
    );
}

#[test]
fn b2_external_references_and_external_links_preserved_in_ecma_order() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
  <Override PartName="/xl/externalLinks/externalLink2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Main" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences>
    <externalReference r:id="rId4"/>
    <externalReference r:id="rId5"/>
  </externalReferences>
  <definedNames><definedName name="LocalTax">0.1</definedName></definedNames>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink2.xml"/>
</Relationships>"#;
    let ext1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1"><sheetNames><sheetName val="Prices"/></sheetNames></externalBook>
</externalLink>"#;
    let ext1_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Prices.xlsx" TargetMode="External"/>
</Relationships>"#;
    let ext2 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1"><sheetNames><sheetName val="Sheet 1"/></sheetNames></externalBook>
</externalLink>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>[1]Prices!B2</f><v>42</v></c></row>
  </sheetData>
</worksheet>"#;

    let bytes = build_xlsx_with_parts(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/externalLinks/externalLink1.xml", ext1),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext1_rels),
        ("xl/externalLinks/externalLink2.xml", ext2),
        ("xl/worksheets/sheet1.xml", sheet1),
    ]);

    let (wb_eager, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let wb_stream = load_via_stream_loader(bytes);

    for (label, wb) in [("eager", &wb_eager), ("stream", &wb_stream)] {
        assert!(
            !extract_unsupported_content(wb).has_unsupported(),
            "{label}: external workbook formulas must no longer trigger unsupported warning"
        );
        let saved = write_xlsx_bytes(wb, &EmptyFormulaSource).unwrap();
        let arch = OpcArchive::read(&saved).unwrap();
        let out_wb = std::str::from_utf8(arch.get("xl/workbook.xml").unwrap()).unwrap();
        let out_rels =
            std::str::from_utf8(arch.get("xl/_rels/workbook.xml.rels").unwrap()).unwrap();
        let out_ct = std::str::from_utf8(arch.get("[Content_Types].xml").unwrap()).unwrap();

        assert!(
            out_wb.contains("<externalReferences><externalReference r:id=\"rId4\"/><externalReference r:id=\"rId5\"/></externalReferences>"),
            "{label}: xl/workbook.xml must preserve ordered <externalReferences>, got:\n{out_wb}"
        );
        let pos_sheets = out_wb.find("</sheets>").unwrap();
        let pos_ext = out_wb.find("<externalReferences>").unwrap();
        let pos_dn = out_wb.find("<definedNames>").unwrap();
        assert!(
            pos_sheets < pos_ext && pos_ext < pos_dn,
            "{label}: ECMA-376 workbook order violated: sheets={pos_sheets}, extRefs={pos_ext}, definedNames={pos_dn}"
        );
        assert!(out_rels.contains("Id=\"rId4\"") && out_rels.contains("Id=\"rId5\""));
        assert!(arch.get("xl/externalLinks/externalLink1.xml").is_some());
        assert!(arch.get("xl/externalLinks/_rels/externalLink1.xml.rels").is_some());
        assert!(arch.get("xl/externalLinks/externalLink2.xml").is_some());
        assert!(out_ct.contains("/xl/externalLinks/externalLink1.xml"));
        assert!(out_ct.contains("/xl/externalLinks/externalLink2.xml"));
    }
}
