use std::collections::HashMap;

use rspreadsheet_model::{CellCoord, CellError, CellValue, FormulaId, Workbook};
use rspreadsheet_xlsx::{
    FormulaExport, FormulaExportSource, LoadOptions, OpcArchive, OpcWriter, XlsxStreamLoader,
    ZipCompression, read_xlsx_bytes, write_xlsx_bytes,
};

struct MapFormulas(HashMap<CellCoord, FormulaExport>);

impl FormulaExportSource for MapFormulas {
    fn formula_for_cell(&self, coord: CellCoord, _id: FormulaId) -> Option<FormulaExport> {
        self.0.get(&coord).cloned()
    }
}

fn read_zip_text(xlsx: &[u8], path: &str) -> String {
    let arch = OpcArchive::read(xlsx).unwrap();
    let bytes = arch
        .get(path)
        .unwrap_or_else(|| panic!("missing part {path}"));
    String::from_utf8(bytes.to_vec()).unwrap()
}

#[test]
fn spill_and_calc_errors_roundtrip_via_xlrichvalue_without_raw_error_text() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;

    // A1: dynamic array formula producing #SPILL!, A2: dynamic array formula producing #CALC!,
    // B1: plain literal #SPILL!, B2: classic #DIV/0! (must remain raw #DIV/0! with no vm).
    let (r0, c0) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    let (r1, c0_b) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(1, 0).unwrap();
    let (r0_b, c1) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 1).unwrap();
    let (r1_b, c1_b) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(1, 1).unwrap();

    let sh = wb.sheet_mut(s0).unwrap();
    sh.set_value(r0, c0, CellValue::Error(CellError::Spill));
    sh.set_formula(r0, c0, Some(FormulaId(0)));
    sh.set_value(r1, c0_b, CellValue::Error(CellError::Calc));
    sh.set_formula(r1, c0_b, Some(FormulaId(1)));
    sh.set_value(r0_b, c1, CellValue::Error(CellError::Spill));
    sh.set_value(r1_b, c1_b, CellValue::Error(CellError::Div0));

    let mut f_map = HashMap::new();
    f_map.insert(
        CellCoord::new(s0, r0, c0),
        FormulaExport {
            xml_formula: "SEQUENCE(3)".to_string(),
            is_dynamic_array: true,
            spill_ref: None,
        },
    );
    f_map.insert(
        CellCoord::new(s0, r1, c0_b),
        FormulaExport {
            xml_formula: "FILTER(C1:C3, C1:C3>999)".to_string(),
            is_dynamic_array: true,
            spill_ref: None,
        },
    );

    let xlsx = write_xlsx_bytes(&wb, &MapFormulas(f_map)).unwrap();

    // 1. Verify raw XML contains 0 `#SPILL!` or `#CALC!` inside `<v>...</v>` and has `vm="..."`.
    let sheet_xml = read_zip_text(&xlsx, "xl/worksheets/sheet1.xml");
    assert!(
        !sheet_xml.contains("<v>#SPILL!</v>"),
        "sheet1.xml must not emit raw #SPILL!: {sheet_xml}"
    );
    assert!(
        !sheet_xml.contains("<v>#CALC!</v>"),
        "sheet1.xml must not emit raw #CALC!: {sheet_xml}"
    );
    assert!(sheet_xml.contains("<v>#VALUE!</v>"));
    assert!(sheet_xml.contains("<v>#DIV/0!</v>"));
    assert!(sheet_xml.contains("vm=\"1\""));
    assert!(sheet_xml.contains("vm=\"2\""));

    // 2. Verify xl/metadata.xml has both XLDAPR and XLRICHVALUE in ECMA-376 order, and richData parts exist.
    let meta_xml = read_zip_text(&xlsx, "xl/metadata.xml");
    assert!(meta_xml.contains("name=\"XLDAPR\""));
    assert!(meta_xml.contains("name=\"XLRICHVALUE\""));
    let pos_types = meta_xml.find("<metadataTypes").unwrap();
    let pos_future = meta_xml.find("<futureMetadata").unwrap();
    let pos_cm = meta_xml.find("<cellMetadata").unwrap();
    let pos_vm = meta_xml.find("<valueMetadata").unwrap();
    assert!(pos_types < pos_future && pos_future < pos_cm && pos_cm < pos_vm);

    let rv_xml = read_zip_text(&xlsx, "xl/richData/rdrichvalue.xml");
    assert!(rv_xml.contains("<v>8</v>"));
    assert!(rv_xml.contains("<v>13</v>"));
    let struct_xml = read_zip_text(&xlsx, "xl/richData/rdrichvaluestructure.xml");
    assert!(struct_xml.contains("t=\"_error\""));
    let _types_xml = read_zip_text(&xlsx, "xl/richData/rdRichValueTypes.xml");

    let wb_rels = read_zip_text(&xlsx, "xl/_rels/workbook.xml.rels");
    assert!(wb_rels.contains("relationships/sheetMetadata"));
    assert!(wb_rels.contains("relationships/rdRichValue\""));
    assert!(wb_rels.contains("relationships/rdRichValueStructure"));
    assert!(wb_rels.contains("relationships/rdRichValueTypes"));

    let ct_xml = read_zip_text(&xlsx, "[Content_Types].xml");
    assert!(ct_xml.contains("rdrichvalue+xml"));
    assert!(ct_xml.contains("rdrichvaluestructure+xml"));
    assert!(ct_xml.contains("rdrichvaluetypes+xml"));

    // 3. Read back without recalculation via BOTH read_xlsx_bytes and XlsxStreamLoader.
    let (mut wb2, _) = read_xlsx_bytes(&xlsx, &LoadOptions::default()).unwrap();
    let sh2 = wb2.sheet(wb2.active_sheet).unwrap();
    assert_eq!(sh2.get_value_at(0, 0), CellValue::Error(CellError::Spill));
    assert_eq!(sh2.get_value_at(1, 0), CellValue::Error(CellError::Calc));
    assert_eq!(sh2.get_value_at(0, 1), CellValue::Error(CellError::Spill));
    assert_eq!(sh2.get_value_at(1, 1), CellValue::Error(CellError::Div0));

    let mut loader = XlsxStreamLoader::start(xlsx.clone(), LoadOptions::default()).unwrap();
    while !loader.step(64).unwrap() {}
    let (wb_stream, _) = loader.finish().unwrap();
    let sh_stream = wb_stream.sheet(wb_stream.active_sheet).unwrap();
    assert_eq!(
        sh_stream.get_value_at(0, 0),
        CellValue::Error(CellError::Spill)
    );
    assert_eq!(
        sh_stream.get_value_at(1, 0),
        CellValue::Error(CellError::Calc)
    );

    // 4. Second round-trip must be idempotent (no duplicate <rv> or <valueMetadata> entries).
    let xlsx2 = write_xlsx_bytes(&wb2, &MapFormulas(HashMap::new())).unwrap();
    let rv_xml2 = read_zip_text(&xlsx2, "xl/richData/rdrichvalue.xml");
    assert!(rv_xml2.contains("count=\"2\""), "rv_xml2={rv_xml2}");
    let meta_xml2 = read_zip_text(&xlsx2, "xl/metadata.xml");
    assert!(
        meta_xml2.contains("<valueMetadata count=\"2\">"),
        "meta_xml2={meta_xml2}"
    );

    // 5. Editing a #SPILL! cell back to a regular number must NOT retain a stale vm attribute.
    wb2.sheet_mut(wb2.active_sheet)
        .unwrap()
        .set_value_at(0, 1, CellValue::Number(99.0))
        .unwrap();
    let xlsx3 = write_xlsx_bytes(&wb2, &MapFormulas(HashMap::new())).unwrap();
    let sheet_xml3 = read_zip_text(&xlsx3, "xl/worksheets/sheet1.xml");
    assert!(
        sheet_xml3.contains("<c r=\"B1\"><v>99</v></c>"),
        "edited cell B1 should not carry stale vm: {sheet_xml3}"
    );
}

#[test]
fn adding_spill_error_preserves_existing_non_error_xlrichvalue_indices() {
    // Build a workbook with an existing Stocks XLRICHVALUE at vm="1" (rv index 0, struct index 0).
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>
  <Override PartName="/xl/richData/rdrichvalue.xml" ContentType="application/vnd.ms-excel.rdrichvalue+xml"/>
  <Override PartName="/xl/richData/rdrichvaluestructure.xml" ContentType="application/vnd.ms-excel.rdrichvaluestructure+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>
  <Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue" Target="richData/rdrichvalue.xml"/>
  <Relationship Id="rId5" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure" Target="richData/rdrichvaluestructure.xml"/>
</Relationships>"#;
    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>
</styleSheet>"#;
    let meta_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata">
  <metadataTypes count="1">
    <metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1"/>
  </metadataTypes>
  <futureMetadata name="XLRICHVALUE" count="1">
    <bk><extLst><ext uri="{3E2802C4-A4D2-4D8B-9148-E3BE6C30E623}"><xlrd:rvb i="0"/></ext></extLst></bk>
  </futureMetadata>
  <valueMetadata count="1">
    <bk><rc t="1" v="0"/></bk>
  </valueMetadata>
</metadata>"#;
    let struct_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="1">
  <s t="Stocks"><k n="Ticker" t="s"/></s>
</rvStructures>"#;
    let rv_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" count="1">
  <rv s="0"><v>MSFT</v></rv>
</rvData>"#;
    let sheet_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" vm="1"><v>420</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let mut opc = OpcWriter::new();
    opc.add_entry("[Content_Types].xml", ct, ZipCompression::Deflate)
        .unwrap();
    opc.add_entry("_rels/.rels", root_rels, ZipCompression::Deflate)
        .unwrap();
    opc.add_entry("xl/workbook.xml", wb_xml, ZipCompression::Deflate)
        .unwrap();
    opc.add_entry(
        "xl/_rels/workbook.xml.rels",
        wb_rels,
        ZipCompression::Deflate,
    )
    .unwrap();
    opc.add_entry("xl/styles.xml", styles_xml, ZipCompression::Deflate)
        .unwrap();
    opc.add_entry("xl/metadata.xml", meta_xml, ZipCompression::Deflate)
        .unwrap();
    opc.add_entry(
        "xl/richData/rdrichvaluestructure.xml",
        struct_xml,
        ZipCompression::Deflate,
    )
    .unwrap();
    opc.add_entry(
        "xl/richData/rdrichvalue.xml",
        rv_xml,
        ZipCompression::Deflate,
    )
    .unwrap();
    opc.add_entry(
        "xl/worksheets/sheet1.xml",
        sheet_xml,
        ZipCompression::Deflate,
    )
    .unwrap();
    let orig_bytes = opc.finish();

    let (mut wb, _) = read_xlsx_bytes(&orig_bytes, &LoadOptions::default()).unwrap();
    // Add a new #SPILL! error at B1 alongside existing Stocks rich value at A1 (vm="1").
    wb.sheet_mut(wb.active_sheet)
        .unwrap()
        .set_value_at(0, 1, CellValue::Error(CellError::Spill))
        .unwrap();

    let saved = write_xlsx_bytes(&wb, &MapFormulas(HashMap::new())).unwrap();

    let out_sheet = read_zip_text(&saved, "xl/worksheets/sheet1.xml");
    assert!(
        out_sheet.contains("<c r=\"A1\" vm=\"1\"><v>420</v></c>"),
        "existing Stocks cell A1 must keep vm=\"1\": {out_sheet}"
    );
    assert!(
        out_sheet.contains("<c r=\"B1\" vm=\"2\" t=\"e\"><v>#VALUE!</v></c>"),
        "new #SPILL! cell B1 must receive vm=\"2\" with #VALUE!: {out_sheet}"
    );

    let out_struct = read_zip_text(&saved, "xl/richData/rdrichvaluestructure.xml");
    assert!(out_struct.contains("count=\"2\""));
    assert!(out_struct.contains("t=\"Stocks\""));
    assert!(out_struct.contains("t=\"_error\""));

    let out_rv = read_zip_text(&saved, "xl/richData/rdrichvalue.xml");
    assert!(out_rv.contains("count=\"2\""));
    assert!(out_rv.contains("<rv s=\"0\"><v>MSFT</v></rv>"));
    assert!(out_rv.contains("<rv s=\"1\"><v>8</v><v>0</v></rv>"));

    // Read back and verify both cells!
    let (wb_back, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
    let sh_back = wb_back.sheet(wb_back.active_sheet).unwrap();
    assert_eq!(sh_back.get_value_at(0, 0), CellValue::Number(420.0));
    assert_eq!(
        sh_back.get_value_at(0, 1),
        CellValue::Error(CellError::Spill)
    );
}

#[test]
fn non_ascii_relationship_type_never_panics_on_rich_data_lookup() {
    let mut w = OpcWriter::new();
    w.add_entry(
        "[Content_Types].xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>
</Types>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "_rels/.rels",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "xl/workbook.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    // Contains a multi-byte UTF-8 character right at the byte-suffix boundary.
    w.add_entry(
        "xl/_rels/workbook.xml.rels",
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>
<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">
  <Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>
  <Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata\" Target=\"metadata.xml\"/>
  <Relationship Id=\"rId4\" Type=\"http://x/đ12345678901\" Target=\"custom.xml\"/>
</Relationships>"
            .as_bytes(),
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "xl/metadata.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#,
        ZipCompression::Deflate,
    )
    .unwrap();
    w.add_entry(
        "xl/worksheets/sheet1.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData>
</worksheet>"#,
        ZipCompression::Deflate,
    )
    .unwrap();

    let bytes = w.finish();
    let (mut wb, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    assert_eq!(wb.sheets[0].get_value_at(0, 0), CellValue::Number(7.0));
    wb.sheets[0]
        .set_value_at(0, 1, CellValue::Error(CellError::Spill))
        .unwrap();
    let saved = write_xlsx_bytes(&wb, &MapFormulas(HashMap::new())).unwrap();
    let (wb2, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
    assert_eq!(
        wb2.sheets[0].get_value_at(0, 1),
        CellValue::Error(CellError::Spill)
    );
}
