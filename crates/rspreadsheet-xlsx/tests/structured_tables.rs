//! Round-trip and header-sync tests for Excel Structured Tables (`xl/tables/table*.xml` -> `SheetStore::tables`).

use rspreadsheet_model::{CellValue, TotalsRowFunction};
use rspreadsheet_xlsx::{
    EmptyFormulaSource, LoadOptions, OpcArchive, OpcWriter, XlsxStreamLoader, read_xlsx_bytes,
    write_xlsx_bytes,
};

fn build_xlsx(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, xml) in parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    opc.finish()
}

fn build_workbook_with_table() -> Vec<u8> {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="BangTinh" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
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
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>SanPham</t></is></c>
      <c r="B1" t="inlineStr"><is><t>SoLuong</t></is></c>
      <c r="C1" t="inlineStr"><is><t>Gia</t></is></c>
      <c r="D1" t="inlineStr"><is><t>ThanhTien</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>Thep</t></is></c>
      <c r="B2"><v>2</v></c>
      <c r="C2"><v>100</v></c>
      <c r="D2"><f>[@SoLuong]*[@Gia]</f><v>200</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>Dong</t></is></c>
      <c r="B3"><v>3</v></c>
      <c r="C3"><v>200</v></c>
      <c r="D3"><f>[@SoLuong]*[@Gia]</f><v>600</v></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>Tong</t></is></c>
      <c r="B4"><f>SUBTOTAL(109,Bang1[SoLuong])</f><v>5</v></c>
      <c r="C4"><v>0</v></c>
      <c r="D4"><f>SUBTOTAL(109,Bang1[ThanhTien])</f><v>800</v></c>
    </row>
  </sheetData>
  <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
</worksheet>"#;
    let sheet1_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>"#;
    let table1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Bang1" displayName="Bang1" ref="A1:D4" headerRowCount="1" totalsRowCount="1">
  <autoFilter ref="A1:D3"/>
  <tableColumns count="4">
    <tableColumn id="1" name="SanPham" totalsRowLabel="Tong"/>
    <tableColumn id="2" name="SoLuong" totalsRowFunction="sum"/>
    <tableColumn id="3" name="Gia"/>
    <tableColumn id="4" name="ThanhTien" totalsRowFunction="sum">
      <calculatedColumnFormula>[@SoLuong]*[@Gia]</calculatedColumnFormula>
      <totalsRowFormula>SUBTOTAL(109,Bang1[ThanhTien])</totalsRowFormula>
    </tableColumn>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium9" showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"#;

    build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles_xml),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
        ("xl/tables/table1.xml", table1),
    ])
}

fn load_stream(bytes: Vec<u8>) -> rspreadsheet_model::Workbook {
    let mut loader = XlsxStreamLoader::start(bytes, LoadOptions::default()).unwrap();
    while !loader.step(64).unwrap() {}
    let (wb, _) = loader.finish().unwrap();
    wb
}

#[test]
fn xlsx_reader_populates_table_defs_with_columns_headers_totals_and_style_eager_and_stream() {
    let bytes = build_workbook_with_table();
    let (wb_eager, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let wb_stream = load_stream(bytes);

    for (mode, wb) in [("eager", &wb_eager), ("stream", &wb_stream)] {
        let sh = &wb.sheets[0];
        assert_eq!(
            sh.tables.len(),
            1,
            "{mode}: reader must populate sheet.tables from xl/tables/table1.xml"
        );
        let tbl = &sh.tables[0];
        assert_eq!(tbl.id, 1);
        assert_eq!(tbl.name, "Bang1");
        assert_eq!(tbl.display_name, "Bang1");
        assert_eq!(tbl.header_row_count, 1);
        assert_eq!(tbl.totals_row_count, 1);
        assert_eq!(sh.rows.index_of(tbl.range.start_row), Some(0));
        assert_eq!(sh.rows.index_of(tbl.range.end_row), Some(3));
        assert_eq!(sh.cols.index_of(tbl.range.start_col), Some(0));
        assert_eq!(sh.cols.index_of(tbl.range.end_col), Some(3));
        assert_eq!(tbl.columns.len(), 4);
        assert_eq!(tbl.columns[0].name, "SanPham");
        assert_eq!(tbl.columns[0].totals_row_label.as_deref(), Some("Tong"));
        assert_eq!(tbl.columns[1].name, "SoLuong");
        assert_eq!(tbl.columns[1].totals_row_function, Some(TotalsRowFunction::Sum));
        assert_eq!(tbl.columns[2].name, "Gia");
        assert_eq!(sh.cols.index_of(tbl.columns[2].col), Some(2));
        assert_eq!(tbl.columns[3].name, "ThanhTien");
        assert_eq!(
            tbl.columns[3].calculated_column_formula.as_deref(),
            Some("[@SoLuong]*[@Gia]")
        );
        assert_eq!(
            tbl.columns[3].totals_row_formula.as_deref(),
            Some("SUBTOTAL(109,Bang1[ThanhTien])")
        );
        assert_eq!(tbl.style_info.style_name.as_deref(), Some("TableStyleMedium9"));
        assert!(tbl.style_info.show_first_column);
        assert!(tbl.style_info.show_row_stripes);
        assert!(tbl.auto_filter.is_some());

        // Round-trip save & re-read preserves table definitions cleanly.
        let saved = write_xlsx_bytes(wb, &EmptyFormulaSource).unwrap();
        let (wb2, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
        assert_eq!(wb2.sheets[0].tables.len(), 1);
        assert_eq!(wb2.sheets[0].tables[0].name, "Bang1");
        assert_eq!(wb2.sheets[0].tables[0].columns.len(), 4);
    }
}

#[test]
fn xlsx_writer_syncs_table_column_names_when_header_cells_edited() {
    let bytes = build_workbook_with_table();
    let (mut wb, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();

    // Rename header cell C1 ("Gia") -> "DonGia"
    let sid = wb.strings.intern("DonGia");
    let _ = wb.sheets[0].set_value_at(0, 2, CellValue::Text(sid));

    let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let table_xml = std::str::from_utf8(arch.get("xl/tables/table1.xml").unwrap()).unwrap();
    assert!(
        table_xml.contains("name=\"DonGia\""),
        "table1.xml must sync renamed header cell C1 into <tableColumn name=\"DonGia\"/>, got:\n{table_xml}"
    );
}
