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

    // Rename header cell C1 ("Gia") -> "DonGia" and D1 ("ThanhTien") -> "TongCong"
    let sid_c = wb.strings.intern("DonGia");
    let sid_d = wb.strings.intern("TongCong");
    let _ = wb.sheets[0].set_value_at(0, 2, CellValue::Text(sid_c));
    let _ = wb.sheets[0].set_value_at(0, 3, CellValue::Text(sid_d));

    let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let table_xml = std::str::from_utf8(arch.get("xl/tables/table1.xml").unwrap()).unwrap();
    assert!(
        table_xml.contains("name=\"DonGia\""),
        "table1.xml must sync renamed header cell C1 into <tableColumn name=\"DonGia\"/>, got:\n{table_xml}"
    );
    assert!(
        table_xml.contains("name=\"TongCong\""),
        "table1.xml must sync renamed header cell D1 into <tableColumn name=\"TongCong\"/>, got:\n{table_xml}"
    );
    assert!(
        table_xml.contains("<calculatedColumnFormula>[@SoLuong]*[@DonGia]</calculatedColumnFormula>"),
        "sibling <calculatedColumnFormula> must rewrite [@Gia] -> [@DonGia], got:\n{table_xml}"
    );
    assert!(
        table_xml.contains("<totalsRowFormula>SUBTOTAL(109,Bang1[TongCong])</totalsRowFormula>"),
        "<totalsRowFormula> must rewrite Bang1[ThanhTien] -> Bang1[TongCong], got:\n{table_xml}"
    );
}

#[test]
fn xlsx_writer_rewrites_spaced_swapped_and_qualified_table_formulas_without_touching_strings_or_other_tables() {
    let mut table_bytes = build_workbook_with_table();
    // Replace table1.xml with complex formulas covering string literals, another table, and nested [#This Row].
    let arch = OpcArchive::read(&table_bytes).unwrap();
    let mut opc = OpcWriter::with_deflate_level(1);
    let custom_table1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Bang1" displayName="Bang1" ref="A1:D4" headerRowCount="1" totalsRowCount="1">
  <autoFilter ref="A1:D3"/>
  <tableColumns count="4">
    <tableColumn id="1" name="SanPham" totalsRowLabel="Tong"/>
    <tableColumn id="2" name="SoLuong" totalsRowFunction="sum"/>
    <tableColumn id="3" name="Gia"/>
    <tableColumn id="4" name="ThanhTien" totalsRowFunction="sum">
      <calculatedColumnFormula>IF([@Gia]&gt;0,Bang1[[#This Row],[SoLuong]]*[@Gia]+SUM(Bang2[Gia]),"keep [Gia] literal")</calculatedColumnFormula>
      <totalsRowFormula>SUBTOTAL(109,Bang1[Gia])+SUM(Bang2[Gia])</totalsRowFormula>
    </tableColumn>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium9" showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"#;
    for name in [
        "[Content_Types].xml",
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
        "xl/styles.xml",
        "xl/worksheets/sheet1.xml",
        "xl/worksheets/_rels/sheet1.xml.rels",
        "xl/tables/table1.xml",
    ] {
        if name == "xl/tables/table1.xml" {
            opc.add_auto(name, custom_table1.as_bytes()).unwrap();
        } else {
            opc.add_auto(name, arch.get(name).unwrap()).unwrap();
        }
    }
    table_bytes = opc.finish();

    let (mut wb, _) = read_xlsx_bytes(&table_bytes, &LoadOptions::default()).unwrap();
    // Rename SoLuong -> Gia and Gia -> Don Gia (simultaneous swap + spaced column name!)
    let sid_b = wb.strings.intern("Gia");
    let sid_c = wb.strings.intern("Don Gia");
    let _ = wb.sheets[0].set_value_at(0, 1, CellValue::Text(sid_b));
    let _ = wb.sheets[0].set_value_at(0, 2, CellValue::Text(sid_c));

    let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let arch2 = OpcArchive::read(&saved).unwrap();
    let table_xml = std::str::from_utf8(arch2.get("xl/tables/table1.xml").unwrap()).unwrap();
    assert!(
        table_xml.contains(
            r#"<calculatedColumnFormula>IF([@[Don Gia]]&gt;0,Bang1[[#This Row],[Gia]]*[@[Don Gia]]+SUM(Bang2[Gia]),&quot;keep [Gia] literal&quot;)</calculatedColumnFormula>"#
        ),
        "unexpected calculatedColumnFormula:\n{table_xml}"
    );
    assert!(
        table_xml.contains(
            "<totalsRowFormula>SUBTOTAL(109,Bang1[Don Gia])+SUM(Bang2[Gia])</totalsRowFormula>"
        ),
        "unexpected totalsRowFormula:\n{table_xml}"
    );
}

#[test]
fn xlsx_writer_prevents_duplicate_table_column_names_across_right_and_inserted_columns() {
    let bytes = build_workbook_with_table();

    // Case 1: Rename A1 ("SanPham") -> "Gia" (collides with unchanged column C1 on the right).
    let (mut wb1, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let sid_gia = wb1.strings.intern("Gia");
    let _ = wb1.sheets[0].set_value_at(0, 0, CellValue::Text(sid_gia));
    let saved1 = write_xlsx_bytes(&wb1, &EmptyFormulaSource).unwrap();
    let (re1, _) = read_xlsx_bytes(&saved1, &LoadOptions::default()).unwrap();
    let names1: Vec<String> = re1.sheets[0].tables[0]
        .columns
        .iter()
        .map(|c| c.name.to_ascii_lowercase())
        .collect();
    let unique1: std::collections::HashSet<&String> = names1.iter().collect();
    assert_eq!(
        names1.len(),
        unique1.len(),
        "tableColumn names must be globally unique case-insensitively: {names1:?}"
    );

    // Case 2: Rename A1 ("SanPham") -> "Moi" AND insert a column inside the table also named "Moi".
    let (mut wb2, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let sid_moi = wb2.strings.intern("Moi");
    let _ = wb2.sheets[0].set_value_at(0, 0, CellValue::Text(sid_moi));
    wb2.sheets[0].insert_cols_at(1, 1, 1).unwrap();
    let sid_moi2 = wb2.strings.intern("Moi");
    let _ = wb2.sheets[0].set_value_at(0, 1, CellValue::Text(sid_moi2));
    let saved2 = write_xlsx_bytes(&wb2, &EmptyFormulaSource).unwrap();
    let (re2, _) = read_xlsx_bytes(&saved2, &LoadOptions::default()).unwrap();
    let names2: Vec<String> = re2.sheets[0].tables[0]
        .columns
        .iter()
        .map(|c| c.name.to_ascii_lowercase())
        .collect();
    let unique2: std::collections::HashSet<&String> = names2.iter().collect();
    assert_eq!(names2.len(), 5);
    assert_eq!(
        names2.len(),
        unique2.len(),
        "renamed + inserted tableColumn names must never duplicate: {names2:?}"
    );
}

#[test]
fn xlsx_writer_keeps_inserted_rows_and_cols_when_table_boundary_is_deleted() {
    let bytes = build_workbook_with_table();
    let (mut wb, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();

    // Insert a data row inside the table (at visual row 3, above totals row 4) with non-zero peer id,
    // then delete the original totals row (now visual row 4).
    wb.sheets[0].insert_rows_at(3, 1, 7).unwrap();
    let sid_item = wb.strings.intern("Nhom");
    let _ = wb.sheets[0].set_value_at(3, 0, CellValue::Text(sid_item));
    let _ = wb.sheets[0].set_value_at(3, 1, CellValue::Number(5.0));
    let _ = wb.sheets[0].set_value_at(3, 2, CellValue::Number(40.0));
    wb.sheets[0].remove_row_at(4);

    // Insert a column inside the table (at visual col 3, before ThanhTien) with non-zero peer id,
    // give it header "Thue", then delete the original rightmost column (now visual col 4).
    wb.sheets[0].insert_cols_at(3, 1, 7).unwrap();
    let sid_thue = wb.strings.intern("Thue");
    let _ = wb.sheets[0].set_value_at(0, 3, CellValue::Text(sid_thue));
    wb.sheets[0].remove_col_at(4);

    let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let table_xml = std::str::from_utf8(arch.get("xl/tables/table1.xml").unwrap()).unwrap();
    assert!(
        table_xml.contains("ref=\"A1:D4\""),
        "table ref must retain inserted row 4 and inserted col D after boundary deletions:\n{table_xml}"
    );
    assert!(
        table_xml.contains("name=\"Thue\""),
        "tableColumns must include inserted column Thue after deleting original last column:\n{table_xml}"
    );
}

#[test]
fn xlsx_writer_skips_quoted_sheets_and_external_refs_and_brackets_special_chars_on_col_rename() {
    let base_bytes = build_workbook_with_table();
    let arch = OpcArchive::read(&base_bytes).unwrap();
    let mut opc = OpcWriter::with_deflate_level(1);
    let custom_table1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Bang1" displayName="Bang1" ref="A1:D4" headerRowCount="1" totalsRowCount="1">
  <autoFilter ref="A1:D3"/>
  <tableColumns count="4">
    <tableColumn id="1" name="SanPham" totalsRowLabel="Tong"/>
    <tableColumn id="2" name="SoLuong" totalsRowFunction="sum"/>
    <tableColumn id="3" name="Gia"/>
    <tableColumn id="4" name="ThanhTien" totalsRowFunction="sum">
      <calculatedColumnFormula>[@SoLuong]*[@Gia]+'Report [Gia]'!A1+[1]Sheet1!A1</calculatedColumnFormula>
      <totalsRowFormula>SUBTOTAL(109,Bang1[Gia])+'Report [Gia]'!B1</totalsRowFormula>
    </tableColumn>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium9" showFirstColumn="1" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"#;
    for name in [
        "[Content_Types].xml",
        "_rels/.rels",
        "xl/workbook.xml",
        "xl/_rels/workbook.xml.rels",
        "xl/styles.xml",
        "xl/worksheets/sheet1.xml",
        "xl/worksheets/_rels/sheet1.xml.rels",
        "xl/tables/table1.xml",
    ] {
        if name == "xl/tables/table1.xml" {
            opc.add_auto(name, custom_table1.as_bytes()).unwrap();
        } else {
            opc.add_auto(name, arch.get(name).unwrap()).unwrap();
        }
    }
    let bytes = opc.finish();

    let (mut wb, _) = read_xlsx_bytes(&bytes, &LoadOptions::default()).unwrap();
    let sid = wb.strings.intern("Gia|VND");
    let _ = wb.sheets[0].set_value_at(0, 2, CellValue::Text(sid));

    let saved = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let arch2 = OpcArchive::read(&saved).unwrap();
    let table_xml = std::str::from_utf8(arch2.get("xl/tables/table1.xml").unwrap()).unwrap();
    assert!(
        table_xml.contains(
            "<calculatedColumnFormula>[@SoLuong]*[@[Gia|VND]]+&apos;Report [Gia]&apos;!A1+[1]Sheet1!A1</calculatedColumnFormula>"
        ) || table_xml.contains(
            "<calculatedColumnFormula>[@SoLuong]*[@[Gia|VND]]+'Report [Gia]'!A1+[1]Sheet1!A1</calculatedColumnFormula>"
        ),
        "single-quoted sheet name and external workbook prefix must remain untouched while | triggers inner brackets:\n{table_xml}"
    );
    assert!(
        table_xml.contains(
            "<totalsRowFormula>SUBTOTAL(109,Bang1[Gia|VND])+&apos;Report [Gia]&apos;!B1</totalsRowFormula>"
        ) || table_xml.contains(
            "<totalsRowFormula>SUBTOTAL(109,Bang1[Gia|VND])+'Report [Gia]'!B1</totalsRowFormula>"
        ),
        "totalsRowFormula must leave single-quoted sheet name untouched:\n{table_xml}"
    );
}
