//! End-to-end tests for Excel Structured Table References and stale cached value propagation
//! for unparseable/verbatim formulas and their downstream dependents in `WorkbookEngine`.

use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{OpcArchive, OpcWriter};

fn build_xlsx(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, xml) in parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    opc.finish()
}

fn minimal_styles() -> &'static str {
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#
}

fn build_structured_table_xlsx() -> Vec<u8> {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="BanHang" sheetId="1" r:id="rId1"/>
    <sheet name="TongHop" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>SanPham</t></is></c>
      <c r="B1" t="inlineStr"><is><t>SoLuong</t></is></c>
      <c r="C1" t="inlineStr"><is><t>Gia</t></is></c>
      <c r="D1" t="inlineStr"><is><t>ThanhTien</t></is></c>
      <c r="F1"><f>SUM(Bang1[Gia])</f><v>300</v></c>
      <c r="G1"><f>F1*2</f><v>600</v></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>Thep</t></is></c>
      <c r="B2"><v>2</v></c>
      <c r="C2"><v>100</v></c>
      <c r="D2"><f>[@SoLuong]*[@Gia]</f><v>200</v></c>
      <c r="F2"><f>Bang1[[#This Row],[Gia]]*10</f><v>1000</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>Dong</t></is></c>
      <c r="B3"><v>3</v></c>
      <c r="C3"><v>200</v></c>
      <c r="D3"><f>[@SoLuong]*[@Gia]</f><v>600</v></c>
      <c r="F3"><f>COUNTA(Bang1[#Headers])</f><v>4</v></c>
    </row>
    <row r="4">
      <c r="A4" t="inlineStr"><is><t>Tong</t></is></c>
      <c r="B4"><f>SUM(Bang1[SoLuong])</f><v>5</v></c>
      <c r="C4"><f>SUM(Bang1[[#Data],[Gia]])</f><v>300</v></c>
      <c r="D4"><f>SUM(Bang1[ThanhTien])</f><v>800</v></c>
      <c r="F4"><f>SUM(Bang1[#Totals])</f><v>1105</v></c>
      <c r="G4"><f>COUNTA(Bang1[#All])</f><v>16</v></c>
    </row>
  </sheetData>
  <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
</worksheet>"#;
    let sheet1_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>"#;
    let sheet2 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>SUM(Bang1[ThanhTien])</f><v>800</v></c></row>
  </sheetData>
</worksheet>"#;
    let table1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Bang1" displayName="Bang1" ref="A1:D4" headerRowCount="1" totalsRowCount="1">
  <autoFilter ref="A1:D3"/>
  <tableColumns count="4">
    <tableColumn id="1" name="SanPham" totalsRowLabel="Tong"/>
    <tableColumn id="2" name="SoLuong"/>
    <tableColumn id="3" name="Gia"/>
    <tableColumn id="4" name="ThanhTien"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"#;

    build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
        ("xl/worksheets/sheet2.xml", sheet2),
        ("xl/tables/table1.xml", table1),
    ])
}

#[test]
fn structured_table_refs_recalc_shift_rename_undo_collab_and_roundtrip_xlsx() {
    let bytes = build_structured_table_xlsx();
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, true).unwrap();
    eng.set_locale("en-US");

    // 1. Live edit inside table recalculates all structured refs & downstream cells immediately!
    eng.set_cell_input_native(0, 1, 2, "500", 1000.0).unwrap(); // C2: 100 -> 500
    assert_eq!(eng.get_cell_display(0, 1, 3), "1000"); // D2 = 2 * 500
    assert_eq!(eng.get_cell_display(0, 0, 5), "700"); // F1 = SUM(Bang1[Gia]) = 500 + 200
    assert_eq!(eng.get_cell_display(0, 0, 6), "1400"); // G1 = F1 * 2
    assert_eq!(eng.get_cell_display(0, 1, 5), "5000"); // F2 = Bang1[[#This Row],[Gia]]*10
    assert_eq!(eng.get_cell_display(0, 2, 5), "4"); // F3 = COUNTA(Bang1[#Headers])
    assert_eq!(eng.get_cell_display(0, 3, 3), "1600"); // D4 = 1000 + 600
    assert_eq!(eng.get_cell_display(0, 3, 5), "2305"); // F4 = 5 + 700 + 1600
    assert_eq!(eng.get_cell_display(0, 3, 6), "16"); // G4 = COUNTA(Bang1[#All])
    assert_eq!(eng.get_cell_display(1, 0, 0), "1600"); // Sheet2 A1 = SUM(Bang1[ThanhTien])
    assert_eq!(eng.stale_external_formula_count(), 0);

    // 2. Insert a row inside the table (at visual row 2, between Thep and Dong) and populate values
    eng.insert_rows(0, 2, 1, 2000.0);
    eng.set_cell_input_native(0, 2, 0, "Nhom", 2100.0).unwrap();
    eng.set_cell_input_native(0, 2, 1, "4", 2200.0).unwrap();
    eng.set_cell_input_native(0, 2, 2, "50", 2300.0).unwrap();
    eng.set_cell_input_native(0, 2, 3, "=[@SoLuong]*[@Gia]", 2400.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 2, 3), "200");
    assert_eq!(eng.get_cell_display(0, 0, 5), "750"); // 500 + 50 + 200
    assert_eq!(eng.get_cell_display(0, 4, 3), "1800"); // 1000 + 200 + 600
    assert_eq!(eng.get_cell_display(1, 0, 0), "1800");

    // 3. Insert column before table (col 0) -> everything shifts right cleanly and keeps exact sums
    eng.insert_cols(0, 0, 1, 3000.0);
    assert_eq!(eng.get_cell_display(0, 0, 6), "750"); // F1 shifted to G1
    assert_eq!(eng.get_cell_display(0, 4, 4), "1800"); // D5 shifted to E5
    assert_eq!(eng.get_cell_display(1, 0, 0), "1800");

    // 4. Rename sheet containing Bang1 -> structured refs keep working
    eng.rename_sheet_native(0, "DuLieuMoi").unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 6), "750");
    assert_eq!(eng.get_cell_display(1, 0, 0), "1800");

    // 5. Undo col insert -> restores column positions and values
    assert!(eng.undo(4000.0)); // undo rename
    assert!(eng.undo(4100.0)); // undo insert_cols
    assert_eq!(eng.get_cell_display(0, 0, 5), "750");
    assert_eq!(eng.get_cell_display(0, 4, 3), "1800");

    // 6. Export .xlsx keeps Excel structured ref syntax + recalculated <v>
    let saved = eng.save_xlsx_native().unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let s1 = std::str::from_utf8(arch.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert_eq!(
        eng.get_cell_formula(0, 1, 3).as_deref(),
        Some("=[@SoLuong]*[@Gia]")
    );
    assert!(s1.contains("<f>SUM(Bang1[Gia])</f><v>750</v>"), "{s1}");
    assert!(
        s1.contains("<f>[[#This Row],[SoLuong]]*[[#This Row],[Gia]]</f><v>1000</v>"),
        "{s1}"
    );
    assert!(
        s1.contains("<f>Bang1[[#This Row],[Gia]]*10</f><v>5000</v>"),
        "{s1}"
    );
    assert!(s1.contains("<f>COUNTA(Bang1[#Headers])</f><v>4</v>"), "{s1}");
    assert!(s1.contains("<f>SUM(Bang1[#Totals])</f>"), "{s1}");
    assert!(s1.contains("<f>COUNTA(Bang1[#All])</f>"), "{s1}");

    // 7. Collab join_room syncs table + structured refs cleanly without breaking RSSN v2
    #[cfg(feature = "collab")]
    {
        let empty_sv: &[u8] = b"RSSV\x01\x00";
        let full_delta = eng.collab_export_delta_native(empty_sv).unwrap();
        let mut peer = WorkbookEngine::join_room_native("en-US", 2, &full_delta, 5000.0).unwrap();
        assert_eq!(peer.get_cell_display(0, 0, 5), "750");
        assert_eq!(peer.get_cell_display(1, 0, 0), "1800");
        peer.set_cell_input_native(0, 1, 2, "100", 6000.0).unwrap();
        assert_eq!(peer.get_cell_display(0, 0, 5), "350");
        assert_eq!(peer.get_cell_display(1, 0, 0), "1000");
    }
}

#[test]
fn unparseable_verbatim_and_downstream_cells_flag_stale_cached_value() {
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
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>10</v></c>
      <c r="D1"><f>SUM(Sheet1:Sheet3!A1)</f><v>300</v></c>
      <c r="E1"><f>D1*2</f><v>600</v></c>
      <c r="F1"><f>E1+10</f><v>610</v></c>
      <c r="G1"><f>A1+5</f><v>15</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles()),
        ("xl/worksheets/sheet1.xml", sheet1),
    ]);

    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    eng.set_locale("en-US");

    // Verbatim cell D1 keeps its cached 300, AND D1 + downstream E1 + 2-hop F1 MUST all report
    // staleCachedFormula:true WITHOUT falsely claiming staleExternalFormula:true (no external links!).
    assert_eq!(eng.get_cell_display(0, 0, 3), "300");
    assert_eq!(eng.get_cell_display(0, 0, 4), "600");
    assert_eq!(eng.get_cell_display(0, 0, 5), "610");
    assert_eq!(eng.stale_external_formula_count(), 3);

    let d1_snap = eng.cell_snapshot(0, 0, 3);
    let e1_snap = eng.cell_snapshot(0, 0, 4);
    let f1_snap = eng.cell_snapshot(0, 0, 5);
    let g1_snap = eng.cell_snapshot(0, 0, 6);
    assert!(
        d1_snap.contains("\"unparseableFormula\":true")
            && d1_snap.contains("\"staleCachedFormula\":true")
            && !d1_snap.contains("\"staleExternalFormula\":true"),
        "verbatim cell D1 must report unparseableFormula+staleCachedFormula without staleExternalFormula: {d1_snap}"
    );
    assert!(
        e1_snap.contains("\"staleCachedFormula\":true")
            && !e1_snap.contains("\"staleExternalFormula\":true"),
        "downstream cell E1 (=D1*2) must report staleCachedFormula without staleExternalFormula: {e1_snap}"
    );
    assert!(
        f1_snap.contains("\"staleCachedFormula\":true")
            && !f1_snap.contains("\"staleExternalFormula\":true"),
        "2-hop downstream cell F1 (=E1+10) must report staleCachedFormula without staleExternalFormula: {f1_snap}"
    );
    assert!(
        !g1_snap.contains("\"staleCachedFormula\":true")
            && !g1_snap.contains("\"staleExternalFormula\":true"),
        "unrelated normal formula G1 (=A1+5) must NOT be flagged stale: {g1_snap}"
    );

    // Overwriting D1 with a concrete value clears stale flags across D1, E1, F1 and recalculates cleanly!
    eng.set_cell_input_native(0, 0, 3, "500", 1000.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 4), "1000");
    assert_eq!(eng.get_cell_display(0, 0, 5), "1010");
    assert_eq!(eng.stale_external_formula_count(), 0);
    assert!(!eng.cell_snapshot(0, 0, 4).contains("\"staleCachedFormula\":true"));
    assert!(!eng.cell_snapshot(0, 0, 5).contains("\"staleCachedFormula\":true"));
}

#[test]
fn inserted_rows_and_cols_survive_table_boundary_deletion_in_eval_and_export() {
    let bytes = build_structured_table_xlsx();
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, true).unwrap();
    eng.set_locale("en-US");

    // Insert a row inside Bang1 (visual row 3, right above totals row 4), populate Gia=50,
    // then delete the original totals row (now visual row 4).
    eng.insert_rows(0, 3, 1, 1000.0);
    eng.set_cell_input_native(0, 3, 0, "Nhom", 1100.0).unwrap();
    eng.set_cell_input_native(0, 3, 1, "4", 1200.0).unwrap();
    eng.set_cell_input_native(0, 3, 2, "50", 1300.0).unwrap();
    eng.delete_rows(0, 4, 1, 1400.0);

    // SUM(Bang1[Gia]) at F1 must still include the inserted row (100 + 200 + 50 = 350)!
    assert_eq!(eng.get_cell_display(0, 0, 5), "350");

    // Insert a column inside Bang1 (visual col 3, before ThanhTien), give it header "PhuPhi" & values,
    // then delete the original rightmost column (now visual col 4).
    eng.insert_cols(0, 3, 1, 1500.0);
    eng.set_cell_input_native(0, 0, 3, "PhuPhi", 1600.0).unwrap();
    eng.set_cell_input_native(0, 1, 3, "10", 1700.0).unwrap();
    eng.set_cell_input_native(0, 2, 3, "20", 1800.0).unwrap();
    eng.set_cell_input_native(0, 3, 3, "30", 1900.0).unwrap();
    eng.delete_cols(0, 4, 1, 2000.0);

    // Formula referencing the inserted column evaluates cleanly after boundary deletion.
    eng.set_cell_input_native(0, 0, 7, "=SUM(Bang1[PhuPhi])", 2100.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 7), "60");

    // Exported table1.xml preserves both the inserted row and the inserted column!
    let saved = eng.save_xlsx_native().unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let table_xml = std::str::from_utf8(arch.get("xl/tables/table1.xml").unwrap()).unwrap();
    assert!(table_xml.contains("ref=\"A1:D4\""), "{table_xml}");
    assert!(table_xml.contains("name=\"PhuPhi\""), "{table_xml}");
}

#[test]
fn duplicate_sheet_preserves_and_renames_tables_across_feature_modes() {
    let bytes = build_structured_table_xlsx();
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, true).unwrap();
    eng.set_locale("en-US");

    // Insert a data row inside Bang1 (Gia=50) and delete original totals row BEFORE duplicating.
    eng.insert_rows(0, 3, 1, 1000.0);
    eng.set_cell_input_native(0, 3, 0, "Nhom", 1100.0).unwrap();
    eng.set_cell_input_native(0, 3, 1, "4", 1200.0).unwrap();
    eng.set_cell_input_native(0, 3, 2, "50", 1300.0).unwrap();
    eng.set_cell_input_native(0, 3, 3, "=[@SoLuong]*[@Gia]", 1350.0)
        .unwrap();
    eng.delete_rows(0, 4, 1, 1400.0);
    assert_eq!(eng.get_cell_display(0, 0, 5), "350");

    // Duplicate Sheet1 -> Sheet1 (2): unqualified [@SoLuong]*[@Gia], qualified SUM(Bang1_2[Gia]),
    // and inserted row SP4 must ALL evaluate cleanly without #REF!
    let copy_idx = eng.duplicate_sheet_native(0, 2000.0).unwrap();
    assert_eq!(
        eng.get_cell_formula(copy_idx, 1, 3).as_deref(),
        Some("=[@SoLuong]*[@Gia]"),
        "duplicated sheet must retain unqualified structured formula without #REF!"
    );
    assert_eq!(eng.get_cell_display(copy_idx, 1, 3), "200");
    assert_eq!(eng.get_cell_display(copy_idx, 3, 3), "200");
    assert_eq!(eng.get_cell_display(copy_idx, 0, 5), "350");

    // Save .xlsx must synthesize xl/tables/table2.xml + <tableParts> for the duplicated sheet,
    // and reloading must preserve both tables cleanly.
    let saved = eng.save_xlsx_native().unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let t2_xml = std::str::from_utf8(
        arch.get("xl/tables/table2.xml")
            .expect("duplicated sheet must export xl/tables/table2.xml"),
    )
    .unwrap();
    assert!(t2_xml.contains("name=\"Bang1_2\""), "{t2_xml}");
    assert!(t2_xml.contains("ref=\"A1:D4\""), "{t2_xml}");
    let s3_xml = std::str::from_utf8(
        arch.get("xl/worksheets/sheet3.xml")
            .expect("duplicated sheet must be exported as xl/worksheets/sheet3.xml"),
    )
    .unwrap();
    assert!(s3_xml.contains("<tableParts"), "{s3_xml}");

    let mut reloaded = WorkbookEngine::load_bytes_native(&saved, true).unwrap();
    reloaded.set_locale("en-US");
    assert_eq!(reloaded.get_cell_display(copy_idx, 1, 3), "200");
    assert_eq!(reloaded.get_cell_display(copy_idx, 0, 5), "350");
    reloaded
        .set_cell_input_native(copy_idx, 1, 2, "400", 3000.0)
        .unwrap();
    assert_eq!(reloaded.get_cell_display(copy_idx, 1, 3), "800");
    assert_eq!(reloaded.get_cell_display(copy_idx, 0, 5), "650");
}

#[test]
fn renaming_table_header_to_duplicate_keeps_sheet_table_and_formulas_three_way_consistent() {
    let bytes = build_structured_table_xlsx();
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, true).unwrap();
    eng.set_locale("en-US");

    // Rename C1 ("Gia") to "SanPham" (colliding with existing A1 "SanPham").
    eng.set_cell_input_native(0, 0, 2, "SanPham", 1000.0).unwrap();

    // Live formula projection must unambiguously target "SanPham2" (Col 2), NEVER Col 0 ("SanPham").
    assert_eq!(
        eng.get_cell_formula(0, 0, 5).as_deref(),
        Some("=SUM(Bang1[SanPham2])")
    );
    assert_eq!(eng.get_cell_display(0, 0, 5), "300");
    assert_eq!(eng.get_cell_display(0, 1, 3), "200");

    // Saved .xlsx must keep sheet1.xml header cell C1, table1.xml <tableColumn>, and <f> formulas
    // 100% consistent as "SanPham2".
    let saved = eng.save_xlsx_native().unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let table_xml = std::str::from_utf8(arch.get("xl/tables/table1.xml").unwrap()).unwrap();
    assert!(table_xml.contains("name=\"SanPham2\""), "{table_xml}");
    let sheet_xml = std::str::from_utf8(arch.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(sheet_xml.contains("<f>SUM(Bang1[SanPham2])</f><v>300</v>"), "{sheet_xml}");

    let mut reloaded = WorkbookEngine::load_bytes_native(&saved, true).unwrap();
    reloaded.set_locale("en-US");
    assert_eq!(reloaded.get_cell_display(0, 0, 0), "SanPham");
    assert_eq!(reloaded.get_cell_display(0, 0, 2), "SanPham2");
    assert_eq!(reloaded.get_cell_display(0, 0, 5), "300");
    assert_eq!(reloaded.get_cell_display(0, 1, 3), "200");
}
