//! RED-FIRST end-to-end regression tests for Part B (B1, B2, B3) through `WorkbookEngine`
//! (both eager and streaming loads, edits, style mutations, row/col shifts, sheet rename/delete,
//! Undo/Redo, CRDT snapshots, and `.xlsx` export).

use rspreadsheet_wasm::{WorkbookEngine, WorkbookLoadSession};
use rspreadsheet_xlsx::{OpcArchive, OpcWriter};

fn build_xlsx(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, xml) in parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    opc.finish()
}

#[test]
fn b1_wasm_engine_sheet_and_cell_protection_survive_edit_bold_rename_delete_undo() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="InputSheet" sheetId="1" r:id="rId1"/>
    <sheet name="ArchiveSheet" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" s="1"><v>10</v></c>
      <c r="B1" s="2"><f>A1*2</f><v>20</v></c>
      <c r="C1" s="3"><v>30</v></c>
      <c r="D1" s="0"><v>40</v></c>
    </row>
  </sheetData>
  <sheetProtection algorithmName="SHA-512" hashValue="hashS1==" saltValue="saltS1==" spinCount="100000" sheet="1" objects="1" scenarios="1" sort="0" autoFilter="0"/>
</worksheet>"#;
    let sheet2 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1"><v>99</v></c></row></sheetData>
  <sheetProtection algorithmName="SHA-512" hashValue="hashS2==" saltValue="saltS2==" spinCount="100000" sheet="1"/>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles_xml),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/sheet2.xml", sheet2),
    ]);

    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    assert!(!eng.unsupported_content_native().has_unsupported());

    // Edit unlocked cell A1, then apply Bold + Fill to A1 and Bold to hidden-formula B1.
    eng.set_cell_input_native(0, 0, 0, "25", 1000.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 1), "50");
    eng.apply_styles_native(0, "0 0 0 0\tb=1\tbg=FFFFEEAA\n0 1 0 1\tb=1", 2000.0)
        .unwrap();

    // Edit A1 again then Undo -> value returns to 25 while Bold+Fill+unlocked remain.
    eng.set_cell_input_native(0, 0, 0, "999", 3000.0).unwrap();
    assert!(eng.undo(4000.0));
    assert_eq!(eng.get_cell_display(0, 0, 0), "25");

    // Rename Sheet1 -> "BangGia" (protection must follow SheetId!).
    eng.rename_sheet_native(0, "BangGia").unwrap();

    // Delete Sheet2 then Undo delete Sheet2 -> Sheet2 protection must be restored!
    assert!(eng.delete_sheet(1));
    assert_eq!(eng.sheet_count(), 1);
    assert!(eng.undo(7000.0));
    assert_eq!(eng.sheet_count(), 2);

    let saved = eng.save_xlsx_native().unwrap();
    let arch = OpcArchive::read(&saved).unwrap();
    let out_s1 = std::str::from_utf8(arch.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    let out_s2 = std::str::from_utf8(arch.get("xl/worksheets/sheet2.xml").unwrap()).unwrap();
    let out_styles = std::str::from_utf8(arch.get("xl/styles.xml").unwrap()).unwrap();

    assert!(
        out_s1.contains("hashValue=\"hashS1==\"") && out_s1.contains("autoFilter=\"0\""),
        "Renamed Sheet1 must retain SHA-512 <sheetProtection>, got:\n{out_s1}"
    );
    assert!(
        out_s2.contains("hashValue=\"hashS2==\""),
        "Sheet2 restored via Undo must retain SHA-512 <sheetProtection>, got:\n{out_s2}"
    );
    assert!(
        out_styles.contains("<protection locked=\"0\"/>")
            && out_styles.contains("<protection hidden=\"1\"/>")
            && out_styles.contains("<protection locked=\"0\" hidden=\"1\"/>")
            && out_styles.contains("<b/>")
            && out_styles.contains("FFEEAA"),
        "Bold+Fill edits must preserve cell protection flags in styles.xml, got:\n{out_styles}"
    );

    // Verify permanent sheet deletion drops only that sheet's protection.
    assert!(eng.delete_sheet(1));
    let saved_after_del = eng.save_xlsx_native().unwrap();
    let arch_del = OpcArchive::read(&saved_after_del).unwrap();
    assert!(arch_del.get("xl/worksheets/sheet2.xml").is_none());
    let out_s1_del =
        std::str::from_utf8(arch_del.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(out_s1_del.contains("hashValue=\"hashS1==\""));

    // Verify CRDT delta sync preserves cell <protection> across peers (via RSOP v1 bool_flags).
    #[cfg(feature = "collab")]
    {
        let mut peer = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
        let delta = eng
            .collab_export_delta_native(&peer.collab_state_vector())
            .unwrap();
        peer.collab_import_delta_native(&delta, 9000.0).unwrap();
        let peer_saved = peer.save_xlsx_native().unwrap();
        let peer_arch = OpcArchive::read(&peer_saved).unwrap();
        let peer_s1 =
            std::str::from_utf8(peer_arch.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
        let peer_styles =
            std::str::from_utf8(peer_arch.get("xl/styles.xml").unwrap()).unwrap();
        assert!(peer_s1.contains("hashValue=\"hashS1==\""));
        assert!(peer_styles.contains("<protection locked=\"0\"/>"));
        assert!(peer_styles.contains("<protection hidden=\"1\"/>"));
        assert!(peer_styles.contains("<protection locked=\"0\" hidden=\"1\"/>"));
    }
}

#[test]
fn b2_wasm_engine_external_formulas_all_forms_cached_values_mixed_shifts_rename_delete_undo() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
  <Override PartName="/xl/externalLinks/externalLink2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
  <Override PartName="/xl/externalLinks/externalLink3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Main" sheetId="1" r:id="rId1"/>
    <sheet name="Sheet2" sheetId="2" r:id="rId2"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId4"/>
    <externalReference r:id="rId5"/>
    <externalReference r:id="rId6"/>
  </externalReferences>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink2.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink3.xml"/>
</Relationships>"#;
    let ext1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/><sheetName val="Price"/><sheetName val="Sheet2"/></sheetNames></externalBook>
</externalLink>"#;
    let ext1_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Book1.xlsx" TargetMode="External"/>
</Relationships>"#;
    let ext2 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1"><sheetNames><sheetName val="Sheet 1"/></sheetNames></externalBook>
</externalLink>"#;
    let ext3 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <externalBook r:id="rId1"><sheetNames><sheetName val="My 'Q1' Sheet"/></sheetNames></externalBook>
</externalLink>"#;

    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>10</v></c>
      <c r="B1"><f>[1]Sheet1!A1</f><v>42</v></c>
      <c r="C1"><f>B1*2</f></c>
    </row>
    <row r="2">
      <c r="A2"><v>20</v></c>
      <c r="B2" t="str"><f>'[2]Sheet 1'!B2</f><v>Widget</v></c>
      <c r="C2"><f>SUM(A1:A5)+[1]Sheet1!B2</f><v>250</v></c>
      <c r="D2"><f t="shared" ref="D2:D4" si="0">VLOOKUP(A2,[1]Price!$A:$B,2,0)</f><v>101</v></c>
    </row>
    <row r="3">
      <c r="A3"><v>30</v></c>
      <c r="B3" t="b"><f>'[3]My ''Q1'' Sheet'!C5</f><v>1</v></c>
      <c r="C3"><f>VLOOKUP(A2,[1]Price!$A:$B,2,FALSE)</f><v>123.45</v></c>
      <c r="D3"><f t="shared" si="0"/><v>102</v></c>
    </row>
    <row r="4">
      <c r="A4"><v>40</v></c>
      <c r="B4" t="e"><f>[1]Sheet1!A:A</f><v>#N/A</v></c>
      <c r="C4"><f>Sheet2!C3+[1]Sheet2!C3</f><v>500</v></c>
      <c r="D4"><f t="shared" si="0"/><v>103</v></c>
    </row>
    <row r="5">
      <c r="A5"><v>50</v></c>
      <c r="B5"><f>'C:\Data\[Book.xlsx]Sheet1'!A1</f><v>77</v></c>
    </row>
    <row r="6">
      <c r="B6"><f>[1]!GlobalRate</f><v>0.15</v></c>
    </row>
    <row r="7">
      <c r="B7"><f>[1]Sheet1!ExtPrice</f><v>99.5</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let sheet2 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="3"><c r="C3"><v>200</v></c></row></sheetData>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/externalLinks/externalLink1.xml", ext1),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext1_rels),
        ("xl/externalLinks/externalLink2.xml", ext2),
        ("xl/externalLinks/externalLink3.xml", ext3),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/sheet2.xml", sheet2),
    ]);

    // Test both eager (with recalculate=true!) and streaming load.
    let mut eng = WorkbookEngine::load_bytes_native(&bytes, true).unwrap();
    assert!(!eng.unsupported_content_native().has_unsupported());

    // Cached values preserved for Number, Text, Bool, Error, Path, ExternalName, Mixed, Shared!
    assert_eq!(eng.get_cell_display(0, 0, 1), "42");
    assert_eq!(eng.get_cell_display(0, 1, 1), "Widget");
    assert_eq!(eng.get_cell_display(0, 2, 1), "TRUE");
    assert_eq!(eng.get_cell_display(0, 3, 1), "#N/A");
    assert_eq!(eng.get_cell_display(0, 4, 1), "77");
    assert_eq!(eng.get_cell_display(0, 5, 1), "0,15");
    assert_eq!(eng.get_cell_display(0, 6, 1), "99,5");
    // Downstream local formula C1 (`=B1*2`) reads cached B1 (42) -> 84!
    assert_eq!(eng.get_cell_display(0, 0, 2), "84");
    assert_eq!(eng.get_cell_display(0, 1, 2), "250");
    assert_eq!(eng.get_cell_display(0, 2, 2), "123,45");
    assert_eq!(eng.get_cell_display(0, 3, 2), "500");
    assert_eq!(eng.get_cell_display(0, 1, 3), "101");
    assert_eq!(eng.get_cell_display(0, 2, 3), "102");
    assert_eq!(eng.get_cell_display(0, 3, 3), "103");

    // Immediate round-trip preserves every external <f> and cached <v> + type attribute!
    let saved0 = eng.save_xlsx_native().unwrap();
    let arch0 = OpcArchive::read(&saved0).unwrap();
    let s1_0 = std::str::from_utf8(arch0.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(s1_0.contains("<f>[1]Sheet1!A1</f><v>42</v>"), "B1 missing:\n{s1_0}");
    assert!(
        s1_0.contains("t=\"str\"><f>&apos;[2]Sheet 1&apos;!B2</f><v>Widget</v>"),
        "B2 missing:\n{s1_0}"
    );
    assert!(
        s1_0.contains("t=\"b\"><f>&apos;[3]My &apos;&apos;Q1&apos;&apos; Sheet&apos;!C5</f><v>1</v>"),
        "B3 missing:\n{s1_0}"
    );
    assert!(
        s1_0.contains("t=\"e\"><f>[1]Sheet1!A:A</f><v>#N/A</v>"),
        "B4 missing:\n{s1_0}"
    );
    assert!(
        s1_0.contains("<f>&apos;C:\\Data\\[Book.xlsx]Sheet1&apos;!A1</f><v>77</v>"),
        "B5 missing:\n{s1_0}"
    );
    assert!(
        s1_0.contains("<f>[1]!GlobalRate</f><v>0.15</v>"),
        "B6 missing:\n{s1_0}"
    );
    assert!(
        s1_0.contains("<f>[1]Sheet1!ExtPrice</f><v>99.5</v>"),
        "B7 missing:\n{s1_0}"
    );
    assert!(
        s1_0.contains("<f>VLOOKUP(A3,[1]Price!$A:$B,2,0)</f><v>102</v>")
            && s1_0.contains("<f>VLOOKUP(A4,[1]Price!$A:$B,2,0)</f><v>103</v>"),
        "Shared formula slaves must expand with external ref intact:\n{s1_0}"
    );

    // Edit external-formula cell B1 -> 999 -> C1 becomes 1998 -> Undo -> restores =[1]Sheet1!A1 & 42 & C1=84!
    eng.set_cell_input_native(0, 0, 1, "999", 1000.0).unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 1), "999");
    assert_eq!(eng.get_cell_display(0, 0, 2), "1998");
    assert!(eng.undo(2000.0));
    assert_eq!(eng.get_cell_display(0, 0, 1), "42");
    assert_eq!(eng.get_cell_display(0, 0, 2), "84");
    assert_eq!(
        eng.get_cell_formula(0, 0, 1).as_deref(),
        Some("=[1]Sheet1!A1")
    );

    // Insert 2 rows at row 0 -> local refs shift down by 2, external refs stay untouched!
    eng.insert_rows(0, 0, 2, 3000.0);
    assert_eq!(
        eng.get_cell_formula(0, 2, 1).as_deref(),
        Some("=[1]Sheet1!A1")
    );
    assert_eq!(eng.get_cell_display(0, 2, 1), "42");
    assert_eq!(eng.get_cell_display(0, 2, 2), "84");
    assert_eq!(
        eng.get_cell_formula(0, 3, 2).as_deref(),
        Some("=SUM(A3:A7)+[1]Sheet1!B2")
    );
    assert_eq!(eng.get_cell_display(0, 3, 2), "250");
    assert_eq!(
        eng.get_cell_formula(0, 4, 2).as_deref(),
        Some("=VLOOKUP(A4;[1]Price!$A:$B;2;FALSE)")
    );
    assert_eq!(eng.get_cell_display(0, 4, 2), "123,45");

    // Insert 1 col at col 0 -> local refs shift right by 1, external refs stay untouched!
    eng.insert_cols(0, 0, 1, 4000.0);
    assert_eq!(
        eng.get_cell_formula(0, 3, 3).as_deref(),
        Some("=SUM(B3:B7)+[1]Sheet1!B2")
    );
    assert_eq!(eng.get_cell_display(0, 3, 3), "250");

    // Rename local Sheet2 -> "LocalData": local Sheet2!C3 updates, external [1]Sheet2!C3 untouched!
    eng.rename_sheet_native(1, "LocalData").unwrap();
    assert_eq!(
        eng.get_cell_formula(0, 5, 3).as_deref(),
        Some("=LocalData!C3+[1]Sheet2!C3")
    );
    assert_eq!(eng.get_cell_display(0, 5, 3), "500");

    // Delete local "LocalData": local ref becomes #REF!, external [1]Sheet2!C3 stays untouched!
    assert!(eng.delete_sheet(1));
    assert_eq!(
        eng.get_cell_formula(0, 5, 3).as_deref(),
        Some("=#REF!+[1]Sheet2!C3")
    );

    // Final export preserves <externalReferences> + shifted local refs + untouched external refs!
    let saved_final = eng.save_xlsx_native().unwrap();
    let arch_f = OpcArchive::read(&saved_final).unwrap();
    let wb_f = std::str::from_utf8(arch_f.get("xl/workbook.xml").unwrap()).unwrap();
    let s1_f = std::str::from_utf8(arch_f.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(wb_f.contains("<externalReferences><externalReference r:id=\"rId4\"/><externalReference r:id=\"rId5\"/><externalReference r:id=\"rId6\"/></externalReferences>"));
    assert!(s1_f.contains("<f>SUM(B3:B7)+[1]Sheet1!B2</f><v>250</v>"));
    assert!(s1_f.contains("<f>#REF!+[1]Sheet2!C3</f>"));

    // Streaming load parity check.
    let mut sess = WorkbookLoadSession::start_native(&bytes, false).unwrap();
    while !sess.step_native(32).unwrap() {}
    let streamed = sess.finish_native().unwrap();
    assert!(!streamed.unsupported_content_native().has_unsupported());
    assert_eq!(streamed.get_cell_display(0, 0, 1), "42");
    assert_eq!(streamed.get_cell_display(0, 0, 2), "84");
}

#[test]
fn b3_controls_and_ole_objects_still_warn_while_protection_and_external_do_not() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Mixed" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sheet_mixed = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData><row r="1"><c r="A1"><f>[1]Source!A1</f><v>99</v></c></row></sheetData>
  <sheetProtection sheet="1"/>
  <controls><control shapeId="1" r:id="rId1" name="Check1"/></controls>
  <oleObjects><oleObject progId="Package" shapeId="2" r:id="rId2"/></oleObjects>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sheet_mixed),
    ]);
    let eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    let rep = eng.unsupported_content_native();
    assert!(rep.has_unsupported());
    assert!(rep.protected_sheets.is_empty());
    assert_eq!(rep.external_formula_count, 0);
    assert!(rep.external_formula_sheets.is_empty());
    assert_eq!(rep.control_count, 1);
    assert_eq!(rep.ole_object_count, 1);
}

#[test]
fn b2_mixed_formula_delete_rows_cols_undo_uncached_manual_and_3d_rejection() {
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId2"/></externalReferences>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#;
    let ext_link = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
  </externalBook>
</externalLink>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>10</v></c><c r="B1"><v>100</v></c></row>
    <row r="2"><c r="A2"><v>20</v></c></row>
    <row r="3"><c r="A3"><v>30</v></c></row>
    <row r="4"><c r="A4"><v>40</v></c></row>
    <row r="5"><c r="A5"><v>50</v></c><c r="C5"><f>SUM(A1:A5)+[1]Sheet1!B2+'https://contoso.sharepoint.com/[Budget 2026.xlsx]Q1'!D4</f><v>333</v></c></row>
  </sheetData>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/externalLinks/externalLink1.xml", ext_link),
    ]);

    let mut eng = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    assert_eq!(eng.get_cell_display(0, 4, 2), "333");

    // Delete row 1 (A2) -> local SUM(A1:A5) shrinks to SUM(A1:A4), external refs stay untouched!
    eng.delete_rows(0, 1, 1, 1000.0);
    assert_eq!(
        eng.get_cell_formula(0, 3, 2).as_deref(),
        Some("=SUM(A1:A4)+[1]Sheet1!B2+'https://contoso.sharepoint.com/[Budget 2026.xlsx]Q1'!D4")
    );
    assert_eq!(eng.get_cell_display(0, 3, 2), "333");

    // Delete col 1 (col B) -> formula cell moves from C4 to B4, local A1:A4 stays A1:A4, external untouched!
    eng.delete_cols(0, 1, 1, 2000.0);
    assert_eq!(
        eng.get_cell_formula(0, 3, 1).as_deref(),
        Some("=SUM(A1:A4)+[1]Sheet1!B2+'https://contoso.sharepoint.com/[Budget 2026.xlsx]Q1'!D4")
    );
    assert_eq!(eng.get_cell_display(0, 3, 1), "333");

    // Undo delete_cols and delete_rows -> restores C5 with SUM(A1:A5) and cached 333!
    assert!(eng.undo(3000.0));
    assert!(eng.undo(4000.0));
    assert_eq!(
        eng.get_cell_formula(0, 4, 2).as_deref(),
        Some("=SUM(A1:A5)+[1]Sheet1!B2+'https://contoso.sharepoint.com/[Budget 2026.xlsx]Q1'!D4")
    );
    assert_eq!(eng.get_cell_display(0, 4, 2), "333");

    // Filled or pasted elsewhere, the formula reads other cells: it must not show the 333 it had
    // at C5. Pasting values only still gives that 333.
    eng.fill_range_native(0, &[4, 2, 4, 2], &[4, 2, 5, 2], "copy", 4100.0)
        .unwrap();
    assert_eq!(
        eng.get_cell_formula(0, 5, 2).as_deref(),
        Some("=SUM(A2:A6)+[1]Sheet1!B3+'https://contoso.sharepoint.com/[Budget 2026.xlsx]Q1'!D5")
    );
    assert_eq!(eng.get_cell_display(0, 5, 2), "#REF!");
    eng.copy_range(0, &[4, 2, 4, 2], false);
    eng.paste_native(0, &[7, 4, 7, 4], "all", "none", false, false, 4200.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 7, 4), "#REF!");
    eng.paste_native(0, &[8, 4, 8, 4], "values", "none", false, false, 4300.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 8, 4), "333");

    // Manually typing a brand-new external formula over a populated cell (A1=10) must NOT keep
    // stale value 10 -> evaluates cleanly to #REF! (no cached external value exists).
    eng.set_cell_input_native(0, 0, 0, "=[1]Sheet1!Z9", 5000.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 0), "#REF!");
    assert_eq!(
        eng.get_cell_formula(0, 0, 0).as_deref(),
        Some("=[1]Sheet1!Z9")
    );

    // Local 3D multi-sheet ref `'Sheet1:Sheet3'!A1` must still be rejected with ParseError.
    let err = eng.set_cell_input_native(0, 1, 1, "='Sheet1:Sheet3'!A1", 6000.0);
    assert!(err.is_err(), "local 3D multi-sheet ref must remain rejected");
}
