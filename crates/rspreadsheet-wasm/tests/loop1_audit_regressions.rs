//! RED-FIRST regression tests for Loop 1 audit findings (`L1-1` through `L1-6`).

use rspreadsheet_wasm::{WorkbookEngine, WorkbookLoadSession};
use rspreadsheet_xlsx::{OpcArchive, OpcWriter};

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

fn xldapr_metadata_xml() -> &'static str {
    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
  <metadataTypes count="1">
    <metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>
  </metadataTypes>
  <futureMetadata name="XLDAPR" count="1">
    <bk><extLst><ext uri="{BDBB8CDC-FA1E-496E-A857-3C3F30C029C3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>
  </futureMetadata>
  <cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>
</metadata>"#
}

fn load_engine_en_us(bytes: &[u8], recalc: bool) -> WorkbookEngine {
    let mut session = WorkbookLoadSession::start_native(bytes, recalc).unwrap();
    while !session.step_native(4096).unwrap() {}
    let mut engine = session.finish_native().unwrap();
    engine.set_locale("en-US");
    engine
}

fn read_zip_part(xlsx_bytes: &[u8], path: &str) -> String {
    let archive = OpcArchive::read(xlsx_bytes).unwrap();
    let raw = archive.get(path).unwrap();
    std::str::from_utf8(raw).unwrap().to_string()
}

// ============================================================================
// L1-1: Unquoted `[n]Sheet1!` external refs across insert/delete/rename/duplicate
//       and `scope_external_defined_name_formula`
// ============================================================================
#[test]
fn l1_1_external_unquoted_sheet_refs_survive_insert_delete_rename_duplicate_and_ext_name_scoping() {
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
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId3"/>
  </externalReferences>
  <definedNames>
    <definedName name="Rate">[1]Sheet1!$A$1</definedName>
    <definedName name="LocalExt" localSheetId="0">[1]Sheet1!$A$1</definedName>
  </definedNames>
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
    <definedNames>
      <definedName name="SelfScoped" refersTo="=[1]Sheet1!$A$1"/>
    </definedNames>
    <sheetDataSet>
      <sheetData sheetId="0">
        <row r="1"><cell r="A1"><v>42</v></cell></row>
      </sheetData>
    </sheetDataSet>
  </externalBook>
</externalLink>"#;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="BookSource.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>10</v></c>
      <c r="B1"><v>5</v></c>
      <c r="C1"><f>Rate*2</f><v>84</v></c>
      <c r="D1"><f>[1]!SelfScoped+1</f><v>43</v></c>
      <c r="E1"><v>5</v></c>
    </row>
    <row r="2">
      <c r="A2"><f>SUM([1]Sheet1!A1:Sheet1!B2)</f><v>200</v></c>
    </row>
    <row r="3">
      <c r="A3"><f>[@Gia]+Sheet1!E1</f><v>55</v></c>
    </row>
  </sheetData>
  <conditionalFormatting sqref="A1">
    <cfRule type="expression" priority="1"><formula>A1&gt;[1]Sheet1!$A$1</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="1">
    <dataValidation type="custom" sqref="B1"><formula1>B1&lt;[1]Sheet1!$A$1</formula1></dataValidation>
  </dataValidations>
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

    let mut engine = load_engine_en_us(&bytes, true);
    assert_eq!(engine.get_cell_display(0, 0, 2), "84");
    assert_eq!(engine.get_cell_display(0, 0, 3), "43");
    assert_eq!(engine.get_cell_display(0, 1, 0), "200");

    // 1. Insert row 0 on local `Sheet1` -> external `[1]Sheet1!$A$1` in Rate/LocalExt/CF/DV must NOT shift!
    engine.insert_rows(0, 0, 1, 1000.0);
    engine
        .set_cell_input_native(0, 0, 5, "=Rate*3", 1100.0)
        .unwrap();
    assert_eq!(engine.get_cell_display(0, 0, 5), "126");
    assert_eq!(engine.get_cell_display(0, 1, 2), "84");
    assert_eq!(engine.get_cell_display(0, 1, 3), "43");

    // 2. Delete inserted row 0 -> external `[1]Sheet1!$A$1` must NOT become `[1]#REF!`!
    engine.delete_rows(0, 0, 1, 2000.0);
    engine
        .set_cell_input_native(0, 0, 5, "=LocalExt*3", 2100.0)
        .unwrap();
    assert_eq!(engine.get_cell_display(0, 0, 5), "126");
    assert_eq!(engine.get_cell_display(0, 0, 2), "84");

    // 3. Duplicate local `Sheet1` -> duplicated sheet's `LocalExt`, CF, DV, and verbatim `A2` must keep `[1]Sheet1!`,
    //    while local verbatim `A3` (`[@Gia]+Sheet1!E1`) rewrites local `Sheet1!` to `'Sheet1 (2)'!` and preserves `"55"`.
    let dup_idx = engine.duplicate_sheet_native(0, 2500.0).unwrap();
    assert_eq!(engine.get_cell_display(dup_idx, 0, 2), "84");
    assert_eq!(engine.get_cell_display(dup_idx, 1, 0), "200");
    assert_eq!(
        engine.get_cell_formula(dup_idx, 1, 0).as_deref(),
        Some("=SUM([1]Sheet1!A1:Sheet1!B2)")
    );
    assert_eq!(engine.get_cell_display(dup_idx, 2, 0), "55");
    assert_eq!(
        engine.get_cell_formula(dup_idx, 2, 0).as_deref(),
        Some("=[@Gia]+'Sheet1 (2)'!E1")
    );

    // 4. Rename local `Sheet1` -> `"My Sheet"` must NOT corrupt `[1]Sheet1!$A$1` into `[1]'My Sheet'!$A$1`!
    engine.rename_sheet_native(0, "My Sheet").unwrap();
    assert_eq!(engine.get_cell_display(0, 0, 2), "84");

    let saved = engine.save_xlsx_native().unwrap();
    let saved_wb_xml = read_zip_part(&saved, "xl/workbook.xml");
    let saved_s1_xml = read_zip_part(&saved, "xl/worksheets/sheet1.xml");
    let saved_s2_xml = read_zip_part(&saved, "xl/worksheets/sheet2.xml");

    assert!(
        saved_wb_xml.contains("<definedName name=\"Rate\">[1]Sheet1!$A$1</definedName>"),
        "Rate corrupted in workbook.xml: {saved_wb_xml}"
    );
    assert!(
        !saved_wb_xml.contains("[1]'My Sheet'")
            && !saved_wb_xml.contains("[1]'Sheet1 (2)'")
            && !saved_wb_xml.contains("[1]$")
            && !saved_wb_xml.contains("[1]#REF!"),
        "External sheet ref corrupted in workbook.xml: {saved_wb_xml}"
    );
    assert!(
        saved_s1_xml.contains("[1]Sheet1!$A$1")
            && !saved_s1_xml.contains("[1]'My Sheet'")
            && !saved_s1_xml.contains("[1]$"),
        "CF/DV external ref corrupted in sheet1.xml: {saved_s1_xml}"
    );
    assert!(
        saved_s2_xml.contains("[1]Sheet1!$A$1")
            && !saved_s2_xml.contains("[1]'Sheet1 (2)'")
            && !saved_s2_xml.contains("[1]'My Sheet'"),
        "CF/DV external ref corrupted in duplicated sheet2.xml: {saved_s2_xml}"
    );
}

// ============================================================================
// L1-2: `sort_range`, `remove_duplicates`, `Cut`/`Copy`+`Paste`, `fill_range`
//       preserve verbatim formulas, uncached external values, and loaded path refs
// ============================================================================
#[test]
fn l1_2_sort_dedup_cut_copy_fill_preserve_verbatim_uncached_external_and_path_formulas() {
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
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId3"/>
  </externalReferences>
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
        <row r="1"><cell r="A1"><v>50</v></cell></row>
      </sheetData>
    </sheetDataSet>
  </externalBook>
</externalLink>"#;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="BookSource.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="str"><v>Gia</v></c>
      <c r="B1" t="str"><v>Verbatim</v></c>
      <c r="C1" t="str"><v>UncachedExt</v></c>
      <c r="D1" t="str"><v>PathExt</v></c>
    </row>
    <row r="2">
      <c r="A2"><v>30</v></c>
      <c r="B2"><f>[@Gia]*2</f><v>60</v></c>
      <c r="C2"><f>[1]Sheet1!Z1</f><v>300</v></c>
      <c r="D2"><f>'C:\Data\[Book.xlsx]Sheet1'!A1</f><v>77</v></c>
    </row>
    <row r="3">
      <c r="A3"><v>10</v></c>
      <c r="B3"><f>[@Gia]*2</f><v>20</v></c>
      <c r="C3"><f>[1]Sheet1!Z2</f><v>100</v></c>
      <c r="D3"><f>'C:\Data\[Book.xlsx]Sheet1'!A2</f><v>88</v></c>
    </row>
    <row r="4">
      <c r="A4"><v>10</v></c>
      <c r="B4"><f>[@Gia]*2</f><v>20</v></c>
      <c r="C4"><f>[1]Sheet1!Z2</f><v>100</v></c>
      <c r="D4"><f>'C:\Data\[Book.xlsx]Sheet1'!A2</f><v>88</v></c>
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

    let mut engine = load_engine_en_us(&bytes, true);

    // 1. Sort rows 2..4 (0-indexed 1..=3) ascending by column A (`&[0, 0, 0, 0]`):
    engine
        .sort_range_native(0, &[1, 0, 3, 3], &[0, 0, 0, 0], &[], 1000.0)
        .unwrap();
    assert_eq!(engine.get_cell_display(0, 1, 0), "10");
    assert_eq!(
        engine.get_cell_formula(0, 1, 1).as_deref(),
        Some("=[@Gia]*2")
    );
    assert_eq!(engine.get_cell_display(0, 1, 1), "20");
    assert_eq!(
        engine.get_cell_formula(0, 1, 2).as_deref(),
        Some("=[1]Sheet1!Z2")
    );
    assert_eq!(engine.get_cell_display(0, 1, 2), "100");
    assert_eq!(engine.get_cell_display(0, 1, 3), "88");

    assert_eq!(engine.get_cell_display(0, 3, 0), "30");
    assert_eq!(
        engine.get_cell_formula(0, 3, 1).as_deref(),
        Some("=[@Gia]*2")
    );
    assert_eq!(engine.get_cell_display(0, 3, 1), "60");
    assert_eq!(
        engine.get_cell_formula(0, 3, 2).as_deref(),
        Some("=[1]Sheet1!Z1")
    );
    assert_eq!(engine.get_cell_display(0, 3, 2), "300");
    assert_eq!(engine.get_cell_display(0, 3, 3), "77");

    // 2. Remove duplicates on rows 2..4 (0-indexed 1..=3) keyed by column A (`&[0]`):
    let removed = engine
        .remove_duplicates_native(0, &[1, 0, 3, 3], &[0], 2000.0)
        .unwrap();
    assert_eq!(removed, 1);
    assert_eq!(
        engine.get_cell_formula(0, 2, 1).as_deref(),
        Some("=[@Gia]*2")
    );
    assert_eq!(engine.get_cell_display(0, 2, 1), "60");
    assert_eq!(engine.get_cell_display(0, 2, 2), "300");
    assert_eq!(engine.get_cell_display(0, 2, 3), "77");

    // 3. Cut + Paste (`move_cells`) of row 3 (`B3:D3`: verbatim, uncached `[1]`, AND legacy file-path `'C:\Data\[Book.xlsx]Sheet1'!A1`):
    engine.copy_range(0, &[2, 1, 2, 3], true);
    engine
        .paste_native(0, &[6, 1, 6, 3], "all", "none", false, false, 3100.0)
        .unwrap();
    assert_eq!(engine.get_cell_display(0, 2, 1), "");
    assert_eq!(engine.get_cell_display(0, 2, 2), "");
    assert_eq!(engine.get_cell_display(0, 2, 3), "");

    assert_eq!(
        engine.get_cell_formula(0, 6, 1).as_deref(),
        Some("=[@Gia]*2")
    );
    assert_eq!(engine.get_cell_display(0, 6, 1), "60");
    assert_eq!(
        engine.get_cell_formula(0, 6, 2).as_deref(),
        Some("=[1]Sheet1!Z1")
    );
    assert_eq!(engine.get_cell_display(0, 6, 2), "300");
    assert!(
        engine
            .get_cell_formula(0, 6, 3)
            .as_deref()
            .is_some_and(|f| f.contains("Book.xlsx")),
        "Expected path formula at D7, got {:?}",
        engine.get_cell_formula(0, 6, 3)
    );
    assert_eq!(engine.get_cell_display(0, 6, 3), "77");

    // 4. Copy + Paste and Fill Down on already-loaded external-path cell D7 (`(6, 3)`):
    engine.copy_range(0, &[6, 3, 6, 3], false);
    engine
        .paste_native(0, &[8, 3, 8, 3], "all", "none", false, false, 3200.0)
        .unwrap();
    assert!(
        engine
            .get_cell_formula(0, 8, 3)
            .as_deref()
            .is_some_and(|f| f.contains("Book.xlsx"))
    );
    engine
        .fill_range_native(0, &[6, 3, 6, 3], &[6, 3, 7, 3], "all", 3300.0)
        .unwrap();
    assert!(
        engine
            .get_cell_formula(0, 7, 3)
            .as_deref()
            .is_some_and(|f| f.contains("Book.xlsx"))
    );
}

// ============================================================================
// L1-3: Verbatim & uncached-external multi-cell array formulas survive recalc,
//       unrelated edits, overwrite + undo, collab sync, and `.xlsx` export
// ============================================================================
#[test]
fn l1_3_verbatim_and_uncached_external_multicell_array_formulas_survive_recalc_undo_collab_and_save()
{
    let ct = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId3"/>
  </externalReferences>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata" Target="metadata.xml"/>
</Relationships>"#;
    let ext_link = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
    <sheetDataSet>
      <sheetData sheetId="0">
        <row r="1"><cell r="A1"><v>1</v></cell></row>
      </sheetData>
    </sheetDataSet>
  </externalBook>
</externalLink>"#;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="BookSource.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>1+1</f><v>2</v></c>
    </row>
    <row r="2">
      <c r="B2" cm="1"><f t="array" ref="B2:B4">_xlfn.SORT(Bang1[Gia])</f><v>10</v></c>
      <c r="D2"><f t="array" ref="D2:D4">Bang1[Gia]*2</f><v>100</v></c>
      <c r="E2" cm="1"><f t="array" ref="E2:E4">[1]Sheet1!Z1:Z3*2</f><v>7</v></c>
    </row>
    <row r="3">
      <c r="B3"><v>20</v></c>
      <c r="D3"><v>200</v></c>
      <c r="E3"><v>8</v></c>
    </row>
    <row r="4">
      <c r="B4"><v>30</v></c>
      <c r="D4"><v>300</v></c>
      <c r="E4"><v>9</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles_xml()),
        ("xl/metadata.xml", xldapr_metadata_xml()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/externalLinks/externalLink1.xml", ext_link),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ]);

    let mut engine = load_engine_en_us(&bytes, true);
    engine.set_cell_input_native(0, 4, 0, "99", 1000.0).unwrap();

    // Non-anchor cached cells MUST NOT be wiped!
    assert_eq!(engine.get_cell_display(0, 1, 1), "10");
    assert_eq!(engine.get_cell_display(0, 2, 1), "20");
    assert_eq!(engine.get_cell_display(0, 3, 1), "30");

    assert_eq!(engine.get_cell_display(0, 1, 3), "100");
    assert_eq!(engine.get_cell_display(0, 2, 3), "200");
    assert_eq!(engine.get_cell_display(0, 3, 3), "300");

    assert_eq!(engine.get_cell_display(0, 1, 4), "7");
    assert_eq!(engine.get_cell_display(0, 2, 4), "8");
    assert_eq!(engine.get_cell_display(0, 3, 4), "9");

    // Overwrite B2 and D2, then undo -> `cm="1"` and `t="array" ref="B2:B4"` / `ref="D2:D4"` must survive!
    engine
        .set_cell_input_native(0, 1, 1, "999", 2000.0)
        .unwrap();
    engine.undo(3000.0);
    engine
        .set_cell_input_native(0, 1, 3, "888", 4000.0)
        .unwrap();
    engine.undo(5000.0);

    let saved = engine.save_xlsx_native().unwrap();
    let s1_xml = read_zip_part(&saved, "xl/worksheets/sheet1.xml");
    assert!(
        s1_xml.contains("r=\"B2\"") && s1_xml.contains("ref=\"B2:B4\""),
        "B2 dynamic array ref=\"B2:B4\" lost after undo/save: {s1_xml}"
    );
    assert!(
        s1_xml.contains("r=\"B2\" cm=\"1\"") || s1_xml.contains("cm=\"1\" r=\"B2\""),
        "B2 cm=\"1\" lost after undo/save: {s1_xml}"
    );
    assert!(
        s1_xml.contains("ref=\"D2:D4\""),
        "D2 CSE multi-cell array ref=\"D2:D4\" lost after undo/save: {s1_xml}"
    );
    assert!(
        s1_xml.contains("ref=\"E2:E4\"")
            && (s1_xml.contains("r=\"E2\" cm=\"1\"") || s1_xml.contains("cm=\"1\" r=\"E2\"")),
        "E2 uncached external dynamic array metadata lost: {s1_xml}"
    );

    #[cfg(feature = "collab")]
    {
        let empty_sv: &[u8] = b"RSSV\x01\x00";
        let full_delta = engine.collab_export_delta_native(empty_sv).unwrap();
        let peer = WorkbookEngine::join_room_native("en-US", 77, &full_delta, 6000.0).unwrap();
        assert_eq!(peer.get_cell_display(0, 2, 1), "20");
        assert_eq!(peer.get_cell_display(0, 3, 1), "30");
        assert_eq!(peer.get_cell_display(0, 2, 3), "200");
        assert_eq!(peer.get_cell_display(0, 3, 3), "300");
        let peer_saved = peer.save_xlsx_native().unwrap();
        let peer_s1_xml = read_zip_part(&peer_saved, "xl/worksheets/sheet1.xml");
        assert!(
            peer_s1_xml.contains("ref=\"B2:B4\"") && peer_s1_xml.contains("ref=\"D2:D4\""),
            "Peer join_room lost multi-cell array refs: {peer_s1_xml}"
        );
    }
}

// ============================================================================
// L1-4 (+ #145 real-Excel sparse `<sheetData>` correction):
//       Sparse external range with omitted blank cells (`B3` blank in `B1:B5`)
//       recalculates live, while completely uncached range (`Z1:Z5`) & absent
//       direct single-cell ref (`B3`) preserve cached `<v>`, plus self-closing
//       `<cell t="str"><v/></cell>`, chained external `<definedName>`, and
//       unparseable local `<definedName>`
// ============================================================================
#[test]
fn l1_4_partial_external_range_empty_str_v_chained_ext_defined_name_and_unparseable_local_defined_name()
{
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
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
  <externalReferences>
    <externalReference r:id="rId3"/>
  </externalReferences>
  <definedNames>
    <definedName name="TblCol">Bang1[Gia]</definedName>
  </definedNames>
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
    <definedNames>
      <definedName name="ExtBase" refersTo="=Sheet1!$A$1"/>
      <definedName name="ChainedExt" refersTo="=ExtBase*2"/>
      <definedName name="SheetScopedChain" refersTo="=Sheet1!ExtBase+5" sheetId="0"/>
    </definedNames>
    <sheetDataSet>
      <sheetData sheetId="0">
        <row r="1">
          <cell r="A1"><v>10</v></cell>
          <cell r="B1"><v>10</v></cell>
          <cell r="C1" t="str"><v/></cell>
        </row>
        <row r="2"><cell r="B2"><v>20</v></cell></row>
        <row r="4"><cell r="B4"><v>40</v></cell></row>
        <row r="5"><cell r="B5"><v>50</v></cell></row>
      </sheetData>
    </sheetDataSet>
  </externalBook>
</externalLink>"#;
    let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="BookSource.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="B1"><f>SUM([1]Sheet1!B1:B5)+D1</f><v>125</v></c>
      <c r="D1"><v>5</v></c>
      <c r="E1"><f>SUM([1]Sheet1!Z1:Z5)+D1</f><v>999</v></c>
    </row>
    <row r="2">
      <c r="B2"><f>INDEX([1]Sheet1!B1:B5,3)+D1</f><v>5</v></c>
      <c r="C2" t="b"><f>ISBLANK(INDEX([1]Sheet1!B1:B5,3))</f><v>1</v></c>
      <c r="E2"><f>[1]Sheet1!B3+D1</f><v>777</v></c>
    </row>
    <row r="3">
      <c r="B3"><f>[1]!ChainedExt+D1</f><v>25</v></c>
      <c r="C3"><f>[1]Sheet1!SheetScopedChain+D1</f><v>20</v></c>
    </row>
    <row r="4">
      <c r="B4" t="str"><f>LEN([1]Sheet1!C1)&amp;"|"&amp;ISBLANK([1]Sheet1!C1)&amp;"|"&amp;ISTEXT([1]Sheet1!C1)</f><v>0|FALSE|TRUE</v></c>
      <c r="C4" t="str"><f>[1]Sheet1!C1</f><v></v></c>
    </row>
    <row r="5">
      <c r="B5"><f>SUM(TblCol)+D1</f><v>65</v></c>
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

    let mut engine = load_engine_en_us(&bytes, true);
    engine.set_cell_input_native(0, 0, 3, "20", 1000.0).unwrap();

    // Real Excel omits blank cells (`B3` in `B1:B5`) from `externalLink*.xml` `<sheetData>`:
    // B1 (`SUM([1]Sheet1!B1:B5)+D1` -> `120 + 20 = 140`), B2 (`INDEX(...,3)+D1` -> `0 + 20 = 20`),
    // and C2 (`ISBLANK(INDEX(...,3))` -> `TRUE`) MUST recalculate live with `staleExternalFormula:false`!
    assert_eq!(engine.get_cell_display(0, 0, 1), "140");
    assert_eq!(engine.get_cell_display(0, 1, 1), "20");
    assert_eq!(engine.get_cell_display(0, 1, 2), "TRUE");
    let b1_snap = engine.cell_snapshot(0, 0, 1);
    let b2_snap = engine.cell_snapshot(0, 1, 1);
    let c2_snap = engine.cell_snapshot(0, 1, 2);
    assert!(
        !b1_snap.contains("\"staleExternalFormula\":true"),
        "Expected B1 staleExternalFormula omitted/false, got: {b1_snap}"
    );
    assert!(
        !b2_snap.contains("\"staleExternalFormula\":true"),
        "Expected B2 staleExternalFormula omitted/false, got: {b2_snap}"
    );
    assert!(
        !c2_snap.contains("\"staleExternalFormula\":true"),
        "Expected C2 staleExternalFormula omitted/false, got: {c2_snap}"
    );

    // Completely uncached range E1 (`[1]Sheet1!Z1:Z5` -> 0 cached cells) and uncached direct single-cell
    // ref E2 (`[1]Sheet1!B3` absent from `present_cells`) MUST preserve cached `"999"` and `"777"`
    // and mark `staleExternalFormula:true`!
    assert_eq!(engine.get_cell_display(0, 0, 4), "999");
    assert_eq!(engine.get_cell_display(0, 1, 4), "777");
    let e1_snap = engine.cell_snapshot(0, 0, 4);
    let e2_snap = engine.cell_snapshot(0, 1, 4);
    assert!(
        e1_snap.contains("\"staleExternalFormula\":true"),
        "Expected E1 staleExternalFormula:true, got: {e1_snap}"
    );
    assert!(
        e2_snap.contains("\"staleExternalFormula\":true"),
        "Expected E2 staleExternalFormula:true, got: {e2_snap}"
    );

    // B3 (`[1]!ChainedExt+D1`) -> `ExtBase (10) * 2 + 20 = 40`
    // C3 (`[1]Sheet1!SheetScopedChain+D1`) -> `Sheet1!ExtBase (10) + 5 + 20 = 35`
    assert_eq!(engine.get_cell_display(0, 2, 1), "40");
    assert_eq!(engine.get_cell_display(0, 2, 2), "35");

    // B4 & C4 (`<cell r="C1" t="str"><v/></cell>`) -> `""`, `ISBLANK=FALSE`, `ISTEXT=TRUE`
    assert_eq!(engine.get_cell_display(0, 3, 1), "0|FALSE|TRUE");
    assert_eq!(engine.get_cell_display(0, 3, 2), "");

    // B5 (`SUM(TblCol)+D1` where `TblCol = Bang1[Gia]` is unparseable) -> preserves cached `"65"`!
    assert_eq!(engine.get_cell_display(0, 4, 1), "65");
}

// ============================================================================
// L1-5: `cellXfs[0]` unlocked default cell protection (`<protection locked="0"/>`)
//       & `duplicate_sheet` `<sheetProtection>` preservation
// ============================================================================
#[test]
fn l1_5_xf0_unlocked_default_protection_and_duplicate_sheet_protection() {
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
  <sheets>
    <sheet name="ProtectedForm" sheetId="1" r:id="rId1"/>
  </sheets>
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
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"><protection locked="0"/></xf></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="1"/></xf>
  </cellXfs>
</styleSheet>"#;
    let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" s="1"><v>999</v></c>
    </row>
  </sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1"/>
</worksheet>"#;

    let bytes = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles_xml),
        ("xl/worksheets/sheet1.xml", sheet1),
    ]);

    let mut engine = load_engine_en_us(&bytes, true);
    // Type `"123"` into blank B5, `"2026-12-28"` into blank D5, and apply Bold to blank C5:
    engine
        .set_cell_input_native(0, 4, 1, "123", 1000.0)
        .unwrap();
    engine
        .apply_styles_native(0, "4 2 4 2\tb=1", 2000.0)
        .unwrap();
    engine
        .set_cell_input_native(0, 4, 3, "2026-12-28", 3000.0)
        .unwrap();
    let _dup = engine.duplicate_sheet_native(0, 3500.0).unwrap();
    let rep = engine.unsupported_content_native();
    assert!(
        rep.protected_sheets.is_empty() && !rep.has_unsupported(),
        "Duplicating a protected sheet must not flag false unsupported content warning: {rep:?}"
    );

    let saved = engine.save_xlsx_native().unwrap();
    let out_styles = read_zip_part(&saved, "xl/styles.xml");
    let out_s1 = read_zip_part(&saved, "xl/worksheets/sheet1.xml");
    let out_s2 = read_zip_part(&saved, "xl/worksheets/sheet2.xml");

    // Parse `<cellXfs>` entries in `out_styles` to check each `xf` index's `locked` flag:
    let cell_xfs_body = out_styles
        .split("<cellXfs")
        .nth(1)
        .and_then(|s| s.split("</cellXfs>").next())
        .unwrap();
    let mut xf_locked: Vec<bool> = Vec::new();
    let mut cursor = cell_xfs_body;
    while let Some(pos) = cursor.find("<xf ") {
        cursor = &cursor[pos + 4..];
        let gt = cursor.find('>').unwrap();
        if cursor[..gt].ends_with('/') {
            xf_locked.push(false);
            cursor = &cursor[gt + 1..];
        } else {
            let end = cursor.find("</xf>").unwrap();
            let xf_inner = &cursor[..end];
            let locked = xf_inner.contains("locked=\"1\"") || xf_inner.contains("locked=\"true\"");
            xf_locked.push(locked);
            cursor = &cursor[end + 5..];
        }
    }

    let style_idx_of_cell = |xml: &str, cell_ref: &str| -> usize {
        let pat = format!("r=\"{cell_ref}\"");
        let idx = xml
            .find(&pat)
            .unwrap_or_else(|| panic!("missing {cell_ref} in {xml}"));
        let c_start = xml[..idx].rfind("<c ").unwrap();
        let c_end = xml[c_start..].find('>').unwrap() + c_start;
        let tag = &xml[c_start..c_end];
        if let Some(sp) = tag.find(" s=\"") {
            let rest = &tag[sp + 4..];
            let eq = rest.find('"').unwrap();
            rest[..eq].parse::<usize>().unwrap()
        } else {
            0
        }
    };

    assert!(
        xf_locked[style_idx_of_cell(&out_s1, "A1")],
        "A1 must remain explicitly locked=\"1\""
    );
    assert!(
        !xf_locked[style_idx_of_cell(&out_s1, "B5")],
        "B5 typed on xf0 unlocked sheet must remain locked=\"0\", styles={out_styles}, s1={out_s1}"
    );
    assert!(
        !xf_locked[style_idx_of_cell(&out_s1, "C5")],
        "C5 bolded on xf0 unlocked sheet must remain locked=\"0\", styles={out_styles}, s1={out_s1}"
    );
    assert!(
        !xf_locked[style_idx_of_cell(&out_s1, "D5")],
        "D5 date-typed on xf0 unlocked sheet must remain locked=\"0\", styles={out_styles}, s1={out_s1}"
    );
    assert!(
        out_s2.contains("<sheetProtection") && out_s2.contains("sheet=\"1\""),
        "Duplicated sheet2.xml lost <sheetProtection>: {out_s2}"
    );

    // Also verify when a protected sheet ALSO has `<oleObjects>` (`has_unsupported() == true`),
    // duplicating the sheet keeps `protected_sheets` empty while preserving `<sheetProtection>`:
    let sheet1_with_ole = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" s="1"><v>999</v></c></row></sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1"/>
  <oleObjects><oleObject progId="Package" shapeId="1025"/></oleObjects>
</worksheet>"#;
    let bytes_ole = build_xlsx(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles_xml),
        ("xl/worksheets/sheet1.xml", sheet1_with_ole),
    ]);
    let mut eng_ole = load_engine_en_us(&bytes_ole, true);
    let _ = eng_ole.duplicate_sheet_native(0, 1000.0).unwrap();
    let rep_ole = eng_ole.unsupported_content_native();
    assert!(
        rep_ole.protected_sheets.is_empty() && rep_ole.ole_object_count == 1,
        "protected_sheets must remain empty even when ole_object_count > 0: {rep_ole:?}"
    );
}

// ============================================================================
// L1-6: Downgraded external formula paste with cached display string starting
//       with `'='` pastes literal text instead of executing as a live formula
// ============================================================================
#[test]
fn l1_6_paste_downgraded_external_formula_with_leading_equals_cached_text() {
    let mut engine = WorkbookEngine::new("en-US");
    engine
        .paste_cells_native(
            0,
            &[0, 0, 0, 4],
            &[0, 0],
            "=[1]Sheet1!A1\t=[1]Sheet1!B1\t=[1]Sheet1!C1\t=[1]Sheet1!D1\t=[1]Sheet1!E1",
            Some("=1+1\t=[9]Sheet1!Q7\t42\t =1+1\t =[9]Sheet1!Q7"),
            "",
            &[],
            "all",
            "none",
            false,
            false,
            1000.0,
        )
        .unwrap();

    assert_eq!(
        engine.take_last_paste_notice_json(),
        r#"{"code":"EXTERNAL_FORMULA_PASTED_AS_VALUES","count":5}"#
    );
    assert_eq!(engine.get_cell_formula(0, 0, 0), None);
    assert_eq!(engine.get_cell_display(0, 0, 0), "=1+1");
    assert_eq!(engine.get_cell_formula(0, 0, 1), None);
    assert_eq!(engine.get_cell_display(0, 0, 1), "=[9]Sheet1!Q7");
    assert_eq!(engine.get_cell_formula(0, 0, 2), None);
    assert_eq!(engine.get_cell_display(0, 0, 2), "42");
    assert_eq!(engine.get_cell_formula(0, 0, 3), None);
    assert_eq!(engine.get_cell_display(0, 0, 3), " =1+1");
    assert_eq!(engine.get_cell_formula(0, 0, 4), None);
    assert_eq!(engine.get_cell_display(0, 0, 4), " =[9]Sheet1!Q7");
}

#[test]
#[ignore]
fn loop1_export_xlsx_samples_for_excel_com() {
    let out_dir = std::path::PathBuf::from(
        std::env::var("RSPREADSHEET_EXCEL_COM_TMP_DIR")
            .expect("RSPREADSHEET_EXCEL_COM_TMP_DIR must be set"),
    );
    std::fs::create_dir_all(&out_dir).unwrap();

    // 1. L1-1: external `[1]Sheet1!$A$1` in Rate, LocalExt, CF, DV + verbatim formulas after
    //    insert_rows, delete_rows, duplicate_sheet, AND rename_sheet("My Sheet")!
    {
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
  <definedNames>
    <definedName name="Rate">[1]Sheet1!$A$1</definedName>
    <definedName name="LocalExt" localSheetId="0">[1]Sheet1!$A$1</definedName>
  </definedNames>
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
    <sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>42</v></cell></row></sheetData></sheetDataSet>
  </externalBook>
</externalLink>"#;
        let ext_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="BookSource.xlsx" TargetMode="External"/>
</Relationships>"#;
        let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>10</v></c><c r="B1"><v>5</v></c><c r="C1"><f>Rate*2</f><v>84</v></c></row>
    <row r="2"><c r="A2"><f>SUM([1]Sheet1!A1:Sheet1!B2)</f><v>200</v></c></row>
  </sheetData>
  <conditionalFormatting sqref="A1">
    <cfRule type="expression" priority="1"><formula>A1&gt;[1]Sheet1!$A$1</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="1">
    <dataValidation type="custom" sqref="B1"><formula1>B1&lt;[1]Sheet1!$A$1</formula1></dataValidation>
  </dataValidations>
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
        let mut engine = load_engine_en_us(&bytes, true);
        engine.insert_rows(0, 0, 1, 1000.0);
        engine.delete_rows(0, 0, 1, 2000.0);
        let _ = engine.duplicate_sheet_native(0, 2500.0).unwrap();
        engine.rename_sheet_native(0, "My Sheet").unwrap();
        std::fs::write(out_dir.join("l1_1_ext_refs.xlsx"), engine.save_xlsx_native().unwrap()).unwrap();
    }

    // 2. L1-5: xf0 unlocked default cell protection + duplicate_sheet `<sheetProtection>`
    {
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
  <sheets><sheet name="ProtectedForm" sheetId="1" r:id="rId1"/></sheets>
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
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"><protection locked="0"/></xf></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="1"/></xf>
  </cellXfs>
</styleSheet>"#;
        let sheet1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData><row r="1"><c r="A1" s="1"><v>999</v></c></row></sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1"/>
</worksheet>"#;
        let bytes = build_xlsx(&[
            ("[Content_Types].xml", ct),
            ("_rels/.rels", root_rels),
            ("xl/workbook.xml", wb_xml),
            ("xl/_rels/workbook.xml.rels", wb_rels),
            ("xl/styles.xml", styles_xml),
            ("xl/worksheets/sheet1.xml", sheet1),
        ]);
        let mut engine = load_engine_en_us(&bytes, true);
        engine.set_cell_input_native(0, 4, 1, "123", 1000.0).unwrap();
        engine.apply_styles_native(0, "4 2 4 2\tb=1", 2000.0).unwrap();
        engine.set_cell_input_native(0, 4, 3, "2026-12-28", 3000.0).unwrap();
        let _ = engine.duplicate_sheet_native(0, 3500.0).unwrap();
        std::fs::write(out_dir.join("l1_5_protection.xlsx"), engine.save_xlsx_native().unwrap()).unwrap();
    }
}
