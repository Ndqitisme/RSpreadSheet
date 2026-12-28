//! Loop 5 RED-FIRST regression tests for `L5-2`, `L5-3`, and `L5-4`:
//! - `L5-2`: Row/column insert or delete on an `.xlsx` worksheet containing an Excel Table
//!   (`xl/tables/table1.xml`) shifts `table@ref` and `<autoFilter ref="..."/>` (and syncs or
//!   cleanly detaches `<tableParts>` when header/columns are structurally altered).
//! - `L5-3`: Duplicating a worksheet with embedded drawings (`xl/drawings/drawing1.xml`)
//!   synthesizes a distinct `xl/drawings/drawing2.xml` + `.rels` + `[Content_Types].xml` override
//!   for the duplicated sheet AND keeps the original sheet's `drawing1.xml` anchors isolated when
//!   rows/columns shift on the duplicate.
//! - `L5-4`: Remote collaborative structural edits (`collab_import_delta_native`) mark verbatim
//!   formulas (`[@Gia]*2`) `unshifted = true` on receiving peers so overwrite save warnings fire.

use rspreadsheet_model::DrawingAnchor;
use rspreadsheet_wasm::{WorkbookEngine, WorkbookLoadSession};
use rspreadsheet_xlsx::{LoadOptions, OpcArchive, OpcWriter, read_xlsx_bytes};

fn build_xlsx_from_parts(parts: &[(&str, &[u8])]) -> Vec<u8> {
    let mut opc = OpcWriter::new();
    for &(path, bytes) in parts {
        opc.add_auto(path, bytes).expect("add zip entry");
    }
    opc.finish()
}

fn build_table_xlsx_fixture() -> Vec<u8> {
    let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let workbook_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sheet1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>SP</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Gia</t></is></c>
      <c r="C1" t="inlineStr"><is><t>NhanDoi</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>Tao</t></is></c>
      <c r="B2"><v>100</v></c>
      <c r="C2"><f>[@Gia]*2</f><v>200</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>Cam</t></is></c>
      <c r="B3"><v>250</v></c>
      <c r="C3"><f>[@Gia]*2</f><v>500</v></c>
    </row>
  </sheetData>
  <tableParts count="1">
    <tablePart r:id="rId1"/>
  </tableParts>
</worksheet>"#;
    let sheet1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>"#;
    let table1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
       id="1" name="TblGia" displayName="TblGia" ref="A1:C3" totalsRowShown="0">
  <autoFilter ref="A1:C3"/>
  <tableColumns count="3">
    <tableColumn id="1" name="SP"/>
    <tableColumn id="2" name="Gia"/>
    <tableColumn id="3" name="NhanDoi">
      <calculatedColumnFormula>TblGia[[#This Row],[Gia]]*2</calculatedColumnFormula>
    </tableColumn>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"#;

    build_xlsx_from_parts(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sheet1_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
        ("xl/tables/table1.xml", table1_xml),
    ])
}

fn build_drawing_xlsx_fixture() -> Vec<u8> {
    let png = b"\x89PNG\r\n\x1a\n\x00\x00\x00\x0dIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x02\x00\x00\x00\x90wS\xde\x00\x00\x00\x0cIDATx\x9cc\xf8\xcf\xc0\x00\x00\x03\x01\x01\x00\xc9\xfe\x92\xef\x00\x00\x00\x00IEND\xaeB`\x82";
    let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let workbook_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sheet1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1"><c r="A1" t="inlineStr"><is><t>ImgTest</t></is></c></row>
  </sheetData>
  <drawing r:id="rId1"/>
</worksheet>"#;
    let sheet1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#;
    let drawing1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>7</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr/>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#;
    let drawing1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>"#;

    build_xlsx_from_parts(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sheet1_xml),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
        ("xl/drawings/drawing1.xml", drawing1_xml),
        ("xl/drawings/_rels/drawing1.xml.rels", drawing1_rels),
        ("xl/media/image1.png", png),
    ])
}

#[test]
fn l5_2_excel_table_ref_and_autofilter_shift_on_row_col_edits_and_detach_when_header_deleted() {
    let xlsx = build_table_xlsx_fixture();

    // 1. Insert 2 rows above row 0 and 1 col before col 0 -> table `A1:C3` MUST shift to `B3:D5`!
    let mut eng = WorkbookEngine::load_bytes_native(&xlsx, false).expect("load table xlsx");
    eng.insert_rows(0, 0, 2, 1000.0);
    eng.insert_cols(0, 0, 1, 1001.0);
    let saved = eng.save_xlsx_native().expect("save shifted table xlsx");

    let archive = OpcArchive::read(&saved).expect("open saved zip");
    let table_xml =
        std::str::from_utf8(archive.get("xl/tables/table1.xml").expect("table1.xml")).unwrap();
    assert!(
        table_xml.contains("ref=\"B3:D5\""),
        "L5-2: expected table@ref=\"B3:D5\" after +2 rows / +1 col, got: {table_xml}"
    );
    assert!(
        table_xml.contains("<autoFilter ref=\"B3:D5\""),
        "L5-2: expected <autoFilter ref=\"B3:D5\"/> after +2 rows / +1 col, got: {table_xml}"
    );

    // 2. Delete original col 0 (`SP`, now at visual col 1) -> table shrinks to `B3:C5` with `count="2"`!
    eng.delete_cols(0, 1, 1, 1002.0);
    let saved_col_del = eng.save_xlsx_native().expect("save col-deleted table xlsx");
    let archive_col_del = OpcArchive::read(&saved_col_del).expect("open zip");
    let table_xml_2 = std::str::from_utf8(
        archive_col_del
            .get("xl/tables/table1.xml")
            .expect("table1.xml after col delete"),
    )
    .unwrap();
    assert!(
        table_xml_2.contains("ref=\"B3:C5\"") && table_xml_2.contains("count=\"2\""),
        "L5-2: deleting 1 table col must sync table@ref=\"B3:C5\" and tableColumns count=\"2\", got: {table_xml_2}"
    );

    // 3. Delete the table's header row (now at visual row 2) -> table must cleanly detach
    //    `<tableParts>` + `table1.xml` so Excel never hits File Repair on headerless tables!
    eng.delete_rows(0, 2, 1, 1003.0);
    let saved_detached = eng.save_xlsx_native().expect("save header-deleted xlsx");
    let archive_detached = OpcArchive::read(&saved_detached).expect("open detached zip");
    let sheet_detached = std::str::from_utf8(
        archive_detached
            .get("xl/worksheets/sheet1.xml")
            .expect("sheet1.xml"),
    )
    .unwrap();
    assert!(
        !sheet_detached.contains("<tableParts") && archive_detached.get("xl/tables/table1.xml").is_none(),
        "L5-2: deleting table header row must cleanly detach <tableParts> and xl/tables/table1.xml"
    );

    // 4. Streaming `WorkbookLoadSession` path must anchor & shift `xl/tables/table1.xml` identically!
    let mut sess = WorkbookLoadSession::start_native(&xlsx, false).expect("start stream session");
    while !sess.step_native(1).expect("step stream session") {}
    let mut streamed_eng = sess.finish_native().expect("finish stream session");
    streamed_eng.insert_rows(0, 0, 2, 2000.0);
    let streamed_saved = streamed_eng.save_xlsx_native().expect("save streamed");
    let streamed_zip = OpcArchive::read(&streamed_saved).expect("read streamed zip");
    let streamed_tbl =
        std::str::from_utf8(streamed_zip.get("xl/tables/table1.xml").expect("table1.xml")).unwrap();
    assert!(
        streamed_tbl.contains("ref=\"A3:C5\"") && streamed_tbl.contains("<autoFilter ref=\"A3:C5\""),
        "L5-2: WorkbookLoadSession must also shift table@ref and autoFilter@ref to A3:C5: {streamed_tbl}"
    );
}

#[test]
fn l5_3_duplicate_sheet_preserves_drawings_on_copy_without_corrupting_original_sheet_anchors() {
    let xlsx = build_drawing_xlsx_fixture();
    let mut eng = WorkbookEngine::load_bytes_native(&xlsx, false).expect("load drawing xlsx");

    // Duplicate `Sheet1` -> `Sheet1 (2)` at index 1
    let dup_idx = eng.duplicate_sheet_native(0, 1000.0).expect("duplicate sheet");
    assert_eq!(dup_idx, 1);

    // Leave `Sheet1` untouched (`B5:D8`, rows 4..7); shift ONLY `Sheet1 (2)` down by +5 rows (`B10:D13`, rows 9..12)!
    eng.insert_rows(1, 0, 5, 1001.0);

    let saved = eng.save_xlsx_native().expect("save duplicated drawing xlsx");
    let (reloaded, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).expect("reload saved xlsx");
    assert_eq!(reloaded.sheets.len(), 2);

    // 1. Original `Sheet1` drawing MUST stay at untouched rows 4..7 (`B5:D8`)!
    assert_eq!(
        reloaded.sheets[0].drawings.len(),
        1,
        "L5-3: Sheet1 must still have 1 drawing"
    );
    match reloaded.sheets[0].drawings[0].anchor {
        DrawingAnchor::TwoCell { from, to, .. } => {
            assert_eq!(
                reloaded.sheets[0].rows.index_of(from.row),
                Some(4),
                "L5-3: untouched Sheet1 drawing from_row must stay at 4 (B5), NOT jump to 9!"
            );
            assert_eq!(reloaded.sheets[0].cols.index_of(from.col), Some(1));
            assert_eq!(reloaded.sheets[0].rows.index_of(to.row), Some(7));
            assert_eq!(reloaded.sheets[0].cols.index_of(to.col), Some(3));
        }
        other => panic!("expected TwoCell on Sheet1, got {other:?}"),
    }

    // 2. Duplicated `Sheet1 (2)` MUST retain its own drawing shifted to rows 9..12 (`B10:D13`)!
    assert_eq!(
        reloaded.sheets[1].drawings.len(),
        1,
        "L5-3: duplicated Sheet1 (2) must retain its drawing after save/reload!"
    );
    match reloaded.sheets[1].drawings[0].anchor {
        DrawingAnchor::TwoCell { from, to, .. } => {
            assert_eq!(reloaded.sheets[1].rows.index_of(from.row), Some(9));
            assert_eq!(reloaded.sheets[1].cols.index_of(from.col), Some(1));
            assert_eq!(reloaded.sheets[1].rows.index_of(to.row), Some(12));
            assert_eq!(reloaded.sheets[1].cols.index_of(to.col), Some(3));
        }
        other => panic!("expected TwoCell on Sheet1 (2), got {other:?}"),
    }

    // 3. Duplicating a SECOND time (`Sheet1 (3)`) and shifting columns on `Sheet1 (3)` keeps all
    //    3 sheets' drawing parts (`drawing1.xml`, `drawing2.xml`, `drawing3.xml`) independent!
    let dup3_idx = eng
        .duplicate_sheet_native(0, 1002.0)
        .expect("duplicate sheet a second time");
    eng.insert_cols(dup3_idx, 0, 3, 1003.0);
    let saved3 = eng.save_xlsx_native().expect("save 3-sheet drawing xlsx");
    let (reloaded3, _) =
        read_xlsx_bytes(&saved3, &LoadOptions::default()).expect("reload 3-sheet xlsx");
    assert_eq!(reloaded3.sheets.len(), 3);
    for sh in &reloaded3.sheets {
        assert_eq!(sh.drawings.len(), 1);
    }
    // Sheet 0 (`Sheet1`): untouched row=4, col=1
    match reloaded3.sheets[0].drawings[0].anchor {
        DrawingAnchor::TwoCell { from, .. } => {
            assert_eq!(reloaded3.sheets[0].rows.index_of(from.row), Some(4));
            assert_eq!(reloaded3.sheets[0].cols.index_of(from.col), Some(1));
        }
        other => panic!("unexpected anchor: {other:?}"),
    }
    // `dup3_idx` (`Sheet1 (3)`, inserted right after `Sheet1` at index 1): row=4, col=1+3=4
    match reloaded3.sheets[dup3_idx as usize].drawings[0].anchor {
        DrawingAnchor::TwoCell { from, .. } => {
            assert_eq!(
                reloaded3.sheets[dup3_idx as usize].rows.index_of(from.row),
                Some(4)
            );
            assert_eq!(
                reloaded3.sheets[dup3_idx as usize].cols.index_of(from.col),
                Some(4)
            );
        }
        other => panic!("unexpected anchor: {other:?}"),
    }
}

#[cfg(feature = "collab")]
fn build_verbatim_formula_xlsx_fixture() -> Vec<u8> {
    let content_types = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let workbook_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Sheet1" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"#;
    let sheet1_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="inlineStr"><is><t>SP</t></is></c>
      <c r="B1" t="inlineStr"><is><t>Gia</t></is></c>
      <c r="C1" t="inlineStr"><is><t>Verbatim</t></is></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>Tao</t></is></c>
      <c r="B2"><v>100</v></c>
      <c r="C2"><f>B2+FUTURE_SYNTAX(</f><v>200</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>Cam</t></is></c>
      <c r="B3"><v>250</v></c>
      <c r="C3"><f>B3+FUTURE_SYNTAX(</f><v>500</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    build_xlsx_from_parts(&[
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", workbook_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/worksheets/sheet1.xml", sheet1_xml),
    ])
}

#[cfg(feature = "collab")]
#[test]
fn l5_4_remote_collab_structural_edits_mark_verbatim_formulas_unshifted_on_receiving_peers() {
    let xlsx = build_verbatim_formula_xlsx_fixture();

    let seed = WorkbookEngine::load_bytes_native(&xlsx, false).expect("seed load");
    let init_delta = seed.collab_export_delta_native(&[]).expect("export init");

    let mut peer1 =
        WorkbookEngine::join_room_native("vi-VN", 11, &init_delta, 1000.0).expect("peer1 join");
    let mut peer2 =
        WorkbookEngine::join_room_native("vi-VN", 12, &init_delta, 1000.0).expect("peer2 join");

    // Initially neither peer has unshifted verbatim formulas
    assert!(!peer1.unsupported_content_native().has_unsupported());
    assert!(!peer2.unsupported_content_native().has_unsupported());

    // Peer 1 performs a non-structural cell edit beyond the initial 3 rows (tail expansion):
    // must NOT trigger false-positive unshifted warning on either peer!
    let sv2_before_edit = peer2.collab_state_vector();
    peer1
        .set_cell_input_native(0, 15, 0, "TailNote", 1100.0)
        .expect("tail edit");
    let tail_delta = peer1
        .collab_export_delta_native(&sv2_before_edit)
        .expect("tail delta");
    peer2
        .collab_import_delta_native(&tail_delta, 1101.0)
        .expect("import tail edit");
    assert!(
        !peer2.unsupported_content_native().has_unsupported(),
        "non-structural tail cell edit must not mark verbatim formulas unshifted"
    );

    // Now Peer 1 inserts 2 rows at row 0 -> shifts `C2:C3` (`[@Gia]*2`) on Sheet1!
    let sv2_before_ins = peer2.collab_state_vector();
    peer1.insert_rows(0, 0, 2, 1200.0);
    assert_eq!(peer1.unsupported_content_native().unshifted_formula_count, 2);

    let ins_delta = peer1
        .collab_export_delta_native(&sv2_before_ins)
        .expect("export insert delta");
    peer2
        .collab_import_delta_native(&ins_delta, 1201.0)
        .expect("peer2 import insert delta");

    let peer2_rep = peer2.unsupported_content_native();
    assert!(
        peer2_rep.has_unsupported()
            && peer2_rep.unshifted_formula_count == 2
            && peer2_rep.unshifted_formula_sheets == vec!["Sheet1".to_string()],
        "L5-4: receiving peer2 must mark verbatim formulas unshifted after remote insertRows, got: {peer2_rep:?}"
    );

    // Late-joining Peer 3 joining AFTER Peer 1's structural `insertRows` must also observe
    // `unshifted_formula_count == 2`!
    let full_after_ins = peer1
        .collab_export_delta_native(&[])
        .expect("export full state for late peer3");
    let peer3 = WorkbookEngine::join_room_native("vi-VN", 13, &full_after_ins, 1300.0)
        .expect("peer3 late join");
    assert_eq!(
        peer3.unsupported_content_native().unshifted_formula_count,
        2,
        "L5-4: late-joining peer3 must also see unshifted verbatim formulas"
    );

    // Also verify remote `rename_sheet_native` marks cross-sheet verbatim formulas unshifted on Peer B!
    let cross_sheet_xlsx = build_xlsx_from_parts(&[
        (
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
        ),
        (
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        ),
        (
            "xl/workbook.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Summary" sheetId="1" r:id="rId1"/>
    <sheet name="DataSrc" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
</Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><f>DataSrc!A1+FUTURE_SYNTAX(</f><v>42</v></c></row>
  </sheetData>
</worksheet>"#,
        ),
        (
            "xl/worksheets/sheet2.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1"><v>42</v></c></row>
  </sheetData>
</worksheet>"#,
        ),
    ]);
    let cs_seed = WorkbookEngine::load_bytes_native(&cross_sheet_xlsx, false).unwrap();
    let cs_init = cs_seed.collab_export_delta_native(&[]).unwrap();
    let mut cs_a = WorkbookEngine::join_room_native("vi-VN", 21, &cs_init, 2000.0).unwrap();
    let mut cs_b = WorkbookEngine::join_room_native("vi-VN", 22, &cs_init, 2000.0).unwrap();
    assert!(!cs_b.unsupported_content_native().has_unsupported());

    let sv_b = cs_b.collab_state_vector();
    cs_a.rename_sheet_native(1, "RenamedSrc").unwrap();
    let ren_delta = cs_a.collab_export_delta_native(&sv_b).unwrap();
    cs_b.collab_import_delta_native(&ren_delta, 2100.0).unwrap();
    assert_eq!(cs_b.unsupported_content_native().unshifted_formula_count, 1);
    assert_eq!(
        cs_b.unsupported_content_native().unshifted_formula_sheets,
        vec!["Summary".to_string()]
    );
}
