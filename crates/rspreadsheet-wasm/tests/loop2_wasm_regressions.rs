//! Loop 2 regressions for `rspreadsheet-wasm`:
//! - `L2-5`: `WorkbookEngine::join_room_native` preserves `date1904`, `xl/externalLinks/*`,
//!   `<sheetProtection>`, and `duplicate_sheet_native` replicates `<sheetProtection>`.
//! - `L2-7`: Concurrent `delete_sheet` of all sheets resurrects deterministic survivor
//!   sheet formulas identically across all peers (`=#REF!*2` -> `#REF!`).
//! - `L2-10`: `set_collab_peer_id` disables client 5-minute HLC drift cap (`.without_drift_limit()`).

#![cfg(feature = "collab")]

use rspreadsheet_wasm::{WorkbookEngine, WorkbookLoadSession};
use rspreadsheet_xlsx::{OpcArchive, OpcWriter};

fn build_xlsx(parts: &[(&str, &str)]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for &(path, body) in parts {
        opc.add_auto(path, body.as_bytes()).unwrap();
    }
    opc.finish()
}

fn load_engine_en_us(bytes: &[u8], recalc: bool) -> WorkbookEngine {
    let mut session = WorkbookLoadSession::start_native(bytes, recalc).unwrap();
    while !session.step_native(4096).unwrap() {}
    let mut engine = session.finish_native().unwrap();
    engine.set_locale("en-US");
    engine
}

fn read_zip_part(xlsx: &[u8], part_path: &str) -> String {
    let archive = OpcArchive::read(xlsx).unwrap();
    std::str::from_utf8(archive.get(part_path).unwrap())
        .unwrap()
        .to_string()
}

#[test]
fn l2_5_join_room_preserves_date1904_external_links_protection_and_duplicate_sheet() {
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
  <workbookPr date1904="1"/>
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
    let styles_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;
    let ext_link = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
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
      <c r="A1" s="0"><v>1</v></c>
      <c r="B1"><f>YEAR(A1)</f><v>1904</v></c>
    </row>
    <row r="2">
      <c r="B2"><f>[1]Sheet1!A1+B3</f><v>47</v></c>
    </row>
    <row r="3">
      <c r="B3"><v>5</v></c>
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
        ("xl/externalLinks/externalLink1.xml", ext_link),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ]);

    let mut host = load_engine_en_us(&bytes, true);
    host.set_collab_peer_id(1);

    let full_delta = host.collab_export_delta_native(b"RSSV\x01\x00").unwrap();
    let mut joiner = WorkbookEngine::join_room_native("en-US", 2, &full_delta, 2000.0).unwrap();

    // Joiner MUST preserve `date1904="1"` (`YEAR(1)` = `1904`, not `1900`!) and live external link cache!
    assert_eq!(joiner.get_cell_display(0, 0, 1), "1904");
    joiner
        .set_cell_input_native(0, 2, 1, "10", 3000.0)
        .unwrap();
    assert_eq!(joiner.get_cell_display(0, 1, 1), "52");

    // Joiner can also author a new formula referencing `[1]Sheet1!A1` without rejection:
    joiner
        .set_cell_input_native(0, 3, 1, "=[1]Sheet1!A1*2", 3500.0)
        .unwrap();
    assert_eq!(joiner.get_cell_display(0, 3, 1), "84");

    // Joiner duplicates protected Sheet1 and syncs back to host -> both preserve `<sheetProtection>` on Sheet2!
    let host_sv = host.collab_state_vector();
    joiner.duplicate_sheet_native(0, 4000.0).unwrap();
    let dup_delta = joiner.collab_export_delta_native(&host_sv).unwrap();
    host.collab_import_delta_native(&dup_delta, 4001.0).unwrap();

    for (label, eng) in [("joiner", &joiner), ("host", &host)] {
        let saved = eng.save_xlsx_native().unwrap();
        let s1 = read_zip_part(&saved, "xl/worksheets/sheet1.xml");
        let s2 = read_zip_part(&saved, "xl/worksheets/sheet2.xml");
        assert!(
            s1.contains("<sheetProtection"),
            "{label} sheet1 lost <sheetProtection>: {s1}"
        );
        assert!(
            s2.contains("<sheetProtection"),
            "{label} duplicated sheet2 lost <sheetProtection>: {s2}"
        );
    }
}

#[test]
fn l2_7_concurrent_all_sheet_deletion_resurrects_survivor_formulas_identically() {
    let mut peer_a = WorkbookEngine::new("en-US");
    peer_a.set_collab_peer_id(1);
    peer_a.add_sheet(Some("Sheet2".to_string()));
    peer_a
        .set_cell_input_native(1, 0, 0, "21", 1001.0)
        .unwrap();
    peer_a
        .set_cell_input_native(0, 0, 0, "=Sheet2!A1*2", 1002.0)
        .unwrap();
    assert_eq!(peer_a.get_cell_display(0, 0, 0), "42");

    let base_delta = peer_a.collab_export_delta_native(b"RSSV\x01\x00").unwrap();
    let mut peer_b = WorkbookEngine::join_room_native("en-US", 2, &base_delta, 1005.0).unwrap();
    assert_eq!(peer_b.get_cell_display(0, 0, 0), "42");

    // Advance Peer A's HLC clock to 9000 before deleting Sheet 0 so Sheet 0 (`alive.hlc.wall_ms >= 9000`)
    // deterministically wins `survivor_sheet_id()` over Sheet 1 (`alive.hlc.wall_ms == 1005` on Peer B):
    peer_a
        .set_cell_input_native(0, 1, 0, "tick", 9000.0)
        .unwrap();
    let tick_delta = peer_a
        .collab_export_delta_native(&peer_b.collab_state_vector())
        .unwrap();
    peer_b
        .collab_import_delta_native(&tick_delta, 1006.0)
        .unwrap();

    // Reset Peer B's view vs Peer A's offline divergence: use a third setup where Peer B's clock stays lower
    // (or let Peer B delete Sheet 0 at HLC 9000 and Peer A delete Sheet 1 at HLC 9500 where Sheet 1 has a formula!):
    // Even simpler: put formulas on BOTH Sheet 0 (`=Sheet2!A1*2`) AND Sheet 1 (`=Sheet1!A1+1`), then
    // whichever sheet wins `survivor_sheet_id()`, the peer that deleted THAT survivor sheet locally first
    // pruned its formula from `bound_formulas` and MUST re-bind it upon resurrection!
    peer_a
        .set_cell_input_native(1, 0, 1, "=Sheet1!A1+1", 9010.0)
        .unwrap();
    let sync_delta = peer_a
        .collab_export_delta_native(&peer_b.collab_state_vector())
        .unwrap();
    peer_b
        .collab_import_delta_native(&sync_delta, 9011.0)
        .unwrap();
    assert_eq!(peer_a.get_cell_display(1, 0, 1), "43");
    assert_eq!(peer_b.get_cell_display(1, 0, 1), "43");

    let sv_a = peer_a.collab_state_vector();
    let sv_b = peer_b.collab_state_vector();

    // Concurrently offline: Peer A deletes Sheet 0; Peer B deletes Sheet 1!
    assert!(peer_a.delete_sheet(0));
    assert!(peer_b.delete_sheet(1));

    let delta_from_a = peer_a.collab_export_delta_native(&sv_b).unwrap();
    let delta_from_b = peer_b.collab_export_delta_native(&sv_a).unwrap();

    peer_a
        .collab_import_delta_native(&delta_from_b, 9500.0)
        .unwrap();
    peer_b
        .collab_import_delta_native(&delta_from_a, 9500.0)
        .unwrap();

    // Whichever sheet is the deterministic survivor, BOTH peers must converge to the exact same sheet name,
    // exact same `#REF!` formula, and exact same `#REF!` display value!
    assert_eq!(peer_a.sheet_name(0), peer_b.sheet_name(0));
    assert_eq!(
        peer_a.get_cell_formula(0, 0, 0),
        peer_b.get_cell_formula(0, 0, 0)
    );
    assert_eq!(
        peer_a.get_cell_formula(0, 0, 1),
        peer_b.get_cell_formula(0, 0, 1)
    );
    assert_eq!(peer_a.get_cell_display(0, 0, 0), peer_b.get_cell_display(0, 0, 0));
    assert_eq!(peer_a.get_cell_display(0, 0, 1), peer_b.get_cell_display(0, 0, 1));
    // Verify the resurrected formula actually evaluated to `#REF!` (not blank `""`!):
    if peer_a.sheet_name(0).as_deref() == Some("Sheet2") {
        assert_eq!(
            peer_a.get_cell_formula(0, 0, 1).as_deref(),
            Some("=#REF!+1")
        );
        assert_eq!(peer_a.get_cell_display(0, 0, 1), "#REF!");
        assert_eq!(peer_b.get_cell_display(0, 0, 1), "#REF!");
    } else {
        assert_eq!(
            peer_a.get_cell_formula(0, 0, 0).as_deref(),
            Some("=#REF!*2")
        );
        assert_eq!(peer_a.get_cell_display(0, 0, 0), "#REF!");
        assert_eq!(peer_b.get_cell_display(0, 0, 0), "#REF!");
    }
}

#[test]
fn l2_10_set_collab_peer_id_disables_client_hlc_drift_cap() {
    let mut sender = WorkbookEngine::new("en-US");
    sender.set_collab_peer_id(2);
    let base_now = 1_000_000.0;
    let ten_min_ahead = base_now + 600_000.0; // +10 min (> 300_000 ms client drift cap, < 24h server cap)
    sender
        .set_cell_input_native(0, 0, 0, "123", ten_min_ahead)
        .unwrap();
    let delta = sender.collab_export_delta_native(b"RSSV\x01\x00").unwrap();

    // Branch 1: unbootstrapped engine calling `set_collab_peer_id` before importing +10 min delta:
    let mut client_unboot = WorkbookEngine::new("en-US");
    client_unboot.set_collab_peer_id(3);
    client_unboot
        .collab_import_delta_native(&delta, base_now)
        .expect("unbootstrapped set_collab_peer_id must accept +10 min HLC delta");
    assert_eq!(client_unboot.get_cell_display(0, 0, 0), "123");

    // Branch 2: already-bootstrapped engine calling `set_collab_peer_id` before importing +10 min delta:
    let mut client_boot = WorkbookEngine::new("en-US");
    client_boot
        .set_cell_input_native(0, 1, 0, "local", base_now)
        .unwrap();
    let _ = client_boot.collab_state_vector(); // ensures collab bootstrapped
    client_boot.set_collab_peer_id(4);
    client_boot
        .collab_import_delta_native(&delta, base_now)
        .expect("bootstrapped set_collab_peer_id must accept +10 min HLC delta");
    assert_eq!(client_boot.get_cell_display(0, 0, 0), "123");
}

#[test]
#[ignore]
fn loop2_excel_com_roundtrip_helper() {
    let dir = std::env::var("LOOP2_EXCEL_COM_DIR").expect("LOOP2_EXCEL_COM_DIR must be set");
    let dir_path = std::path::Path::new(&dir);

    // 1. Construct `AdA.xlsx`-style `.xlsx` with `&#x0;&#x0;Ɛ&#x0;` + `&#xFFFE;` + raw `0x00` in `sharedStrings.xml`
    //    and inline `<is>`, load in `WorkbookEngine`, save to `ada_recovered.xlsx`:
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="AdA&#x0;" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>"#;
    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;
    let mut sst = Vec::new();
    sst.extend_from_slice(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"2\" uniqueCount=\"2\">\
         <si><t>&#x0;&#x0;Ɛ&#x0;&#0;&#x1;&#xFFFE;&#xFFFF;</t></si>\
         <si><t>Raw"
            .as_bytes(),
    );
    sst.push(0x00);
    sst.extend_from_slice(b"End</t></si></sst>");
    let sheet1 = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1" t="s"><v>1</v></c>
      <c r="C1" t="inlineStr"><is><t>In&#x0;line</t></is></c>
      <c r="D1"><f>10&#x0;+5</f><v>15</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let mut opc = OpcWriter::with_deflate_level(1);
    for (p, b) in [
        ("[Content_Types].xml", &ct[..]),
        ("_rels/.rels", &root_rels[..]),
        ("xl/workbook.xml", &wb_xml[..]),
        ("xl/_rels/workbook.xml.rels", &wb_rels[..]),
        ("xl/styles.xml", &styles_xml[..]),
        ("xl/sharedStrings.xml", &sst[..]),
        ("xl/worksheets/sheet1.xml", &sheet1[..]),
    ] {
        opc.add_auto(p, b).unwrap();
    }
    let ada_eng = load_engine_en_us(&opc.finish(), true);
    assert_eq!(ada_eng.get_cell_display(0, 0, 0), "Ɛ");
    assert_eq!(ada_eng.get_cell_display(0, 0, 1), "RawEnd");
    assert_eq!(ada_eng.get_cell_display(0, 0, 2), "Inline");
    assert_eq!(ada_eng.get_cell_display(0, 0, 3), "15");
    std::fs::write(
        dir_path.join("ada_recovered.xlsx"),
        ada_eng.save_xlsx_native().unwrap(),
    )
    .unwrap();

    // 2. Load real Excel-generated `Consumer.xlsx` (`SUM([1]Price!B1:B5)+D1` with blank `B3` in `Price.xlsx`),
    //    edit `D1` from `5` to `20`, assert live recalculation to `140` (`staleExternalFormula` omitted/false),
    //    and save `Consumer_saved.xlsx` for Excel 2013 COM verification:
    let consumer_in = std::fs::read(dir_path.join("Consumer.xlsx")).unwrap();
    let mut consumer_eng = load_engine_en_us(&consumer_in, true);
    assert_eq!(consumer_eng.get_cell_display(0, 0, 1), "125");
    consumer_eng
        .set_cell_input_native(0, 0, 3, "20", 1000.0)
        .unwrap();
    assert_eq!(consumer_eng.get_cell_display(0, 0, 1), "140");
    let b1_snap = consumer_eng.cell_snapshot(0, 0, 1);
    assert!(
        !b1_snap.contains("\"staleExternalFormula\":true"),
        "Real Excel sparse range B1:B5 with blank B3 must not mark staleExternalFormula:true: {b1_snap}"
    );
    std::fs::write(
        dir_path.join("Consumer_saved.xlsx"),
        consumer_eng.save_xlsx_native().unwrap(),
    )
    .unwrap();
}
