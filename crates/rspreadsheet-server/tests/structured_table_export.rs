//! Server-side CRDT recalculation & `.xlsx` export tests for Excel Structured Table References.

use std::path::PathBuf;

use rspreadsheet_collab::OpDeltaFrame;
use rspreadsheet_server::{RoomManager, RoomManagerConfig, RoomRole, unix_now_ms};
use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{OpcArchive, OpcWriter};

struct TempDirGuard(PathBuf);

impl TempDirGuard {
    fn new(label: &str) -> Self {
        let nanos = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|d| d.as_nanos())
            .unwrap_or(0);
        let p = std::env::temp_dir().join(format!(
            "rspreadsheet-tbl-srv-{label}-{}-{nanos}",
            std::process::id()
        ));
        let _ = std::fs::remove_dir_all(&p);
        std::fs::create_dir_all(&p).unwrap();
        Self(p)
    }
}

impl Drop for TempDirGuard {
    fn drop(&mut self) {
        for _ in 0..20 {
            if std::fs::remove_dir_all(&self.0).is_ok() || !self.0.exists() {
                return;
            }
            std::thread::sleep(std::time::Duration::from_millis(25));
        }
    }
}

fn build_table_seed_xlsx() -> Vec<u8> {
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
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#;
    let wb_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let styles = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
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
      <c r="F1"><f>SUM(Bang1[Gia])</f><v>300</v></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>Thep</t></is></c>
      <c r="B2"><v>2</v></c>
      <c r="C2"><v>100</v></c>
      <c r="D2"><f>[@SoLuong]*[@Gia]</f><v>200</v></c>
      <c r="F2"><f>Bang1[[#This Row],[Gia]]*2</f><v>200</v></c>
    </row>
    <row r="3">
      <c r="A3" t="inlineStr"><is><t>Dong</t></is></c>
      <c r="B3"><v>3</v></c>
      <c r="C3"><v>200</v></c>
      <c r="D3"><f>[@SoLuong]*[@Gia]</f><v>600</v></c>
    </row>
  </sheetData>
  <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
</worksheet>"#;
    let sheet1_rels = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/>
</Relationships>"#;
    let table1 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Bang1" displayName="Bang1" ref="A1:D3" headerRowCount="1" totalsRowCount="0">
  <autoFilter ref="A1:D3"/>
  <tableColumns count="4">
    <tableColumn id="1" name="SanPham"/>
    <tableColumn id="2" name="SoLuong"/>
    <tableColumn id="3" name="Gia"/>
    <tableColumn id="4" name="ThanhTien"/>
  </tableColumns>
  <tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>
</table>"#;

    let mut opc = OpcWriter::with_deflate_level(1);
    for (p, xml) in [
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", styles),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
        ("xl/tables/table1.xml", table1),
    ] {
        opc.add_auto(p, xml.as_bytes()).unwrap();
    }
    opc.finish()
}

#[tokio::test]
async fn server_collab_room_recalculates_and_exports_structured_table_formulas() {
    let dir = TempDirGuard::new("structured-export");
    std::fs::write(dir.0.join("r1.xlsx"), build_table_seed_xlsx()).unwrap();

    let rooms = RoomManager::new_async(RoomManagerConfig {
        data_dir: dir.0.clone(),
        ..Default::default()
    })
    .await
    .unwrap();
    let room = rooms.open_or_create_room("r1").await.unwrap();

    let now = unix_now_ms();
    let join = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let mut peer =
        WorkbookEngine::join_room_native("en-US", join.peer_id, &join.welcome_frame.missing_delta, now as f64)
            .unwrap();
    let since = peer.collab_state_vector();

    // Edit C2 (Gia of Thep: 100 -> 400) and enter a brand-new structured ref formula in F3
    peer.set_cell_input_native(0, 1, 2, "400", now as f64).unwrap();
    peer.set_cell_input_native(0, 2, 5, "=SUM(Bang1[ThanhTien])", (now + 1) as f64)
        .unwrap();
    assert_eq!(peer.get_cell_display(0, 0, 5), "600");
    assert_eq!(peer.get_cell_display(0, 1, 3), "800");
    assert_eq!(peer.get_cell_display(0, 2, 5), "1400");

    let delta = peer.collab_export_delta_native(&since).unwrap();
    let frame = OpDeltaFrame {
        delta,
        origin_peer_id: None,
        client_seq: Some(1),
    };
    room.handle_op_delta(join.peer_id, frame, now + 2)
        .await
        .unwrap();

    let exported = room.export_xlsx_bytes().await.unwrap();
    let arch = OpcArchive::read(&exported).unwrap();
    let s1 = std::str::from_utf8(arch.get("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(s1.contains("<f>SUM(Bang1[Gia])</f><v>600</v>"), "{s1}");
    assert!(
        s1.contains("<f>[[#This Row],[SoLuong]]*[[#This Row],[Gia]]</f><v>800</v>"),
        "{s1}"
    );
    assert!(
        s1.contains("<f>Bang1[[#This Row],[Gia]]*2</f><v>800</v>"),
        "{s1}"
    );
    assert!(
        s1.contains("<f>SUM(Bang1[ThanhTien])</f><v>1400</v>"),
        "{s1}"
    );

    rooms.close_all_wals().await;
}
