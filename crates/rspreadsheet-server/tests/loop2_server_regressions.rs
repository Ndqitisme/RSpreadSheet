//! Loop 2 regressions for `rspreadsheet-server`:
//! - `L2-1`: Server-loaded `.xlsx` baseline formulas are anchored as `\x1fRSF1:` `StableId` ASTs
//!   so `insertRows` + `renameSheet` converge identically across early peers, late-joiners, and `/export.xlsx`.
//! - `L2-2`: Server-loaded `.xlsx` dynamic arrays (`_xlfn._xlws.FILTER`) strip cached spill ghost `<v>`
//!   cells on load without `#SPILL!` (while preserving non-anchor cells of verbatim/uncached-external arrays).
//! - `L2-3`: Server-loaded `.xlsx` with `xl/media/image1.png` + `drawing1.xml` + formulas preserves
//!   embedded images and drawings across `/export.xlsx`, autosave, and WAL compaction + reopen.
//! - `L2-4`: `build_export_workbook` never overwrites legitimate `#DIV/0!` / `#REF!` errors with stale
//!   pre-existing cached `<v>` values.
//! - `L2-5`: Server room delivers `date1904`, `xl/externalLinks/*`, and `<sheetProtection>` on join
//!   and preserves `<sheetProtection>` on `duplicateSheet` in `/export.xlsx`.
//! - `L2-9`: `atomic_save_xlsx` and corrupt WAL backup account for `.bak` bytes under `max_data_dir_bytes`
//!   so a permitted save never permanently wedges `data_dir` over quota.
//! - `L2-11`: `--allowed-origin` with uncompressed IPv6 literal (`[2001:0db8:0:0:0:0:0:1]:3000`) matches
//!   RFC 5952 browser `Origin: http://[2001:db8::1]:3000`.

use std::env;
use std::fs;
use std::io::Write;
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::Duration;

use rspreadsheet_collab::{OpDeltaFrame, RswsFrame, decode_rsws_frame};
use rspreadsheet_model::{CellValue, Workbook};
use rspreadsheet_server::{
    AuthConfig, CollabServer, FixedRoomConfig, JoinedPeerSession, RoomHandle, RoomManager,
    RoomManagerConfig, RoomRole, ServerConfig, StorageLimits, WalFile, WalRecordKind,
    atomic_save_xlsx, unix_now_ms,
};
use rspreadsheet_wasm::{WorkbookEngine, WorkbookLoadSession};
use rspreadsheet_xlsx::{
    EmptyFormulaSource, LoadOptions, OpcArchive, OpcWriter, read_xlsx_bytes, write_xlsx_bytes,
};
use tokio::io::{AsyncReadExt, AsyncWriteExt};
use tokio::net::TcpStream;

static LOOP2_COUNTER: AtomicU64 = AtomicU64::new(1);

struct TempDirGuard {
    path: PathBuf,
}

impl TempDirGuard {
    fn new(prefix: &str) -> Self {
        let seq = LOOP2_COUNTER.fetch_add(1, Ordering::Relaxed);
        let pid = std::process::id();
        let now = unix_now_ms();
        let dir = env::temp_dir().join(format!("rspreadsheet-l2-srv-{prefix}-{pid}-{now}-{seq}"));
        fs::create_dir_all(&dir).unwrap();
        Self { path: dir }
    }

    fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for TempDirGuard {
    fn drop(&mut self) {
        for attempt in 0..6 {
            if !self.path.exists() || fs::remove_dir_all(&self.path).is_ok() {
                return;
            }
            if attempt < 5 {
                std::thread::sleep(Duration::from_millis(20 * (attempt + 1)));
            }
        }
    }
}

fn build_xlsx_bytes(parts: &[(&str, &[u8])]) -> Vec<u8> {
    let mut opc = OpcWriter::with_deflate_level(1);
    for &(path, body) in parts {
        opc.add_auto(path, body).unwrap();
    }
    opc.finish()
}

fn read_zip_entry_bytes(xlsx: &[u8], part_path: &str) -> Option<Vec<u8>> {
    let archive = OpcArchive::read(xlsx).unwrap();
    archive.get(part_path).map(<[u8]>::to_vec)
}

fn load_engine_en_us(bytes: &[u8], recalc: bool) -> WorkbookEngine {
    let mut session = WorkbookLoadSession::start_native(bytes, recalc).unwrap();
    while !session.step_native(4096).unwrap() {}
    let mut engine = session.finish_native().unwrap();
    engine.set_locale("en-US");
    engine
}

async fn join_engine(
    room: &RoomHandle,
    name: &str,
    now_ms: f64,
) -> (JoinedPeerSession, WorkbookEngine) {
    let mut sess: JoinedPeerSession = room
        .join_peer(RoomRole::ReadWrite, b"RSSV\x01\x00", Some(name.to_string()))
        .await
        .unwrap();
    let mut eng = WorkbookEngine::join_room_native(
        "en-US",
        sess.welcome_frame.assigned_peer_id,
        &sess.welcome_frame.missing_delta,
        now_ms,
    )
    .unwrap();
    while let Ok(frame_bytes) = sess.outbound_rx.try_recv() {
        if let Ok(RswsFrame::OpDelta(op)) = decode_rsws_frame(&frame_bytes) {
            eng.collab_import_delta_native(&op.delta, now_ms).unwrap();
        }
    }
    (sess, eng)
}

fn minimal_styles() -> &'static [u8] {
    br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#
}

fn xldapr_metadata() -> &'static [u8] {
    br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">
  <metadataTypes count="1">
    <metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/>
  </metadataTypes>
  <futureMetadata name="XLDAPR" count="1">
    <bk><extLst><ext uri="{BDB98CDC-FA1E-496E-A857-3C3F30C029C3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>
  </futureMetadata>
  <cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>
</metadata>"#
}

fn make_manager(dir: &Path, storage_limits: StorageLimits) -> RoomManager {
    RoomManager::new(RoomManagerConfig {
        data_dir: dir.to_path_buf(),
        fixed_room: None,
        max_rooms: 16,
        max_peers_per_room: 16,
        auto_create_rooms: true,
        storage_limits,
        max_frame_bytes: rspreadsheet_collab::MAX_RSWS_FRAME_BYTES,
        auto_compact_oplog_threshold: 10_000,
        auto_compact_wal_bytes: 64 * 1024 * 1024,
        room_timezone_offset_minutes: 0,
    })
    .unwrap()
}

#[tokio::test]
async fn l2_1_server_loaded_xlsx_baseline_formulas_shift_for_late_joiners_and_export() {
    let tmp = TempDirGuard::new("l2-1");
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Tồn kho" sheetId="1" r:id="rId1"/>
    <sheet name="Phụ lục" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#;
    let sheet1 = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="2">
      <c r="B2"><v>7</v></c>
      <c r="C2"><f>B2*10</f><v>70</v></c>
    </row>
  </sheetData>
</worksheet>"#;
    let sheet2 = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><f>'Tồn kho'!B2+1</f><v>8</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let xlsx = build_xlsx_bytes(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml.as_bytes()),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/sheet2.xml", sheet2.as_bytes()),
    ]);
    fs::write(tmp.path().join("so.xlsx"), &xlsx).unwrap();

    let mgr = make_manager(tmp.path(), StorageLimits::default());
    let room = mgr.get_or_open_room("so").unwrap();

    let (s_an, mut an) = join_engine(&room, "An", 1000.0).await;
    let (_s_binh, mut binh) = join_engine(&room, "Bình", 1000.0).await;

    let sv_before = an.collab_state_vector();
    an.insert_rows(0, 0, 1, 2000.0);
    an.rename_sheet_native(0, "Kho chính").unwrap();
    let delta = an.collab_export_delta_native(&sv_before).unwrap();

    room.handle_op_delta(
        s_an.peer_id,
        OpDeltaFrame {
            delta: delta.clone(),
            origin_peer_id: Some(s_an.peer_id),
            client_seq: Some(1),
        },
        unix_now_ms(),
    )
    .await
    .unwrap();
    binh.collab_import_delta_native(&delta, 2002.0).unwrap();

    // Late joiner Chi joins AFTER `insertRows` + `renameSheet`:
    let (_s_chi, chi) = join_engine(&room, "Chi", 3000.0).await;

    for (name, eng) in [("An", &an), ("Bình", &binh), ("Chi", &chi)] {
        assert_eq!(
            eng.get_cell_formula(0, 2, 2).as_deref(),
            Some("=B3*10"),
            "{name} C3 formula mismatch"
        );
        assert_eq!(
            eng.get_cell_display(0, 2, 2),
            "70",
            "{name} C3 value mismatch"
        );
        assert_eq!(
            eng.get_cell_formula(1, 0, 0).as_deref(),
            Some("='Kho chính'!B3+1"),
            "{name} Phụ lục!A1 formula mismatch"
        );
        assert_eq!(
            eng.get_cell_display(1, 0, 0),
            "8",
            "{name} Phụ lục!A1 value mismatch"
        );
    }

    // Server export `.xlsx` MUST also have `<f>B3*10</f><v>70</v>` and `<f>'Kho chính'!B3+1</f><v>8</v>`!
    let exported = room.export_xlsx_bytes().await.unwrap();
    let exp_eng = load_engine_en_us(&exported, true);
    assert_eq!(exp_eng.get_cell_formula(0, 2, 2).as_deref(), Some("=B3*10"));
    assert_eq!(exp_eng.get_cell_display(0, 2, 2), "70");
    assert_eq!(
        exp_eng.get_cell_formula(1, 0, 0).as_deref(),
        Some("='Kho chính'!B3+1")
    );
    assert_eq!(exp_eng.get_cell_display(1, 0, 0), "8");
}

#[tokio::test]
async fn l2_2_server_loaded_xlsx_dynamic_array_strips_spill_ghosts_without_spill_error() {
    let tmp = TempDirGuard::new("l2-2");
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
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
</Relationships>"#;
    let sheet1 = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>10</v></c>
      <c r="C1" cm="1"><f t="array" ref="C1:C2">_xlfn._xlws.FILTER(A1:A3,A1:A3&gt;50)</f><v>60</v></c>
      <c r="E1" cm="1"><f t="array" ref="E1:E2">_xlfn.SORT(Bang1[Gia])</f><v>100</v></c>
    </row>
    <row r="2">
      <c r="A2"><v>60</v></c>
      <c r="C2"><v>80</v></c>
      <c r="E2"><v>200</v></c>
    </row>
    <row r="3">
      <c r="A3"><v>80</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let xlsx = build_xlsx_bytes(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles()),
        ("xl/metadata.xml", xldapr_metadata()),
        ("xl/worksheets/sheet1.xml", sheet1),
    ]);
    fs::write(tmp.path().join("da.xlsx"), &xlsx).unwrap();

    let mgr = make_manager(tmp.path(), StorageLimits::default());
    let room = mgr.get_or_open_room("da").unwrap();
    let (s_an, mut an) = join_engine(&room, "An", 1000.0).await;

    assert_eq!(an.get_cell_display(0, 0, 2), "60");
    assert_eq!(an.get_cell_display(0, 1, 2), "80");
    assert_eq!(an.get_cell_display(0, 0, 4), "100");
    assert_eq!(an.get_cell_display(0, 1, 4), "200");

    let sv = an.collab_state_vector();
    an.set_cell_input_native(0, 1, 0, "70", 2000.0).unwrap();
    assert_eq!(an.get_cell_display(0, 0, 2), "70");
    assert_eq!(an.get_cell_display(0, 1, 2), "80");
    let delta = an.collab_export_delta_native(&sv).unwrap();
    room.handle_op_delta(
        s_an.peer_id,
        OpDeltaFrame {
            delta,
            origin_peer_id: Some(s_an.peer_id),
            client_seq: Some(1),
        },
        unix_now_ms(),
    )
    .await
    .unwrap();

    let exported = room.export_xlsx_bytes().await.unwrap();
    let exp_eng = load_engine_en_us(&exported, true);
    assert_eq!(exp_eng.get_cell_display(0, 0, 2), "70");
    assert_eq!(exp_eng.get_cell_display(0, 1, 2), "80");
    assert_eq!(exp_eng.get_cell_display(0, 0, 4), "100");
    assert_eq!(exp_eng.get_cell_display(0, 1, 4), "200");
}

#[tokio::test]
async fn l2_3_server_loaded_xlsx_preserves_embedded_media_and_drawings_across_export_and_compaction()
{
    let tmp = TempDirGuard::new("l2-3");
    let png_bytes: &[u8] = b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR\x00\x00\x00\x01\x00\x00\x00\x01\x08\x06\x00\x00\x00\x1f\x15\xc4\x89\x00\x00\x00\nIDATx\x9cc\x00\x01\x00\x00\x05\x00\x01\r\n-\xb4\x00\x00\x00\x00IEND\xaeB`\x82";
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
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
</Relationships>"#;
    let sheet1 = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheetData>
    <row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>
  </sheetData>
  <drawing r:id="rId1"/>
</worksheet>"#;
    let sheet1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
</Relationships>"#;
    let drawing1 = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <xdr:twoCellAnchor>
    <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
    <xdr:pic>
      <xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
      <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
    </xdr:pic>
    <xdr:clientData/>
  </xdr:twoCellAnchor>
</xdr:wsDr>"#;
    let drawing1_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>"#;

    let xlsx = build_xlsx_bytes(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/worksheets/_rels/sheet1.xml.rels", sheet1_rels),
        ("xl/drawings/drawing1.xml", drawing1),
        ("xl/drawings/_rels/drawing1.xml.rels", drawing1_rels),
        ("xl/media/image1.png", png_bytes),
    ]);
    fs::write(tmp.path().join("img.xlsx"), &xlsx).unwrap();

    let mgr = make_manager(tmp.path(), StorageLimits::default());
    let room = mgr.get_or_open_room("img").unwrap();

    let exported1 = room.export_xlsx_bytes().await.unwrap();
    assert_eq!(
        read_zip_entry_bytes(&exported1, "xl/media/image1.png").as_deref(),
        Some(png_bytes),
        "initial export_xlsx_bytes lost xl/media/image1.png"
    );

    let (s_an, mut an) = join_engine(&room, "An", 1000.0).await;
    // Joining peer's own `.xlsx` export must ALSO preserve `xl/media/image1.png` (`L2-5`)!
    let peer_saved = an.save_xlsx_native().unwrap();
    assert_eq!(
        read_zip_entry_bytes(&peer_saved, "xl/media/image1.png").as_deref(),
        Some(png_bytes),
        "joining peer save_xlsx_native lost xl/media/image1.png"
    );

    let sv = an.collab_state_vector();
    an.set_cell_input_native(0, 0, 1, "99", 2000.0).unwrap();
    let delta = an.collab_export_delta_native(&sv).unwrap();
    room.handle_op_delta(
        s_an.peer_id,
        OpDeltaFrame {
            delta,
            origin_peer_id: Some(s_an.peer_id),
            client_seq: Some(1),
        },
        unix_now_ms(),
    )
    .await
    .unwrap();

    room.compact_wal(unix_now_ms()).await.unwrap();
    mgr.flush_and_save_all(true).await.unwrap();
    mgr.close_all_wals().await;
    drop(room);
    drop(mgr);

    // Reopen from compacted WAL + saved `.xlsx`:
    let mgr2 = make_manager(tmp.path(), StorageLimits::default());
    let room2 = mgr2.get_or_open_room("img").unwrap();
    let exported2 = room2.export_xlsx_bytes().await.unwrap();
    assert_eq!(
        read_zip_entry_bytes(&exported2, "xl/media/image1.png").as_deref(),
        Some(png_bytes),
        "reopened compacted room lost xl/media/image1.png"
    );
    let (reloaded_wb, _) = read_xlsx_bytes(&exported2, &LoadOptions::default()).unwrap();
    assert_eq!(reloaded_wb.sheets[0].drawings.len(), 1);
}

#[tokio::test]
async fn l2_4_server_export_never_overwrites_legitimate_formula_errors_with_stale_cached_values() {
    let tmp = TempDirGuard::new("l2-4");
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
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
</Relationships>"#;
    let sheet1 = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>10</v></c>
      <c r="B1"><v>2</v></c>
      <c r="C1"><f>A1/B1</f><v>5</v></c>
      <c r="D1"><f>IFERROR(C1,999)</f><v>5</v></c>
    </row>
  </sheetData>
</worksheet>"#;

    let xlsx = build_xlsx_bytes(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles()),
        ("xl/worksheets/sheet1.xml", sheet1),
    ]);
    fs::write(tmp.path().join("div0.xlsx"), &xlsx).unwrap();

    let mgr = make_manager(tmp.path(), StorageLimits::default());
    let room = mgr.get_or_open_room("div0").unwrap();
    let (s_an, mut an) = join_engine(&room, "An", 1000.0).await;
    let sv = an.collab_state_vector();
    an.set_cell_input_native(0, 0, 1, "0", 2000.0).unwrap();
    let delta = an.collab_export_delta_native(&sv).unwrap();
    room.handle_op_delta(
        s_an.peer_id,
        OpDeltaFrame {
            delta,
            origin_peer_id: Some(s_an.peer_id),
            client_seq: Some(1),
        },
        unix_now_ms(),
    )
    .await
    .unwrap();

    let exported = room.export_xlsx_bytes().await.unwrap();
    let (raw_wb, _) = read_xlsx_bytes(&exported, &LoadOptions::default()).unwrap();
    assert_eq!(
        raw_wb.sheets[0].get_value_at(0, 2),
        CellValue::Error(rspreadsheet_model::CellError::Div0),
        "C1 cached <v> in exported .xlsx must be #DIV/0!, not stale 5"
    );
    assert_eq!(
        raw_wb.sheets[0].get_value_at(0, 3),
        CellValue::Number(999.0),
        "D1 cached <v> in exported .xlsx must be 999"
    );
}

#[tokio::test]
async fn l2_5_server_join_delivers_date1904_external_links_and_replicates_duplicated_sheet_protection()
{
    let tmp = TempDirGuard::new("l2-5");
    let ct = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>
</Types>"#;
    let root_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#;
    let wb_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr date1904="1"/>
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
  <externalReferences><externalReference r:id="rId3"/></externalReferences>
</workbook>"#;
    let wb_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/>
</Relationships>"#;
    let ext_link = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <externalBook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1">
    <sheetNames><sheetName val="Sheet1"/></sheetNames>
    <sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>42</v></cell></row></sheetData></sheetDataSet>
  </externalBook>
</externalLink>"#;
    let ext_rels = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="BookSource.xlsx" TargetMode="External"/>
</Relationships>"#;
    let sheet1 = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1">
      <c r="A1"><v>1</v></c>
      <c r="B1"><f>YEAR(A1)</f><v>1904</v></c>
    </row>
    <row r="2"><c r="B2"><f>[1]Sheet1!A1+B3</f><v>47</v></c></row>
    <row r="3"><c r="B3"><v>5</v></c></row>
  </sheetData>
  <sheetProtection sheet="1" objects="1" scenarios="1"/>
</worksheet>"#;

    let xlsx = build_xlsx_bytes(&[
        ("[Content_Types].xml", ct),
        ("_rels/.rels", root_rels),
        ("xl/workbook.xml", wb_xml),
        ("xl/_rels/workbook.xml.rels", wb_rels),
        ("xl/styles.xml", minimal_styles()),
        ("xl/worksheets/sheet1.xml", sheet1),
        ("xl/externalLinks/externalLink1.xml", ext_link),
        ("xl/externalLinks/_rels/externalLink1.xml.rels", ext_rels),
    ]);
    fs::write(tmp.path().join("ext1904.xlsx"), &xlsx).unwrap();

    let mgr = make_manager(tmp.path(), StorageLimits::default());
    let room = mgr.get_or_open_room("ext1904").unwrap();
    let (s_an, mut an) = join_engine(&room, "An", 1000.0).await;

    assert_eq!(an.get_cell_display(0, 0, 1), "1904");
    let sv = an.collab_state_vector();
    an.set_cell_input_native(0, 2, 1, "10", 2000.0).unwrap();
    assert_eq!(an.get_cell_display(0, 1, 1), "52");
    an.duplicate_sheet_native(0, 2001.0).unwrap();
    let delta = an.collab_export_delta_native(&sv).unwrap();
    room.handle_op_delta(
        s_an.peer_id,
        OpDeltaFrame {
            delta,
            origin_peer_id: Some(s_an.peer_id),
            client_seq: Some(1),
        },
        unix_now_ms(),
    )
    .await
    .unwrap();

    let exported = room.export_xlsx_bytes().await.unwrap();
    let s2_bytes = read_zip_entry_bytes(&exported, "xl/worksheets/sheet2.xml").unwrap();
    let s2_xml = std::str::from_utf8(&s2_bytes).unwrap();
    assert!(
        s2_xml.contains("<sheetProtection"),
        "server export sheet2.xml lost <sheetProtection>: {s2_xml}"
    );
}

#[test]
fn l2_9_atomic_save_and_corrupt_wal_backup_respect_max_data_dir_bytes_without_wedging_room() {
    let tmp = TempDirGuard::new("l2-9");
    let mut wb = Workbook::new();
    wb.sheets[0].name = "Quota".to_string();
    let mut seed: u64 = 0x9E37_79B9_7F4A_7C15;
    for row in 0..320u32 {
        let mut s = String::with_capacity(96);
        for _ in 0..16 {
            seed = seed.wrapping_mul(6364136223846793005).wrapping_add(1);
            s.push_str(&format!("{:06x}", (seed >> 40) & 0xFF_FFFF));
        }
        let sid = wb.strings.intern(&s);
        let (r, c) = wb.sheets[0].ensure_cell_ids(row, 0).unwrap();
        wb.sheets[0].set_value(r, c, CellValue::Text(sid));
    }
    let baseline_bytes = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let file_len = baseline_bytes.len() as u64;
    assert!(
        file_len >= 20_000,
        "expected >=20 KiB serialized .xlsx, got {file_len}"
    );

    let max_dir = file_len + (file_len / 2);
    let xlsx_path = tmp.path().join("so.xlsx");
    let wal_path = tmp.path().join("so.rswal");
    fs::write(&xlsx_path, &baseline_bytes).unwrap();

    let limits = StorageLimits {
        max_xlsx_file_bytes: file_len * 2,
        max_wal_file_bytes: file_len * 2,
        max_wal_snapshot_bytes: (file_len * 2) as usize,
        max_data_dir_bytes: max_dir,
        ..StorageLimits::default()
    };

    let (mut wal, _) = WalFile::open_or_recover(&wal_path, limits, 1000).unwrap();
    wal.check_can_append(Some(tmp.path()), 6).unwrap();
    wal.append_and_sync(WalRecordKind::RsopDelta, b"delta1", 1000)
        .unwrap();

    // First `atomic_save_xlsx` WOULD create `so.xlsx.bak` (`+file_len`), pushing `data_dir` to `2 * file_len > max_dir`.
    // It MUST reject cleanly BEFORE writing `.bak` (or keep `data_dir <= max_dir`) so subsequent WAL appends NEVER wedge!
    let _ = atomic_save_xlsx(&xlsx_path, &wb, &EmptyFormulaSource, &limits);

    wal.check_can_append(Some(tmp.path()), 6)
        .expect("WAL check_can_append must NEVER be permanently wedged over max_data_dir_bytes!");
    wal.append_and_sync(WalRecordKind::RsopDelta, b"delta2", 2000)
        .unwrap();
    drop(wal);

    // Also test torn WAL tail recovery when `data_dir` is near `max_data_dir_bytes`:
    // Pad WAL near `max_dir - file_len` so copying a full `.rswal.corrupt-*.bak` would exceed `max_dir`:
    let big_delta = vec![0x42u8; (file_len as usize) / 3];
    {
        let (mut wal_pad, _) = WalFile::open_or_recover(&wal_path, limits, 2100).unwrap();
        wal_pad
            .append_and_sync(WalRecordKind::RsopDelta, &big_delta, 2100)
            .unwrap();
    }
    {
        let mut f = fs::OpenOptions::new().append(true).open(&wal_path).unwrap();
        f.write_all(&[0xDE, 0xAD, 0xBE, 0xEF, 0x01]).unwrap();
        f.flush().unwrap();
    }
    let (mut wal2, rec2) = WalFile::open_or_recover(&wal_path, limits, 2500).unwrap();
    assert!(rec2.truncated_tail_bytes > 0);
    wal2.check_can_append(Some(tmp.path()), 6)
        .expect("WAL check_can_append after torn-tail recovery must not be wedged over max_data_dir_bytes!");
    wal2.append_and_sync(WalRecordKind::RsopDelta, b"delta3", 3000)
        .unwrap();
}

#[tokio::test]
async fn l2_11_ipv6_allowed_origin_and_same_host_canonicalize_rfc5952() {
    let tmp = TempDirGuard::new("l2-11");
    let cfg = ServerConfig {
        bind_addr: SocketAddr::new(IpAddr::V4(Ipv4Addr::LOCALHOST), 0),
        auth: AuthConfig {
            pin: Some("123456".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().to_path_buf(),
            fixed_room: Some(FixedRoomConfig {
                room_id: "main".to_string(),
                xlsx_path: tmp.path().join("main.xlsx"),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            ..RoomManagerConfig::default()
        },
        // Uncompressed IPv6 literal in `--allowed-origin`:
        allowed_origins: vec!["http://[2001:0db8:0:0:0:0:0:1]:3000".to_string()],
        save_interval_secs: 0,
        ..ServerConfig::default()
    };

    let srv = CollabServer::start(cfg).await.unwrap();
    let addr = srv.local_addr();

    let mut stream = TcpStream::connect(addr).await.unwrap();
    let req = format!(
        "GET /ws/main HTTP/1.1\r\n\
         Host: {addr}\r\n\
         Origin: http://[2001:db8::1]:3000\r\n\
         Upgrade: websocket\r\n\
         Connection: Upgrade\r\n\
         Sec-WebSocket-Key: dGhlIHNhbXBsZSBub25jZQ==\r\n\
         Sec-WebSocket-Version: 13\r\n\r\n"
    );
    stream.write_all(req.as_bytes()).await.unwrap();
    stream.flush().await.unwrap();

    let mut resp = vec![0u8; 512];
    let n = stream.read(&mut resp).await.unwrap();
    let head = std::str::from_utf8(&resp[..n]).unwrap();
    drop(stream);
    let _ = srv.shutdown().await;

    assert!(
        head.starts_with("HTTP/1.1 101"),
        "Expected 101 Switching Protocols for canonical RFC 5952 IPv6 Origin, got: {head}"
    );
}

#[test]
fn l2_6_cli_shutdown_on_stdin_eof_flushes_xlsx_and_exits_cleanly() {
    use std::io::BufRead;
    use std::process::{Command, Stdio};

    let tmp = TempDirGuard::new("l2-6");
    let bin = env!("CARGO_BIN_EXE_rspreadsheet-server");
    let mut child = Command::new(bin)
        .args([
            "--bind",
            "127.0.0.1",
            "--port",
            "0",
            "--data-dir",
            &tmp.path().to_string_lossy(),
            "--pin",
            "123456",
            "--save-interval-secs",
            "0",
            "--shutdown-on-stdin-eof",
        ])
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .unwrap();

    // Wait for banner showing bound address on stdout (or immediate non-zero exit before fix):
    let stdout = child.stdout.take().unwrap();
    let mut reader = std::io::BufReader::new(stdout);
    let mut saw_listening = false;
    let mut line = String::new();
    while reader.read_line(&mut line).unwrap() > 0 {
        if line.contains("listening on") || line.contains("RSWS Endpoint") {
            saw_listening = true;
            break;
        }
        line.clear();
    }
    if !saw_listening {
        let status = child.wait().unwrap();
        let mut err_out = String::new();
        if let Some(mut se) = child.stderr.take() {
            use std::io::Read;
            let _ = se.read_to_string(&mut err_out);
        }
        panic!("rspreadsheet-server exited early ({status}): {err_out}");
    }

    // Close stdin (`EOF`) -> server must flush and exit cleanly with code 0!
    drop(child.stdin.take());
    let status = child.wait().unwrap();
    assert!(
        status.success(),
        "Expected graceful exit code 0 on stdin EOF, got: {status}"
    );
}

fn one_sheet_xlsx(sheet_data: &str, extra: &[(&str, &[u8])]) -> Vec<u8> {
    let sheet = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{sheet_data}</sheetData></worksheet>"#
    );
    let mut parts: Vec<(&str, &[u8])> = vec![
        ("[Content_Types].xml", br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#),
        ("_rels/.rels", br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#),
        ("xl/workbook.xml", br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <workbookPr date1904="1"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#),
        ("xl/_rels/workbook.xml.rels", br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#),
        ("xl/styles.xml", minimal_styles()),
        ("xl/worksheets/sheet1.xml", sheet.as_bytes()),
    ];
    parts.extend_from_slice(extra);
    build_xlsx_bytes(&parts)
}

#[tokio::test]
async fn export_keeps_cached_results_of_functions_the_engine_does_not_have() {
    let tmp = TempDirGuard::new("unknown-fn");
    let xlsx = one_sheet_xlsx(
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>MYADDIN(A1)</f><v>777</v></c><c r="C1"><f>IFERROR(CUBEVALUE("c",A1),0)</f><v>888</v></c><c r="D1"><f>B1+A1</f><v>778</v></c><c r="E1"><f>LET(f,LAMBDA(x,x*2),f(A1))</f><v>2</v></c></row>"#,
        &[],
    );
    fs::write(tmp.path().join("addin.xlsx"), &xlsx).unwrap();
    let mgr = make_manager(tmp.path(), StorageLimits::default());
    let room = mgr.get_or_open_room("addin").unwrap();
    let (s_an, mut an) = join_engine(&room, "An", 1000.0).await;
    let sv = an.collab_state_vector();
    an.set_cell_input_native(0, 0, 0, "5", 2000.0).unwrap();
    let frame = OpDeltaFrame {
        delta: an.collab_export_delta_native(&sv).unwrap(),
        origin_peer_id: Some(s_an.peer_id),
        client_seq: Some(1),
    };
    room.handle_op_delta(s_an.peer_id, frame, unix_now_ms())
        .await
        .unwrap();

    let exported = room.export_xlsx_bytes().await.unwrap();
    let (wb, _) = read_xlsx_bytes(&exported, &LoadOptions::default()).unwrap();
    let row: Vec<CellValue> = (0..5).map(|c| wb.sheets[0].get_value_at(0, c)).collect();
    assert_eq!(row, [5.0, 777.0, 888.0, 782.0, 10.0].map(CellValue::Number));
}

#[tokio::test]
async fn a_part_larger_than_a_frame_does_not_keep_peers_out_of_the_room() {
    let tmp = TempDirGuard::new("big-part");
    // Noise: the reader refuses entries that compress like a ZIP bomb.
    let mut x = 1u32;
    let big: Vec<u8> = (0..=rspreadsheet_collab::MAX_RSWS_FRAME_BYTES)
        .map(|_| {
            x = x.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            (x >> 24) as u8
        })
        .collect();
    let xlsx = one_sheet_xlsx(
        r#"<row r="1"><c r="A1"><v>42</v></c></row>"#,
        &[("xl/custom/big.bin", &big)],
    );
    fs::write(tmp.path().join("big.xlsx"), &xlsx).unwrap();
    let mgr = make_manager(tmp.path(), StorageLimits::default());
    let room = mgr.get_or_open_room("big").unwrap();
    let (_sess, an) = join_engine(&room, "An", 1000.0).await;
    assert_eq!(an.get_cell_display(0, 0, 0), "42");

    // Dates still read right for the peer, and the server still saves the whole file.
    let (peer_wb, _) =
        read_xlsx_bytes(&an.save_xlsx_native().unwrap(), &LoadOptions::default()).unwrap();
    assert!(peer_wb.date_system_1904);
    let exported = room.export_xlsx_bytes().await.unwrap();
    assert_eq!(read_zip_entry_bytes(&exported, "xl/custom/big.bin").map(|b| b.len()), Some(big.len()));
}
