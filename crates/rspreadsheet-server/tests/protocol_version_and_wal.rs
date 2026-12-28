//! Protocol version handshake rejection and delta-only legacy WAL recovery tests.

use std::env;
use std::fs;
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::Duration;

use futures_util::{SinkExt, StreamExt};
use rspreadsheet_collab::{
    ClientHelloFrame, RSWS_PROTOCOL_VERSION, RswsFrame, decode_rsws_frame, encode_rsws_frame,
    rsws_error_code,
};
use rspreadsheet_model::{
    AutoFilterState, CellComment, CellCoord, CellStyle, CellValue, ColId, FormulaId, RowId,
    SheetId, SheetStore, StableRange, StyleId, Workbook,
};
use rspreadsheet_server::{
    AuthConfig, CollabServer, RoomManager, RoomManagerConfig, RoomRole, ServerConfig,
    StorageLimits, WalFile, WalRecordKind, unix_now_ms,
};
use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{
    FormulaExport, LoadOptions, MapFormulaSource, read_xlsx_bytes, write_xlsx_bytes,
};
use tokio::io::{AsyncReadExt, AsyncWriteExt};
use tokio::net::TcpStream;
use tokio::time::timeout;
use tokio_tungstenite::tungstenite::Message as WsMessage;

static TEST_COUNTER: AtomicU64 = AtomicU64::new(1);

struct TempDirGuard {
    path: PathBuf,
}

impl TempDirGuard {
    fn new(prefix: &str) -> Self {
        let seq = TEST_COUNTER.fetch_add(1, Ordering::Relaxed);
        let pid = std::process::id();
        let now = unix_now_ms();
        let path = env::temp_dir().join(format!("rspreadsheet-proto-wal-{prefix}-{pid}-{now}-{seq}"));
        fs::create_dir_all(&path).expect("create temp dir");
        Self { path }
    }

    fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for TempDirGuard {
    fn drop(&mut self) {
        for attempt in 0..8 {
            if !self.path.exists() || fs::remove_dir_all(&self.path).is_ok() {
                return;
            }
            if attempt < 7 {
                std::thread::sleep(Duration::from_millis(20 * (attempt + 1)));
            }
        }
    }
}

fn build_raw_client_hello(protocol_version: u8, room_id: &str) -> Vec<u8> {
    let mut bytes = encode_rsws_frame(&RswsFrame::ClientHello(ClientHelloFrame {
        protocol_version: RSWS_PROTOCOL_VERSION,
        room_id: room_id.to_owned(),
        auth_token_or_pin: String::new(),
        state_vector: Vec::new(),
        display_name: Some("Tester".to_owned()),
    }))
    .expect("encode baseline hello");
    bytes[1] = protocol_version;
    bytes
}

async fn http_get_body(addr: SocketAddr, path: &str) -> String {
    let mut stream = TcpStream::connect(addr).await.expect("connect http");
    let req = format!("GET {path} HTTP/1.1\r\nHost: {addr}\r\nConnection: close\r\n\r\n");
    stream.write_all(req.as_bytes()).await.expect("write req");
    let mut buf = Vec::new();
    stream.read_to_end(&mut buf).await.expect("read resp");
    let text = String::from_utf8_lossy(&buf).into_owned();
    text.split_once("\r\n\r\n")
        .map_or(text.clone(), |(_, body)| body.to_owned())
}

#[tokio::test]
async fn handshake_rejects_mismatched_protocol_version_with_direction_guidance() {
    let tmp = TempDirGuard::new("handshake-version");
    let cfg = ServerConfig {
        bind_addr: SocketAddr::new(IpAddr::V4(Ipv4Addr::LOCALHOST), 0),
        auth: AuthConfig {
            allow_anonymous: true,
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().to_path_buf(),
            ..RoomManagerConfig::default()
        },
        ..ServerConfig::default()
    };

    let server = CollabServer::start(cfg).await.expect("start server");
    let addr = server.local_addr();

    // 1. /health reports RSWS v2
    let health_body = http_get_body(addr, "/health").await;
    let health: serde_json::Value = serde_json::from_str(&health_body).expect("health json");
    assert_eq!(health["protocol"], "rsws-v2");
    assert_eq!(health["protocol_version"], 2);
    assert_eq!(RSWS_PROTOCOL_VERSION, 2);

    // 2. Outdated v1 client -> rejected immediately with INVALID_PROTOCOL (1001) advising client update
    let ws_url = format!("ws://{addr}/ws/r1");
    let (mut ws_old, _) = tokio_tungstenite::connect_async(&ws_url)
        .await
        .expect("connect ws v1");
    ws_old
        .send(WsMessage::Binary(build_raw_client_hello(1, "r1").into()))
        .await
        .expect("send v1 hello");
    let reply_old = timeout(Duration::from_secs(3), ws_old.next())
        .await
        .expect("reply timeout")
        .expect("stream item")
        .expect("ws msg");
    let WsMessage::Binary(raw_old) = reply_old else {
        panic!("expected binary ERROR_FRAME, got {reply_old:?}");
    };
    let decoded_old = decode_rsws_frame(&raw_old).expect("decode ERROR_FRAME");
    match decoded_old {
        RswsFrame::Error(err) => {
            assert_eq!(err.error_code, rsws_error_code::INVALID_PROTOCOL);
            assert!(
                err.reason.contains("version 1") && err.reason.contains("expected 2"),
                "reason must list client and server versions: {}",
                err.reason
            );
            assert!(
                err.reason.to_ascii_lowercase().contains("client"),
                "reason must indicate client needs update: {}",
                err.reason
            );
        }
        other => panic!("expected ERROR_FRAME for v1 client, got {other:?}"),
    }

    // 3. Future v99 client -> rejected immediately with INVALID_PROTOCOL (1001) advising server update
    let (mut ws_new, _) = tokio_tungstenite::connect_async(&ws_url)
        .await
        .expect("connect ws v99");
    ws_new
        .send(WsMessage::Binary(build_raw_client_hello(99, "r1").into()))
        .await
        .expect("send v99 hello");
    let reply_new = timeout(Duration::from_secs(3), ws_new.next())
        .await
        .expect("reply timeout")
        .expect("stream item")
        .expect("ws msg");
    let WsMessage::Binary(raw_new) = reply_new else {
        panic!("expected binary ERROR_FRAME, got {reply_new:?}");
    };
    let decoded_new = decode_rsws_frame(&raw_new).expect("decode ERROR_FRAME");
    match decoded_new {
        RswsFrame::Error(err) => {
            assert_eq!(err.error_code, rsws_error_code::INVALID_PROTOCOL);
            assert!(
                err.reason.contains("version 99") && err.reason.contains("expected 2"),
                "reason must list client and server versions: {}",
                err.reason
            );
            assert!(
                err.reason.to_ascii_lowercase().contains("server"),
                "reason must indicate server needs update: {}",
                err.reason
            );
        }
        other => panic!("expected ERROR_FRAME for v99 client, got {other:?}"),
    }

    let _ = server.shutdown().await;
}

#[tokio::test]
async fn delta_only_legacy_wal_replays_cleanly_on_blank_and_seeded_rooms() {
    let fixture: &[u8] = include_bytes!("data/room-0.1.0-delta-only.rswal");

    // Verify the fixture contains strictly RsopDelta records and zero CompactedSnapshot records.
    let tmp_check = TempDirGuard::new("delta-wal-verify");
    let verify_path = tmp_check.path().join("check.rswal");
    fs::write(&verify_path, fixture).expect("write verify fixture");
    let (wal_check, recovery) =
        WalFile::open_or_recover(&verify_path, StorageLimits::default(), unix_now_ms())
            .expect("open fixture WAL");
    assert_eq!(recovery.entries.len(), 2);
    assert!(
        recovery
            .entries
            .iter()
            .all(|e| e.kind == WalRecordKind::RsopDelta),
        "fixture must contain only RsopDelta records without any CompactedSnapshot"
    );
    drop(wal_check);

    // 1. Blank room + delta-only 0.1.0 WAL
    let tmp_blank = TempDirGuard::new("delta-wal-blank");
    fs::write(tmp_blank.path().join("legacy_blank.rswal"), fixture).expect("write blank WAL");
    let rooms = RoomManager::new_async(RoomManagerConfig {
        data_dir: tmp_blank.path().to_path_buf(),
        ..Default::default()
    })
    .await
    .expect("create manager");
    let room = rooms
        .open_or_create_room("legacy_blank")
        .await
        .expect("open blank legacy room");
    let join = room
        .join_peer(RoomRole::ReadWrite, &[], Some("Peer".to_owned()))
        .await
        .expect("join blank legacy room");
    let now = unix_now_ms() as f64;
    let engine = WorkbookEngine::join_room_native(
        "en-US",
        join.peer_id,
        &join.welcome_frame.missing_delta,
        now,
    )
    .expect("hydrate client engine");
    assert_eq!(engine.get_cell_display(0, 0, 0), "legacy-delta");
    assert_eq!(engine.get_cell_display(0, 0, 1), "42");
    assert_eq!(engine.get_cell_display(0, 0, 2), "84");

    let exported = room.export_xlsx_bytes().await.expect("export blank legacy");
    let (wb_out, _) = read_xlsx_bytes(&exported, &LoadOptions::default()).expect("parse exported");
    let sh0 = &wb_out.sheets[0];
    assert_eq!(
        sh0.get_value_at(0, 0).as_text().map(|s| wb_out.strings.get(s)),
        Some("legacy-delta")
    );
    assert_eq!(sh0.get_value_at(0, 1), CellValue::Number(42.0));
    assert_eq!(sh0.get_value_at(0, 2), CellValue::Number(84.0));
    let sid = sh0.get_style(sh0.rows.id_at(0).unwrap(), sh0.cols.id_at(0).unwrap());
    assert!(wb_out.styles.get(sid).bold, "bold style from legacy delta must persist");
    assert_eq!(sh0.rows.metric_of(sh0.rows.id_at(0).unwrap()).size_px, 44);
    rooms.close_all_wals().await;

    // 2. Seeded `.xlsx` room (formulas + comment + AutoFilter) + delta-only 0.1.0 WAL
    let tmp_seeded = TempDirGuard::new("delta-wal-seeded");
    let mut seed_wb = Workbook::empty();
    let initial_str = seed_wb.strings.intern("Initial");
    let mut seed_sheet = SheetStore::with_dimensions(SheetId(0), "Sheet1", 10, 5);
    let _ = seed_sheet.set_value_at(0, 0, CellValue::Text(initial_str));
    let _ = seed_sheet.set_value_at(1, 0, CellValue::Number(10.0));
    let _ = seed_sheet.set_value_at(2, 0, CellValue::Number(20.0));
    let _ = seed_sheet.set_value_at(3, 0, CellValue::Number(30.0));
    let r1 = seed_sheet.rows.id_at(1).unwrap();
    let r3 = seed_sheet.rows.id_at(3).unwrap();
    let c0 = seed_sheet.cols.id_at(0).unwrap();
    let sum_fid = FormulaId(1);
    seed_sheet.set_formula(r3, c0, Some(sum_fid));
    seed_sheet.set_comment(
        r1,
        c0,
        Some(CellComment {
            author: "Audit".to_owned(),
            text: "Seed comment".to_owned(),
            resolved: false,
        }),
    );
    seed_sheet.auto_filter = Some(AutoFilterState {
        range: StableRange::new(RowId(1), ColId(1), RowId(4), ColId(3)),
        column_filters: Vec::new(),
        sort_specs: Vec::new(),
    });
    let bold_sid: StyleId = seed_wb.styles.intern(CellStyle {
        bold: true,
        ..CellStyle::default()
    });
    seed_sheet.set_style(r1, c0, bold_sid);
    let _ = seed_wb.push_sheet(seed_sheet);

    let mut formulas = MapFormulaSource::new();
    formulas.insert_coord(
        CellCoord::new(SheetId(0), r3, c0),
        FormulaExport {
            xml_formula: "SUM(A2:A3)".to_owned(),
            is_dynamic_array: false,
            spill_ref: None,
        },
    );
    let seed_bytes = write_xlsx_bytes(&seed_wb, &formulas).expect("write seed xlsx");
    fs::write(tmp_seeded.path().join("legacy_seeded.xlsx"), &seed_bytes).expect("save seed xlsx");
    fs::write(tmp_seeded.path().join("legacy_seeded.rswal"), fixture).expect("save delta WAL");

    let rooms2 = RoomManager::new_async(RoomManagerConfig {
        data_dir: tmp_seeded.path().to_path_buf(),
        ..Default::default()
    })
    .await
    .expect("create seeded manager");
    let room2 = rooms2
        .open_or_create_room("legacy_seeded")
        .await
        .expect("open seeded legacy room");
    let exported2 = room2.export_xlsx_bytes().await.expect("export seeded legacy");
    let (wb2, _) = read_xlsx_bytes(&exported2, &LoadOptions::default()).expect("read seeded out");
    let sh2 = &wb2.sheets[0];
    // Legacy delta edits applied on top of seeded workbook
    assert_eq!(
        sh2.get_value_at(0, 0).as_text().map(|s| wb2.strings.get(s)),
        Some("legacy-delta")
    );
    assert_eq!(sh2.get_value_at(0, 1), CellValue::Number(42.0));
    assert_eq!(sh2.get_value_at(0, 2), CellValue::Number(84.0));
    // Seeded formula, comment, and autofilter preserved intact alongside legacy deltas
    assert_eq!(sh2.get_value_at(3, 0), CellValue::Number(30.0));
    assert_eq!(
        sh2.get_comment(sh2.rows.id_at(1).unwrap(), sh2.cols.id_at(0).unwrap())
            .map(|c| c.text.as_str()),
        Some("Seed comment")
    );
    assert!(sh2.auto_filter.is_some(), "seed AutoFilter must survive legacy WAL replay");
    rooms2.close_all_wals().await;
}
