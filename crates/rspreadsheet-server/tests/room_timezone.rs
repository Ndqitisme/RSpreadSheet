//! Collaboration room timezone propagation (`SERVER_WELCOME`, `/api/rooms/{room}/info`, and `.xlsx` export).

use std::env;
use std::fs;
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::Duration;

use futures_util::{SinkExt, StreamExt};
use rspreadsheet_collab::{
    ClientHelloFrame, OpDeltaFrame, RSWS_PROTOCOL_VERSION, RswsFrame, decode_rsws_frame,
    encode_rsws_frame,
};
use rspreadsheet_model::CellValue;
use rspreadsheet_server::{
    AuthConfig, CollabServer, RoomManagerConfig, ServerConfig, format_timezone_offset,
    parse_timezone_offset_minutes, unix_now_ms,
};
use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{LoadOptions, read_xlsx_bytes};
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
        let path = env::temp_dir().join(format!("rspreadsheet-tz-{prefix}-{pid}-{now}-{seq}"));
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

async fn http_get_json(addr: SocketAddr, path: &str) -> serde_json::Value {
    let mut stream = TcpStream::connect(addr).await.expect("connect http");
    let req = format!("GET {path} HTTP/1.1\r\nHost: {addr}\r\nConnection: close\r\n\r\n");
    stream.write_all(req.as_bytes()).await.expect("write req");
    let mut buf = Vec::new();
    stream.read_to_end(&mut buf).await.expect("read resp");
    let text = String::from_utf8_lossy(&buf);
    let body = text
        .split_once("\r\n\r\n")
        .map_or(text.as_ref(), |(_, b)| b);
    serde_json::from_str(body).expect("parse json body")
}

#[test]
fn timezone_parser_validates_formats_and_bounds() {
    assert_eq!(parse_timezone_offset_minutes("UTC").unwrap(), 0);
    assert_eq!(parse_timezone_offset_minutes("z").unwrap(), 0);
    assert_eq!(parse_timezone_offset_minutes("+07:00").unwrap(), 420);
    assert_eq!(parse_timezone_offset_minutes("UTC+07:00").unwrap(), 420);
    assert_eq!(parse_timezone_offset_minutes("UTC+7").unwrap(), 420);
    assert_eq!(parse_timezone_offset_minutes("+05:30").unwrap(), 330);
    assert_eq!(parse_timezone_offset_minutes("-05:00").unwrap(), -300);
    assert_eq!(parse_timezone_offset_minutes("420").unwrap(), 420);
    assert_eq!(parse_timezone_offset_minutes("-720").unwrap(), -720);
    assert_eq!(parse_timezone_offset_minutes("840").unwrap(), 840);
    assert_eq!(format_timezone_offset(0), "UTC");
    assert_eq!(format_timezone_offset(420), "UTC+07:00");
    assert_eq!(format_timezone_offset(-300), "UTC-05:00");

    for bad in ["", "  ", "Asia/Ho_Chi_Minh", "+07:60", "+15:00", "-13:00", "841", "-721", "07:00"] {
        assert!(
            parse_timezone_offset_minutes(bad).is_err(),
            "expected invalid timezone {bad:?} to be rejected"
        );
    }
}

#[tokio::test]
async fn room_configured_with_utc_plus_7_evaluates_today_consistently_on_server_and_clients() {
    // 2026-12-27T23:30:00Z = 2026-12-27 in UTC (serial 46383), 2026-12-28 06:30 in UTC+7 (serial 46384)
    const FIXED_UNIX_MS: u64 = 1_798_414_200_000;
    const SERIAL_2026_12_27: f64 = 46383.0;
    const SERIAL_2026_12_28: f64 = 46384.0;

    for (tz_offset, expected_serial) in [(0i32, SERIAL_2026_12_27), (420i32, SERIAL_2026_12_28)] {
        let tmp = TempDirGuard::new(if tz_offset == 0 { "utc" } else { "utc-plus-7" });
        let cfg = ServerConfig {
            bind_addr: SocketAddr::new(IpAddr::V4(Ipv4Addr::LOCALHOST), 0),
            auth: AuthConfig {
                allow_anonymous: true,
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: tmp.path().to_path_buf(),
                room_timezone_offset_minutes: tz_offset,
                ..RoomManagerConfig::default()
            },
            ..ServerConfig::default()
        };

        let server = CollabServer::start(cfg).await.expect("start server");
        let addr = server.local_addr();
        let ws_url = format!("ws://{addr}/ws/tzroom");

        let (mut ws, _) = tokio_tungstenite::connect_async(&ws_url)
            .await
            .expect("connect ws");
        let hello = encode_rsws_frame(&RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: "tzroom".to_owned(),
            auth_token_or_pin: String::new(),
            state_vector: Vec::new(),
            display_name: Some("TZ Tester".to_owned()),
        }))
        .expect("encode hello");
        ws.send(WsMessage::Binary(hello.into()))
            .await
            .expect("send hello");

        let welcome_raw = match timeout(Duration::from_secs(3), ws.next())
            .await
            .expect("welcome timeout")
            .expect("ws item")
            .expect("ws ok")
        {
            WsMessage::Binary(b) => b,
            other => panic!("expected binary welcome, got {other:?}"),
        };
        let RswsFrame::ServerWelcome(welcome) =
            decode_rsws_frame(&welcome_raw).expect("decode welcome")
        else {
            panic!("expected SERVER_WELCOME");
        };
        assert_eq!(welcome.room_timezone_offset_minutes, tz_offset as i16);

        // /api/rooms/tzroom/info exposes the same room_timezone_offset_minutes
        let info = http_get_json(addr, "/api/rooms/tzroom/info").await;
        assert_eq!(info["room_timezone_offset_minutes"], tz_offset);

        // Client joins, applies server-reported room timezone, and writes `=TODAY()` into A1
        let now_ms = unix_now_ms();
        let mut engine = WorkbookEngine::join_room_native(
            "en-US",
            welcome.assigned_peer_id,
            &welcome.missing_delta,
            now_ms as f64,
        )
        .expect("join engine");
        engine.set_timezone_offset_minutes(i32::from(welcome.room_timezone_offset_minutes));
        engine.set_clock_unix_ms(FIXED_UNIX_MS as f64);

        let before_sv = engine.collab_state_vector();
        engine
            .set_cell_input_native(0, 0, 0, "=TODAY()", FIXED_UNIX_MS as f64)
            .expect("set =TODAY()");
        let client_delta = engine
            .collab_export_delta_native(&before_sv)
            .expect("export delta");

        let op_bytes = encode_rsws_frame(&RswsFrame::OpDelta(OpDeltaFrame {
            delta: client_delta,
            origin_peer_id: None,
            client_seq: Some(1),
        }))
        .expect("encode op");
        ws.send(WsMessage::Binary(op_bytes.into()))
            .await
            .expect("send op");

        // Wait for ACK
        let ack_raw = match timeout(Duration::from_secs(3), ws.next())
            .await
            .expect("ack timeout")
            .expect("ack item")
            .expect("ack ok")
        {
            WsMessage::Binary(b) => b,
            other => panic!("expected binary ack, got {other:?}"),
        };
        assert!(matches!(
            decode_rsws_frame(&ack_raw).expect("decode ack"),
            RswsFrame::AckCheckpoint(_)
        ));

        // Server export at exact FIXED_UNIX_MS must evaluate `=TODAY()` identically to the client!
        let room_handle = server
            .room_manager()
            .open_existing_room("tzroom")
            .await
            .expect("open room");
        let xlsx_bytes = room_handle
            .export_xlsx_bytes_at_unix_ms(Some(FIXED_UNIX_MS))
            .await
            .expect("export xlsx");
        let (exported_wb, _) =
            read_xlsx_bytes(&xlsx_bytes, &LoadOptions::default()).expect("read exported xlsx");
        assert_eq!(
            exported_wb.sheets[0].get_value_at(0, 0),
            CellValue::Number(expected_serial),
            "tz_offset={tz_offset}: server exported =TODAY() serial mismatch"
        );

        let _ = ws.close(None).await;
        let _ = server.shutdown().await;
    }
}
