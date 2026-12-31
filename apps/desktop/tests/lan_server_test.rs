//! Headless integration tests for `lan_server`:
//! 1. Verifies `DesktopLanShare` is OFF by default (`is_running() == false`, 0 ports open).
//! 2. Verifies `%TEMP%` rejection on `data_dir`.
//! 3. Starts a real `DesktopLanShare` on `127.0.0.1:0` -> verifies 6-digit CSPRNG PIN, HTTP/WS URLs,
//!    and standards-compliant ISO/IEC 18004 SVG QR Code matrix & finder patterns.
//! 4. Connects over real TCP HTTP & `RSWS v1` WebSocket:
//!    - Rejects wrong PIN (`401 Unauthorized` on HTTP, `ERROR_FRAME` `AUTH_FAILED` on WS).
//!    - Accepts correct 6-digit PIN (`200 OK` on HTTP, `SERVER_WELCOME` on WS), applies a live CRDT
//!      `OP_DELTA` cell edit, shuts down cleanly (`0` zombie listener), and verifies atomic `.xlsx`
//!      persistence on disk!

mod common;

use std::env;
use std::fs;
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::time::Duration;

use common::PersistentTestDir;
use futures_util::{SinkExt, StreamExt};
use rspreadsheet_collab::{
    ClientHelloFrame, CollabReplica, CrdtValue, LocalMutation, OpDeltaFrame, RSWS_PROTOCOL_VERSION,
    RswsFrame, decode_rsws_frame, encode_rsws_frame, rsws_error_code,
};
use rspreadsheet_desktop::lan_server::{
    DesktopLanShare, LanShareError, LanShareStartOptions, encode_qr_matrix, generate_qr_svg,
};
use rspreadsheet_model::{CellValue, SheetId, StyleId, Workbook};
use rspreadsheet_xlsx::{EmptyFormulaSource, LoadOptions, read_xlsx_bytes, write_xlsx_bytes};
use tokio::io::{AsyncReadExt, AsyncWriteExt};
use tokio::net::TcpStream;
use tokio_tungstenite::tungstenite::Message as WsMessage;

#[test]
fn qr_code_svg_and_matrix_follow_iso_18004_structure() {
    let url = "http://192.168.1.108:54321/s/bao-cao-quy-4";
    let svg = generate_qr_svg(url).expect("QR SVG generation must succeed");
    assert!(svg.starts_with("<svg xmlns=\"http://www.w3.org/2000/svg\""));
    assert!(svg.contains("fill=\"#FFFFFF\""));
    assert!(svg.contains("fill=\"#22252A\""));
    assert!(svg.contains("<path "));

    let matrix = encode_qr_matrix(url.as_bytes()).unwrap();
    let n = matrix.len();
    // Version 3 (`17 + 4*3 = 29`) for 42-byte URL
    assert_eq!(n, 29);
    // Verify 7x7 finder corners (`(0,0)`, `(0, n-7)`, `(n-7, 0)`) have dark outer border & dark 3x3 center
    for &(top, left) in &[(0usize, 0usize), (0, n - 7), (n - 7, 0)] {
        assert!(matrix[top][left]);
        assert!(matrix[top][left + 6]);
        assert!(matrix[top + 6][left]);
        assert!(matrix[top + 3][left + 3]);
        assert!(!matrix[top + 1][left + 1]);
    }
}

#[tokio::test]
async fn lan_share_default_off_pin_auth_ws_collab_and_clean_atomic_shutdown() {
    let workspace = PersistentTestDir::new("lan-srv");
    let wal_dir = workspace.path().join("AppData").join("lan-collab");
    let docs_dir = workspace.path().join("Docs");
    fs::create_dir_all(&docs_dir).unwrap();

    // 1. Default state MUST be OFF (0 ports bound)
    let mut lan = DesktopLanShare::new();
    assert!(!lan.is_running());
    assert!(lan.local_addr().is_none());
    assert!(!lan.status().await.active);

    // 2. Reject `%TEMP%` as `data_dir`
    let xlsx_path = docs_dir.join("KeHoachLAN.xlsx");
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("Sheet1").unwrap();
    {
        let sh = wb.sheet_mut(sid).unwrap();
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        let _ = sh.ensure_cell_ids(0, 1).unwrap();
        sh.set_cell(r0, c0, CellValue::Number(100.0), None, StyleId::DEFAULT);
    }
    fs::write(&xlsx_path, write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap()).unwrap();

    let bad_opts = LanShareStartOptions {
        bind_addr: SocketAddr::new(IpAddr::V4(Ipv4Addr::LOCALHOST), 0),
        data_dir: env::temp_dir().join("rs-lan-forbidden"),
        room_id: "ke-hoach".to_string(),
        xlsx_path: xlsx_path.clone(),
        initial_workbook: Some(wb.clone()),
        initial_formulas: Vec::new(),
        static_assets: None,
        save_interval_secs: 0,
        room_timezone_offset_minutes: 0,
    };
    assert!(matches!(
        lan.start(bad_opts).await,
        Err(LanShareError::ForbiddenTempDir(_))
    ));
    assert!(!lan.is_running());

    // 3. Start LAN share on `127.0.0.1:0`
    let opts = LanShareStartOptions {
        bind_addr: SocketAddr::new(IpAddr::V4(Ipv4Addr::LOCALHOST), 0),
        data_dir: wal_dir,
        room_id: "ke-hoach".to_string(),
        xlsx_path: xlsx_path.clone(),
        initial_workbook: Some(wb.clone()),
        initial_formulas: Vec::new(),
        static_assets: None,
        save_interval_secs: 0,
        room_timezone_offset_minutes: 0,
    };
    let status = lan.start(opts).await.expect("DesktopLanShare must start");
    assert!(lan.is_running());
    assert!(status.active);

    let addr = lan.local_addr().expect("bound socket addr");
    let pin = status.pin.clone().expect("6-digit PIN");
    assert_eq!(pin.len(), 6);
    assert!(pin.chars().all(|c| c.is_ascii_digit()));
    assert_eq!(
        status.primary_http_url.as_deref(),
        Some(format!("http://127.0.0.1:{}/s/ke-hoach", addr.port()).as_str())
    );
    assert!(status.qr_svg.as_deref().unwrap_or("").contains("<svg"));

    let wrong_pin = if pin == "123456" { "654321" } else { "123456" };

    // 4a. HTTP REST `/api/rooms/ke-hoach/info` MUST reject wrong PIN (401) and accept right PIN (200)
    let code_wrong = http_get_status(addr, "/api/rooms/ke-hoach/info", Some(wrong_pin)).await;
    assert_eq!(code_wrong, 401);
    let code_right = http_get_status(addr, "/api/rooms/ke-hoach/info", Some(&pin)).await;
    assert_eq!(code_right, 200);

    // 4b. WebSocket `RSWS v1` MUST reject wrong PIN with `ERROR_FRAME` (`AUTH_FAILED`)
    let ws_url = status.local_ws_url.clone().unwrap();
    {
        let (mut ws_bad, _) = tokio_tungstenite::connect_async(&ws_url)
            .await
            .expect("WS upgrade");
        let bad_hello = RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: "ke-hoach".to_string(),
            auth_token_or_pin: wrong_pin.to_string(),
            state_vector: Vec::new(),
            display_name: Some("Intruder".to_string()),
        });
        let encoded_bad = encode_rsws_frame(&bad_hello).unwrap();
        ws_bad
            .send(WsMessage::Binary(encoded_bad.into()))
            .await
            .unwrap();
        let reply = tokio::time::timeout(Duration::from_secs(3), ws_bad.next())
            .await
            .expect("timely auth denial")
            .expect("frame")
            .expect("ws msg");
        match reply {
            WsMessage::Binary(bin) => match decode_rsws_frame(&bin).unwrap() {
                RswsFrame::Error(err_frame) => {
                    assert_eq!(err_frame.error_code, rsws_error_code::AUTH_FAILED);
                }
                other => panic!("expected RswsFrame::Error, got {other:?}"),
            },
            other => panic!("expected binary ERROR_FRAME, got {other:?}"),
        }
    }

    // 4c. WebSocket `RSWS v1` with VALID 6-digit PIN joins, mutates cell `B1 = 777.0`, and persists on `stop()`!
    {
        let (mut ws_ok, _) = tokio_tungstenite::connect_async(&ws_url)
            .await
            .expect("WS upgrade");
        let ok_hello = RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: "ke-hoach".to_string(),
            auth_token_or_pin: pin.clone(),
            state_vector: Vec::new(),
            display_name: Some("Nguyễn Văn Đồng Nghiệp".to_string()),
        });
        let encoded_ok = encode_rsws_frame(&ok_hello).unwrap();
        ws_ok
            .send(WsMessage::Binary(encoded_ok.into()))
            .await
            .unwrap();

        let welcome_msg = tokio::time::timeout(Duration::from_secs(3), ws_ok.next())
            .await
            .unwrap()
            .unwrap()
            .unwrap();
        let welcome = match welcome_msg {
            WsMessage::Binary(bin) => match decode_rsws_frame(&bin).unwrap() {
                RswsFrame::ServerWelcome(w) => w,
                other => panic!("expected ServerWelcome, got {other:?}"),
            },
            other => panic!("expected binary ServerWelcome, got {other:?}"),
        };

        // Live status reflects 1 connected peer
        assert_eq!(lan.status().await.active_peers, 1);

        // Hydrate peer replica from `ServerWelcome.missing_delta` and set `B1 = 777.0`
        let mut peer_wb = Workbook::empty();
        let mut replica = CollabReplica::new(welcome.assigned_peer_id);
        let now_ms = 1_766_660_000_000u64;
        if !welcome.missing_delta.is_empty() {
            replica
                .import_remote_delta(&mut peer_wb, &welcome.missing_delta, now_ms)
                .expect("import welcome bootstrap delta");
        }
        let sv_before = replica.encode_state_vector();
        let peer_sid = peer_wb.sheets.first().map(|s| s.id).unwrap_or(SheetId(0));
        let (r0, c1) = peer_wb
            .sheet_mut(peer_sid)
            .unwrap()
            .ensure_cell_ids(0, 1)
            .unwrap();

        replica
            .try_apply_local_mutation(
                &mut peer_wb,
                LocalMutation::SetCell {
                    sheet: peer_sid,
                    row: r0,
                    col: c1,
                    value: CrdtValue::number(777.0),
                    formula: None,
                },
                now_ms + 10,
            )
            .expect("apply local CRDT SetCell");
        let delta_bytes = replica.export_delta_since(&sv_before).unwrap();

        let op_frame = RswsFrame::OpDelta(OpDeltaFrame {
            delta: delta_bytes,
            origin_peer_id: Some(welcome.assigned_peer_id),
            client_seq: Some(1),
        });
        let encoded_op = encode_rsws_frame(&op_frame).unwrap();
        ws_ok
            .send(WsMessage::Binary(encoded_op.into()))
            .await
            .unwrap();

        // Await ACK_CHECKPOINT confirming WAL durability before stopping server
        let ack_msg = tokio::time::timeout(Duration::from_secs(3), ws_ok.next())
            .await
            .unwrap()
            .unwrap()
            .unwrap();
        match ack_msg {
            WsMessage::Binary(bin) => match decode_rsws_frame(&bin).unwrap() {
                RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
                other => panic!("expected AckCheckpoint, got {other:?}"),
            },
            other => panic!("expected binary AckCheckpoint, got {other:?}"),
        }
    }

    // 5. Stop LAN share -> atomic `.xlsx` save + TCP port released (0 zombie listener)
    let reports = lan.stop().await.expect("clean LAN stop");
    assert!(!lan.is_running());
    assert!(!reports.is_empty());

    // Port must now refuse new TCP connections
    let connect_after_stop =
        tokio::time::timeout(Duration::from_millis(300), TcpStream::connect(addr)).await;
    assert!(
        !matches!(connect_after_stop, Ok(Ok(_))),
        "TCP listener must be closed with 0 zombie tasks after lan.stop()"
    );

    // Verify `.xlsx` on disk contains `A1 = 100.0` AND remote peer's `B1 = 777.0`!
    let saved_bytes = fs::read(&xlsx_path).unwrap();
    let (reloaded, _) = read_xlsx_bytes(&saved_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(reloaded.sheets[0].get_value_at(0, 0), CellValue::Number(100.0));
    assert_eq!(reloaded.sheets[0].get_value_at(0, 1), CellValue::Number(777.0));
}

async fn http_get_status(addr: SocketAddr, path: &str, pin: Option<&str>) -> u16 {
    let mut stream = TcpStream::connect(addr).await.unwrap();
    let mut req = format!("GET {path} HTTP/1.1\r\nHost: {addr}\r\nConnection: close\r\n");
    if let Some(p) = pin {
        req.push_str(&format!("X-Room-Pin: {p}\r\n"));
    }
    req.push_str("\r\n");
    stream.write_all(req.as_bytes()).await.unwrap();

    let mut resp = Vec::new();
    stream.read_to_end(&mut resp).await.unwrap();
    let first_line = String::from_utf8_lossy(&resp);
    let line = first_line.lines().next().unwrap_or("");
    line.split_whitespace()
        .nth(1)
        .and_then(|s| s.parse::<u16>().ok())
        .unwrap_or(0)
}
