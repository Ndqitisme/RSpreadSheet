//! Comprehensive end-to-end integration test suite for `rspreadsheet-server`:
//! 1. Auth (`verify_room_access`): wrong PIN / wrong Bearer / expired & cross-room HMAC-SHA256 /
//!    IP brute-force lockout across HTTP REST & WebSocket (`ERROR_FRAME`), plus `ReadOnly` write block.
//! 2. Real 2-client concurrent `RSWS v1` collaboration: cell edits + concurrent `InsertRows` ->
//!    100% `Workbook` convergence, WAL-durable `ACK_CHECKPOINT` (`acked_client_seq`), reconnect
//!    `missing_delta` catch-up, and idempotent duplicate `OP_DELTA` replay (0 duplicate rows/edits).
//! 3. Hard `16 MiB` (`MAX_RSWS_FRAME_BYTES`) frame ceiling (`ERROR_FRAME` `FRAME_TOO_LARGE = 1003`
//!    without truncation or OOM while server stays healthy for other clients) + `PRESENCE_UPDATE`
//!    throttling (`<= 20/s`) + `OP_DELTA` rate limiting.
//! 4. `.rswal` WAL crash recovery (including torn tail bytes from simulated power loss) + atomic
//!    `.xlsx` persistence (`.xlsx.tmp` -> `OpcArchive::read` -> `.xlsx.bak` -> `.xlsx` round-trip).
//! 5. 100% Path Traversal blocking on `room_id` (`../etc`, `%2e%2e`, Windows device names) and
//!    `--static-dir` (raw TCP `GET /../../secret.txt`, `%2e%2e`, SPA `/s/{room}`, security headers).
//! 6. Real Cross-Language JS <-> Rust Interop executing Node.js with `packages/collab/dist/index.js`
//!    (`LanCollabClient`) over live WebSocket TCP against `rspreadsheet-server` and verifying final
//!    converged `.xlsx` output.

use std::env;
use std::fs::{self, OpenOptions};
use std::io::Write;
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};
use std::process::Command;
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::Duration;

use futures_util::{SinkExt, StreamExt};
use rspreadsheet_collab::{
    ClientHelloFrame, CollabReplica, CrdtValue, LocalMutation, MAX_RSWS_FRAME_BYTES, OpDeltaFrame,
    PresenceUpdateFrame, RSWS_PROTOCOL_VERSION, RswsFrame, RswsPeerPresence, ServerWelcomeFrame,
    VisualCellCoord, decode_rsws_frame, encode_rsws_frame, rsws_error_code,
};
use rspreadsheet_model::{CellCoord, CellStyle, CellValue, FormulaId, SheetId, StyleId, Workbook};
use rspreadsheet_server::{
    AuthConfig, CollabServer, FixedRoomConfig, HmacClaims, RateLimitConfig, RoomManagerConfig,
    RoomRole, ServerConfig, StorageLimits, generate_csprng_pin, issue_hmac_token, unix_now_ms,
};
use rspreadsheet_xlsx::{
    EmptyFormulaSource, FormulaExport, LoadOptions, MapFormulaSource, OpcArchive, read_xlsx_bytes,
    write_xlsx_bytes,
};
use tokio::io::{AsyncReadExt, AsyncWriteExt};
use tokio::net::TcpStream;
use tokio::time::timeout;
mod common;

use common::TempDirGuard;
use tokio_tungstenite::tungstenite::Message as WsMessage;
use tokio_tungstenite::tungstenite::protocol::WebSocketConfig;

static TEST_COUNTER: AtomicU64 = AtomicU64::new(1);

/// RAII temporary file guard ensuring temporary Node script cleanup in `%TEMP%` even on test failure.
struct TempFileGuard {
    path: PathBuf,
}

impl TempFileGuard {
    fn new(name_prefix: &str, ext: &str, content: &str) -> Result<Self, Box<dyn std::error::Error>> {
        let seq = TEST_COUNTER.fetch_add(1, Ordering::Relaxed);
        let pid = std::process::id();
        let now = unix_now_ms();
        let path = env::temp_dir().join(format!("{name_prefix}-{pid}-{now}-{seq}.{ext}"));
        fs::write(&path, content.as_bytes())?;
        Ok(Self { path })
    }

    fn path(&self) -> &Path {
        &self.path
    }
}

impl Drop for TempFileGuard {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.path);
    }
}

fn ephemeral_loopback() -> SocketAddr {
    SocketAddr::new(IpAddr::V4(Ipv4Addr::LOCALHOST), 0)
}

/// Minimal raw HTTP/1.1 client over `TcpStream` allowing exact un-normalized URI testing (e.g.
/// `GET /../../secret.txt HTTP/1.1`) and binary body retrieval without extra HTTP client crates.
async fn raw_http_get(
    addr: SocketAddr,
    raw_request_target: &str,
    extra_headers: &[(&str, &str)],
) -> Result<(u16, Vec<(String, String)>, Vec<u8>), Box<dyn std::error::Error>> {
    let mut stream = TcpStream::connect(addr).await?;
    let mut req = format!(
        "GET {raw_request_target} HTTP/1.1\r\nHost: {addr}\r\nConnection: close\r\n"
    );
    for (k, v) in extra_headers {
        req.push_str(&format!("{k}: {v}\r\n"));
    }
    req.push_str("\r\n");
    stream.write_all(req.as_bytes()).await?;
    stream.flush().await?;

    let mut buf = Vec::new();
    stream.read_to_end(&mut buf).await?;

    let Some(hdr_end) = buf.windows(4).position(|w| w == b"\r\n\r\n") else {
        return Err("missing HTTP response header terminator".into());
    };
    let head_str = std::str::from_utf8(&buf[..hdr_end])?;
    let mut lines = head_str.split("\r\n");
    let status_line = lines.next().ok_or("empty HTTP status line")?;
    let status_code: u16 = status_line
        .split_whitespace()
        .nth(1)
        .ok_or("malformed HTTP status line")?
        .parse()?;

    let mut headers = Vec::new();
    let mut is_chunked = false;
    for line in lines {
        if let Some((k, v)) = line.split_once(':') {
            let key = k.trim().to_ascii_lowercase();
            let val = v.trim().to_string();
            if key == "transfer-encoding" && val.to_ascii_lowercase().contains("chunked") {
                is_chunked = true;
            }
            headers.push((key, val));
        }
    }

    let raw_body = &buf[hdr_end + 4..];
    let body = if is_chunked {
        decode_chunked_body(raw_body)?
    } else {
        raw_body.to_vec()
    };

    Ok((status_code, headers, body))
}

fn decode_chunked_body(mut input: &[u8]) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let mut out = Vec::new();
    while let Some(crlf) = input.windows(2).position(|w| w == b"\r\n") {
        let size_hex = std::str::from_utf8(&input[..crlf])?
            .split(';')
            .next()
            .unwrap_or("")
            .trim();
        let chunk_len = usize::from_str_radix(size_hex, 16)?;
        input = &input[crlf + 2..];
        if chunk_len == 0 {
            break;
        }
        if input.len() < chunk_len + 2 {
            return Err("truncated HTTP chunked body".into());
        }
        out.extend_from_slice(&input[..chunk_len]);
        input = &input[chunk_len + 2..];
    }
    Ok(out)
}

type WsStream =
    tokio_tungstenite::WebSocketStream<tokio_tungstenite::MaybeTlsStream<tokio::net::TcpStream>>;

async fn connect_ws(addr: SocketAddr, path: &str) -> Result<WsStream, Box<dyn std::error::Error>> {
    let url = format!("ws://{addr}{path}");
    let mut ws_cfg = WebSocketConfig::default();
    ws_cfg.max_message_size = None;
    ws_cfg.max_frame_size = None;
    let (ws, _) = tokio_tungstenite::connect_async_with_config(url, Some(ws_cfg), false).await?;
    Ok(ws)
}

async fn send_rsws(ws: &mut WsStream, frame: &RswsFrame) -> Result<(), Box<dyn std::error::Error>> {
    let bytes = encode_rsws_frame(frame)?;
    ws.send(WsMessage::Binary(bytes.into())).await?;
    Ok(())
}

async fn recv_next_rsws(ws: &mut WsStream) -> Result<RswsFrame, Box<dyn std::error::Error>> {
    let deadline = Duration::from_secs(5);
    loop {
        let next_opt = timeout(deadline, ws.next())
            .await
            .map_err(|_| "timed out waiting for RSWS frame")?;
        let Some(msg_res) = next_opt else {
            return Err("WebSocket closed before RSWS frame arrived".into());
        };
        let msg = msg_res?;
        match msg {
            WsMessage::Binary(b) => return Ok(decode_rsws_frame(&b)?),
            WsMessage::Ping(_) | WsMessage::Pong(_) => continue,
            WsMessage::Close(c) => {
                return Err(format!("WebSocket closed early: {c:?}").into());
            }
            other => return Err(format!("unexpected non-binary WS message: {other:?}").into()),
        }
    }
}

async fn handshake_rsws_client(
    addr: SocketAddr,
    room_id: &str,
    auth_token_or_pin: &str,
    state_vector: Vec<u8>,
    display_name: &str,
) -> Result<(WsStream, ServerWelcomeFrame), Box<dyn std::error::Error>> {
    let mut ws = connect_ws(addr, &format!("/ws/{room_id}")).await?;
    send_rsws(
        &mut ws,
        &RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: room_id.to_string(),
            auth_token_or_pin: auth_token_or_pin.to_string(),
            state_vector,
            display_name: Some(display_name.to_string()),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws).await? {
        RswsFrame::ServerWelcome(w) => Ok((ws, w)),
        RswsFrame::Error(e) => {
            Err(format!("RSWS handshake rejected ({}): {}", e.error_code, e.reason).into())
        }
        other => Err(format!("expected SERVER_WELCOME, got {other:?}").into()),
    }
}

fn create_seed_workbook_with_formula_and_unknown_part() -> Workbook {
    let mut wb = Workbook::new();
    let sid = SheetId(0);
    let col_b_label = wb.strings.intern("Ghi chú");
    let col_c_label = wb.strings.intern("Dự phòng");
    if let Some(sheet) = wb.sheet_mut(sid) {
        let rows = sheet.rows.insert_at(0, 3, 0);
        let cols = sheet.cols.insert_at(0, 3, 0);
        sheet.set_cell(
            rows[0],
            cols[0],
            CellValue::Number(100.0),
            None,
            StyleId::DEFAULT,
        );
        sheet.set_cell(
            rows[0],
            cols[1],
            CellValue::Text(col_b_label),
            None,
            StyleId::DEFAULT,
        );
        sheet.set_cell(
            rows[0],
            cols[2],
            CellValue::Text(col_c_label),
            None,
            StyleId::DEFAULT,
        );
        sheet.set_cell(
            rows[1],
            cols[0],
            CellValue::Number(250.0),
            None,
            StyleId::DEFAULT,
        );
        sheet.set_cell(
            rows[2],
            cols[0],
            CellValue::Number(350.0),
            Some(FormulaId(1)),
            StyleId::DEFAULT,
        );
    }
    wb.unknown_parts.raw_zip_entries.insert(
        "customXml/item1.xml".to_string(),
        std::sync::Arc::from(b"<?xml version=\"1.0\" encoding=\"UTF-8\"?><enterpriseMeta dept=\"finance\"/>".as_slice()),
    );
    wb
}

fn cell_text(wb: &Workbook, sheet: SheetId, v_row: u32, v_col: u32) -> Option<&str> {
    let sh = wb.sheet(sheet)?;
    let rid = sh.rows.id_at(v_row)?;
    let cid = sh.cols.id_at(v_col)?;
    match sh.get_cell(rid, cid).value {
        CellValue::Text(sid) => Some(wb.strings.get(sid)),
        _ => None,
    }
}

fn visible_cells(wb: &Workbook) -> Vec<(SheetId, u32, u32, String, CellStyle)> {
    let mut cells = Vec::new();
    for sh in &wb.sheets {
        for (row, col, _, _, view) in sh.iter_populated_cells() {
            let value = match view.value {
                CellValue::Text(sid) => format!("text:{}", wb.strings.get(sid)),
                other => format!("{other:?}"),
            };
            cells.push((sh.id, row, col, value, wb.styles.get(view.style).clone()));
        }
    }
    cells.sort_by_key(|c| (c.0, c.1, c.2));
    cells
}

fn cell_number(wb: &Workbook, sheet: SheetId, v_row: u32, v_col: u32) -> Option<f64> {
    let sh = wb.sheet(sheet)?;
    let rid = sh.rows.id_at(v_row)?;
    let cid = sh.cols.id_at(v_col)?;
    match sh.get_cell(rid, cid).value {
        CellValue::Number(n) => Some(n),
        _ => None,
    }
}

// ============================================================================
// 1. Auth, HMAC-SHA256, ReadOnly Write-Rejection & Brute-Force Lockout
// ============================================================================

#[tokio::test]
async fn test_auth_pin_token_hmac_readonly_and_bruteforce() -> Result<(), Box<dyn std::error::Error>>
{
    let tmp = TempDirGuard::new("auth")?;
    let hmac_secret = b"rspreadsheet-onprem-hmac-key-2026!!".to_vec();

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("482910".to_string()),
            read_only_pin: None,
            bearer_token: Some("rw-bearer-secret-token".to_string()),
            read_only_token: Some("ro-viewer-token-only".to_string()),
            hmac_secret: Some(hmac_secret.clone()),
            allow_anonymous: false,
            max_failed_attempts: 4,
            brute_force_window_ms: 30_000,
            brute_force_lockout_ms: 10_000,
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("data"),
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        static_assets: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    // Verify Debug redaction never leaks secrets (`may-chu-du-lieu.md` §3).
    let debug_dump = format!("{cfg:?}");
    assert!(!debug_dump.contains("482910"));
    assert!(!debug_dump.contains("rw-bearer-secret-token"));
    assert!(!debug_dump.contains("ro-viewer-token-only"));
    assert!(debug_dump.contains("<REDACTED>"));

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    // 1. `/health` liveness works cleanly and includes security headers.
    let (st_health, hdrs_health, body_health) = raw_http_get(addr, "/health", &[]).await?;
    assert_eq!(st_health, 200);
    assert!(
        hdrs_health
            .iter()
            .any(|(k, v)| k == "x-content-type-options" && v == "nosniff")
    );
    let health_json: serde_json::Value = serde_json::from_slice(&body_health)?;
    assert_eq!(health_json["status"], "ok");
    assert_eq!(health_json["protocol"], "rsws-v2");

    // 2. Unauthenticated HTTP room access -> 401 (does NOT burn brute-force attempts).
    let (st_no_auth, _, _) = raw_http_get(addr, "/api/rooms/finance/info", &[]).await?;
    assert_eq!(st_no_auth, 401);
    let (st_no_auth_exp, _, _) = raw_http_get(addr, "/api/rooms/finance/export.xlsx", &[]).await?;
    assert_eq!(st_no_auth_exp, 401);

    // 3. Before room "finance" exists, HTTP `GET /info` is side-effect-free (`#7` -> 404).
    let (st_missing_get, _, _) =
        raw_http_get(addr, "/api/rooms/finance/info", &[("X-Room-Pin", "482910")]).await?;
    assert_eq!(st_missing_get, 404);

    // Create room "finance" via an authenticated ReadWrite RSWS session, then test HTTP GETs.
    {
        let (mut ws_init, _) =
            handshake_rsws_client(addr, "finance", "482910", Vec::new(), "HostCreator").await?;
        let _ = ws_init.close(None).await;
    }

    // Valid 6-digit PIN, ReadWrite Bearer, ReadOnly Bearer, and HMAC tokens on HTTP.
    let (st_pin, _, body_pin) =
        raw_http_get(addr, "/api/rooms/finance/info", &[("X-Room-Pin", "482910")]).await?;
    assert_eq!(st_pin, 200);
    let info_pin: serde_json::Value = serde_json::from_slice(&body_pin)?;
    assert_eq!(info_pin["role"], "read_write");

    let (st_ro, _, body_ro) = raw_http_get(
        addr,
        "/api/rooms/finance/info",
        &[("Authorization", "Bearer ro-viewer-token-only")],
    )
    .await?;
    assert_eq!(st_ro, 200);
    let info_ro: serde_json::Value = serde_json::from_slice(&body_ro)?;
    assert_eq!(info_ro["role"], "read_only");

    // Valid HMAC-SHA256 token for room "finance".
    let now_ms = unix_now_ms();
    let valid_hmac = issue_hmac_token(
        &hmac_secret,
        &HmacClaims {
            room: "finance".to_string(),
            role: RoomRole::ReadWrite,
            exp_unix_ms: now_ms + 60_000,
        },
    )?;
    let (st_hmac, _, _) = raw_http_get(
        addr,
        "/api/rooms/finance/export.xlsx",
        &[("Authorization", &format!("Bearer {valid_hmac}"))],
    )
    .await?;
    assert_eq!(st_hmac, 200);

    // Expired HMAC token -> 401 HTTP & `AUTH_EXPIRED (2002)` on WebSocket.
    let expired_hmac = issue_hmac_token(
        &hmac_secret,
        &HmacClaims {
            room: "finance".to_string(),
            role: RoomRole::ReadWrite,
            exp_unix_ms: now_ms.saturating_sub(1_000),
        },
    )?;
    let (st_exp_http, _, _) = raw_http_get(
        addr,
        "/api/rooms/finance/info",
        &[("Authorization", &format!("Bearer {expired_hmac}"))],
    )
    .await?;
    assert_eq!(st_exp_http, 401);

    let mut ws_exp = connect_ws(addr, "/ws/finance").await?;
    send_rsws(
        &mut ws_exp,
        &RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: "finance".to_string(),
            auth_token_or_pin: expired_hmac,
            state_vector: Vec::new(),
            display_name: Some("ExpiredPeer".to_string()),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws_exp).await? {
        RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::AUTH_EXPIRED),
        other => return Err(format!("expected AUTH_EXPIRED ERROR_FRAME, got {other:?}").into()),
    }

    // Wrong-room HMAC token -> 403 HTTP & `AUTH_FAILED (2001)` on WebSocket.
    let wrong_room_hmac = issue_hmac_token(
        &hmac_secret,
        &HmacClaims {
            room: "hr_only".to_string(),
            role: RoomRole::ReadWrite,
            exp_unix_ms: now_ms + 60_000,
        },
    )?;
    let (st_wrong_room, _, _) = raw_http_get(
        addr,
        "/api/rooms/finance/info",
        &[("Authorization", &format!("Bearer {wrong_room_hmac}"))],
    )
    .await?;
    assert_eq!(st_wrong_room, 403);

    // 4. `ReadOnly` client can connect and watch live updates, but `OP_DELTA` is blocked with
    //    `FORBIDDEN_WRITE (2004)` while keeping the connection open!
    let (mut ws_ro, welcome_ro) = handshake_rsws_client(
        addr,
        "finance",
        "Bearer ro-viewer-token-only",
        Vec::new(),
        "Viewer",
    )
    .await?;
    let mut wb_ro = Workbook::empty();
    let mut rep_ro = CollabReplica::new(welcome_ro.assigned_peer_id);
    if !welcome_ro.missing_delta.is_empty() {
        rep_ro.import_remote_delta(&mut wb_ro, &welcome_ro.missing_delta, now_ms)?;
    }
    let sv_before_ro = rep_ro.encode_state_vector();
    rep_ro.try_apply_local_mutation(
        &mut wb_ro,
        LocalMutation::InsertRows {
            sheet: SheetId(0),
            at_visual_idx: 0,
            count: 1,
        },
        now_ms + 10,
    )?;
    let forbidden_delta = rep_ro.export_delta_since(&sv_before_ro)?;

    send_rsws(
        &mut ws_ro,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: forbidden_delta,
            origin_peer_id: Some(welcome_ro.assigned_peer_id),
            client_seq: Some(1),
        }),
    )
    .await?;

    match recv_next_rsws(&mut ws_ro).await? {
        RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::FORBIDDEN_WRITE),
        other => return Err(format!("expected FORBIDDEN_WRITE ERROR_FRAME, got {other:?}").into()),
    }

    // Confirm server workbook was NOT modified by the ReadOnly client!
    let room_handle = server.room_manager().get_or_open_room("finance")?;
    let server_wb = room_handle.snapshot_workbook().await;
    assert_eq!(
        server_wb
            .sheet(SheetId(0))
            .map(|s| s.rows.len())
            .unwrap_or(99),
        rspreadsheet_server::DEFAULT_NEW_ROOM_ROWS
    );
    let _ = ws_ro.close(None).await;

    // 5. Wrong PIN / wrong Token & Brute-Force Lockout (`max_failed_attempts = 4`):
    //    2 wrong HTTP PINs + 1 wrong WebSocket PIN -> 3 failures. Open a parallel pre-lockout WS,
    //    then trigger the 4th failure -> IP is immediately locked out for BOTH already-upgraded
    //    `CLIENT_HELLO` (`ERROR_FRAME 3001`) AND any new WebSocket upgrade (`HTTP 429`)!
    for bad_pin in ["000000", "111111"] {
        let (st, _, _) =
            raw_http_get(addr, "/api/rooms/finance/info", &[("X-Room-Pin", bad_pin)]).await?;
        assert_eq!(st, 401);
    }
    {
        let mut ws_bad1 = connect_ws(addr, "/ws/finance").await?;
        send_rsws(
            &mut ws_bad1,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "finance".to_string(),
                auth_token_or_pin: "999999".to_string(),
                state_vector: Vec::new(),
                display_name: None,
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws_bad1).await? {
            RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::AUTH_FAILED),
            other => return Err(format!("expected AUTH_FAILED ERROR_FRAME, got {other:?}").into()),
        }
    }

    // Upgrade a second WS connection just BEFORE the 4th failed attempt triggers IP lockout.
    let mut ws_pre_upgraded = connect_ws(addr, "/ws/finance").await?;

    {
        let mut ws_bad2 = connect_ws(addr, "/ws/finance").await?;
        send_rsws(
            &mut ws_bad2,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "finance".to_string(),
                auth_token_or_pin: "Bearer wrong-token".to_string(),
                state_vector: Vec::new(),
                display_name: None,
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws_bad2).await? {
            RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::AUTH_FAILED),
            other => return Err(format!("expected AUTH_FAILED ERROR_FRAME, got {other:?}").into()),
        }
    }

    // IP is now locked out!
    // (a) HTTP REST rejects with 429 even with the CORRECT PIN `"482910"`.
    let (st_locked_http, _, _) =
        raw_http_get(addr, "/api/rooms/finance/info", &[("X-Room-Pin", "482910")]).await?;
    assert_eq!(st_locked_http, 429);

    // (b) New WebSocket upgrade WITHOUT headers is ALSO blocked immediately at HTTP upgrade (`429`)!
    let ws_upgrade_blocked = connect_ws(addr, "/ws/finance").await;
    assert!(
        ws_upgrade_blocked.is_err(),
        "locked-out IP must be rejected at WebSocket HTTP upgrade even without auth headers"
    );

    // (c) Already-upgraded WebSocket sending `CLIENT_HELLO` (even with CORRECT PIN) receives
    //     structured `ERROR_FRAME` (`RATE_LIMITED = 3001`).
    send_rsws(
        &mut ws_pre_upgraded,
        &RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: "finance".to_string(),
            auth_token_or_pin: "482910".to_string(),
            state_vector: Vec::new(),
            display_name: Some("LockedOutPeer".to_string()),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws_pre_upgraded).await? {
        RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::RATE_LIMITED),
        other => return Err(format!("expected RATE_LIMITED ERROR_FRAME, got {other:?}").into()),
    }

    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// 2. Concurrent 2-Peer CRDT Convergence, ACK_CHECKPOINT & Idempotent Replay
// ============================================================================

#[tokio::test]
async fn test_two_clients_concurrent_edits_row_inserts_ack_and_idempotent_reconnect()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("collab2")?;
    let xlsx_path = tmp.path().join("q4_budget.xlsx");

    let seed_wb = create_seed_workbook_with_formula_and_unknown_part();
    let mut seed_formulas = MapFormulaSource::new();
    let r2 = seed_wb
        .sheet(SheetId(0))
        .and_then(|s| s.rows.id_at(2))
        .ok_or("missing seed row 2")?;
    let c0 = seed_wb
        .sheet(SheetId(0))
        .and_then(|s| s.cols.id_at(0))
        .ok_or("missing seed col 0")?;
    seed_formulas.insert_coord(
        CellCoord::new(SheetId(0), r2, c0),
        FormulaExport {
            xml_formula: "SUM(A1:A2)".to_string(),
            is_dynamic_array: false,
            spill_ref: None,
        },
    );
    fs::write(&xlsx_path, write_xlsx_bytes(&seed_wb, &seed_formulas)?)?;

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("654321".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("wal"),
            fixed_room: Some(FixedRoomConfig {
                room_id: "q4_budget".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        static_assets: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();
    let t0 = unix_now_ms();

    // Connect Peer A.
    let (mut ws_a, welcome_a) =
        handshake_rsws_client(addr, "q4_budget", "654321", Vec::new(), "Lan Anh").await?;
    assert_ne!(welcome_a.assigned_peer_id, 0);
    assert_eq!(welcome_a.color_slot, 0);
    assert!(welcome_a.active_peers.is_empty());

    let mut wb_a = Workbook::empty();
    let mut rep_a = CollabReplica::new(welcome_a.assigned_peer_id);
    rep_a.import_remote_delta(&mut wb_a, &welcome_a.missing_delta, t0)?;
    assert_eq!(cell_number(&wb_a, SheetId(0), 0, 0), Some(100.0));

    // Connect Peer B -> Peer B sees Peer A in `active_peers`, and Peer A receives join presence!
    let (mut ws_b, welcome_b) =
        handshake_rsws_client(addr, "q4_budget", "654321", Vec::new(), "Minh Quân").await?;
    assert!(![0, welcome_a.assigned_peer_id].contains(&welcome_b.assigned_peer_id));
    assert_eq!(welcome_b.color_slot, 1);
    assert_eq!(welcome_b.active_peers.len(), 1);
    assert_eq!(welcome_b.active_peers[0].display_name, "Lan Anh");

    match recv_next_rsws(&mut ws_a).await? {
        RswsFrame::PresenceUpdate(p) => {
            assert!(!p.leaving);
            assert_eq!(p.presence.peer_id, welcome_b.assigned_peer_id);
            assert_eq!(p.presence.display_name, "Minh Quân");
        }
        other => return Err(format!("expected join PresenceUpdate on A, got {other:?}").into()),
    }

    let mut wb_b = Workbook::empty();
    let mut rep_b = CollabReplica::new(welcome_b.assigned_peer_id);
    rep_b.import_remote_delta(&mut wb_b, &welcome_b.missing_delta, t0)?;

    // Concurrent local mutations BEFORE syncing:
    // Peer A inserts 2 rows at visual index 1 and writes Vietnamese text + number.
    let sv_a0 = rep_a.encode_state_vector();
    rep_a.try_apply_local_mutation(
        &mut wb_a,
        LocalMutation::InsertRows {
            sheet: SheetId(0),
            at_visual_idx: 1,
            count: 2,
        },
        t0 + 100,
    )?;
    let a_new_row = wb_a
        .sheet(SheetId(0))
        .and_then(|s| s.rows.id_at(1))
        .ok_or("missing A inserted row")?;
    let col_b = wb_a
        .sheet(SheetId(0))
        .and_then(|s| s.cols.id_at(1))
        .ok_or("missing col B")?;
    rep_a.try_apply_local_mutation(
        &mut wb_a,
        LocalMutation::set_cell_value(
            SheetId(0),
            a_new_row,
            col_b,
            "Chi phí vận hành máy chủ nội bộ",
        ),
        t0 + 101,
    )?;
    let delta_a1 = rep_a.export_delta_since(&sv_a0)?;

    // Concurrently, Peer B inserts 1 row at visual index 0 and edits cell C1!
    let sv_b0 = rep_b.encode_state_vector();
    rep_b.try_apply_local_mutation(
        &mut wb_b,
        LocalMutation::InsertRows {
            sheet: SheetId(0),
            at_visual_idx: 0,
            count: 1,
        },
        t0 + 102,
    )?;
    let b_top_row = wb_b
        .sheet(SheetId(0))
        .and_then(|s| s.rows.id_at(0))
        .ok_or("missing B inserted row")?;
    let col_c = wb_b
        .sheet(SheetId(0))
        .and_then(|s| s.cols.id_at(2))
        .ok_or("missing col C")?;
    rep_b.try_apply_local_mutation(
        &mut wb_b,
        LocalMutation::set_cell_value(SheetId(0), b_top_row, col_c, 987_654.25),
        t0 + 103,
    )?;
    let delta_b1 = rep_b.export_delta_since(&sv_b0)?;

    // Both transmit concurrently with distinct `client_seq`s (and test spoofing `origin_peer_id: Some(999)`).
    send_rsws(
        &mut ws_a,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: delta_a1.clone(),
            origin_peer_id: Some(999),
            client_seq: Some(42),
        }),
    )
    .await?;
    send_rsws(
        &mut ws_b,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: delta_b1.clone(),
            origin_peer_id: Some(888),
            client_seq: Some(77),
        }),
    )
    .await?;

    // Collect ACK + remote OP_DELTA on Peer A (in either arrival order).
    let mut a_got_ack = false;
    let mut a_got_remote = false;
    for _ in 0..2 {
        match recv_next_rsws(&mut ws_a).await? {
            RswsFrame::AckCheckpoint(ack) => {
                assert_eq!(ack.acked_client_seq, Some(42));
                assert!(!ack.state_vector.is_empty());
                assert!(ack.server_timestamp_ms.is_some());
                a_got_ack = true;
            }
            RswsFrame::OpDelta(rem) => {
                // Server must overwrite spoofed `origin_peer_id = 888` with the actual peer!
                assert_eq!(rem.origin_peer_id, Some(welcome_b.assigned_peer_id));
                rep_a.import_remote_delta(&mut wb_a, &rem.delta, t0 + 200)?;
                a_got_remote = true;
            }
            other => return Err(format!("unexpected frame on A: {other:?}").into()),
        }
    }
    assert!(a_got_ack && a_got_remote);

    // Collect ACK + remote OP_DELTA on Peer B.
    let mut b_got_ack = false;
    let mut b_got_remote = false;
    for _ in 0..2 {
        match recv_next_rsws(&mut ws_b).await? {
            RswsFrame::AckCheckpoint(ack) => {
                assert_eq!(ack.acked_client_seq, Some(77));
                b_got_ack = true;
            }
            RswsFrame::OpDelta(rem) => {
                assert_eq!(rem.origin_peer_id, Some(welcome_a.assigned_peer_id));
                rep_b.import_remote_delta(&mut wb_b, &rem.delta, t0 + 200)?;
                b_got_remote = true;
            }
            other => return Err(format!("unexpected frame on B: {other:?}").into()),
        }
    }
    assert!(b_got_ack && b_got_remote);

    // Total rows: 3 initial + 2 from A + 1 from B = 6 rows, 100% bit-for-bit identical!
    let room_handle = server.room_manager().get_or_open_room("q4_budget")?;
    let wb_srv = room_handle.snapshot_workbook().await;
    assert_eq!(
        wb_srv.sheet(SheetId(0)).map(|s| s.rows.len()),
        Some(6)
    );
    assert_eq!(wb_a, wb_b);
    assert_eq!(wb_a.sheets, wb_srv.sheets);
    assert_eq!(wb_a.strings, wb_srv.strings);
    assert_eq!(wb_a.styles, wb_srv.styles);

    // Disconnect Peer A abruptly -> Peer B must receive `PresenceUpdate { leaving: true }`!
    drop(ws_a);
    match recv_next_rsws(&mut ws_b).await? {
        RswsFrame::PresenceUpdate(p) => {
            assert!(p.leaving);
            assert_eq!(p.presence.peer_id, welcome_a.assigned_peer_id);
        }
        other => return Err(format!("expected leaving PresenceUpdate on B, got {other:?}").into()),
    }

    // While Peer A is offline, Peer B edits cell (row 0, col 0) = "Bản cập nhật khi A rớt mạng".
    let sv_b1 = rep_b.encode_state_vector();
    let col_a = wb_b
        .sheet(SheetId(0))
        .and_then(|s| s.cols.id_at(0))
        .ok_or("missing col A")?;
    rep_b.try_apply_local_mutation(
        &mut wb_b,
        LocalMutation::set_cell_value(SheetId(0), b_top_row, col_a, "Bản cập nhật khi A rớt mạng"),
        t0 + 300,
    )?;
    let delta_b2 = rep_b.export_delta_since(&sv_b1)?;
    send_rsws(
        &mut ws_b,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: delta_b2,
            origin_peer_id: None,
            client_seq: Some(78),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws_b).await? {
        RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(78)),
        other => return Err(format!("expected ACK 78 on B, got {other:?}").into()),
    }

    // Peer A reconnects passing its `StateVector` AND replays `delta_a1` (which contained
    // `InsertRows(count=2)`) TWICE to verify 100% idempotency (`0` duplicate rows!).
    let (mut ws_a_reconn, welcome_a2) = handshake_rsws_client(
        addr,
        "q4_budget",
        "654321",
        rep_a.encode_state_vector(),
        "Lan Anh (Reconnected)",
    )
    .await?;
    assert!(!welcome_a2.missing_delta.is_empty());
    rep_a.import_remote_delta(&mut wb_a, &welcome_a2.missing_delta, t0 + 400)?;

    // Drain join presence notification on Peer B.
    match recv_next_rsws(&mut ws_b).await? {
        RswsFrame::PresenceUpdate(p) => assert!(!p.leaving),
        other => return Err(format!("expected join presence on B, got {other:?}").into()),
    }

    for dup_seq in [42u64, 42u64] {
        send_rsws(
            &mut ws_a_reconn,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: delta_a1.clone(),
                origin_peer_id: None,
                client_seq: Some(dup_seq),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws_a_reconn).await? {
            RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(dup_seq)),
            other => return Err(format!("expected duplicate ACK, got {other:?}").into()),
        }
    }

    let wb_srv_after = room_handle.snapshot_workbook().await;
    assert_eq!(
        wb_srv_after.sheet(SheetId(0)).map(|s| s.rows.len()),
        Some(6),
        "duplicate InsertRows replay must NEVER duplicate rows"
    );
    // Both `wb_a` (incremental `import_remote_delta`) and `wb_b` (in-place local edits) intern
    // strings in edit order. Their contents must match cell by cell across A, B, and the server,
    // and their CRDT states must project to the exact same canonical workbook bit for bit.
    assert_eq!(visible_cells(&wb_a), visible_cells(&wb_b));
    assert_eq!(visible_cells(&wb_a), visible_cells(&wb_srv_after));
    assert_eq!(
        rep_a.checkout_at(rep_a.current_hlc()),
        rep_b.checkout_at(rep_b.current_hlc())
    );
    assert_eq!(wb_a.sheets, wb_srv_after.sheets);
    assert_eq!(wb_a.strings, wb_srv_after.strings);
    assert_eq!(wb_a.styles, wb_srv_after.styles);
    assert_eq!(
        cell_text(&wb_a, SheetId(0), 0, 0),
        Some("Bản cập nhật khi A rớt mạng")
    );

    let _ = ws_a_reconn.close(None).await;
    let _ = ws_b.close(None).await;
    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// 3. Hard 16 MiB Frame Limit (`ERROR_FRAME`) + Rate Limiting & Server Liveness
// ============================================================================

#[tokio::test]
async fn test_16mib_oversized_frame_and_rate_limits_keep_server_alive()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("limits")?;

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("135790".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("data"),
            auto_create_rooms: true,
            max_frame_bytes: MAX_RSWS_FRAME_BYTES, // Full 16 MiB production ceiling!
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        static_assets: None,
        rate_limits: RateLimitConfig {
            presence_min_interval_ms: 50,
            op_delta_per_sec: 1,
            op_delta_burst: 2,
            handshake_timeout_ms: 5_000,
            ..RateLimitConfig::default()
        },
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    // Healthy bystander client connected BEFORE the oversized attack.
    let (mut ws_good, _welcome_good) =
        handshake_rsws_client(addr, "stress", "135790", Vec::new(), "HealthyPeer").await?;

    // Offending client connects and sends a binary frame > 16 MiB (`16 MiB + 4,096` bytes).
    let (mut ws_big, _welcome_big) =
        handshake_rsws_client(addr, "stress", "135790", Vec::new(), "OversizePeer").await?;
    // Drain OversizePeer join presence on HealthyPeer.
    let _ = recv_next_rsws(&mut ws_good).await?;

    let oversized_payload = vec![0x03u8; MAX_RSWS_FRAME_BYTES + 4096];
    ws_big
        .send(WsMessage::Binary(oversized_payload.into()))
        .await?;

    match recv_next_rsws(&mut ws_big).await? {
        RswsFrame::Error(err) => {
            assert_eq!(err.error_code, rsws_error_code::FRAME_TOO_LARGE);
            assert!(err.reason.contains("exceeds limit"));
        }
        other => return Err(format!("expected FRAME_TOO_LARGE ERROR_FRAME, got {other:?}").into()),
    }

    // Drain OversizePeer leaving presence on HealthyPeer (proving automatic cleanup after kick!).
    match recv_next_rsws(&mut ws_good).await? {
        RswsFrame::PresenceUpdate(p) => assert!(p.leaving),
        other => return Err(format!("expected leaving presence after kick, got {other:?}").into()),
    }

    // Verify `PRESENCE_UPDATE` throttling (`<= 20 packets/s/client`) & anti-spoofing:
    // Second peer joins and blasts 10 `PRESENCE_UPDATE` packets back-to-back with a spoofed peer_id.
    let (mut ws_spam, welcome_spam) =
        handshake_rsws_client(addr, "stress", "135790", Vec::new(), "SpamPeer").await?;
    let _ = recv_next_rsws(&mut ws_good).await?; // join presence

    for col_idx in 0..10u32 {
        let mut spoofed = RswsPeerPresence::new(9999, "SpamPeer", 11, SheetId(0));
        spoofed.cursor = Some(VisualCellCoord::new(0, col_idx));
        send_rsws(
            &mut ws_spam,
            &RswsFrame::PresenceUpdate(PresenceUpdateFrame {
                presence: spoofed,
                leaving: false,
            }),
        )
        .await?;
    }

    // Only the leading packet may pass inside a < 50 ms burst window, and its `peer_id` MUST be
    // overwritten by the server to `welcome_spam.assigned_peer_id`!
    match recv_next_rsws(&mut ws_good).await? {
        RswsFrame::PresenceUpdate(p) => {
            assert_eq!(p.presence.peer_id, welcome_spam.assigned_peer_id);
            assert_eq!(p.presence.color_slot, welcome_spam.color_slot);
            assert_eq!(p.presence.cursor, Some(VisualCellCoord::new(0, 0)));
        }
        other => return Err(format!("expected throttled PresenceUpdate, got {other:?}").into()),
    }
    let extra = timeout(Duration::from_millis(35), ws_good.next()).await;
    assert!(
        extra.is_err(),
        "server must throttle excess PRESENCE_UPDATE frames (> 20 packets/s)"
    );

    // Verify `OP_DELTA` token-bucket rate limiter (`burst = 2`) emits `RATE_LIMITED (3001)` on 3rd burst packet,
    // while `HealthyPeer` still operates normally!
    let mut wb_spam = Workbook::empty();
    let mut rep_spam = CollabReplica::new(welcome_spam.assigned_peer_id);
    let now_ms = unix_now_ms();
    rep_spam.import_remote_delta(&mut wb_spam, &welcome_spam.missing_delta, now_ms)?;
    let sv0 = rep_spam.encode_state_vector();
    rep_spam.try_apply_local_mutation(
        &mut wb_spam,
        LocalMutation::InsertRows {
            sheet: SheetId(0),
            at_visual_idx: 0,
            count: 1,
        },
        now_ms + 1,
    )?;
    let valid_delta = rep_spam.export_delta_since(&sv0)?;

    for seq in 1..=3u64 {
        send_rsws(
            &mut ws_spam,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: valid_delta.clone(),
                origin_peer_id: None,
                client_seq: Some(seq),
            }),
        )
        .await?;
    }

    let mut saw_rate_limited = false;
    for _ in 0..3 {
        match recv_next_rsws(&mut ws_spam).await? {
            RswsFrame::AckCheckpoint(_) => {}
            RswsFrame::Error(err) if err.error_code == rsws_error_code::RATE_LIMITED => {
                saw_rate_limited = true;
            }
            other => return Err(format!("unexpected frame during rate-limit test: {other:?}").into()),
        }
    }
    assert!(saw_rate_limited, "3rd burst OP_DELTA must trigger RATE_LIMITED (3001)");

    // Confirm HealthyPeer still sends & receives `ACK_CHECKPOINT` cleanly!
    send_rsws(
        &mut ws_good,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: valid_delta,
            origin_peer_id: None,
            client_seq: Some(500),
        }),
    )
    .await?;
    // HealthyPeer may receive the first broadcast from SpamPeer before its own ACK; drain until ACK 500.
    let mut got_healthy_ack = false;
    for _ in 0..3 {
        match recv_next_rsws(&mut ws_good).await? {
            RswsFrame::AckCheckpoint(ack) if ack.acked_client_seq == Some(500) => {
                got_healthy_ack = true;
                break;
            }
            RswsFrame::OpDelta(_) => continue,
            other => return Err(format!("unexpected frame on HealthyPeer: {other:?}").into()),
        }
    }
    assert!(got_healthy_ack);

    let _ = ws_good.close(None).await;
    let _ = ws_spam.close(None).await;
    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// 4. `.rswal` WAL Torn-Tail Crash Recovery + Atomic `.xlsx` & `.xlsx.bak` Save
// ============================================================================

#[tokio::test]
async fn test_wal_crash_recovery_and_atomic_xlsx_backup_persistence()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("wal-atomic")?;
    let data_dir = tmp.path().join("wal_dir");
    let xlsx_path = tmp.path().join("inventory.xlsx");
    let bak_path = tmp.path().join("inventory.xlsx.bak");
    let wal_path = data_dir.join("inventory.rswal");

    // Seed initial `.xlsx` on disk with formula + Unknown Part (`customXml/item1.xml`).
    let seed_wb = create_seed_workbook_with_formula_and_unknown_part();
    let mut seed_formulas = MapFormulaSource::new();
    let r2 = seed_wb
        .sheet(SheetId(0))
        .and_then(|s| s.rows.id_at(2))
        .ok_or("missing r2")?;
    let c0 = seed_wb
        .sheet(SheetId(0))
        .and_then(|s| s.cols.id_at(0))
        .ok_or("missing c0")?;
    seed_formulas.insert_coord(
        CellCoord::new(SheetId(0), r2, c0),
        FormulaExport {
            xml_formula: "SUM(A1:A2)".to_string(),
            is_dynamic_array: false,
            spill_ref: None,
        },
    );
    fs::write(&xlsx_path, write_xlsx_bytes(&seed_wb, &seed_formulas)?)?;

    let make_cfg = || ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("778899".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            fixed_room: Some(FixedRoomConfig {
                room_id: "inventory".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            storage_limits: StorageLimits::default(),
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        static_assets: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let t0 = unix_now_ms();

    // --- Run #1: Save v1 -> `.xlsx.bak` has seed, `.xlsx` has v1; then write v2 to WAL only! ---
    {
        let server1 = CollabServer::start(make_cfg()).await?;
        let addr1 = server1.local_addr();
        let (mut ws, welcome) =
            handshake_rsws_client(addr1, "inventory", "778899", Vec::new(), "Editor1").await?;

        let mut wb_c = Workbook::empty();
        let mut rep_c = CollabReplica::new(welcome.assigned_peer_id);
        rep_c.import_remote_delta(&mut wb_c, &welcome.missing_delta, t0)?;

        let r0 = wb_c
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("r0")?;
        let col_b = wb_c
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(1))
            .ok_or("col_b")?;

        // Edit v1: B1 = "Lô hàng đã chốt lưu v1"
        let sv0 = rep_c.encode_state_vector();
        rep_c.try_apply_local_mutation(
            &mut wb_c,
            LocalMutation::set_cell_value(SheetId(0), r0, col_b, "Lô hàng đã chốt lưu v1"),
            t0 + 10,
        )?;
        let d1 = rep_c.export_delta_since(&sv0)?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: d1,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;

        // Explicit atomic save #1 -> `inventory.xlsx.bak` holds original seed, `inventory.xlsx` holds v1!
        let reports = server1.save_all(true).await?;
        assert_eq!(reports.len(), 1);
        assert!(bak_path.exists(), ".xlsx.bak must be created preserving prior valid .xlsx");

        let bak_bytes = fs::read(&bak_path)?;
        let _ = OpcArchive::read(&bak_bytes)?;
        let (bak_wb, bak_formulas) = read_xlsx_bytes(&bak_bytes, &LoadOptions::default())?;
        assert_eq!(cell_text(&bak_wb, SheetId(0), 0, 1), Some("Ghi chú"));
        assert_eq!(bak_formulas.len(), 1);

        let v1_bytes = fs::read(&xlsx_path)?;
        let (v1_wb, v1_formulas) = read_xlsx_bytes(&v1_bytes, &LoadOptions::default())?;
        assert_eq!(
            cell_text(&v1_wb, SheetId(0), 0, 1),
            Some("Lô hàng đã chốt lưu v1")
        );
        assert_eq!(v1_formulas.len(), 1);
        assert!(
            v1_wb
                .unknown_parts
                .raw_zip_entries
                .contains_key("customXml/item1.xml"),
            "Unknown Parts must survive atomic .xlsx save!"
        );

        // Edit v2 (persisted in `.rswal` WAL ONLY — NOT saved to `.xlsx` before simulated crash!):
        let sv1 = rep_c.encode_state_vector();
        let col_c = wb_c
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(2))
            .ok_or("col_c")?;
        rep_c.try_apply_local_mutation(
            &mut wb_c,
            LocalMutation::set_cell_formula(
                SheetId(0),
                r0,
                col_c,
                "=A1*2",
                CrdtValue::number(200.0),
            ),
            t0 + 20,
        )?;
        let d2 = rep_c.export_delta_since(&sv1)?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: d2,
                origin_peer_id: None,
                client_seq: Some(2),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(2)),
            other => return Err(format!("expected ACK 2, got {other:?}").into()),
        }

        // Simulate abrupt power loss: drop server handle WITHOUT calling `shutdown()`, then
        // append 19 torn/corrupted bytes to the end of `inventory.rswal`!
        let _ = ws.close(None).await;
        drop(server1);
        tokio::time::sleep(Duration::from_millis(80)).await;
    }

    //Confirm `inventory.xlsx` on disk still has seed `"Dự phòng"` in C1 (NOT Edit v2 `200.0` yet).
    {
        let pre_recover_wb = read_xlsx_bytes(&fs::read(&xlsx_path)?, &LoadOptions::default())?.0;
        assert_eq!(cell_number(&pre_recover_wb, SheetId(0), 0, 2), None);
        assert_eq!(
            cell_text(&pre_recover_wb, SheetId(0), 0, 2),
            Some("Dự phòng")
        );
    }

    // Append simulated power-loss torn tail record (19 corrupted bytes) to `inventory.rswal`.
    {
        let mut f = OpenOptions::new().append(true).open(&wal_path)?;
        // Valid-looking record tag `0x01`, timestamp, length `500`, wrong CRC, and only 2 payload bytes!
        let mut torn = Vec::new();
        torn.push(0x01u8);
        torn.extend_from_slice(&t0.to_le_bytes());
        torn.extend_from_slice(&500u32.to_le_bytes());
        torn.extend_from_slice(&0xDEAD_BEEFu32.to_le_bytes());
        torn.extend_from_slice(&[0xAA, 0xBB]);
        f.write_all(&torn)?;
        f.sync_all()?;
    }

    // --- Run #2: Restart from `.xlsx` + torn `.rswal` -> recovers 100% of v1 & v2, truncates 19B! ---
    let server2 = CollabServer::start(make_cfg()).await?;
    let room2 = server2.room_manager().get_or_open_room("inventory")?;
    let (replayed_count, truncated_bytes) = room2.recovery_stats().await;
    assert_eq!(replayed_count, 2, "both committed WAL deltas must replay");
    assert_eq!(
        truncated_bytes, 19,
        "torn trailing 19 bytes must be safely truncated"
    );

    // Also verify a fresh client connecting after restart gets `assigned_peer_id >= 2` (never
    // colliding with historical `peer_id = 1` from the WAL!).
    let (mut ws2, welcome2) =
        handshake_rsws_client(server2.local_addr(), "inventory", "778899", Vec::new(), "NewPeer")
            .await?;
    assert!(
        welcome2.assigned_peer_id >= 2,
        "post-recovery peer_id must advance past WAL peer_id=1, got {}",
        welcome2.assigned_peer_id
    );
    let _ = ws2.close(None).await;

    // Graceful `shutdown()` flushes WAL & atomically writes v2 (including CRDT formula `=A1*2`) to `inventory.xlsx`!
    let shutdown_saves = server2.shutdown().await?;
    assert_eq!(shutdown_saves.len(), 1);

    let final_bytes = fs::read(&xlsx_path)?;
    let (final_wb, final_formulas) = read_xlsx_bytes(&final_bytes, &LoadOptions::default())?;
    assert_eq!(
        cell_text(&final_wb, SheetId(0), 0, 1),
        Some("Lô hàng đã chốt lưu v1")
    );
    assert_eq!(cell_number(&final_wb, SheetId(0), 0, 2), Some(200.0));
    assert!(
        final_formulas.iter().any(|df| df.formula == "A1*2"),
        "CRDT formula must persist into atomic .xlsx save: {final_formulas:?}"
    );
    assert!(
        final_formulas.iter().any(|df| df.formula == "SUM(A1:A2)"),
        "untouched baseline formula must also persist: {final_formulas:?}"
    );
    assert!(
        final_wb
            .unknown_parts
            .raw_zip_entries
            .contains_key("customXml/item1.xml")
    );

    Ok(())
}

// ============================================================================
// 5. Path Traversal Defense (`room_id` & `--static-dir`)
// ============================================================================

#[tokio::test]
async fn web_ui_held_in_memory_is_served_like_a_directory() -> Result<(), Box<dyn std::error::Error>> {
    const PAGE: &str = "<!doctype html><script type=\"importmap\">{\r\n}</script>";
    fn lookup(path: &str) -> Option<Vec<u8>> {
        match path {
            "index.html" => Some(PAGE.as_bytes().to_vec()),
            "assets/core/index.js" => Some(b"export {};".to_vec()),
            _ => None,
        }
    }
    let tmp = TempDirGuard::new("memory_ui")?;
    let (mut cfg, _pin) = ServerConfig::with_generated_pin()?;
    cfg.bind_addr = ephemeral_loopback();
    cfg.rooms.data_dir = tmp.path().join("rooms");
    cfg.static_assets = Some(lookup);
    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    for (path, content_type, expected) in [
        ("/", "text/html; charset=utf-8", PAGE),
        ("/s/room-1", "text/html; charset=utf-8", PAGE),
        ("/assets/core/index.js", "text/javascript; charset=utf-8", "export {};"),
    ] {
        let (status, headers, body) = raw_http_get(addr, path, &[]).await?;
        assert_eq!((status, &body[..]), (200, expected.as_bytes()), "{path}");
        assert!(headers.iter().any(|(k, v)| k == "content-type" && v == content_type));
        assert!(headers.iter().any(|(k, _)| k == "content-security-policy"));
    }
    // SHA-256 of "{\n}": the browser drops the carriage return before hashing.
    let (_, headers, _) = raw_http_get(addr, "/", &[]).await?;
    let policy = &headers.iter().find(|(k, _)| k == "content-security-policy").unwrap().1;
    assert!(policy.contains("script-src 'self' 'sha256-jrlby8FUUwkx4V/EGMix/pkQlWcUCVUgmeoapZaZnt4=' 'wasm-unsafe-eval'"), "{policy}");

    assert_eq!(raw_http_get(addr, "/assets/core/none.js", &[]).await?.0, 404);
    assert_eq!(raw_http_get(addr, "/assets/%2e%2e/index.html", &[]).await?.0, 400);

    server.shutdown().await?;
    Ok(())
}

#[tokio::test]
async fn test_path_traversal_blocked_100_percent() -> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("traversal")?;
    let canary_secret = tmp.path().join("secret.txt");
    fs::write(&canary_secret, b"TOP_SECRET_DO_NOT_LEAK")?;

    let nested_root = tmp.path().join("sub").join("web_static");
    fs::create_dir_all(&nested_root)?;
    fs::write(
        nested_root.join("index.html"),
        b"<!doctype html><html><body>RSpreadsheet LAN UI</body></html>",
    )?;
    fs::write(nested_root.join("app.js"), b"console.log('rspreadsheet');")?;

    let data_dir = tmp.path().join("sub").join("data_rooms");

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("112233".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        static_dir: Some(nested_root),
        static_assets: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    // 1. Legitimate static routes `/`, `/s/team_room_1`, `/app.js` work with security headers.
    for ok_path in ["/", "/s/team_room_1", "/app.js"] {
        let (st, hdrs, body) = raw_http_get(addr, ok_path, &[]).await?;
        assert_eq!(st, 200, "expected 200 for {ok_path}");
        assert!(!body.is_empty());
        assert!(hdrs.iter().any(|(k, _)| k == "content-security-policy"));
        assert!(
            hdrs.iter()
                .any(|(k, v)| k == "x-frame-options" && v == "SAMEORIGIN")
        );
    }

    // 2. Raw TCP HTTP traversal attacks against `--static-dir` and `/api/rooms/{room}/*`:
    let http_traversal_vectors = [
        "/../../secret.txt",
        "/../secret.txt",
        "/%2e%2e/%2e%2e/secret.txt",
        "/%2E%2E/%2E%2E/secret.txt",
        "/..%5c..%5csecret.txt",
        "/\\..\\..\\secret.txt",
        "/s/../../secret.txt",
        "/s/%2e%2e",
        "/s/CON",
        "/api/rooms/../etc/info",
        "/api/rooms/%2e%2e%2fetc/info",
        "/api/rooms/CON/info",
        "/api/rooms/NUL/export.xlsx",
        "/api/rooms/bad$room/info",
        "/ws/..%2fetc",
    ];
    for attack_uri in http_traversal_vectors {
        let (st, _, body) =
            raw_http_get(addr, attack_uri, &[("X-Room-Pin", "112233")]).await?;
        assert!(
            st == 400 || st == 403 || st == 404,
            "traversal URI {attack_uri:?} must be rejected, got HTTP {st}"
        );
        let body_str = String::from_utf8_lossy(&body);
        assert!(
            !body_str.contains("TOP_SECRET_DO_NOT_LEAK"),
            "secret leaked on {attack_uri:?}!"
        );
    }

    // 3. WebSocket `CLIENT_HELLO` `room_id` traversal vectors via `/ws`:
    let long_id = "a".repeat(65);
    let ws_bad_rooms = [
        "../etc",
        "../../secret",
        "..\\secret",
        "room/sub",
        "CON",
        "LPT1",
        "",
        long_id.as_str(),
    ];
    for bad_room in ws_bad_rooms {
        let mut ws = connect_ws(addr, "/ws").await?;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: bad_room.to_string(),
                auth_token_or_pin: "112233".to_string(),
                state_vector: Vec::new(),
                display_name: None,
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(err) => {
                assert_eq!(err.error_code, rsws_error_code::INVALID_PROTOCOL);
            }
            other => {
                return Err(format!(
                    "expected INVALID_PROTOCOL for bad room {bad_room:?}, got {other:?}"
                )
                .into());
            }
        }
    }

    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// 6. Real Cross-Language JS (`packages/collab/dist/index.js` LanCollabClient) <-> Rust Server
// ============================================================================

#[tokio::test]
async fn test_real_js_lan_collab_client_interop_with_rust_server()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("js-interop")?;
    let xlsx_path = tmp.path().join("js_rust_shared.xlsx");

    // Seed initial `.xlsx` with populated cells across 2 rows x 3 columns so `read_xlsx_bytes`
    // materializes identical `RowId`/`ColId` axes on both server and delta builders!
    let mut raw_seed_wb = Workbook::new();
    let h1 = raw_seed_wb.strings.intern("Cột A");
    let h2 = raw_seed_wb.strings.intern("Cột B");
    let h3 = raw_seed_wb.strings.intern("Cột C");
    if let Some(sh) = raw_seed_wb.sheet_mut(SheetId(0)) {
        let r = sh.rows.insert_at(0, 2, 0);
        let c = sh.cols.insert_at(0, 3, 0);
        sh.set_cell(r[0], c[0], CellValue::Text(h1), None, StyleId::DEFAULT);
        sh.set_cell(r[0], c[1], CellValue::Text(h2), None, StyleId::DEFAULT);
        sh.set_cell(r[0], c[2], CellValue::Text(h3), None, StyleId::DEFAULT);
        sh.set_cell(r[1], c[0], CellValue::Number(1.0), None, StyleId::DEFAULT);
    }
    let seed_xlsx_bytes = write_xlsx_bytes(&raw_seed_wb, &EmptyFormulaSource)?;
    fs::write(&xlsx_path, &seed_xlsx_bytes)?;

    let (seed_wb, _) = read_xlsx_bytes(&seed_xlsx_bytes, &LoadOptions::default())?;
    let (row0, col0, col1, col2) = {
        let sh = seed_wb.sheet(SheetId(0)).ok_or("missing Sheet1")?;
        let r0 = sh.rows.id_at(0).ok_or("r0")?;
        let c0 = sh.cols.id_at(0).ok_or("c0")?;
        let c1 = sh.cols.id_at(1).ok_or("c1")?;
        let c2 = sh.cols.id_at(2).ok_or("c2")?;
        (r0, c0, c1, c2)
    };

    // Build two genuine `RSOP v1` binary deltas using Rust `CollabReplica` so the Node.js
    // `LanCollabClient` sends real CRDT deltas that mutate the server's `Workbook` & WAL!
    let t0 = unix_now_ms();
    let delta_js1_hex = {
        let mut wb = seed_wb.clone();
        let mut rep = CollabReplica::new(10);
        rep.bootstrap_from_workbook(&wb, t0);
        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(
                SheetId(0),
                row0,
                col0,
                "Xin chào từ LanCollabClient JS!",
            ),
            t0 + 10,
        )?;
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), row0, col1, 2026.75),
            t0 + 11,
        )?;
        bytes_to_hex(&rep.export_delta_since(&sv0)?)
    };

    let delta_js2_hex = {
        let mut wb = seed_wb.clone();
        let mut rep = CollabReplica::new(11);
        rep.bootstrap_from_workbook(&wb, t0);
        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(
                SheetId(0),
                row0,
                col2,
                "Đồng bộ hai chiều Node <-> Rust 100%",
            ),
            t0 + 20,
        )?;
        bytes_to_hex(&rep.export_delta_since(&sv0)?)
    };

    let pin = generate_csprng_pin()?;
    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some(pin.clone()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("wal"),
            fixed_room: Some(FixedRoomConfig {
                room_id: "lan_js_room".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        static_assets: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let ws_endpoint = format!("ws://{}/ws/lan_js_room", server.local_addr());

    let manifest_dir = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    let collab_dist_index = manifest_dir
        .parent()
        .and_then(Path::parent)
        .ok_or("failed resolving repo root")?
        .join("packages")
        .join("collab")
        .join("dist")
        .join("index.js");
    assert!(
        collab_dist_index.exists(),
        "expected compiled packages/collab/dist/index.js at {:?}",
        collab_dist_index
    );

    let node_script = r#"
import assert from 'node:assert/strict';
import { pathToFileURL } from 'node:url';

const [distPath, endpointUrl, roomId, validPin, delta1Hex, delta2Hex, stableRowStr, stableColStr] =
  process.argv.slice(2);

const collab = await import(pathToFileURL(distPath).href);
const { LanCollabClient, RswsErrorCode } = collab;

function hexToBytes(hex) {
  const out = new Uint8Array(hex.length / 2);
  for (let i = 0; i < out.length; i++) {
    out[i] = parseInt(hex.slice(i * 2, i * 2 + 2), 16);
  }
  return out;
}

function waitFor(predicate, label, timeoutMs = 5000) {
  const start = Date.now();
  return new Promise((resolve, reject) => {
    const tick = () => {
      if (predicate()) return resolve();
      if (Date.now() - start > timeoutMs) {
        return reject(new Error(`Timed out waiting for: ${label}`));
      }
      setTimeout(tick, 15);
    };
    tick();
  });
}

// 1. Wrong PIN must be rejected with AUTH_FAILED (2001) and non-retryable fatal state 'error'.
const wrongPin = validPin === '000000' ? '999999' : '000000';
const badErrors = [];
const badClient = new LanCollabClient({
  endpointUrl,
  roomId,
  displayName: 'Intruder',
  auth: { kind: 'pin', token: wrongPin },
  reconnect: { enabled: true, maxAttempts: 3 },
});
badClient.subscribe({
  onError: (e) => badErrors.push(e),
});
await assert.rejects(
  () => badClient.connect(new Uint8Array(0)),
  (err) => String(err.message).includes('2001'),
);
assert.equal(badClient.state, 'error');
assert.equal(badErrors.length, 1);
assert.equal(badErrors[0].code, RswsErrorCode.AuthFailed);
assert.equal(badErrors[0].retryable, false);
await badClient.dispose();

// 2. Connect two real LanCollabClient peers with the valid 6-digit PIN.
const c1Events = { welcomes: [], deltas: [], acks: [], presences: [], errors: [] };
const c2Events = { welcomes: [], deltas: [], acks: [], presences: [], errors: [] };

const client1 = new LanCollabClient({
  endpointUrl,
  roomId,
  displayName: 'Thảo Nguyên (JS-1)',
  auth: { kind: 'pin', token: validPin },
});
client1.subscribe({
  onWelcome: (w) => c1Events.welcomes.push(w),
  onDelta: (d) => c1Events.deltas.push(d),
  onAck: (a) => c1Events.acks.push(a),
  onPresence: (p) => c1Events.presences.push(p),
  onError: (e) => c1Events.errors.push(e),
});

const client2 = new LanCollabClient({
  endpointUrl,
  roomId,
  displayName: 'Hoàng Nam (JS-2)',
  auth: { kind: 'pin', token: validPin },
});
client2.subscribe({
  onWelcome: (w) => c2Events.welcomes.push(w),
  onDelta: (d) => c2Events.deltas.push(d),
  onAck: (a) => c2Events.acks.push(a),
  onPresence: (p) => c2Events.presences.push(p),
  onError: (e) => c2Events.errors.push(e),
});

await client1.connect(new Uint8Array(0));
assert.equal(client1.state, 'connected');
assert.equal(c1Events.welcomes.length, 1);
assert.ok(client1.peerId >= 1);
assert.ok(client1.colorSlot >= 0 && client1.colorSlot <= 11);
assert.ok(c1Events.welcomes[0].missingDelta instanceof Uint8Array);

await client2.connect(new Uint8Array(0));
assert.equal(client2.state, 'connected');
assert.notEqual(client1.peerId, client2.peerId);
assert.equal(client2.activePeers.length, 1);
assert.equal(client2.activePeers[0].displayName, 'Thảo Nguyên (JS-1)');

await waitFor(() => client1.activePeers.length === 1, 'client1 sees client2 join presence');
assert.equal(client1.activePeers[0].peerId, client2.peerId);

// 3. Bi-directional OP_DELTA + ACK_CHECKPOINT queue clearing.
const delta1 = hexToBytes(delta1Hex);
await client1.sendDelta(delta1);
await waitFor(() => c1Events.acks.length >= 1, 'client1 receives ACK_CHECKPOINT');
assert.equal(c1Events.acks[0].ackedClientSeq, 1);
assert.ok(c1Events.acks[0].stateVector.byteLength > 0);
assert.equal(await client1.getPendingDeltaCount(), 0);

await waitFor(() => c2Events.deltas.length === 1, 'client2 receives delta1 broadcast');
assert.equal(c2Events.deltas[0].originPeerId, client1.peerId);
assert.deepEqual(Buffer.from(c2Events.deltas[0].delta), Buffer.from(delta1));

const delta2 = hexToBytes(delta2Hex);
await client2.sendDelta(delta2);
await waitFor(() => c2Events.acks.length >= 1, 'client2 receives ACK_CHECKPOINT');
assert.equal(c2Events.acks[0].ackedClientSeq, 1);
assert.equal(await client2.getPendingDeltaCount(), 0);

await waitFor(() => c1Events.deltas.length === 1, 'client1 receives delta2 broadcast');
assert.equal(c1Events.deltas[0].originPeerId, client2.peerId);
assert.deepEqual(Buffer.from(c1Events.deltas[0].delta), Buffer.from(delta2));

// 4. Ephemeral PRESENCE_UPDATE with 64-bit StableId coordinates (BigInt).
const stableRow = BigInt(stableRowStr);
const stableCol = BigInt(stableColStr);
client1.sendPresence({
  peerId: client1.peerId,
  displayName: 'Thảo Nguyên (JS-1)',
  colorSlot: client1.colorSlot,
  activeSheetId: 0,
  stableCursor: { rowId: stableRow, colId: stableCol },
});

await waitFor(
  () =>
    client2.activePeers.length === 1 &&
    client2.activePeers[0].stableCursor !== undefined &&
    client2.activePeers[0].stableCursor.rowId === stableRow &&
    client2.activePeers[0].stableCursor.colId === stableCol,
  'client2 receives 64-bit StableId cursor presence from client1',
);

// 5. Disconnect client1 -> client2 activePeers automatically clears to 0.
await client1.disconnect();
await waitFor(() => client2.activePeers.length === 0, 'client2 sees client1 departure');
await client2.disconnect();

assert.equal(c1Events.errors.length, 0);
assert.equal(c2Events.errors.length, 0);
await client1.dispose();
await client2.dispose();
console.log('JS_INTEROP_OK');
"#;

    let script_guard = TempFileGuard::new("rspreadsheet-js-interop", "mjs", node_script)?;
    let script_path = script_guard.path().to_path_buf();
    let dist_str = collab_dist_index.to_string_lossy().into_owned();
    let r0_str = row0.raw().to_string();
    let c0_str = col0.raw().to_string();

    let node_out = tokio::task::spawn_blocking(move || {
        Command::new("node")
            .arg(&script_path)
            .arg(&dist_str)
            .arg(&ws_endpoint)
            .arg("lan_js_room")
            .arg(&pin)
            .arg(&delta_js1_hex)
            .arg(&delta_js2_hex)
            .arg(&r0_str)
            .arg(&c0_str)
            .output()
    })
    .await??;

    let stdout = String::from_utf8_lossy(&node_out.stdout);
    let stderr = String::from_utf8_lossy(&node_out.stderr);
    assert!(
        node_out.status.success() && stdout.contains("JS_INTEROP_OK"),
        "Node LanCollabClient interop script failed (status {:?}):\nSTDOUT:\n{stdout}\nSTDERR:\n{stderr}",
        node_out.status
    );

    // Ensure temporary Node script is deleted cleanly right away (`script_guard` also cleans on drop).
    drop(script_guard);

    // Shut down Rust server gracefully -> flushes WAL + writes atomic `.xlsx` -> verify JS edits in `.xlsx`!
    let saved = server.shutdown().await?;
    assert_eq!(saved.len(), 1);

    let (reloaded_wb, _) = read_xlsx_bytes(&fs::read(&xlsx_path)?, &LoadOptions::default())?;
    assert_eq!(
        cell_text(&reloaded_wb, SheetId(0), 0, 0),
        Some("Xin chào từ LanCollabClient JS!")
    );
    assert_eq!(cell_number(&reloaded_wb, SheetId(0), 0, 1), Some(2026.75));
    assert_eq!(
        cell_text(&reloaded_wb, SheetId(0), 0, 2),
        Some("Đồng bộ hai chiều Node <-> Rust 100%")
    );

    Ok(())
}

fn bytes_to_hex(bytes: &[u8]) -> String {
    const LUT: &[u8; 16] = b"0123456789abcdef";
    let mut s = String::with_capacity(bytes.len() * 2);
    for &b in bytes {
        s.push(LUT[(b >> 4) as usize] as char);
        s.push(LUT[(b & 0x0F) as usize] as char);
    }
    s
}

// ============================================================================
// 7. WAL Compaction, Quota Atomicity & Corrupt `.xlsx` Backup Guard
// ============================================================================

#[tokio::test]
async fn test_wal_compaction_quota_atomicity_and_backup_guard()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("compact-quota")?;
    let data_dir = tmp.path().join("wal_data");
    let xlsx_path = tmp.path().join("ledger.xlsx");
    let bak_path = tmp.path().join("ledger.xlsx.bak");

    let seed_wb = create_seed_workbook_with_formula_and_unknown_part();
    fs::write(&xlsx_path, write_xlsx_bytes(&seed_wb, &EmptyFormulaSource)?)?;

    let t0 = unix_now_ms();

    // Part A: Write multiple edits, run `compact_wal`, restart server, verify recovery & sync!
    {
        let cfg = ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("246810".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: data_dir.clone(),
                fixed_room: Some(FixedRoomConfig {
                    room_id: "ledger".to_string(),
                    xlsx_path: xlsx_path.clone(),
                    initial_workbook: None,
                    initial_formulas: Vec::new(),
                }),
                auto_create_rooms: false,
                ..RoomManagerConfig::default()
            },
            static_dir: None,
            static_assets: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: 0,
            allowed_origins: Vec::new(),
        };
        let srv = CollabServer::start(cfg).await?;
        let (mut ws, welcome) =
            handshake_rsws_client(srv.local_addr(), "ledger", "246810", Vec::new(), "Editor")
                .await?;
        let mut wb_c = Workbook::empty();
        let mut rep_c = CollabReplica::new(welcome.assigned_peer_id);
        rep_c.import_remote_delta(&mut wb_c, &welcome.missing_delta, t0)?;

        let r0 = wb_c
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("r0")?;
        let c0 = wb_c
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(0))
            .ok_or("c0")?;

        for step in 1..=5u64 {
            let sv = rep_c.encode_state_vector();
            rep_c.try_apply_local_mutation(
                &mut wb_c,
                LocalMutation::set_cell_value(SheetId(0), r0, c0, (step * 1000) as f64),
                t0 + step * 10,
            )?;
            let delta = rep_c.export_delta_since(&sv)?;
            send_rsws(
                &mut ws,
                &RswsFrame::OpDelta(OpDeltaFrame {
                    delta,
                    origin_peer_id: None,
                    client_seq: Some(step),
                }),
            )
            .await?;
            let _ = recv_next_rsws(&mut ws).await?;
        }

        let room = srv.room_manager().get_or_open_room("ledger")?;
        room.compact_wal(t0 + 100).await?;
        let _ = ws.close(None).await;
        // Drop without saving `.xlsx` so restart must recover exclusively from compacted `.rswal`!
        drop(srv);
        tokio::time::sleep(Duration::from_millis(60)).await;
    }

    // Restart with tight WAL quota (`max_wal_file_bytes = current_wal_len + 10`) to test both
    // compacted WAL recovery AND atomic rejection when WAL quota is full!
    let compacted_wal_len = fs::metadata(data_dir.join("ledger.rswal"))?.len();
    {
        let cfg = ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("246810".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: data_dir.clone(),
                fixed_room: Some(FixedRoomConfig {
                    room_id: "ledger".to_string(),
                    xlsx_path: xlsx_path.clone(),
                    initial_workbook: None,
                    initial_formulas: Vec::new(),
                }),
                auto_create_rooms: false,
                storage_limits: StorageLimits {
                    max_wal_file_bytes: compacted_wal_len + 8, // Not enough room for another record!
                    ..StorageLimits::default()
                },
                ..RoomManagerConfig::default()
            },
            static_dir: None,
            static_assets: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: 0,
            allowed_origins: Vec::new(),
        };
        let srv2 = CollabServer::start(cfg).await?;
        let room2 = srv2.room_manager().get_or_open_room("ledger")?;
        let recovered_wb = room2.snapshot_workbook().await;
        assert_eq!(cell_number(&recovered_wb, SheetId(0), 0, 0), Some(5000.0));

        // New client connects and receives `5000.0` via `missing_delta` from compacted snapshot!
        let (mut ws, welcome) =
            handshake_rsws_client(srv2.local_addr(), "ledger", "246810", Vec::new(), "LatePeer")
                .await?;
        let mut wb_late = Workbook::empty();
        let mut rep_late = CollabReplica::new(welcome.assigned_peer_id);
        rep_late.import_remote_delta(&mut wb_late, &welcome.missing_delta, t0 + 200)?;
        assert_eq!(cell_number(&wb_late, SheetId(0), 0, 0), Some(5000.0));

        // Attempt an edit that exceeds `max_wal_file_bytes` -> MUST fail with `SERVER_BUSY (3002)`
        // AND leave server's in-memory `Workbook` untouched at `5000.0` (atomic rejection)!
        let r0 = wb_late
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("r0")?;
        let c0 = wb_late
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(0))
            .ok_or("c0")?;
        let sv = rep_late.encode_state_vector();
        rep_late.try_apply_local_mutation(
            &mut wb_late,
            LocalMutation::set_cell_value(SheetId(0), r0, c0, 99999.0),
            t0 + 210,
        )?;
        let over_quota_delta = rep_late.export_delta_since(&sv)?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: over_quota_delta,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::SERVER_BUSY),
            other => return Err(format!("expected SERVER_BUSY on WAL quota, got {other:?}").into()),
        }
        assert_eq!(
            cell_number(&room2.snapshot_workbook().await, SheetId(0), 0, 0),
            Some(5000.0),
            "in-memory workbook must NOT diverge from WAL when WAL quota rejects op"
        );

        let _ = ws.close(None).await;
        // Save #1 -> creates `ledger.xlsx.bak` (holding seed `100.0`) and `ledger.xlsx` (`5000.0`).
        srv2.shutdown().await?;
    }

    assert!(bak_path.exists());
    let good_bak_bytes = fs::read(&bak_path)?;
    let (good_bak_wb, _) = read_xlsx_bytes(&good_bak_bytes, &LoadOptions::default())?;
    assert_eq!(cell_number(&good_bak_wb, SheetId(0), 0, 0), Some(100.0));

    // Part B: Corrupt `ledger.xlsx` on disk to 0 bytes, then run `atomic_save_xlsx`.
    // Verify `ledger.xlsx.bak` is NOT overwritten by the 0-byte broken file!
    fs::write(&xlsx_path, b"")?;
    let mut fresh_wb = create_seed_workbook_with_formula_and_unknown_part();
    if let Some(sh) = fresh_wb.sheet_mut(SheetId(0)) {
        if let (Some(r0), Some(c0)) = (sh.rows.id_at(0), sh.cols.id_at(0)) {
            sh.set_cell(r0, c0, CellValue::Number(7777.0), None, StyleId::DEFAULT);
        }
    }
    rspreadsheet_server::atomic_save_xlsx(
        &xlsx_path,
        &fresh_wb,
        &EmptyFormulaSource,
        &StorageLimits::default(),
    )?;

    // `ledger.xlsx` is repaired to `7777.0`, AND `ledger.xlsx.bak` STILL holds the valid `100.0` backup!
    let (repaired_wb, _) = read_xlsx_bytes(&fs::read(&xlsx_path)?, &LoadOptions::default())?;
    assert_eq!(cell_number(&repaired_wb, SheetId(0), 0, 0), Some(7777.0));
    let (preserved_bak_wb, _) = read_xlsx_bytes(&fs::read(&bak_path)?, &LoadOptions::default())?;
    assert_eq!(
        cell_number(&preserved_bak_wb, SheetId(0), 0, 0),
        Some(100.0),
        "atomic_save_xlsx must NEVER clobber a valid .xlsx.bak with a 0-byte .xlsx"
    );

    Ok(())
}

// ============================================================================
// 8. Standalone CLI Binary Process Test + Negative RSWS Protocol Framing Inputs
// ============================================================================

#[tokio::test]
async fn test_cli_binary_spawn_and_negative_rsws_protocol_inputs()
-> Result<(), Box<dyn std::error::Error>> {
    let bin_path = env!("CARGO_BIN_EXE_rspreadsheet-server");

    // 1. `--version` and `--help` and invalid CLI flags.
    let ver_out = Command::new(bin_path).arg("--version").output()?;
    assert!(ver_out.status.success());
    assert!(
        String::from_utf8_lossy(&ver_out.stdout).contains("rspreadsheet-server"),
        "expected version banner"
    );

    let help_out = Command::new(bin_path).arg("--help").output()?;
    assert!(help_out.status.success());
    let help_txt = String::from_utf8_lossy(&help_out.stdout);
    for flag in [
        "--bind",
        "--port",
        "--data-dir",
        "--xlsx",
        "--pin",
        "--token",
        "--read-only-token",
        "--static-dir",
        "--save-interval-secs",
    ] {
        assert!(help_txt.contains(flag), "missing {flag} in --help output");
    }

    let bad_cli = Command::new(bin_path).arg("--unknown-flag").output()?;
    assert!(!bad_cli.status.success());

    // 2a. Spawn live CLI process on `127.0.0.1:0` with auto-generated CSPRNG PIN and redirected
    //     non-interactive stdout -> MUST NOT print the auto-generated PIN to stdout/logs.
    struct ChildKillGuard(std::process::Child);
    impl Drop for ChildKillGuard {
        fn drop(&mut self) {
            let _ = self.0.kill();
            let _ = self.0.wait();
        }
    }

    let tmp = TempDirGuard::new("cli-bin")?;
    {
        let mut auto_child = ChildKillGuard(
            Command::new(bin_path)
                .arg("--bind")
                .arg("127.0.0.1")
                .arg("--port")
                .arg("0")
                .arg("--room")
                .arg("cli_room")
                .arg("--data-dir")
                .arg(tmp.path().join("cli_data_auto"))
                .arg("--save-interval-secs")
                .arg("0")
                .env_remove("RSPREADSHEET_PIN")
                .env_remove("RSPREADSHEET_TOKEN")
                .env_remove("RSPREADSHEET_READ_ONLY_TOKEN")
                .env_remove("RSPREADSHEET_HMAC_SECRET")
                .stdout(std::process::Stdio::piped())
                .stderr(std::process::Stdio::piped())
                .spawn()?,
        );

        let auto_stdout = auto_child.0.stdout.take().ok_or("missing child stdout")?;
        let (auto_addr, auto_banner) = timeout(
            Duration::from_secs(5),
            tokio::task::spawn_blocking(move || -> Result<(SocketAddr, String), String> {
                use std::io::{BufRead, BufReader};
                let mut lines_reader = BufReader::new(auto_stdout);
                let mut bound_addr: Option<SocketAddr> = None;
                let mut collected = String::new();
                let mut line_buf = String::new();
                for _ in 0..16 {
                    line_buf.clear();
                    let n = lines_reader
                        .read_line(&mut line_buf)
                        .map_err(|e| e.to_string())?;
                    if n == 0 {
                        break;
                    }
                    if let Some((_, addr_part)) = line_buf.split_once("listening on ") {
                        bound_addr = Some(
                            addr_part
                                .trim()
                                .parse::<SocketAddr>()
                                .map_err(|e| e.to_string())?,
                        );
                    }
                    collected.push_str(&line_buf);
                    if line_buf.contains("Press Ctrl+C") {
                        break;
                    }
                }
                let addr =
                    bound_addr.ok_or_else(|| "CLI did not print bound SocketAddr".to_string())?;
                Ok((addr, collected))
            }),
        )
        .await???;

        assert!(
            !auto_banner.contains("6-Digit PIN    :"),
            "auto-generated PIN must NOT be printed on non-interactive stdout: {auto_banner}"
        );
        assert!(
            auto_banner.contains("suppressed on non-interactive stdout"),
            "expected non-interactive PIN suppression notice in banner: {auto_banner}"
        );

        let (st_auto_health, _, _) = raw_http_get(auto_addr, "/health", &[]).await?;
        assert_eq!(st_auto_health, 200);
        let (st_auto_unauth, _, _) = raw_http_get(auto_addr, "/api/rooms/cli_room/info", &[]).await?;
        assert_eq!(st_auto_unauth, 401);
        drop(auto_child);
    }

    // 2b. Spawn live CLI process on `127.0.0.1:0` with configured `RSPREADSHEET_PIN` ->
    //     MUST NOT print the configured PIN to stdout/logs, while accepting it on HTTP/WS.
    let cli_pin = "482910".to_string();
    let mut child = ChildKillGuard(
        Command::new(bin_path)
            .arg("--bind")
            .arg("127.0.0.1")
            .arg("--port")
            .arg("0")
            .arg("--room")
            .arg("cli_room")
            .arg("--data-dir")
            .arg(tmp.path().join("cli_data"))
            .arg("--save-interval-secs")
            .arg("0")
            .env("RSPREADSHEET_PIN", &cli_pin)
            .env_remove("RSPREADSHEET_TOKEN")
            .env_remove("RSPREADSHEET_READ_ONLY_TOKEN")
            .env_remove("RSPREADSHEET_HMAC_SECRET")
            .stdout(std::process::Stdio::piped())
            .stderr(std::process::Stdio::piped())
            .spawn()?,
    );

    let stdout = child.0.stdout.take().ok_or("missing child stdout")?;
    let (cli_addr, cfg_banner) = timeout(
        Duration::from_secs(5),
        tokio::task::spawn_blocking(move || -> Result<(SocketAddr, String), String> {
            use std::io::{BufRead, BufReader};
            let mut lines_reader = BufReader::new(stdout);
            let mut bound_addr: Option<SocketAddr> = None;
            let mut collected = String::new();
            let mut line_buf = String::new();
            for _ in 0..16 {
                line_buf.clear();
                let n = lines_reader
                    .read_line(&mut line_buf)
                    .map_err(|e| e.to_string())?;
                if n == 0 {
                    break;
                }
                if let Some((_, addr_part)) = line_buf.split_once("listening on ") {
                    bound_addr = Some(
                        addr_part
                            .trim()
                            .parse::<SocketAddr>()
                            .map_err(|e| e.to_string())?,
                    );
                }
                collected.push_str(&line_buf);
                if line_buf.contains("Press Ctrl+C") {
                    break;
                }
            }
            let addr = bound_addr.ok_or_else(|| "CLI did not print bound SocketAddr".to_string())?;
            Ok((addr, collected))
        }),
    )
    .await???;

    assert!(
        !cfg_banner.contains(&cli_pin),
        "configured PIN must NEVER be printed to stdout/logs: {cfg_banner}"
    );
    assert!(
        cfg_banner.contains("6-Digit PIN (configured)"),
        "expected configured PIN auth mode notice in banner: {cfg_banner}"
    );

    let (st_cli_health, _, _) = raw_http_get(cli_addr, "/health", &[]).await?;
    assert_eq!(st_cli_health, 200);

    let (st_cli_info, _, _) = raw_http_get(
        cli_addr,
        "/api/rooms/cli_room/info",
        &[("X-Room-Pin", &cli_pin)],
    )
    .await?;
    assert_eq!(st_cli_info, 200);

    // Negative RSWS protocol framing tests against the live CLI server:
    // (a) Text frame -> MALFORMED_FRAME (1002)
    {
        let mut ws = connect_ws(cli_addr, "/ws/cli_room").await?;
        ws.send(WsMessage::Text("hello text".into())).await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(e) => assert_eq!(e.error_code, rsws_error_code::MALFORMED_FRAME),
            other => return Err(format!("expected MALFORMED_FRAME on text, got {other:?}").into()),
        }
    }
    // (b) Empty 0-byte binary frame -> MALFORMED_FRAME (1002)
    {
        let mut ws = connect_ws(cli_addr, "/ws/cli_room").await?;
        ws.send(WsMessage::Binary(Vec::new().into())).await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(e) => assert_eq!(e.error_code, rsws_error_code::MALFORMED_FRAME),
            other => return Err(format!("expected MALFORMED_FRAME on 0-byte, got {other:?}").into()),
        }
    }
    // (c) OP_DELTA sent before CLIENT_HELLO -> INVALID_PROTOCOL (1001)
    {
        let mut ws = connect_ws(cli_addr, "/ws/cli_room").await?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: vec![1, 2, 3],
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(e) => assert_eq!(e.error_code, rsws_error_code::INVALID_PROTOCOL),
            other => return Err(format!("expected INVALID_PROTOCOL, got {other:?}").into()),
        }
    }
    // (d) Path room `/ws/cli_room` vs mismatched `CLIENT_HELLO.room_id = "other_room"` -> INVALID_PROTOCOL (1001)
    {
        let mut ws = connect_ws(cli_addr, "/ws/cli_room").await?;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "other_room".to_string(),
                auth_token_or_pin: cli_pin.clone(),
                state_vector: Vec::new(),
                display_name: None,
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(e) => assert_eq!(e.error_code, rsws_error_code::INVALID_PROTOCOL),
            other => return Err(format!("expected INVALID_PROTOCOL on mismatch, got {other:?}").into()),
        }
    }
    // (e) Unknown room on single-room `--room cli_room` server -> ROOM_NOT_FOUND (2003)
    {
        let mut ws = connect_ws(cli_addr, "/ws/nonexistent_room").await?;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "nonexistent_room".to_string(),
                auth_token_or_pin: cli_pin,
                state_vector: Vec::new(),
                display_name: None,
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(e) => assert_eq!(e.error_code, rsws_error_code::ROOM_NOT_FOUND),
            other => return Err(format!("expected ROOM_NOT_FOUND, got {other:?}").into()),
        }
    }

    // Terminate ONLY our spawned child process cleanly (also guaranteed on panic via Drop).
    drop(child);
    Ok(())
}

// ============================================================================
// 9. Brand-New Room Web/WASM (`WorkbookEngine::new`) `A1:Z100` Edits + Formulas
//    (`#221` Release Blocker #1: `GET /api/rooms/{room}/export.xlsx` & Atomic `<room>.xlsx`)
// ============================================================================

#[tokio::test]
async fn test_new_room_web_wasm_a1_z100_export_and_atomic_save_xlsx_roundtrip()
-> Result<(), Box<dyn std::error::Error>> {
    use rspreadsheet_wasm::WorkbookEngine;

    let tmp = TempDirGuard::new("new-room-wasm-a1-z100")?;
    let data_dir = tmp.path().join("data");
    let pin = "482910";

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some(pin.to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            fixed_room: None,
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        static_assets: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg.clone()).await?;
    let addr = server.local_addr();
    let t0 = unix_now_ms() as f64;

    // 1. Two real Web/WASM `WorkbookEngine::new("vi-VN")` clients connect to brand-new room `demo-lan`
    //    (no `.xlsx` on disk yet; both clients have `100` rows x `26` cols `RowId(0, 1..=100)`, `ColId(0, 1..=26)`).
    let mut tab_a = WorkbookEngine::new("vi-VN");
    let mut tab_b = WorkbookEngine::new("vi-VN");

    let (mut ws_a, welcome_a) = handshake_rsws_client(
        addr,
        "demo-lan",
        pin,
        tab_a.collab_state_vector(),
        "Người dùng A",
    )
    .await?;
    tab_a.set_collab_peer_id(welcome_a.assigned_peer_id);
    if !welcome_a.missing_delta.is_empty() {
        let _ = tab_a.collab_import_delta_native(&welcome_a.missing_delta, t0)?;
    }

    let (mut ws_b, welcome_b) = handshake_rsws_client(
        addr,
        "demo-lan",
        pin,
        tab_b.collab_state_vector(),
        "Người dùng B",
    )
    .await?;
    tab_b.set_collab_peer_id(welcome_b.assigned_peer_id);
    if !welcome_b.missing_delta.is_empty() {
        let _ = tab_b.collab_import_delta_native(&welcome_b.missing_delta, t0)?;
    }
    // Drain B's join presence on A.
    let _ = recv_next_rsws(&mut ws_a).await?;

    // 2. Tab A edits cells across `A1:Z100` (without emitting any `InsertRow`/`InsertCol`!)
    //    including Vietnamese stacked diacritics `ệộữẳ`, `=SUM(B2:B3)`, Excel 365 `=LET(t;B4;t*1,08)`,
    //    dynamic array `=FILTER(A2:B3;B2:B3>15000000)`, and bottom-right corner `Z100` (`row=99, col=25`).
    let sv_a0 = tab_a.collab_state_vector();
    tab_a.set_cell_input_native(0, 0, 0, "Bảng đối soát LAN — ệộữẳ", t0 + 10.0)?;
    tab_a.set_cell_input_native(0, 0, 1, "Giá trị (VNĐ)", t0 + 11.0)?;
    tab_a.set_cell_input_native(0, 1, 0, "Doanh thu Quý 1", t0 + 12.0)?;
    tab_a.set_cell_input_native(0, 1, 1, "12500000", t0 + 13.0)?;
    tab_a.set_cell_input_native(0, 2, 0, "Doanh thu Quý 2", t0 + 14.0)?;
    tab_a.set_cell_input_native(0, 2, 1, "18750000", t0 + 15.0)?;
    tab_a.set_cell_input_native(0, 3, 0, "Tổng cộng (SUM)", t0 + 16.0)?;
    tab_a.set_cell_input_native(0, 3, 1, "=SUM(B2:B3)", t0 + 17.0)?;
    tab_a.set_cell_input_native(0, 4, 0, "Sau thuế GTGT 8% (LET)", t0 + 18.0)?;
    tab_a.set_cell_input_native(0, 4, 1, "=LET(t;B4;t*1,08)", t0 + 19.0)?;
    tab_a.set_cell_input_native(0, 1, 2, "Ghi chú A (bản 1)", t0 + 20.0)?;
    tab_a.set_cell_input_native(0, 1, 5, "=FILTER(A2:B3;B2:B3>15000000)", t0 + 21.0)?;
    tab_a.set_cell_input_native(0, 99, 25, "Góc cuối Z100 — ệộữẳ", t0 + 22.0)?;
    let delta_a = tab_a.collab_export_delta_native(&sv_a0)?;

    send_rsws(
        &mut ws_a,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: delta_a,
            origin_peer_id: None,
            client_seq: Some(1),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws_a).await? {
        RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
        other => return Err(format!("expected ACK 1 on Tab A, got {other:?}").into()),
    }
    match recv_next_rsws(&mut ws_b).await? {
        RswsFrame::OpDelta(rem) => {
            let _ = tab_b.collab_import_delta_native(&rem.delta, t0 + 30.0)?;
        }
        other => return Err(format!("expected OP_DELTA on Tab B, got {other:?}").into()),
    }

    // 3. Tab B edits `D2` (`row=1, col=3`) and Tab A edits `C2` then performs Per-Peer Undo.
    let sv_b0 = tab_b.collab_state_vector();
    tab_b.set_cell_input_native(0, 1, 3, "Dữ liệu của Người dùng B (giữ nguyên)", t0 + 40.0)?;
    let delta_b = tab_b.collab_export_delta_native(&sv_b0)?;
    send_rsws(
        &mut ws_b,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: delta_b,
            origin_peer_id: None,
            client_seq: Some(1),
        }),
    )
    .await?;
    let _ = recv_next_rsws(&mut ws_b).await?;
    if let RswsFrame::OpDelta(rem) = recv_next_rsws(&mut ws_a).await? {
        let _ = tab_a.collab_import_delta_native(&rem.delta, t0 + 50.0)?;
    }

    // 4. Call `GET /api/rooms/demo-lan/export.xlsx` over live HTTP!
    let (status, _, exported_xlsx) = raw_http_get(
        addr,
        "/api/rooms/demo-lan/export.xlsx",
        &[("X-Room-Pin", pin)],
    )
    .await?;
    assert_eq!(status, 200);
    assert!(exported_xlsx.starts_with(b"PK\x03\x04"));

    let _ = ws_a.close(None).await;
    let _ = ws_b.close(None).await;

    // 5. Shut down server cleanly -> triggers atomic `<room>.xlsx` persistence (`data_dir/demo-lan.xlsx`)!
    let saved_reports = server.shutdown().await?;
    assert_eq!(saved_reports.len(), 1);
    let atomic_xlsx_path = data_dir.join("demo-lan.xlsx");
    assert!(atomic_xlsx_path.exists());
    let atomic_xlsx_bytes = fs::read(&atomic_xlsx_path)?;

    // 5b. Restart server on the same `data_dir` to verify `.rswal` recovery + post-restart `.xlsx` export!
    let server_restarted = CollabServer::start(cfg).await?;
    let (status_after_restart, _, restarted_exported_xlsx) = raw_http_get(
        server_restarted.local_addr(),
        "/api/rooms/demo-lan/export.xlsx",
        &[("X-Room-Pin", pin)],
    )
    .await?;
    assert_eq!(status_after_restart, 200);
    server_restarted.shutdown().await?;

    // 6. Verify `export.xlsx`, atomically saved `demo-lan.xlsx`, AND post-WAL-restart `export.xlsx` across:
    //    (a) `read_xlsx_bytes(..., LoadOptions::default())` (`recalculate_on_load: false`)
    //    (b) `WorkbookEngine::load_bytes_native(..., false)` (zero-recalc cached `<v>` load)
    //    (c) `WorkbookEngine::load_bytes_native(..., true)` (full formula DAG recalculation)
    for (label, bytes) in [
        ("GET /export.xlsx", &exported_xlsx),
        ("atomic demo-lan.xlsx", &atomic_xlsx_bytes),
        ("post-WAL-restart GET /export.xlsx", &restarted_exported_xlsx),
    ] {
        // Ensure zero raw `\x1f` CRDT Unit Separator bytes leaked into any XML entry inside the OPC ZIP!
        let opc = OpcArchive::read(bytes)?;
        for (name, xml_bytes) in opc.entries() {
            if name.ends_with(".xml") {
                assert!(
                    !xml_bytes.contains(&0x1F),
                    "{label}: illegal 0x1F control byte leaked into OpenXML part {name}"
                );
            }
        }

        let (parsed_wb, deferred_formulas) = read_xlsx_bytes(bytes, &LoadOptions::default())?;
        assert_eq!(
            cell_text(&parsed_wb, SheetId(0), 0, 0),
            Some("Bảng đối soát LAN — ệộữẳ"),
            "{label}: A1 Vietnamese stacked diacritics lost"
        );
        assert_eq!(
            cell_number(&parsed_wb, SheetId(0), 3, 1),
            Some(31_250_000.0),
            "{label}: B4 cached SUM value missing"
        );
        assert_eq!(
            cell_number(&parsed_wb, SheetId(0), 4, 1),
            Some(33_750_000.0),
            "{label}: B5 cached LET value missing"
        );
        assert_eq!(
            cell_text(&parsed_wb, SheetId(0), 1, 2),
            Some("Ghi chú A (bản 1)"),
            "{label}: C2 missing"
        );
        assert_eq!(
            cell_text(&parsed_wb, SheetId(0), 1, 3),
            Some("Dữ liệu của Người dùng B (giữ nguyên)"),
            "{label}: D2 missing"
        );
        assert_eq!(
            cell_text(&parsed_wb, SheetId(0), 99, 25),
            Some("Góc cuối Z100 — ệộữẳ"),
            "{label}: Z100 corner cell missing"
        );
        assert!(
            deferred_formulas.iter().any(|f| f.formula == "SUM(B2:B3)"),
            "{label}: missing SUM(B2:B3) in deferred formulas: {deferred_formulas:?}"
        );
        assert!(
            deferred_formulas
                .iter()
                .any(|f| f.formula == "LET(t,B4,t*1.08)"),
            "{label}: missing LET(t,B4,t*1.08) in deferred formulas: {deferred_formulas:?}"
        );
        assert!(
            deferred_formulas
                .iter()
                .any(|f| f.is_dynamic_array && f.formula.starts_with("FILTER(")),
            "{label}: missing XLDAPR dynamic array FILTER formula: {deferred_formulas:?}"
        );

        for recalc in [false, true] {
            let eng = WorkbookEngine::load_bytes_native(bytes, recalc)?;
            assert_eq!(
                eng.get_cell_display(0, 0, 0),
                "Bảng đối soát LAN — ệộữẳ",
                "{label} (recalc={recalc}): A1 mismatch"
            );
            assert_eq!(
                eng.get_cell_display(0, 3, 1),
                "31250000",
                "{label} (recalc={recalc}): B4 SUM display mismatch"
            );
            assert_eq!(
                eng.get_cell_formula(0, 3, 1).as_deref(),
                Some("=SUM(B2:B3)"),
                "{label} (recalc={recalc}): B4 formula mismatch"
            );
            assert_eq!(
                eng.get_cell_display(0, 4, 1),
                "33750000",
                "{label} (recalc={recalc}): B5 LET display mismatch"
            );
            assert_eq!(
                eng.get_cell_formula(0, 4, 1).as_deref(),
                Some("=LET(t;B4;t*1,08)"),
                "{label} (recalc={recalc}): B5 LET vi-VN formula mismatch"
            );
            assert_eq!(
                eng.get_cell_display(0, 1, 2),
                "Ghi chú A (bản 1)",
                "{label} (recalc={recalc}): C2 mismatch"
            );
            assert_eq!(
                eng.get_cell_display(0, 1, 3),
                "Dữ liệu của Người dùng B (giữ nguyên)",
                "{label} (recalc={recalc}): D2 mismatch"
            );
            assert_eq!(
                eng.get_cell_display(0, 1, 5),
                "Doanh thu Quý 2",
                "{label} (recalc={recalc}): F2 FILTER spilled col 0 mismatch"
            );
            assert_eq!(
                eng.get_cell_display(0, 1, 6),
                "18750000",
                "{label} (recalc={recalc}): G2 FILTER spilled col 1 mismatch"
            );
            assert_eq!(
                eng.get_cell_display(0, 99, 25),
                "Góc cuối Z100 — ệộữẳ",
                "{label} (recalc={recalc}): Z100 mismatch"
            );
        }
    }

    Ok(())
}

/// #62 #2: `RoomManager::new` opening an `.xlsx` with custom `font[0]` (`Times New Roman` 12pt)
/// must seed `default_style` into the room's `CollabReplica` so a WASM client joining via
/// `join_room_native` preserves `Times New Roman` 12pt at `font[0]` on `save_xlsx_native()`
/// (both when the workbook has zero formulas and when it contains formulas).
#[tokio::test]
async fn regression_62_2_room_manager_seeds_default_style_for_wasm_join_room()
-> Result<(), Box<dyn std::error::Error>> {
    use rspreadsheet_server::RoomManager;
    use rspreadsheet_wasm::WorkbookEngine;
    use rspreadsheet_xlsx::OpcWriter;

    let styles_xml = br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="12"/><name val="Times New Roman"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>
</styleSheet>"#;

    let cases: &[(&str, &[u8])] = &[
        (
            "no-formulas",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" s="0" t="inlineStr"><is><t>Header</t></is></c></row>
  </sheetData>
</worksheet>"#,
        ),
        (
            "with-formulas",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>
    <row r="1"><c r="A1" s="0"><v>10</v></c><c r="B1" s="0"><f>A1*2</f><v>20</v></c></row>
  </sheetData>
</worksheet>"#,
        ),
    ];

    for (label, sheet_xml) in cases {
        let mut opc = OpcWriter::new();
        opc.add_auto(
            "[Content_Types].xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"#,
        )?;
        opc.add_auto(
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"#,
        )?;
        opc.add_auto(
            "xl/workbook.xml",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
</workbook>"#,
        )?;
        opc.add_auto(
            "xl/_rels/workbook.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"#,
        )?;
        opc.add_auto("xl/styles.xml", styles_xml)?;
        opc.add_auto("xl/worksheets/sheet1.xml", sheet_xml)?;
        let seed_bytes = opc.finish();

        let dir = TempDirGuard::new(&format!("xf0-{label}"))?;
        let xlsx_path = dir.path().join("times_new_roman.xlsx");
        fs::write(&xlsx_path, &seed_bytes)?;

        let manager = RoomManager::new(RoomManagerConfig {
            data_dir: dir.path().to_path_buf(),
            fixed_room: Some(FixedRoomConfig {
                room_id: "default".to_string(),
                xlsx_path,
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        })?;

        let handle = manager.open_existing_room("default").await?;
        let joined = handle.join_peer(RoomRole::ReadWrite, &[], None).await?;
        let now = unix_now_ms() as f64;
        let mut client = WorkbookEngine::join_room_native(
            "en-US",
            joined.welcome_frame.assigned_peer_id,
            &joined.welcome_frame.missing_delta,
            now,
        )?;

        client.set_cell_input_native(0, 4, 1, "client-edit", now + 10.0)?;
        let saved_client = client.save_xlsx_native()?;
        let zip_client = OpcArchive::read(&saved_client)?;
        let st_client = std::str::from_utf8(
            zip_client
                .get("xl/styles.xml")
                .ok_or("missing xl/styles.xml in client export")?,
        )?;
        assert!(
            st_client.contains(r#"<font><sz val="12"/><name val="Times New Roman"/></font>"#),
            "{label}: WASM client joined from server lost Times New Roman 12pt font[0]: {st_client}"
        );

        let saved_server = handle.export_xlsx_bytes().await?;
        let zip_server = OpcArchive::read(&saved_server)?;
        let st_server = std::str::from_utf8(
            zip_server
                .get("xl/styles.xml")
                .ok_or("missing xl/styles.xml in server export")?,
        )?;
        assert!(
            st_server.contains(r#"<font><sz val="12"/><name val="Times New Roman"/></font>"#),
            "{label}: server export lost Times New Roman 12pt font[0]: {st_server}"
        );
        manager.close_all_wals().await;
    }

    Ok(())
}

#[tokio::test]
async fn test_unedited_room_export_recalculates_volatile_today_under_room_timezone()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("rspreadsheet_srv_tz_unedited_export")?;
    let xlsx_path = tmp.path().join("today-stale-cache.xlsx");

    // Seed an .xlsx whose A1 has `=TODAY()` with a stale cached value from year 2000 (serial 36526).
    let mut seed_wb = Workbook::new();
    let s0 = seed_wb.sheets[0].id;
    seed_wb.sheets[0].ensure_grid_size(4, 4)?;
    let r0 = seed_wb.sheets[0].rows.id_at(0).ok_or("missing r0")?;
    let c0 = seed_wb.sheets[0].cols.id_at(0).ok_or("missing c0")?;
    let fid = rspreadsheet_model::FormulaId(1);
    seed_wb.sheets[0].set_formula(r0, c0, Some(fid));
    seed_wb.sheets[0].set_value(r0, c0, CellValue::Number(36526.0));
    let mut fsrc = rspreadsheet_xlsx::MapFormulaSource::new();
    fsrc.insert_coord(
        CellCoord::new(s0, r0, c0),
        rspreadsheet_xlsx::FormulaExport {
            xml_formula: "TODAY()".to_string(),
            is_dynamic_array: false,
            spill_ref: None,
        },
    );
    let seed_bytes = write_xlsx_bytes(&seed_wb, &fsrc)?;
    std::fs::write(&xlsx_path, seed_bytes)?;

    // Open room with UTC+07:00 (+420 min) and export WITHOUT applying any user edits.
    let manager = rspreadsheet_server::RoomManager::new(RoomManagerConfig {
        data_dir: tmp.path().join("wal"),
        fixed_room: Some(FixedRoomConfig {
            room_id: "tz-unedited".to_string(),
            xlsx_path,
            initial_workbook: None,
            initial_formulas: Vec::new(),
        }),
        auto_create_rooms: false,
        room_timezone_offset_minutes: 420,
        ..RoomManagerConfig::default()
    })?;

    let handle = manager.open_existing_room("tz-unedited").await?;
    // 2026-03-01T20:00:00Z is 2026-03-02T03:00:00+07:00 -> Excel serial 46083 (vs UTC 46082!).
    let utc_ms: u64 = 1_772_395_200_000;
    let exported = handle.export_xlsx_bytes_at_unix_ms(Some(utc_ms)).await?;
    let (parsed, _) = read_xlsx_bytes(&exported, &LoadOptions::default())?;
    let serial = cell_number(&parsed, SheetId(0), 0, 0).ok_or("missing numeric A1")?;
    assert_eq!(
        serial, 46083.0,
        "unedited room export must recalculate volatile TODAY() using room timezone (+07:00)"
    );
    manager.close_all_wals().await;
    Ok(())
}
