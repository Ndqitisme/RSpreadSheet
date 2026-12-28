//! Regression test suite verifying 14/14 security & durability fixes from independent audit `#138`:
//! - `#1` Cross-Room Auth Bypass via `/ws` + room-scoped HMAC token & delayed `CLIENT_HELLO` expiry.
//! - `#2` Brute-force lockout counter preservation across `ReadOnly` / room-scoped requests.
//! - `#3` True Write-Ahead Logging (WAL `fsync` BEFORE in-memory CRDT mutation; 100% lossless retry).
//! - `#4` Zero "Zombie Formula" resurrection after `compact_wal` + server restart.
//! - `#5` Rejection of client-injected `CompactedWatermark`, `BOOTSTRAP_PEER_ID`, and `seq` poisoning.
//! - `#6` Pre-auth WebSocket frame ceiling (`<= max_pre_auth_frame_bytes`), IP lockout on WS upgrade,
//!   and connection / pending-handshake `Semaphore` caps.
//! - `#7` Side-effect-free `ReadOnly` / HTTP `GET` (no ghost rooms) + clean LRU idle room eviction.
//! - `#8` Clean closure on `PRESENCE_UPDATE (leaving = true)` without spurious `ERROR_FRAME 3002`.
//! - `#9` Non-blocking `spawn_blocking` room open/save/export preserving instant `/health` liveness.
//! - `#10` Exclusive WAL file locking, non-destructive WAL limit mismatch error (zero `set_len` data
//!   loss when `max_frame_bytes` is lowered), `rewrite_compacted` storage quota enforcement,
//!   automatic background WAL compaction, and `--static-dir` vs `--data-dir`/`--xlsx` isolation.
//! - `#11..#14` `display_name` UTF-8 128-byte truncation & control-character stripping, no hardcoded
//!   default PIN in `ServerConfig::default()`, and `.trim()` parity on Bearer tokens.

use std::env;
use std::fs;
use std::io::Read;
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::Duration;

use futures_util::{SinkExt, StreamExt};
use rspreadsheet_collab::{
    BOOTSTRAP_PEER_ID, CellContent, ClientHelloFrame, CollabReplica, CrdtOp, CrdtValue, Hlc,
    LocalMutation, OpDeltaFrame, OpId, OpPayload, PeerProgress, PresenceUpdateFrame,
    RSWS_PROTOCOL_VERSION, RswsFrame, RswsPeerPresence, ServerWelcomeFrame, StateVector,
    decode_rsws_frame, encode_rsop_delta, encode_rsws_frame, rsws_error_code,
};
use rspreadsheet_model::{
    BorderEdge, BorderStyle, CellBorders, CellCoord, CellStyle, CellValue, ColId, FormulaId,
    HorizontalAlign, MAX_PEER_ID, RowId, SheetId, StyleId, Workbook,
};
use rspreadsheet_server::{
    AuthConfig, CollabServer, FixedRoomConfig, HmacClaims, MAX_DISPLAY_NAME_BYTES, RateLimitConfig,
    RoomManagerConfig, RoomRole, ServerConfig, ServerError, StorageError, StorageLimits, WalFile,
    WalRecordKind, issue_hmac_token, sanitize_display_name, unix_now_ms,
};
use rspreadsheet_xlsx::{
    FormulaExport, LoadOptions, MapFormulaSource, OpcArchive, read_xlsx_bytes, write_xlsx_bytes,
};
use tokio::io::{AsyncReadExt, AsyncWriteExt};
use tokio::net::TcpStream;
use tokio::time::timeout;
use tokio_tungstenite::tungstenite::Message as WsMessage;
use tokio_tungstenite::tungstenite::http::Request as HttpRequest;
use tokio_tungstenite::tungstenite::protocol::WebSocketConfig;

static REG_COUNTER: AtomicU64 = AtomicU64::new(1);

struct TempDirGuard {
    path: PathBuf,
}

impl TempDirGuard {
    fn new(prefix: &str) -> Result<Self, Box<dyn std::error::Error>> {
        let seq = REG_COUNTER.fetch_add(1, Ordering::Relaxed);
        let pid = std::process::id();
        let now = unix_now_ms();
        let dir = env::temp_dir().join(format!("rspreadsheet-reg-{prefix}-{pid}-{now}-{seq}"));
        fs::create_dir_all(&dir)?;
        Ok(Self { path: dir })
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

fn ephemeral_loopback() -> SocketAddr {
    SocketAddr::new(IpAddr::V4(Ipv4Addr::LOCALHOST), 0)
}

async fn raw_http_get(
    addr: SocketAddr,
    target: &str,
    extra_headers: &[(&str, &str)],
) -> Result<(u16, Vec<u8>), Box<dyn std::error::Error>> {
    let mut stream = TcpStream::connect(addr).await?;
    let mut req = format!("GET {target} HTTP/1.1\r\nHost: {addr}\r\nConnection: close\r\n");
    for (k, v) in extra_headers {
        req.push_str(&format!("{k}: {v}\r\n"));
    }
    req.push_str("\r\n");
    stream.write_all(req.as_bytes()).await?;
    stream.flush().await?;

    let mut buf = Vec::new();
    stream.read_to_end(&mut buf).await?;
    let Some(hdr_end) = buf.windows(4).position(|w| w == b"\r\n\r\n") else {
        return Err("missing HTTP header terminator".into());
    };
    let head_str = std::str::from_utf8(&buf[..hdr_end])?;
    let status_line = head_str.lines().next().ok_or("empty HTTP status line")?;
    let code: u16 = status_line
        .split_whitespace()
        .nth(1)
        .ok_or("invalid status line")?
        .parse()?;
    Ok((code, buf[hdr_end + 4..].to_vec()))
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

async fn connect_ws_with_bearer(
    addr: SocketAddr,
    path: &str,
    bearer: &str,
) -> Result<WsStream, Box<dyn std::error::Error>> {
    let uri = format!("ws://{addr}{path}");
    let key = tokio_tungstenite::tungstenite::handshake::client::generate_key();
    let req = HttpRequest::builder()
        .method("GET")
        .uri(&uri)
        .header("Host", addr.to_string())
        .header("Connection", "Upgrade")
        .header("Upgrade", "websocket")
        .header("Sec-WebSocket-Version", "13")
        .header("Sec-WebSocket-Key", key)
        .header("Authorization", format!("Bearer {bearer}"))
        .body(())?;
    let mut ws_cfg = WebSocketConfig::default();
    ws_cfg.max_message_size = None;
    ws_cfg.max_frame_size = None;
    let (ws, _) = tokio_tungstenite::connect_async_with_config(req, Some(ws_cfg), false).await?;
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
        match msg_res? {
            WsMessage::Binary(b) => return Ok(decode_rsws_frame(&b)?),
            WsMessage::Ping(_) | WsMessage::Pong(_) => continue,
            WsMessage::Close(c) => return Err(format!("WebSocket closed early: {c:?}").into()),
            other => return Err(format!("unexpected non-binary WS message: {other:?}").into()),
        }
    }
}

async fn handshake_client(
    addr: SocketAddr,
    room_id: &str,
    cred: &str,
    display_name: &str,
) -> Result<(WsStream, ServerWelcomeFrame), Box<dyn std::error::Error>> {
    let mut ws = connect_ws(addr, &format!("/ws/{room_id}")).await?;
    send_rsws(
        &mut ws,
        &RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: room_id.to_string(),
            auth_token_or_pin: cred.to_string(),
            state_vector: Vec::new(),
            display_name: Some(display_name.to_string()),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws).await? {
        RswsFrame::ServerWelcome(w) => Ok((ws, w)),
        RswsFrame::Error(e) => {
            Err(format!("handshake rejected ({}): {}", e.error_code, e.reason).into())
        }
        other => Err(format!("expected SERVER_WELCOME, got {other:?}").into()),
    }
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
// #1: Cross-Room Auth Bypass via `/ws` + Room-Scoped HMAC & Delayed HELLO Expiry
// ============================================================================

#[tokio::test]
async fn test_reg_01_cross_room_hmac_bypass_and_delayed_hello_expiry_blocked()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg01-hmac")?;
    let secret = b"rspreadsheet-hmac-audit-secret-key-2026".to_vec();

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("908172".to_string()),
            hmac_secret: Some(secret.clone()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("data"),
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    // Seed both target rooms via host PIN.
    for r in ["vault_alpha", "vault_beta"] {
        let (mut ws_host, _) = handshake_client(addr, r, "908172", "Admin").await?;
        let _ = ws_host.close(None).await;
    }

    let now_ms = unix_now_ms();
    let alpha_only_hmac = issue_hmac_token(
        &secret,
        &HmacClaims {
            room: "vault_alpha".to_string(),
            role: RoomRole::ReadWrite,
            exp_unix_ms: now_ms + 60_000,
        },
    )?;

    // Attack 1A: Connect via `/ws?token=<alpha_only_hmac>` (no path room) and request `vault_beta`
    // with empty `auth_token_or_pin = ""` -> MUST fail with `AUTH_FAILED (2001)`!
    {
        let mut ws = connect_ws(addr, &format!("/ws?token={alpha_only_hmac}")).await?;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "vault_beta".to_string(),
                auth_token_or_pin: String::new(),
                state_vector: Vec::new(),
                display_name: Some("CrossRoomAttacker".to_string()),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::AUTH_FAILED),
            other => {
                return Err(format!(
                    "CRITICAL #1 regression: cross-room query HMAC was not blocked: {other:?}"
                )
                .into());
            }
        }
    }

    // Attack 1B: Connect via `/ws` with HTTP `Authorization: Bearer <alpha_only_hmac>` header
    // and request `vault_beta` with empty `auth_token_or_pin` -> MUST ALSO fail with `2001`!
    {
        let mut ws = connect_ws_with_bearer(addr, "/ws", &alpha_only_hmac).await?;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "vault_beta".to_string(),
                auth_token_or_pin: String::new(),
                state_vector: Vec::new(),
                display_name: Some("HeaderAttacker".to_string()),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::AUTH_FAILED),
            other => {
                return Err(format!(
                    "CRITICAL #1 regression: cross-room header HMAC was not blocked: {other:?}"
                )
                .into());
            }
        }
    }

    // Legitimate control: `/ws?token=<alpha_only_hmac>` requesting `vault_alpha` succeeds!
    {
        let mut ws = connect_ws(addr, &format!("/ws?token={alpha_only_hmac}")).await?;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "vault_alpha".to_string(),
                auth_token_or_pin: String::new(),
                state_vector: Vec::new(),
                display_name: Some("AuthorizedAlphaUser".to_string()),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::ServerWelcome(w) => assert!(w.assigned_peer_id >= 1),
            other => return Err(format!("expected SERVER_WELCOME for alpha, got {other:?}").into()),
        }
        let _ = ws.close(None).await;
    }

    // Attack 1C: Short-lived HMAC token valid during HTTP upgrade (`+250 ms`) that expires BEFORE
    // `CLIENT_HELLO` arrives (`+350 ms`) -> MUST fail with `AUTH_EXPIRED (2002)`!
    {
        let short_hmac = issue_hmac_token(
            &secret,
            &HmacClaims {
                room: "vault_alpha".to_string(),
                role: RoomRole::ReadWrite,
                exp_unix_ms: unix_now_ms() + 250,
            },
        )?;
        let mut ws =
            connect_ws(addr, &format!("/ws/vault_alpha?token={short_hmac}")).await?;
        tokio::time::sleep(Duration::from_millis(350)).await;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "vault_alpha".to_string(),
                auth_token_or_pin: String::new(),
                state_vector: Vec::new(),
                display_name: Some("ExpiredAtHello".to_string()),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::AUTH_EXPIRED),
            other => {
                return Err(
                    format!("expected AUTH_EXPIRED at delayed CLIENT_HELLO, got {other:?}").into(),
                );
            }
        }
    }

    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// #2: ReadOnly / Room-Scoped Credentials Cannot Reset 6-Digit PIN Brute-Force
// ============================================================================

#[tokio::test]
async fn test_reg_02_readonly_credentials_cannot_reset_pin_bruteforce_counter()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg02-bf")?;
    let hmac_secret = b"bruteforce-defense-hmac-key-2026!!".to_vec();

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("582041".to_string()),
            read_only_pin: Some("111222".to_string()),
            bearer_token: None,
            read_only_token: Some("viewer-ro-token".to_string()),
            hmac_secret: Some(hmac_secret.clone()),
            allow_anonymous: false,
            max_failed_attempts: 4,
            brute_force_window_ms: 60_000,
            brute_force_lockout_ms: 15_000,
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("data"),
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    // Initialize room "sales" so HTTP `/info` returns 200 for valid viewer credentials.
    {
        let (mut ws, _) = handshake_client(addr, "sales", "582041", "Host").await?;
        let _ = ws.close(None).await;
    }

    let scoped_rw_hmac = issue_hmac_token(
        &hmac_secret,
        &HmacClaims {
            room: "sales".to_string(),
            role: RoomRole::ReadWrite,
            exp_unix_ms: unix_now_ms() + 60_000,
        },
    )?;

    // Interleave 3 wrong PIN guesses with valid ReadOnly Bearer, ReadOnly PIN, /health + token,
    // and room-scoped HMAC requests. NONE of them may clear the IP's failure count!
    let (s1, _) = raw_http_get(addr, "/api/rooms/sales/info", &[("X-Room-Pin", "000001")]).await?;
    assert_eq!(s1, 401);
    let (ok_ro1, _) = raw_http_get(
        addr,
        "/api/rooms/sales/info",
        &[("Authorization", "Bearer viewer-ro-token")],
    )
    .await?;
    assert_eq!(ok_ro1, 200);

    let (s2, _) = raw_http_get(addr, "/api/rooms/sales/info", &[("X-Room-Pin", "000002")]).await?;
    assert_eq!(s2, 401);
    let (ok_ro2, _) =
        raw_http_get(addr, "/api/rooms/sales/info", &[("X-Room-Pin", "111222")]).await?;
    assert_eq!(ok_ro2, 200);

    let (s3, _) = raw_http_get(addr, "/api/rooms/sales/info", &[("X-Room-Pin", "000003")]).await?;
    assert_eq!(s3, 401);
    let (ok_health, _) = raw_http_get(
        addr,
        "/health",
        &[("Authorization", "Bearer viewer-ro-token")],
    )
    .await?;
    assert_eq!(ok_health, 200);
    let (ok_scoped, _) = raw_http_get(
        addr,
        "/api/rooms/sales/info",
        &[("Authorization", &format!("Bearer {scoped_rw_hmac}"))],
    )
    .await?;
    assert_eq!(ok_scoped, 200);

    // 4th wrong PIN guess MUST hit `max_failed_attempts = 4` and lock out the IP!
    let (s4, _) = raw_http_get(addr, "/api/rooms/sales/info", &[("X-Room-Pin", "000004")]).await?;
    assert_eq!(s4, 401);

    // Now locked out: BOTH valid ReadWrite PIN and valid ReadOnly token are blocked with 429!
    let (locked_rw, _) =
        raw_http_get(addr, "/api/rooms/sales/info", &[("X-Room-Pin", "582041")]).await?;
    assert_eq!(locked_rw, 429);
    let (locked_ro, _) = raw_http_get(
        addr,
        "/api/rooms/sales/info",
        &[("Authorization", "Bearer viewer-ro-token")],
    )
    .await?;
    assert_eq!(locked_ro, 429);

    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// #3: True Write-Ahead Logging — Transient WAL I/O Failure + Lossless Retry
// ============================================================================

#[tokio::test]
async fn test_reg_03_true_write_ahead_logging_recovers_100_percent_on_retry_after_io_failure()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg03-wal-first")?;
    let xlsx_path = tmp.path().join("accounting.xlsx");

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("314159".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("wal"),
            fixed_room: Some(FixedRoomConfig {
                room_id: "accounting".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();
    let t0 = unix_now_ms();

    // Save baseline `.xlsx` so `dirty_since_save` starts at `false`.
    let _ = server.save_all(true).await?;
    let room = server.room_manager().get_or_open_room("accounting")?;
    assert!(!room.info_snapshot().await.dirty_since_save);

    let (mut ws_a, welcome_a) = handshake_client(addr, "accounting", "314159", "EditorA").await?;
    let (mut ws_b, welcome_b) =
        handshake_client(addr, "accounting", "314159", "ColleagueB").await?;
    // Drain B's join presence on A.
    let _ = recv_next_rsws(&mut ws_a).await?;

    let mut wb_a = Workbook::empty();
    let mut rep_a = CollabReplica::new(welcome_a.assigned_peer_id);
    rep_a.import_remote_delta(&mut wb_a, &welcome_a.missing_delta, t0)?;

    let mut wb_b = Workbook::empty();
    let mut rep_b = CollabReplica::new(welcome_b.assigned_peer_id);
    rep_b.import_remote_delta(&mut wb_b, &welcome_b.missing_delta, t0)?;

    // Build an OP_DELTA on EditorA (inserting 1 row & 1 col and setting a Vietnamese audit note).
    let sv0 = rep_a.encode_state_vector();
    rep_a.try_apply_local_mutation(
        &mut wb_a,
        LocalMutation::InsertRows {
            sheet: SheetId(0),
            at_visual_idx: 0,
            count: 1,
        },
        t0 + 10,
    )?;
    rep_a.try_apply_local_mutation(
        &mut wb_a,
        LocalMutation::InsertCols {
            sheet: SheetId(0),
            at_visual_idx: 0,
            count: 1,
        },
        t0 + 11,
    )?;
    let r0 = wb_a
        .sheet(SheetId(0))
        .and_then(|s| s.rows.id_at(0))
        .ok_or("r0")?;
    let c0 = wb_a
        .sheet(SheetId(0))
        .and_then(|s| s.cols.id_at(0))
        .ok_or("c0")?;
    rep_a.try_apply_local_mutation(
        &mut wb_a,
        LocalMutation::set_cell_value(
            SheetId(0),
            r0,
            c0,
            "Bút toán 500 triệu bảo toàn sau lỗi I/O WAL",
        ),
        t0 + 12,
    )?;
    let critical_delta = rep_a.export_delta_since(&sv0)?;

    // Inject 1 transient physical disk failure inside `WalFile::append_and_sync`.
    room.set_simulated_wal_write_failures(1).await;

    // Attempt #1: WAL append fails -> server returns `INTERNAL_ERROR (5000)` AND leaves in-memory
    // CRDT replica / Workbook untouched (`DEFAULT_NEW_ROOM_ROWS` rows, `!dirty_since_save`)!
    send_rsws(
        &mut ws_a,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: critical_delta.clone(),
            origin_peer_id: None,
            client_seq: Some(99),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws_a).await? {
        RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::INTERNAL_ERROR),
        other => return Err(format!("expected INTERNAL_ERROR on WAL failure, got {other:?}").into()),
    }

    let snap_after_fail = room.info_snapshot().await;
    assert!(
        !snap_after_fail.dirty_since_save,
        "dirty_since_save must remain false when WAL append fails"
    );
    assert_eq!(
        room.snapshot_workbook()
            .await
            .sheet(SheetId(0))
            .map(|s| s.rows.len()),
        Some(rspreadsheet_server::DEFAULT_NEW_ROOM_ROWS),
        "in-memory workbook must NOT mutate before WAL fsync succeeds"
    );

    // Attempt #2 (Client retry with the EXACT SAME `critical_delta` once disk recovers):
    // MUST persist to WAL, mutate RAM, set `dirty_since_save = true`, broadcast to ColleagueB,
    // and emit `ACK_CHECKPOINT (99)`!
    send_rsws(
        &mut ws_a,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: critical_delta,
            origin_peer_id: None,
            client_seq: Some(99),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws_a).await? {
        RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(99)),
        other => return Err(format!("expected ACK_CHECKPOINT on retry, got {other:?}").into()),
    }

    // ColleagueB MUST receive the broadcast delta and converge 100%!
    match recv_next_rsws(&mut ws_b).await? {
        RswsFrame::OpDelta(bcast) => {
            assert_eq!(bcast.origin_peer_id, Some(welcome_a.assigned_peer_id));
            rep_b.import_remote_delta(&mut wb_b, &bcast.delta, t0 + 50)?;
        }
        other => return Err(format!("expected broadcast OP_DELTA on B, got {other:?}").into()),
    }
    assert_eq!(
        cell_text(&wb_b, SheetId(0), 0, 0),
        Some("Bút toán 500 triệu bảo toàn sau lỗi I/O WAL")
    );
    assert!(room.info_snapshot().await.dirty_since_save);

    let _ = ws_a.close(None).await;
    let _ = ws_b.close(None).await;
    let saved = server.shutdown().await?;
    assert_eq!(saved.len(), 1);

    let (disk_wb, _) = read_xlsx_bytes(&fs::read(&xlsx_path)?, &LoadOptions::default())?;
    assert_eq!(
        cell_text(&disk_wb, SheetId(0), 0, 0),
        Some("Bút toán 500 triệu bảo toàn sau lỗi I/O WAL")
    );

    Ok(())
}

// ============================================================================
// #4: Zero "Zombie Formula" Resurrection After `compact_wal` + Restart
// ============================================================================

#[tokio::test]
async fn test_reg_04_no_zombie_formula_resurrection_after_compact_wal_and_restart()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg04-zombie-formula")?;
    let data_dir = tmp.path().join("wal");
    let xlsx_path = tmp.path().join("formulas.xlsx");

    // Seed `.xlsx` with 3 baseline formulas:
    // - A3 (row 2, col 0): `=SUM(A1:A2)` -> will be overwritten by plain number `999.5`
    // - B3 (row 2, col 1): `=A1*10`     -> will be cleared to `Empty`
    // - C3 (row 2, col 2): `=A1+A2`     -> left untouched (MUST survive!)
    let mut seed_wb = Workbook::new();
    let (r0, r2, c0, c1, c2) = {
        let sh = seed_wb.sheet_mut(SheetId(0)).ok_or("missing sheet")?;
        let rows = sh.rows.insert_at(0, 3, 0);
        let cols = sh.cols.insert_at(0, 3, 0);
        sh.set_cell(rows[0], cols[0], CellValue::Number(10.0), None, StyleId::DEFAULT);
        sh.set_cell(rows[1], cols[0], CellValue::Number(20.0), None, StyleId::DEFAULT);
        sh.set_cell(
            rows[2],
            cols[0],
            CellValue::Number(30.0),
            Some(FormulaId(1)),
            StyleId::DEFAULT,
        );
        sh.set_cell(
            rows[2],
            cols[1],
            CellValue::Number(100.0),
            Some(FormulaId(2)),
            StyleId::DEFAULT,
        );
        sh.set_cell(
            rows[2],
            cols[2],
            CellValue::Number(30.0),
            Some(FormulaId(3)),
            StyleId::DEFAULT,
        );
        (rows[0], rows[2], cols[0], cols[1], cols[2])
    };
    let mut seed_formulas = MapFormulaSource::new();
    seed_formulas.insert_coord(
        CellCoord::new(SheetId(0), r2, c0),
        FormulaExport {
            xml_formula: "SUM(A1:A2)".to_string(),
            is_dynamic_array: false,
            spill_ref: None,
        },
    );
    seed_formulas.insert_coord(
        CellCoord::new(SheetId(0), r2, c1),
        FormulaExport {
            xml_formula: "A1*10".to_string(),
            is_dynamic_array: false,
            spill_ref: None,
        },
    );
    seed_formulas.insert_coord(
        CellCoord::new(SheetId(0), r2, c2),
        FormulaExport {
            xml_formula: "A1+A2".to_string(),
            is_dynamic_array: false,
            spill_ref: None,
        },
    );
    let _ = r0;
    fs::write(&xlsx_path, write_xlsx_bytes(&seed_wb, &seed_formulas)?)?;

    let make_cfg = || ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("445566".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            fixed_room: Some(FixedRoomConfig {
                room_id: "formulas".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let t0 = unix_now_ms();

    // Run #1: Overwrite A3 with plain scalar `999.5`, clear B3 to Empty, add new formula `=A1*5`
    // on B1, run `compact_wal`, and crash WITHOUT saving `formulas.xlsx`!
    {
        let srv1 = CollabServer::start(make_cfg()).await?;
        let (mut ws, welcome) =
            handshake_client(srv1.local_addr(), "formulas", "445566", "FormulaEditor").await?;
        let mut wb_c = Workbook::empty();
        let mut rep_c = CollabReplica::new(welcome.assigned_peer_id);
        rep_c.import_remote_delta(&mut wb_c, &welcome.missing_delta, t0)?;

        let row0 = wb_c
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("row0")?;
        let row2 = wb_c
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(2))
            .ok_or("row2")?;
        let col0 = wb_c
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(0))
            .ok_or("col0")?;
        let col1 = wb_c
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(1))
            .ok_or("col1")?;

        let sv0 = rep_c.encode_state_vector();
        rep_c.try_apply_local_mutation(
            &mut wb_c,
            LocalMutation::set_cell_value(SheetId(0), row2, col0, 999.5),
            t0 + 10,
        )?;
        rep_c.try_apply_local_mutation(
            &mut wb_c,
            LocalMutation::set_cell_value(SheetId(0), row2, col1, CrdtValue::Empty),
            t0 + 11,
        )?;
        rep_c.try_apply_local_mutation(
            &mut wb_c,
            LocalMutation::set_cell_formula(
                SheetId(0),
                row0,
                col1,
                "=A1*5",
                CrdtValue::number(50.0),
            ),
            t0 + 12,
        )?;
        let delta = rep_c.export_delta_since(&sv0)?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;

        let room1 = srv1.room_manager().get_or_open_room("formulas")?;
        room1.compact_wal(t0 + 50).await?;

        let _ = ws.close(None).await;
        drop(srv1);
        tokio::time::sleep(Duration::from_millis(60)).await;
    }

    // Run #2: Restart from old `formulas.xlsx` + compacted `.rswal`, then shut down cleanly to save `.xlsx`.
    let srv2 = CollabServer::start(make_cfg()).await?;
    let saves = srv2.shutdown().await?;
    assert_eq!(saves.len(), 1);

    let (final_wb, final_formulas) = read_xlsx_bytes(&fs::read(&xlsx_path)?, &LoadOptions::default())?;
    assert_eq!(cell_number(&final_wb, SheetId(0), 2, 0), Some(999.5));

    // Verify B3 is genuinely Empty!
    let sh = final_wb.sheet(SheetId(0)).ok_or("sheet")?;
    let f_r2 = sh.rows.id_at(2).ok_or("f_r2")?;
    let f_c0 = sh.cols.id_at(0).ok_or("f_c0")?;
    let f_c1 = sh.cols.id_at(1).ok_or("f_c1")?;
    let f_c2 = sh.cols.id_at(2).ok_or("f_c2")?;
    let f_r0 = sh.rows.id_at(0).ok_or("f_r0")?;
    assert!(sh.get_cell(f_r2, f_c1).value.is_empty());

    // Zombie formulas `SUM(A1:A2)` (on A3) and `A1*10` (on B3) MUST NOT resurrect!
    assert!(
        !final_formulas
            .iter()
            .any(|df| df.coord == CellCoord::new(SheetId(0), f_r2, f_c0) || df.formula == "SUM(A1:A2)"),
        "zombie formula SUM(A1:A2) resurrected on overwritten cell A3: {final_formulas:?}"
    );
    assert!(
        !final_formulas
            .iter()
            .any(|df| df.coord == CellCoord::new(SheetId(0), f_r2, f_c1) || df.formula == "A1*10"),
        "zombie formula A1*10 resurrected on cleared cell B3: {final_formulas:?}"
    );
    // Untouched baseline formula `A1+A2` (on C3) and new CRDT formula `A1*5` (on B1) MUST exist!
    assert!(
        final_formulas
            .iter()
            .any(|df| df.coord == CellCoord::new(SheetId(0), f_r2, f_c2) && df.formula == "A1+A2"),
        "untouched baseline formula A1+A2 missing: {final_formulas:?}"
    );
    assert!(
        final_formulas
            .iter()
            .any(|df| df.coord == CellCoord::new(SheetId(0), f_r0, f_c1) && df.formula == "A1*5"),
        "CRDT formula A1*5 missing after compacted restart: {final_formulas:?}"
    );

    Ok(())
}

// ============================================================================
// #5: Reject Client `CompactedWatermark`, `BOOTSTRAP_PEER_ID`, and `seq` Poisoning
// ============================================================================

#[tokio::test]
async fn test_reg_05_reject_compacted_watermark_bootstrap_spoofing_and_seq_poisoning()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg05-sv-poison")?;
    let data_dir = tmp.path().join("data");

    let make_cfg = || ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("556677".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let t0 = unix_now_ms();
    {
        let srv = CollabServer::start(make_cfg()).await?;
        let addr = srv.local_addr();

        let (mut ws_attacker, welcome_att) =
            handshake_client(addr, "secure_crdt", "556677", "Attacker").await?;
        let (mut ws_victim, welcome_vic) =
            handshake_client(addr, "secure_crdt", "556677", "Victim").await?;
        let _ = recv_next_rsws(&mut ws_attacker).await?;

        // Poison payload #1: `OpPayload::CompactedWatermark` setting `contiguous_seq = u64::MAX`
        // for Victim's `assigned_peer_id`!
        let mut poisoned_sv = StateVector::new();
        poisoned_sv.peers.insert(
            welcome_vic.assigned_peer_id,
            PeerProgress {
                contiguous_seq: u64::MAX,
                out_of_order: Default::default(),
            },
        );
        let watermark_delta = encode_rsop_delta(&[CrdtOp {
            id: OpId::new(welcome_att.assigned_peer_id, 1),
            hlc: Hlc::new(t0, 0, welcome_att.assigned_peer_id),
            payload: OpPayload::CompactedWatermark {
                state_vector: poisoned_sv,
            },
        }]);

        // Poison payload #2: Spoofed `BOOTSTRAP_PEER_ID` (`op.id.peer_id == 0`).
        let bootstrap_id_delta = encode_rsop_delta(&[CrdtOp {
            id: OpId::new(BOOTSTRAP_PEER_ID, 999),
            hlc: Hlc::new(t0, 1, welcome_att.assigned_peer_id),
            payload: OpPayload::SetCellContent {
                coord: CellCoord::new(SheetId(0), RowId(1), ColId(1)),
                content: CellContent {
                    value: CrdtValue::text("bootstrap spoof"),
                    formula: None,
                    is_cse_array: false,
                },
            },
        }]);

        // Poison payload #3: Spoofed `Hlc::BOOTSTRAP` (`hlc.peer_id == 0`).
        let bootstrap_hlc_delta = encode_rsop_delta(&[CrdtOp {
            id: OpId::new(welcome_att.assigned_peer_id, 1),
            hlc: Hlc::BOOTSTRAP,
            payload: OpPayload::SetCellContent {
                coord: CellCoord::new(SheetId(0), RowId(1), ColId(1)),
                content: CellContent::empty(),
            },
        }]);

        // Poison payload #4: `op.id.seq = u64::MAX` sequence jump attack.
        let max_seq_delta = encode_rsop_delta(&[CrdtOp {
            id: OpId::new(welcome_vic.assigned_peer_id, u64::MAX),
            hlc: Hlc::new(t0, 2, welcome_att.assigned_peer_id),
            payload: OpPayload::SetCellContent {
                coord: CellCoord::new(SheetId(0), RowId(1), ColId(1)),
                content: CellContent::empty(),
            },
        }]);

        for bad_delta in [
            watermark_delta,
            bootstrap_id_delta,
            bootstrap_hlc_delta,
            max_seq_delta,
        ] {
            send_rsws(
                &mut ws_attacker,
                &RswsFrame::OpDelta(OpDeltaFrame {
                    delta: bad_delta,
                    origin_peer_id: None,
                    client_seq: Some(1),
                }),
            )
            .await?;
            match recv_next_rsws(&mut ws_attacker).await? {
                RswsFrame::Error(err) => {
                    assert_eq!(err.error_code, rsws_error_code::MALFORMED_FRAME);
                }
                other => {
                    return Err(
                        format!("CRITICAL #5 regression: malicious op accepted: {other:?}").into(),
                    );
                }
            }
        }

        // Verify Victim's legitimate `seq = 1` edit STILL applies and persists normally!
        let mut wb_v = Workbook::empty();
        let mut rep_v = CollabReplica::new(welcome_vic.assigned_peer_id);
        rep_v.import_remote_delta(&mut wb_v, &welcome_vic.missing_delta, t0)?;
        let sv_v0 = rep_v.encode_state_vector();
        rep_v.try_apply_local_mutation(
            &mut wb_v,
            LocalMutation::InsertRows {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 20,
        )?;
        rep_v.try_apply_local_mutation(
            &mut wb_v,
            LocalMutation::InsertCols {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 21,
        )?;
        let r0 = wb_v
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("r0")?;
        let c0 = wb_v
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(0))
            .ok_or("c0")?;
        rep_v.try_apply_local_mutation(
            &mut wb_v,
            LocalMutation::set_cell_value(SheetId(0), r0, c0, "Dữ liệu của đồng nghiệp an toàn 100%"),
            t0 + 22,
        )?;
        let legit_delta = rep_v.export_delta_since(&sv_v0)?;

        send_rsws(
            &mut ws_victim,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: legit_delta,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws_victim).await? {
            RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
            other => return Err(format!("expected ACK for victim, got {other:?}").into()),
        }

        // Also send 1 valid op from an offline replica with `peer_id = MAX_PEER_ID` to ensure
        // restarting the server does NOT exhaust `allocate_peer_slot`!
        let high_peer_delta = {
            let mut wb_h = wb_v.clone();
            let mut rep_h = CollabReplica::new(MAX_PEER_ID);
            rep_h.bootstrap_from_workbook(&wb_h, t0);
            let sv_h0 = rep_h.encode_state_vector();
            rep_h.try_apply_local_mutation(
                &mut wb_h,
                LocalMutation::set_cell_value(
                    SheetId(0),
                    r0,
                    c0,
                    "Dữ liệu sau khi MAX_PEER_ID xuất hiện",
                ),
                t0 + 30,
            )?;
            rep_h.export_delta_since(&sv_h0)?
        };
        send_rsws(
            &mut ws_victim,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: high_peer_delta,
                origin_peer_id: None,
                client_seq: Some(2),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws_victim).await?;

        let room = srv.room_manager().get_or_open_room("secure_crdt")?;
        assert_eq!(
            cell_text(&room.snapshot_workbook().await, SheetId(0), 0, 0),
            Some("Dữ liệu sau khi MAX_PEER_ID xuất hiện")
        );

        let _ = ws_attacker.close(None).await;
        let _ = ws_victim.close(None).await;
        srv.shutdown().await?;
    }

    // Restart server and verify new clients STILL receive unused peer slots cleanly!
    let srv2 = CollabServer::start(make_cfg()).await?;
    let (mut ws_new, welcome_new) =
        handshake_client(srv2.local_addr(), "secure_crdt", "556677", "PostRestartPeer").await?;
    assert!(
        (1..MAX_PEER_ID).contains(&welcome_new.assigned_peer_id),
        "expected fresh peer_id in 1..MAX_PEER_ID, got {}",
        welcome_new.assigned_peer_id
    );
    let _ = ws_new.close(None).await;
    srv2.shutdown().await?;

    Ok(())
}

// ============================================================================
// #6: Pre-Auth WS Frame Cap + Connection & Pending-Handshake Semaphores
// ============================================================================

#[tokio::test]
async fn test_reg_06_pre_auth_ws_frame_cap_and_connection_handshake_semaphores()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg06-preauth-dos")?;

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("102030".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("data"),
            auto_create_rooms: true,
            max_frame_bytes: 512 * 1024, // 512 KiB post-auth
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig {
            max_ws_connections: 3,
            max_pending_handshakes: 2,
            max_pre_auth_frame_bytes: 8 * 1024, // 8 KiB pre-auth cap!
            ..RateLimitConfig::default()
        },
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    // (a) Unauthenticated client blasting a 64 KiB frame (> 8 KiB pre-auth cap, << 512 KiB
    //     post-auth cap) is immediately rejected with `FRAME_TOO_LARGE (1003)`!
    {
        let mut ws_unauth_big = connect_ws(addr, "/ws/dos_room").await?;
        let pre_auth_bomb = vec![0x01u8; 64 * 1024];
        ws_unauth_big
            .send(WsMessage::Binary(pre_auth_bomb.into()))
            .await?;
        match recv_next_rsws(&mut ws_unauth_big).await? {
            RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::FRAME_TOO_LARGE),
            other => {
                return Err(
                    format!("expected FRAME_TOO_LARGE for pre-auth bomb, got {other:?}").into(),
                );
            }
        }
    }

    // (b) Authenticated client promotes dynamically from 8 KiB -> 512 KiB and CAN send a 40 KiB `OP_DELTA`!
    {
        let (mut ws_ok, welcome) =
            handshake_client(addr, "dos_room", "102030", "LegitHeavyUser").await?;
        let t0 = unix_now_ms();
        let mut wb = Workbook::empty();
        let mut rep = CollabReplica::new(welcome.assigned_peer_id);
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;
        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::InsertRows {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 1,
        )?;
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::InsertCols {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 2,
        )?;
        let r0 = wb
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("r0")?;
        let c0 = wb
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(0))
            .ok_or("c0")?;
        // 32 KiB text payload (> 8 KiB pre-auth limit, < 512 KiB post-auth limit).
        let big_text = "Bảng tính lớn ".repeat(2_048);
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), r0, c0, big_text),
            t0 + 3,
        )?;
        let big_delta = rep.export_delta_since(&sv0)?;
        assert!(big_delta.len() > 20 * 1024);

        send_rsws(
            &mut ws_ok,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: big_delta,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws_ok).await? {
            RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
            other => {
                return Err(
                    format!("post-auth 32 KiB OP_DELTA should succeed, got {other:?}").into(),
                );
            }
        }
        let _ = ws_ok.close(None).await;
        tokio::time::sleep(Duration::from_millis(30)).await;
    }

    // (c) `max_pending_handshakes = 2`: hold 2 upgraded sockets idle without sending `CLIENT_HELLO`;
    //     a 3rd upgrade attempt MUST be rejected with HTTP 503!
    let mut pending1 = connect_ws(addr, "/ws/dos_room").await?;
    let mut pending2 = connect_ws(addr, "/ws/dos_room").await?;
    assert!(
        connect_ws(addr, "/ws/dos_room").await.is_err(),
        "3rd concurrent pending handshake must be rejected by handshake Semaphore"
    );

    // Complete `CLIENT_HELLO` on `pending1` and `pending2` -> releases handshake permits!
    for (idx, sock) in [&mut pending1, &mut pending2].into_iter().enumerate() {
        send_rsws(
            sock,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "dos_room".to_string(),
                auth_token_or_pin: "102030".to_string(),
                state_vector: Vec::new(),
                display_name: Some(format!("Peer{idx}")),
            }),
        )
        .await?;
        let _ = recv_next_rsws(sock).await?;
    }

    // Now a 3rd connection CAN upgrade and handshake (total active connections = 3 == `max_ws_connections`)!
    let (mut active3, _) = handshake_client(addr, "dos_room", "102030", "Peer3").await?;

    // With 3 active WS connections (`max_ws_connections = 3`), a 4th connection MUST be rejected!
    assert!(
        connect_ws(addr, "/ws/dos_room").await.is_err(),
        "4th total WS connection must be rejected by max_ws_connections Semaphore"
    );

    let _ = pending1.close(None).await;
    let _ = pending2.close(None).await;
    let _ = active3.close(None).await;
    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// #7: ReadOnly / HTTP GET Never Creates Ghost Rooms + Clean Idle LRU Eviction
// ============================================================================

#[tokio::test]
async fn test_reg_07_readonly_never_creates_rooms_and_idle_room_lru_eviction_preserves_rows()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg07-evict")?;
    let data_dir = tmp.path().join("data");

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("717273".to_string()),
            read_only_token: Some("ro-viewer-only".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            auto_create_rooms: true,
            max_rooms: 2,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    // 1. Blast 10 HTTP GET probes + 5 ReadOnly WS `CLIENT_HELLO` probes at non-existent rooms ->
    //    ALL must return 404 / `ROOM_NOT_FOUND (2003)` and create ZERO files on disk!
    for i in 0..5 {
        let room_name = format!("ghost_room_{i}");
        let (st_info, _) = raw_http_get(
            addr,
            &format!("/api/rooms/{room_name}/info"),
            &[("Authorization", "Bearer ro-viewer-only")],
        )
        .await?;
        assert_eq!(st_info, 404);

        let (st_exp, _) = raw_http_get(
            addr,
            &format!("/api/rooms/{room_name}/export.xlsx"),
            &[("X-Room-Pin", "717273")],
        )
        .await?;
        assert_eq!(st_exp, 404);

        let mut ws_ro = connect_ws(addr, &format!("/ws/{room_name}")).await?;
        send_rsws(
            &mut ws_ro,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: room_name,
                auth_token_or_pin: "Bearer ro-viewer-only".to_string(),
                state_vector: Vec::new(),
                display_name: Some("ViewerProbe".to_string()),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws_ro).await? {
            RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::ROOM_NOT_FOUND),
            other => return Err(format!("expected ROOM_NOT_FOUND for ReadOnly, got {other:?}").into()),
        }
    }
    assert_eq!(server.room_manager().room_count(), 0);

    // 2. Create `room_1` as ReadWrite, insert 3 rows + cell text, then disconnect (`0` active peers).
    let t0 = unix_now_ms();
    {
        let (mut ws1, welcome1) = handshake_client(addr, "room_1", "717273", "Creator1").await?;
        let mut wb1 = Workbook::empty();
        let mut rep1 = CollabReplica::new(welcome1.assigned_peer_id);
        rep1.import_remote_delta(&mut wb1, &welcome1.missing_delta, t0)?;
        let sv0 = rep1.encode_state_vector();
        rep1.try_apply_local_mutation(
            &mut wb1,
            LocalMutation::InsertRows {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 3,
            },
            t0 + 10,
        )?;
        rep1.try_apply_local_mutation(
            &mut wb1,
            LocalMutation::InsertCols {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 11,
        )?;
        let r0 = wb1
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("r0")?;
        let c0 = wb1
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(0))
            .ok_or("c0")?;
        rep1.try_apply_local_mutation(
            &mut wb1,
            LocalMutation::set_cell_value(SheetId(0), r0, c0, "Bản ghi phòng 1 trước khi thu hồi"),
            t0 + 12,
        )?;
        let d1 = rep1.export_delta_since(&sv0)?;
        send_rsws(
            &mut ws1,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: d1,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws1).await?;
        let _ = ws1.close(None).await;
        tokio::time::sleep(Duration::from_millis(40)).await;
    }

    // 3. Open `room_2` and keep its peer CONNECTED (`active_peers == 1`). Now `room_count == 2`.
    let (mut ws2_live, _) = handshake_client(addr, "room_2", "717273", "LivePeer2").await?;
    assert_eq!(server.room_manager().room_count(), 2);

    // 4. Open `room_3` -> `RoomManager` MUST evict idle `room_1` (saving `room_1.xlsx` + closing
    //    `room_1.rswal`), keep live `room_2`, and admit `room_3`!
    let (mut ws3_live, _) = handshake_client(addr, "room_3", "717273", "LivePeer3").await?;
    assert_eq!(server.room_manager().room_count(), 2);
    assert!(
        data_dir.join("room_1.xlsx").exists(),
        "evicted dirty room_1 must be saved atomically to room_1.xlsx"
    );

    // 5. While BOTH `room_2` and `room_3` have active connected peers, opening `room_4` fails with
    //    `SERVER_BUSY (3002)` because 0 rooms are idle!
    {
        let mut ws4 = connect_ws(addr, "/ws/room_4").await?;
        send_rsws(
            &mut ws4,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "room_4".to_string(),
                auth_token_or_pin: "717273".to_string(),
                state_vector: Vec::new(),
                display_name: Some("Peer4".to_string()),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws4).await? {
            RswsFrame::Error(err) => assert_eq!(err.error_code, rsws_error_code::SERVER_BUSY),
            other => return Err(format!("expected SERVER_BUSY when all rooms busy, got {other:?}").into()),
        }
    }

    // 6. Disconnect `ws3_live` so `room_3` becomes idle, then let a `ReadOnly` viewer re-open
    //    `room_1` from disk and verify exact 3-row preservation (0 duplicate rows after reload!).
    let _ = ws3_live.close(None).await;
    tokio::time::sleep(Duration::from_millis(40)).await;

    let (mut ws1_viewer, welcome_v) =
        handshake_client(addr, "room_1", "Bearer ro-viewer-only", "ReturningViewer").await?;
    let mut wb_v = Workbook::empty();
    let mut rep_v = CollabReplica::new(welcome_v.assigned_peer_id);
    rep_v.import_remote_delta(&mut wb_v, &welcome_v.missing_delta, t0 + 200)?;
    assert_eq!(
        wb_v.sheet(SheetId(0)).map(|s| s.rows.len()),
        Some(rspreadsheet_server::DEFAULT_NEW_ROOM_ROWS + 3),
        "reloaded room_1 after eviction must have exact DEFAULT_NEW_ROOM_ROWS + 3 rows (never duplicated)"
    );
    assert_eq!(
        cell_text(&wb_v, SheetId(0), 0, 0),
        Some("Bản ghi phòng 1 trước khi thu hồi")
    );

    let _ = ws1_viewer.close(None).await;
    let _ = ws2_live.close(None).await;
    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// #8: `PRESENCE_UPDATE (leaving = true)` Closes Cleanly Without `ERROR_FRAME 3002`
// ============================================================================

#[tokio::test]
async fn test_reg_08_presence_leaving_true_closes_cleanly_without_error_3002()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg08-leaving")?;

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("808182".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("data"),
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    let (mut ws_a, welcome_a) = handshake_client(addr, "team_sync", "808182", "PeerA").await?;
    let (mut ws_b, _welcome_b) = handshake_client(addr, "team_sync", "808182", "PeerB").await?;
    let _ = recv_next_rsws(&mut ws_a).await?; // drain B's join presence

    // PeerA gracefully departs via `PRESENCE_UPDATE { leaving: true }`.
    let leave_presence = RswsPeerPresence::new(
        welcome_a.assigned_peer_id,
        "PeerA",
        welcome_a.color_slot,
        SheetId(0),
    );
    send_rsws(
        &mut ws_a,
        &RswsFrame::PresenceUpdate(PresenceUpdateFrame {
            presence: leave_presence,
            leaving: true,
        }),
    )
    .await?;

    // Drain ws_a until close: MUST NOT receive ANY `RswsFrame::Error` (especially `3002 SERVER_BUSY`)!
    let mut saw_clean_close = false;
    while let Some(msg_res) = timeout(Duration::from_secs(3), ws_a.next()).await? {
        match msg_res {
            Ok(WsMessage::Binary(b)) => {
                let frame = decode_rsws_frame(&b)?;
                return Err(format!(
                    "expected zero binary frames after leaving=true, got {frame:?}"
                )
                .into());
            }
            Ok(WsMessage::Close(close_opt)) => {
                if let Some(cf) = close_opt {
                    assert_eq!(u16::from(cf.code), 1000);
                }
                saw_clean_close = true;
                break;
            }
            Ok(WsMessage::Ping(_) | WsMessage::Pong(_)) => {}
            Ok(other) => return Err(format!("unexpected WS message: {other:?}").into()),
            Err(_) => break,
        }
    }
    assert!(saw_clean_close, "expected clean WebSocket Close(1000) frame");

    // PeerB receives PeerA's `leaving = true` presence notification cleanly.
    match recv_next_rsws(&mut ws_b).await? {
        RswsFrame::PresenceUpdate(p) => {
            assert!(p.leaving);
            assert_eq!(p.presence.peer_id, welcome_a.assigned_peer_id);
        }
        other => return Err(format!("expected leaving presence on PeerB, got {other:?}").into()),
    }

    let _ = ws_b.close(None).await;
    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// #9 & #10: WAL Locking, Non-Destructive `max_frame_bytes` Mismatch, Quotas,
//           Auto-Compaction, Non-Blocking `/health`, and Static-Dir Isolation
// ============================================================================

#[tokio::test]
async fn test_reg_09_10_wal_lock_nondestructive_limit_autocompact_and_static_isolation()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg10-storage")?;

    // --- 10a: Exclusive WAL file locking prevents two handles from opening the same `.rswal` ---
    {
        let lock_wal_path = tmp.path().join("lock_check.rswal");
        let (mut wal1, _) =
            WalFile::open_or_recover(&lock_wal_path, StorageLimits::default(), unix_now_ms())?;
        let second_open =
            WalFile::open_or_recover(&lock_wal_path, StorageLimits::default(), unix_now_ms());
        assert!(
            second_open.is_err(),
            "second concurrent WalFile::open_or_recover on the same .rswal MUST fail"
        );
        wal1.close()?;
        let (mut wal3, _) =
            WalFile::open_or_recover(&lock_wal_path, StorageLimits::default(), unix_now_ms())?;
        wal3.close()?;
    }

    // --- 10b: `rewrite_compacted_in_dir` enforces `max_wal_file_bytes` & `max_data_dir_bytes`
    //          and preserves a live `self.file` handle on quota rejection ---
    {
        let quota_dir = tmp.path().join("quota_wal_dir");
        fs::create_dir_all(&quota_dir)?;
        let wal_p = quota_dir.join("qroom.rswal");
        let tight_limits = StorageLimits {
            max_wal_record_bytes: 4096,
            max_wal_snapshot_bytes: 4096,
            max_wal_file_bytes: 120,
            max_xlsx_file_bytes: 1024 * 1024,
            max_data_dir_bytes: 200,
        };
        let (mut wal, _) = WalFile::open_or_recover(&wal_p, tight_limits, unix_now_ms())?;
        let big_snap = vec![0xABu8; 110]; // 20 + 17 + 110 = 147 > 120 `max_wal_file_bytes`
        let res = wal.rewrite_compacted_in_dir(Some(&quota_dir), &big_snap, unix_now_ms());
        assert!(matches!(res, Err(StorageError::LimitExceeded { .. })));
        // Handle must still be open and able to append a small valid record!
        wal.append_and_sync(WalRecordKind::RsopDelta, &[1, 2, 3, 4], unix_now_ms())?;
        wal.close()?;
    }

    // --- 10c: Lowering `max_frame_bytes` on restart MUST NEVER `set_len` truncate valid WAL! ---
    {
        let hist_dir = tmp.path().join("hist_wal");
        let xlsx_p = tmp.path().join("hist.xlsx");
        let wal_p = hist_dir.join("hist.rswal");
        let t0 = unix_now_ms();

        // Session 1 (`max_frame_bytes = 64 KiB`): commit 1 large record (~6 KiB) + 2 follow-up records.
        {
            let cfg1 = ServerConfig {
                bind_addr: ephemeral_loopback(),
                auth: AuthConfig {
                    pin: Some("121314".to_string()),
                    ..AuthConfig::default()
                },
                rooms: RoomManagerConfig {
                    data_dir: hist_dir.clone(),
                    fixed_room: Some(FixedRoomConfig {
                        room_id: "hist".to_string(),
                        xlsx_path: xlsx_p.clone(),
                        initial_workbook: None,
                        initial_formulas: Vec::new(),
                    }),
                    auto_create_rooms: false,
                    max_frame_bytes: 64 * 1024,
                    ..RoomManagerConfig::default()
                },
                static_dir: None,
                rate_limits: RateLimitConfig::default(),
                save_interval_secs: 0,
                allowed_origins: Vec::new(),
            };
            let s1 = CollabServer::start(cfg1).await?;
            let (mut ws, welcome) =
                handshake_client(s1.local_addr(), "hist", "121314", "Author").await?;
            let mut wb = Workbook::empty();
            let mut rep = CollabReplica::new(welcome.assigned_peer_id);
            rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;

            let sv0 = rep.encode_state_vector();
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::InsertRows {
                    sheet: SheetId(0),
                    at_visual_idx: 0,
                    count: 2,
                },
                t0 + 1,
            )?;
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::InsertCols {
                    sheet: SheetId(0),
                    at_visual_idx: 0,
                    count: 1,
                },
                t0 + 2,
            )?;
            let r0 = wb
                .sheet(SheetId(0))
                .and_then(|s| s.rows.id_at(0))
                .ok_or("r0")?;
            let r1 = wb
                .sheet(SheetId(0))
                .and_then(|s| s.rows.id_at(1))
                .ok_or("r1")?;
            let c0 = wb
                .sheet(SheetId(0))
                .and_then(|s| s.cols.id_at(0))
                .ok_or("c0")?;
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::set_cell_value(SheetId(0), r0, c0, "X".repeat(6_000)),
                t0 + 3,
            )?;
            let d_big = rep.export_delta_since(&sv0)?;
            send_rsws(
                &mut ws,
                &RswsFrame::OpDelta(OpDeltaFrame {
                    delta: d_big,
                    origin_peer_id: None,
                    client_seq: Some(1),
                }),
            )
            .await?;
            let _ = recv_next_rsws(&mut ws).await?;

            // Follow-up small record AFTER the 6 KiB record!
            let sv1 = rep.encode_state_vector();
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::set_cell_value(
                    SheetId(0),
                    r1,
                    c0,
                    "Bản ghi phía sau không được phép mất!",
                ),
                t0 + 4,
            )?;
            let d_tail = rep.export_delta_since(&sv1)?;
            send_rsws(
                &mut ws,
                &RswsFrame::OpDelta(OpDeltaFrame {
                    delta: d_tail,
                    origin_peer_id: None,
                    client_seq: Some(2),
                }),
            )
            .await?;
            let _ = recv_next_rsws(&mut ws).await?;

            let _ = ws.close(None).await;
            drop(s1);
            tokio::time::sleep(Duration::from_millis(60)).await;
        }

        let original_wal_bytes = {
            let mut f = fs::File::open(&wal_p)?;
            let mut b = Vec::new();
            f.read_to_end(&mut b)?;
            b
        };

        // Session 2: Restart with lowered `max_frame_bytes = 2 KiB` (< 6 KiB historical record) ->
        // MUST fail with `LimitExceeded` AND leave `hist.rswal` byte-for-byte intact!
        let cfg_lowered = ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("121314".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: hist_dir.clone(),
                fixed_room: Some(FixedRoomConfig {
                    room_id: "hist".to_string(),
                    xlsx_path: xlsx_p.clone(),
                    initial_workbook: None,
                    initial_formulas: Vec::new(),
                }),
                auto_create_rooms: false,
                max_frame_bytes: 2 * 1024,
                ..RoomManagerConfig::default()
            },
            static_dir: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: 0,
            allowed_origins: Vec::new(),
        };
        let lowered_start = CollabServer::start(cfg_lowered).await;
        assert!(
            matches!(
                lowered_start,
                Err(ServerError::Storage(StorageError::LimitExceeded { .. }))
            ),
            "expected LimitExceeded on lowered max_frame_bytes, got {lowered_start:?}"
        );
        assert_eq!(
            fs::read(&wal_p)?,
            original_wal_bytes,
            "CRITICAL #10 regression: lowered max_frame_bytes truncated committed WAL bytes!"
        );

        // Session 3: Restore `max_frame_bytes = 64 KiB` -> 100% of both records recover cleanly!
        let cfg_restored = ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("121314".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: hist_dir,
                fixed_room: Some(FixedRoomConfig {
                    room_id: "hist".to_string(),
                    xlsx_path: xlsx_p,
                    initial_workbook: None,
                    initial_formulas: Vec::new(),
                }),
                auto_create_rooms: false,
                max_frame_bytes: 64 * 1024,
                ..RoomManagerConfig::default()
            },
            static_dir: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: 0,
            allowed_origins: Vec::new(),
        };
        let s3 = CollabServer::start(cfg_restored).await?;
        let wb_rec = s3
            .room_manager()
            .get_or_open_room("hist")?
            .snapshot_workbook()
            .await;
        assert_eq!(
            cell_text(&wb_rec, SheetId(0), 1, 0),
            Some("Bản ghi phía sau không được phép mất!")
        );
        s3.shutdown().await?;
    }

    // --- 9 & 10d: Automatic WAL compaction + concurrent `/health` responsiveness ---
    {
        let auto_dir = tmp.path().join("auto_compact");
        let cfg_auto = ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("919293".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: auto_dir,
                auto_create_rooms: true,
                auto_compact_oplog_threshold: 8, // Compact automatically once oplog >= 8 ops!
                ..RoomManagerConfig::default()
            },
            static_dir: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: 0,
            allowed_origins: Vec::new(),
        };
        let srv = CollabServer::start(cfg_auto).await?;
        let addr = srv.local_addr();
        let (mut ws, welcome) =
            handshake_client(addr, "long_lived", "919293", "ContinuousEditor").await?;

        let t0 = unix_now_ms();
        let mut wb = Workbook::empty();
        let mut rep = CollabReplica::new(welcome.assigned_peer_id);
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;

        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::InsertRows {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 1,
        )?;
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::InsertCols {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 2,
        )?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: rep.export_delta_since(&sv0)?,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;

        let r0 = wb
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("r0")?;
        let c0 = wb
            .sheet(SheetId(0))
            .and_then(|s| s.cols.id_at(0))
            .ok_or("c0")?;

        for step in 2..=12u64 {
            let sv = rep.encode_state_vector();
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::set_cell_value(SheetId(0), r0, c0, (step * 100) as f64),
                t0 + step * 5,
            )?;
            send_rsws(
                &mut ws,
                &RswsFrame::OpDelta(OpDeltaFrame {
                    delta: rep.export_delta_since(&sv)?,
                    origin_peer_id: None,
                    client_seq: Some(step),
                }),
            )
            .await?;
            let _ = recv_next_rsws(&mut ws).await?;
        }

        // Verify automatic compaction folded `oplog_len` below the 8-op threshold AND `/health`
        // responds immediately while exporting `.xlsx` concurrently!
        let room = srv.room_manager().get_or_open_room("long_lived")?;
        let snap = room.info_snapshot().await;
        assert!(
            snap.oplog_len < 8,
            "expected automatic WAL compaction to bound oplog_len (< 8), got {}",
            snap.oplog_len
        );

        let (health_res, export_res) = tokio::join!(
            raw_http_get(addr, "/health", &[]),
            raw_http_get(
                addr,
                "/api/rooms/long_lived/export.xlsx",
                &[("X-Room-Pin", "919293")]
            )
        );
        assert_eq!(health_res?.0, 200);
        let (exp_status, exp_bytes) = export_res?;
        assert_eq!(exp_status, 200);
        let (exp_wb, _) = read_xlsx_bytes(&exp_bytes, &LoadOptions::default())?;
        assert_eq!(cell_number(&exp_wb, SheetId(0), 0, 0), Some(1200.0));

        let _ = ws.close(None).await;
        srv.shutdown().await?;
    }

    // --- 10e: Reject `--static-dir` overlapping `--data-dir` or `--xlsx` parent directory ---
    {
        let web_root = tmp.path().join("web_ui");
        let sub_ui = web_root.join("public");
        fs::create_dir_all(&sub_ui)?;
        fs::write(sub_ui.join("index.html"), b"<html></html>")?;

        // Case 1: `static_dir == data_dir` -> Rejected!
        let bad1 = CollabServer::start(ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("112233".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: web_root.clone(),
                ..RoomManagerConfig::default()
            },
            static_dir: Some(web_root.clone()),
            ..ServerConfig::default()
        })
        .await;
        assert!(matches!(bad1, Err(ServerError::InvalidConfig(_))));

        // Case 2: `data_dir` nested inside `static_dir` -> Rejected!
        let bad2 = CollabServer::start(ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("112233".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: web_root.join("nested_wal_leak"),
                ..RoomManagerConfig::default()
            },
            static_dir: Some(web_root.clone()),
            ..ServerConfig::default()
        })
        .await;
        assert!(matches!(bad2, Err(ServerError::InvalidConfig(_))));

        // Case 3: `static_dir` nested inside `data_dir` -> Rejected!
        let bad3 = CollabServer::start(ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("112233".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: web_root.clone(),
                ..RoomManagerConfig::default()
            },
            static_dir: Some(sub_ui),
            ..ServerConfig::default()
        })
        .await;
        assert!(matches!(bad3, Err(ServerError::InvalidConfig(_))));

        // Case 4: `--xlsx` placed inside `static_dir` (even if `data_dir` is separate) -> Rejected!
        let bad4 = CollabServer::start(ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("112233".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: tmp.path().join("safe_separate_wal"),
                fixed_room: Some(FixedRoomConfig {
                    room_id: "leaked".to_string(),
                    xlsx_path: web_root.join("sub").join("confidential.xlsx"),
                    initial_workbook: None,
                    initial_formulas: Vec::new(),
                }),
                auto_create_rooms: false,
                ..RoomManagerConfig::default()
            },
            static_dir: Some(web_root),
            ..ServerConfig::default()
        })
        .await;
        assert!(matches!(bad4, Err(ServerError::InvalidConfig(_))));
    }

    Ok(())
}

// ============================================================================
// #11, #12, #13: `display_name` Sanitization, No Default PIN, Trimmed Tokens
// ============================================================================

#[tokio::test]
async fn test_reg_11_12_13_minor_hardening_display_name_default_config_and_token_trim()
-> Result<(), Box<dyn std::error::Error>> {
    // --- #12: `ServerConfig::default()` has NO hardcoded `"123456"` PIN ---
    let def_cfg = ServerConfig::default();
    assert!(
        def_cfg.auth.pin.is_none(),
        "ServerConfig::default() must NOT hardcode a predictable default PIN"
    );
    assert!(
        matches!(
            CollabServer::start(def_cfg).await,
            Err(ServerError::InvalidConfig(_))
        ),
        "starting ServerConfig::default() without configuring auth must fail safely"
    );

    let (mut gen_cfg, generated_pin) = ServerConfig::with_generated_pin()?;
    assert_eq!(generated_pin.len(), 6);

    // --- #11: `sanitize_display_name` strips control chars & truncates safely <= 128 UTF-8 bytes ---
    let dirty_vi_name = format!(
        "  \x00\x1bNguyễn\n\r\t Thị Bích Phượng (ệộữẳ) — {}",
        "Đồng nghiệp ".repeat(30)
    );
    let clean = sanitize_display_name(Some(&dirty_vi_name), "Peer 1");
    assert!(clean.len() <= MAX_DISPLAY_NAME_BYTES);
    assert!(!clean.chars().any(char::is_control));
    assert!(clean.starts_with("Nguyễn Thị Bích Phượng (ệộữẳ)"));

    // --- #13: Padded Bearer tokens in `AuthConfig` match trimmed HTTP & WS credentials ---
    let tmp = TempDirGuard::new("reg11-13")?;
    gen_cfg.bind_addr = ephemeral_loopback();
    gen_cfg.save_interval_secs = 0;
    gen_cfg.rooms = RoomManagerConfig {
        data_dir: tmp.path().join("data"),
        auto_create_rooms: true,
        ..RoomManagerConfig::default()
    };
    gen_cfg.auth.bearer_token = Some("  rw-token-from-k8s-secret-file\n".to_string());
    gen_cfg.auth.read_only_token = Some("\tro-token-from-env-with-spaces  ".to_string());

    let srv = CollabServer::start(gen_cfg).await?;
    let addr = srv.local_addr();

    // Connect Peer 1 using trimmed RW Bearer token & oversized dirty `display_name`.
    let (mut ws1, _w1) = handshake_client(
        addr,
        "trim_room",
        "Bearer rw-token-from-k8s-secret-file",
        &dirty_vi_name,
    )
    .await?;

    // Connect Peer 2 using trimmed RO Bearer token -> verify Peer 1's active presence name is sanitized!
    let (mut ws2, w2) = handshake_client(
        addr,
        "trim_room",
        "Bearer ro-token-from-env-with-spaces",
        "Viewer2",
    )
    .await?;
    assert_eq!(w2.active_peers.len(), 1);
    assert!(w2.active_peers[0].display_name.len() <= MAX_DISPLAY_NAME_BYTES);
    assert!(
        !w2.active_peers[0]
            .display_name
            .chars()
            .any(char::is_control)
    );

    let (st_ro_http, body_ro) = raw_http_get(
        addr,
        "/api/rooms/trim_room/info",
        &[("Authorization", "Bearer ro-token-from-env-with-spaces")],
    )
    .await?;
    assert_eq!(st_ro_http, 200);
    let info_val: serde_json::Value = serde_json::from_slice(&body_ro)?;
    assert_eq!(info_val["role"], "read_only");

    let _ = ws1.close(None).await;
    let _ = ws2.close(None).await;
    srv.shutdown().await?;
    Ok(())
}

// ============================================================================
// #14 (Audit #150 Case 1): `InsertRows` + `shutdown()` / `autosave` + Restart
//     MUST NEVER Duplicate or Shift Live Rows
// ============================================================================

#[tokio::test]
async fn test_reg_14_insert_rows_clean_shutdown_and_autosave_restart_zero_row_duplication()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg14-insert-restart")?;
    let t0 = unix_now_ms();

    // --- Case 1A (Exact reproduction of #150 Case 1):
    //     `InsertRows(3)` + write `"Doanh thu Q4"` on row 0 (rows 1..=2 empty) -> clean `shutdown()`
    //     -> Restart -> must preserve exact 3 rows `["Doanh thu Q4", None, None]` (0 shift to 4 rows!).
    {
        let data_dir = tmp.path().join("case1a_wal");
        let xlsx_path = tmp.path().join("case1a.xlsx");
        let make_cfg = || ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("141414".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: data_dir.clone(),
                fixed_room: Some(FixedRoomConfig {
                    room_id: "q4_case1a".to_string(),
                    xlsx_path: xlsx_path.clone(),
                    initial_workbook: None,
                    initial_formulas: Vec::new(),
                }),
                auto_create_rooms: false,
                ..RoomManagerConfig::default()
            },
            static_dir: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: 0,
            allowed_origins: Vec::new(),
        };

        {
            let srv1 = CollabServer::start(make_cfg()).await?;
            let (mut ws, welcome) =
                handshake_client(srv1.local_addr(), "q4_case1a", "141414", "Author").await?;
            let mut wb = Workbook::empty();
            let mut rep = CollabReplica::new(welcome.assigned_peer_id);
            rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;

            let sv0 = rep.encode_state_vector();
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::InsertRows {
                    sheet: SheetId(0),
                    at_visual_idx: 0,
                    count: 3,
                },
                t0 + 10,
            )?;
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::InsertCols {
                    sheet: SheetId(0),
                    at_visual_idx: 0,
                    count: 1,
                },
                t0 + 11,
            )?;
            let r0 = wb
                .sheet(SheetId(0))
                .and_then(|s| s.rows.id_at(0))
                .ok_or("r0")?;
            let c0 = wb
                .sheet(SheetId(0))
                .and_then(|s| s.cols.id_at(0))
                .ok_or("c0")?;
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::set_cell_value(SheetId(0), r0, c0, "Doanh thu Q4"),
                t0 + 12,
            )?;

            send_rsws(
                &mut ws,
                &RswsFrame::OpDelta(OpDeltaFrame {
                    delta: rep.export_delta_since(&sv0)?,
                    origin_peer_id: None,
                    client_seq: Some(1),
                }),
            )
            .await?;
            let _ = recv_next_rsws(&mut ws).await?;
            let _ = ws.close(None).await;

            let saved = srv1.shutdown().await?;
            assert_eq!(saved.len(), 1);
        }

        // Restart #1: verify server `Workbook` AND late-joining client see exact 3 rows with
        // `"Doanh thu Q4"` at visual row 0 (never 4 rows `["<EMPTY>", "Doanh thu Q4", ...]`).
        let srv2 = CollabServer::start(make_cfg()).await?;
        let room2 = srv2.room_manager().get_or_open_room("q4_case1a")?;
        let wb_srv2 = room2.snapshot_workbook().await;
        let expected_rows = rspreadsheet_server::DEFAULT_NEW_ROOM_ROWS + 3;
        assert_eq!(
            wb_srv2.sheet(SheetId(0)).map(|s| s.rows.len()),
            Some(expected_rows),
            "restarted room must preserve exact CRDT rows (never truncated or duplicated)"
        );
        assert_eq!(cell_text(&wb_srv2, SheetId(0), 0, 0), Some("Doanh thu Q4"));
        assert_eq!(cell_text(&wb_srv2, SheetId(0), 1, 0), None);
        assert_eq!(cell_text(&wb_srv2, SheetId(0), 2, 0), None);

        let (mut ws2, welcome2) =
            handshake_client(srv2.local_addr(), "q4_case1a", "141414", "Verifier").await?;
        let mut wb_client2 = Workbook::empty();
        let mut rep_client2 = CollabReplica::new(welcome2.assigned_peer_id);
        rep_client2.import_remote_delta(&mut wb_client2, &welcome2.missing_delta, t0 + 100)?;
        assert_eq!(
            wb_client2.sheet(SheetId(0)).map(|s| s.rows.len()),
            Some(expected_rows)
        );
        assert_eq!(
            cell_text(&wb_client2, SheetId(0), 0, 0),
            Some("Doanh thu Q4")
        );
        let _ = ws2.close(None).await;
        srv2.shutdown().await?;
    }

    // --- Case 1B: All 3 inserted rows populated + periodic `autosave` + trailing post-autosave edit
    //     + `shutdown()` + multiple Restarts -> MUST stay exact 3 rows (never duplicated to 6 rows!).
    {
        let data_dir = tmp.path().join("case1b_wal");
        let xlsx_path = tmp.path().join("case1b.xlsx");
        let make_cfg = |save_secs: u64| ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("141415".to_string()),
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: data_dir.clone(),
                fixed_room: Some(FixedRoomConfig {
                    room_id: "q4_case1b".to_string(),
                    xlsx_path: xlsx_path.clone(),
                    initial_workbook: None,
                    initial_formulas: Vec::new(),
                }),
                auto_create_rooms: false,
                ..RoomManagerConfig::default()
            },
            static_dir: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: save_secs,
            allowed_origins: Vec::new(),
        };

        {
            let srv1 = CollabServer::start(make_cfg(1)).await?;
            let (mut ws, welcome) =
                handshake_client(srv1.local_addr(), "q4_case1b", "141415", "AuthorB").await?;
            let mut wb = Workbook::empty();
            let mut rep = CollabReplica::new(welcome.assigned_peer_id);
            rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;

            let sv0 = rep.encode_state_vector();
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::InsertRows {
                    sheet: SheetId(0),
                    at_visual_idx: 0,
                    count: 3,
                },
                t0 + 20,
            )?;
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::InsertCols {
                    sheet: SheetId(0),
                    at_visual_idx: 0,
                    count: 1,
                },
                t0 + 21,
            )?;
            let (r0, r1, r2, c0) = {
                let sh = wb.sheet(SheetId(0)).ok_or("sh")?;
                (
                    sh.rows.id_at(0).ok_or("r0")?,
                    sh.rows.id_at(1).ok_or("r1")?,
                    sh.rows.id_at(2).ok_or("r2")?,
                    sh.cols.id_at(0).ok_or("c0")?,
                )
            };
            for (idx, (rid, label)) in [
                (r0, "Doanh thu Q1"),
                (r1, "Doanh thu Q2"),
                (r2, "Doanh thu Q4"),
            ]
            .into_iter()
            .enumerate()
            {
                rep.try_apply_local_mutation(
                    &mut wb,
                    LocalMutation::set_cell_value(SheetId(0), rid, c0, label),
                    t0 + 22 + idx as u64,
                )?;
            }
            send_rsws(
                &mut ws,
                &RswsFrame::OpDelta(OpDeltaFrame {
                    delta: rep.export_delta_since(&sv0)?,
                    origin_peer_id: None,
                    client_seq: Some(1),
                }),
            )
            .await?;
            let _ = recv_next_rsws(&mut ws).await?;

            // Wait for background `autosave_task` (`1s`) to write `case1b.xlsx` once!
            let room1 = srv1.room_manager().get_or_open_room("q4_case1b")?;
            for _ in 0..40 {
                if xlsx_path.exists() && !room1.info_snapshot().await.dirty_since_save {
                    break;
                }
                tokio::time::sleep(Duration::from_millis(50)).await;
            }
            assert!(
                xlsx_path.exists(),
                "periodic autosave_task must write case1b.xlsx"
            );

            // Emit one more edit AFTER autosave, then simulate abrupt crash before next autosave!
            let sv1 = rep.encode_state_vector();
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::set_cell_value(SheetId(0), r1, c0, "Doanh thu Q2 (đã kiểm toán)"),
                t0 + 90,
            )?;
            send_rsws(
                &mut ws,
                &RswsFrame::OpDelta(OpDeltaFrame {
                    delta: rep.export_delta_since(&sv1)?,
                    origin_peer_id: None,
                    client_seq: Some(2),
                }),
            )
            .await?;
            let _ = recv_next_rsws(&mut ws).await?;
            let _ = ws.close(None).await;
            drop(srv1);
            tokio::time::sleep(Duration::from_millis(60)).await;
        }

        let expected_rows_1b = rspreadsheet_server::DEFAULT_NEW_ROOM_ROWS + 3;
        // Restart after autosave + trailing delta crash, then clean shutdown, then second restart!
        {
            let srv2 = CollabServer::start(make_cfg(0)).await?;
            let wb2 = srv2
                .room_manager()
                .get_or_open_room("q4_case1b")?
                .snapshot_workbook()
                .await;
            assert_eq!(
                wb2.sheet(SheetId(0)).map(|s| s.rows.len()),
                Some(expected_rows_1b),
                "rows must NOT duplicate after autosave + trailing delta recovery"
            );
            assert_eq!(cell_text(&wb2, SheetId(0), 0, 0), Some("Doanh thu Q1"));
            assert_eq!(
                cell_text(&wb2, SheetId(0), 1, 0),
                Some("Doanh thu Q2 (đã kiểm toán)")
            );
            assert_eq!(cell_text(&wb2, SheetId(0), 2, 0), Some("Doanh thu Q4"));
            srv2.shutdown().await?;
        }

        let srv3 = CollabServer::start(make_cfg(0)).await?;
        let wb3 = srv3
            .room_manager()
            .get_or_open_room("q4_case1b")?
            .snapshot_workbook()
            .await;
        assert_eq!(
            wb3.sheet(SheetId(0)).map(|s| s.rows.len()),
            Some(expected_rows_1b)
        );
        assert_eq!(cell_text(&wb3, SheetId(0), 0, 0), Some("Doanh thu Q1"));
        assert_eq!(
            cell_text(&wb3, SheetId(0), 1, 0),
            Some("Doanh thu Q2 (đã kiểm toán)")
        );
        assert_eq!(cell_text(&wb3, SheetId(0), 2, 0), Some("Doanh thu Q4"));
        srv3.shutdown().await?;
    }

    Ok(())
}

// ============================================================================
// #15 (Audit #150 Case 2): `DeleteRows` Middle Row + Clean `shutdown()`
//     + Restart MUST NEVER Delete Surviving Neighbor Rows
// ============================================================================

#[tokio::test]
async fn test_reg_15_delete_middle_row_clean_shutdown_restart_preserves_surviving_rows()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg15-delete-row-survive")?;
    let data_dir = tmp.path().join("wal");
    let xlsx_path = tmp.path().join("rows_delete.xlsx");

    // Seed 3-row workbook `["Row A", "Row B (deleted)", "Row C (MUST SURVIVE!)"]`.
    {
        let mut seed_wb = Workbook::new();
        let s_a = seed_wb.strings.intern("Row A");
        let s_b = seed_wb.strings.intern("Row B (deleted)");
        let s_c = seed_wb.strings.intern("Row C (MUST SURVIVE!)");
        let sh = seed_wb.sheet_mut(SheetId(0)).ok_or("missing sheet")?;
        let rows = sh.rows.insert_at(0, 3, 0);
        let cols = sh.cols.insert_at(0, 1, 0);
        sh.set_cell(rows[0], cols[0], CellValue::Text(s_a), None, StyleId::DEFAULT);
        sh.set_cell(rows[1], cols[0], CellValue::Text(s_b), None, StyleId::DEFAULT);
        sh.set_cell(rows[2], cols[0], CellValue::Text(s_c), None, StyleId::DEFAULT);
        fs::write(
            &xlsx_path,
            write_xlsx_bytes(&seed_wb, &MapFormulaSource::new())?,
        )?;
    }

    let make_cfg = || ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("151515".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            fixed_room: Some(FixedRoomConfig {
                room_id: "rows_delete".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let t0 = unix_now_ms();

    // Run #1: Delete middle row `Row B (deleted)` (`visual row 1`), then clean `shutdown()`.
    {
        let srv1 = CollabServer::start(make_cfg()).await?;
        let (mut ws, welcome) =
            handshake_client(srv1.local_addr(), "rows_delete", "151515", "Editor").await?;
        let mut wb = Workbook::empty();
        let mut rep = CollabReplica::new(welcome.assigned_peer_id);
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;

        let mid_row = wb
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(1))
            .ok_or("mid_row")?;
        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::DeleteRows {
                sheet: SheetId(0),
                rows: vec![mid_row],
            },
            t0 + 10,
        )?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: rep.export_delta_since(&sv0)?,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;
        let _ = ws.close(None).await;

        let saved = srv1.shutdown().await?;
        assert_eq!(saved.len(), 1);
    }

    // Verify `.xlsx` written on shutdown has 2 rows `["Row A", "Row C (MUST SURVIVE!)"]`.
    {
        let (disk_wb, _) = read_xlsx_bytes(&fs::read(&xlsx_path)?, &LoadOptions::default())?;
        assert_eq!(disk_wb.sheet(SheetId(0)).map(|s| s.rows.len()), Some(2));
        assert_eq!(cell_text(&disk_wb, SheetId(0), 0, 0), Some("Row A"));
        assert_eq!(
            cell_text(&disk_wb, SheetId(0), 1, 0),
            Some("Row C (MUST SURVIVE!)")
        );
    }

    // Run #2 (Restart): `"Row C (MUST SURVIVE!)"` MUST survive intact (never wiped by replaying
    // `SetRowAlive { row: RowId(0, 2), alive: false }` onto a re-numbered workbook!).
    let srv2 = CollabServer::start(make_cfg()).await?;
    let room2 = srv2.room_manager().get_or_open_room("rows_delete")?;
    let wb2 = room2.snapshot_workbook().await;
    assert_eq!(
        wb2.sheet(SheetId(0)).map(|s| s.rows.len()),
        Some(2),
        "Row C MUST SURVIVE after restart (expected 2 rows, not 1)"
    );
    assert_eq!(cell_text(&wb2, SheetId(0), 0, 0), Some("Row A"));
    assert_eq!(
        cell_text(&wb2, SheetId(0), 1, 0),
        Some("Row C (MUST SURVIVE!)")
    );

    // Also verify HTTP `.xlsx` export and fresh RSWS client handshake after restart!
    let (exp_status, exp_bytes) = raw_http_get(
        srv2.local_addr(),
        "/api/rooms/rows_delete/export.xlsx",
        &[("X-Room-Pin", "151515")],
    )
    .await?;
    assert_eq!(exp_status, 200);
    let (exp_wb, _) = read_xlsx_bytes(&exp_bytes, &LoadOptions::default())?;
    assert_eq!(exp_wb.sheet(SheetId(0)).map(|s| s.rows.len()), Some(2));
    assert_eq!(cell_text(&exp_wb, SheetId(0), 0, 0), Some("Row A"));
    assert_eq!(
        cell_text(&exp_wb, SheetId(0), 1, 0),
        Some("Row C (MUST SURVIVE!)")
    );

    let (mut ws2, welcome2) =
        handshake_client(srv2.local_addr(), "rows_delete", "151515", "Auditor").await?;
    let mut wb_c2 = Workbook::empty();
    let mut rep_c2 = CollabReplica::new(welcome2.assigned_peer_id);
    rep_c2.import_remote_delta(&mut wb_c2, &welcome2.missing_delta, t0 + 100)?;
    assert_eq!(wb_c2.sheet(SheetId(0)).map(|s| s.rows.len()), Some(2));
    assert_eq!(
        cell_text(&wb_c2, SheetId(0), 1, 0),
        Some("Row C (MUST SURVIVE!)")
    );
    let _ = ws2.close(None).await;
    srv2.shutdown().await?;

    Ok(())
}

// ============================================================================
// #16 & #17 (Audit #150 Cases 3a & 3b): Baseline Formulas Survive
//           `InsertRows`, `DeleteRows`, LRU Eviction, `compact_wal` & Restart
//           Without Loss, Row-Swapping, or Zombie Resurrection
// ============================================================================

#[tokio::test]
async fn test_reg_16_single_baseline_formula_survives_insert_delete_lru_eviction_and_restart()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg16-formula-3a")?;
    let data_dir = tmp.path().join("data");
    fs::create_dir_all(&data_dir)?;
    let room_xlsx = data_dir.join("room_f1.xlsx");

    // Seed `room_f1.xlsx` with 3 rows:
    // - A1 = 100, A2 = 250
    // - A3 = `=SUM(A1:A2)` (cached 350.0)
    // - B3 = `=AVERAGE(A1:A2)` (uncached `CellValue::Empty` formula edge case!)
    {
        let mut seed_wb = Workbook::new();
        let (r2, c0, c1) = {
            let sh = seed_wb.sheet_mut(SheetId(0)).ok_or("sheet")?;
            let rows = sh.rows.insert_at(0, 3, 0);
            let cols = sh.cols.insert_at(0, 2, 0);
            sh.set_cell(
                rows[0],
                cols[0],
                CellValue::Number(100.0),
                None,
                StyleId::DEFAULT,
            );
            sh.set_cell(
                rows[1],
                cols[0],
                CellValue::Number(250.0),
                None,
                StyleId::DEFAULT,
            );
            sh.set_cell(
                rows[2],
                cols[0],
                CellValue::Number(350.0),
                Some(FormulaId(1)),
                StyleId::DEFAULT,
            );
            sh.set_cell(
                rows[2],
                cols[1],
                CellValue::Empty,
                Some(FormulaId(2)),
                StyleId::DEFAULT,
            );
            (rows[2], cols[0], cols[1])
        };
        let mut fsrc = MapFormulaSource::new();
        fsrc.insert_coord(
            CellCoord::new(SheetId(0), r2, c0),
            FormulaExport {
                xml_formula: "SUM(A1:A2)".to_string(),
                is_dynamic_array: false,
                spill_ref: None,
            },
        );
        fsrc.insert_coord(
            CellCoord::new(SheetId(0), r2, c1),
            FormulaExport {
                xml_formula: "AVERAGE(A1:A2)".to_string(),
                is_dynamic_array: false,
                spill_ref: None,
            },
        );
        fs::write(&room_xlsx, write_xlsx_bytes(&seed_wb, &fsrc)?)?;
    }

    let make_cfg = || ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("161616".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            auto_create_rooms: true,
            max_rooms: 1, // Force immediate LRU eviction when a second room opens!
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let t0 = unix_now_ms();
    let srv = CollabServer::start(make_cfg()).await?;
    let addr = srv.local_addr();

    // 1. Open `room_f1`, run `InsertRows(at: 0, count: 1)` shifting formulas to visual row 3, disconnect.
    {
        let (mut ws, welcome) = handshake_client(addr, "room_f1", "161616", "Editor1").await?;
        let mut wb = Workbook::empty();
        let mut rep = CollabReplica::new(welcome.assigned_peer_id);
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;

        // Confirm joining peer ALSO receives baseline formulas via CRDT `missing_delta`!
        let sh0 = wb.sheet(SheetId(0)).ok_or("sh0")?;
        let init_r2 = sh0.rows.id_at(2).ok_or("init_r2")?;
        let init_c0 = sh0.cols.id_at(0).ok_or("init_c0")?;
        let init_c1 = sh0.cols.id_at(1).ok_or("init_c1")?;
        let f_c0 = rep
            .cell_formula(CellCoord::new(SheetId(0), init_r2, init_c0))
            .unwrap_or("");
        let f_c1 = rep
            .cell_formula(CellCoord::new(SheetId(0), init_r2, init_c1))
            .unwrap_or("");
        assert!(
            f_c0.starts_with("\x1fRSF1:") && f_c0.contains("SUM"),
            "expected StableId-anchored \\x1fRSF1: SUM formula, got {f_c0:?}"
        );
        assert!(
            f_c1.starts_with("\x1fRSF1:") && f_c1.contains("AVERAGE"),
            "expected StableId-anchored \\x1fRSF1: AVERAGE formula, got {f_c1:?}"
        );

        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::InsertRows {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 10,
        )?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: rep.export_delta_since(&sv0)?,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;
        let _ = ws.close(None).await;
        tokio::time::sleep(Duration::from_millis(40)).await;
    }

    // 2. Trigger LRU Eviction of `room_f1` by opening `evictor_room` (`max_rooms = 1`).
    {
        let (mut ws_ev, _) = handshake_client(addr, "evictor_room", "161616", "Evictor").await?;
        let _ = ws_ev.close(None).await;
        tokio::time::sleep(Duration::from_millis(40)).await;
    }

    // 3. Reload `room_f1` via HTTP `GET /api/rooms/room_f1/export.xlsx` -> BOTH baseline formulas
    //    MUST sit on visual row 3 (never lost due to `RowId(0, 4)` mismatch!).
    {
        let (status, exp_bytes) = raw_http_get(
            addr,
            "/api/rooms/room_f1/export.xlsx",
            &[("X-Room-Pin", "161616")],
        )
        .await?;
        assert_eq!(status, 200);
        let (exp_wb, exp_formulas) = read_xlsx_bytes(&exp_bytes, &LoadOptions::default())?;
        let sh = exp_wb.sheet(SheetId(0)).ok_or("exp_sh")?;
        assert_eq!(sh.rows.len(), 4);
        let row3 = sh.rows.id_at(3).ok_or("row3")?;
        let col0 = sh.cols.id_at(0).ok_or("col0")?;
        let col1 = sh.cols.id_at(1).ok_or("col1")?;
        assert_eq!(
            exp_formulas.len(),
            2,
            "100% of baseline formulas must survive InsertRows + LRU eviction + reload: {exp_formulas:?}"
        );
        assert!(
            exp_formulas
                .iter()
                .any(|df| df.coord == CellCoord::new(SheetId(0), row3, col0)
                    && df.formula == "SUM(A2:A3)"),
            "expected shifted SUM(A2:A3) at visual row 3 col 0, got {exp_formulas:?}"
        );
        assert!(
            exp_formulas
                .iter()
                .any(|df| df.coord == CellCoord::new(SheetId(0), row3, col1)
                    && df.formula == "AVERAGE(A2:A3)"),
            "expected shifted AVERAGE(A2:A3) at visual row 3 col 1, got {exp_formulas:?}"
        );
    }

    // 4. Now delete the inserted top row (shifting formulas back to visual row 2), run `compact_wal`,
    //    `shutdown()`, and restart server -> verify formulas sit cleanly at visual row 2!
    {
        let (mut ws, welcome) = handshake_client(addr, "room_f1", "161616", "Editor2").await?;
        let mut wb = Workbook::empty();
        let mut rep = CollabReplica::new(welcome.assigned_peer_id);
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0 + 100)?;
        let top_inserted_row = wb
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("top_row")?;
        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::DeleteRows {
                sheet: SheetId(0),
                rows: vec![top_inserted_row],
            },
            t0 + 110,
        )?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: rep.export_delta_since(&sv0)?,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;
        let _ = ws.close(None).await;

        let room = srv.room_manager().get_or_open_room("room_f1")?;
        room.compact_wal(t0 + 120).await?;
        srv.shutdown().await?;
    }

    let srv2 = CollabServer::start(make_cfg()).await?;
    let (status2, exp_bytes2) = raw_http_get(
        srv2.local_addr(),
        "/api/rooms/room_f1/export.xlsx",
        &[("X-Room-Pin", "161616")],
    )
    .await?;
    assert_eq!(status2, 200);
    let (wb2, formulas2) = read_xlsx_bytes(&exp_bytes2, &LoadOptions::default())?;
    let sh2 = wb2.sheet(SheetId(0)).ok_or("sh2")?;
    assert_eq!(sh2.rows.len(), 3);
    let r2 = sh2.rows.id_at(2).ok_or("r2")?;
    let c0 = sh2.cols.id_at(0).ok_or("c0")?;
    let c1 = sh2.cols.id_at(1).ok_or("c1")?;
    assert_eq!(formulas2.len(), 2);
    assert!(
        formulas2
            .iter()
            .any(|df| df.coord == CellCoord::new(SheetId(0), r2, c0) && df.formula == "SUM(A1:A2)")
    );
    assert!(
        formulas2
            .iter()
            .any(|df| df.coord == CellCoord::new(SheetId(0), r2, c1)
                && df.formula == "AVERAGE(A1:A2)")
    );
    srv2.shutdown().await?;

    Ok(())
}

#[tokio::test]
async fn test_reg_17_multiple_baseline_formulas_never_swap_or_resurrect_across_eviction_and_restart()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg17-formula-3b")?;
    let data_dir = tmp.path().join("data");
    fs::create_dir_all(&data_dir)?;
    let room_xlsx = data_dir.join("room_f2.xlsx");

    // Exact reproduction of #150 Case 3b + zombie-formula checks:
    // - Row 0: A1 = 10.0, B1 = `=A1+5` (will be overwritten with plain number 42.0),
    //          C1 = `=A1*9` (will be cleared to Empty)
    // - Row 1: A2 = `=A1*2` (cached 20.0 — MUST stay on this row, NEVER jump down!)
    // - Row 2: A3 = `=SUM(A1:A2)` (cached 30.0 — MUST stay on total row, NEVER be overwritten by `=A1*2`!)
    {
        let mut seed_wb = Workbook::new();
        let (r0, r1, r2, c0, c1, c2) = {
            let sh = seed_wb.sheet_mut(SheetId(0)).ok_or("sheet")?;
            let rows = sh.rows.insert_at(0, 3, 0);
            let cols = sh.cols.insert_at(0, 3, 0);
            sh.set_cell(
                rows[0],
                cols[0],
                CellValue::Number(10.0),
                None,
                StyleId::DEFAULT,
            );
            sh.set_cell(
                rows[0],
                cols[1],
                CellValue::Number(15.0),
                Some(FormulaId(1)),
                StyleId::DEFAULT,
            );
            sh.set_cell(
                rows[0],
                cols[2],
                CellValue::Number(90.0),
                Some(FormulaId(2)),
                StyleId::DEFAULT,
            );
            sh.set_cell(
                rows[1],
                cols[0],
                CellValue::Number(20.0),
                Some(FormulaId(3)),
                StyleId::DEFAULT,
            );
            sh.set_cell(
                rows[2],
                cols[0],
                CellValue::Number(30.0),
                Some(FormulaId(4)),
                StyleId::DEFAULT,
            );
            (rows[0], rows[1], rows[2], cols[0], cols[1], cols[2])
        };
        let mut fsrc = MapFormulaSource::new();
        for (coord, expr) in [
            (CellCoord::new(SheetId(0), r0, c1), "A1+5"),
            (CellCoord::new(SheetId(0), r0, c2), "A1*9"),
            (CellCoord::new(SheetId(0), r1, c0), "A1*2"),
            (CellCoord::new(SheetId(0), r2, c0), "SUM(A1:A2)"),
        ] {
            fsrc.insert_coord(
                coord,
                FormulaExport {
                    xml_formula: expr.to_string(),
                    is_dynamic_array: false,
                    spill_ref: None,
                },
            );
        }
        fs::write(&room_xlsx, write_xlsx_bytes(&seed_wb, &fsrc)?)?;
    }

    let make_cfg = || ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("171717".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            auto_create_rooms: true,
            max_rooms: 1,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let t0 = unix_now_ms();
    let srv = CollabServer::start(make_cfg()).await?;
    let addr = srv.local_addr();

    // 1. Overwrite B1 with 42.0, clear C1 to Empty, `InsertRows(at: 0, count: 1)`, and write a
    //    new CRDT formula `=1+1` on the newly inserted top row `(visual row 0, col 1)`.
    {
        let (mut ws, welcome) = handshake_client(addr, "room_f2", "171717", "Editor").await?;
        let mut wb = Workbook::empty();
        let mut rep = CollabReplica::new(welcome.assigned_peer_id);
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;

        let (orig_r0, c1, c2) = {
            let sh = wb.sheet(SheetId(0)).ok_or("sh")?;
            (
                sh.rows.id_at(0).ok_or("r0")?,
                sh.cols.id_at(1).ok_or("c1")?,
                sh.cols.id_at(2).ok_or("c2")?,
            )
        };

        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), orig_r0, c1, 42.0),
            t0 + 10,
        )?;
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), orig_r0, c2, CrdtValue::Empty),
            t0 + 11,
        )?;
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::InsertRows {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 12,
        )?;
        let inserted_top = wb
            .sheet(SheetId(0))
            .and_then(|s| s.rows.id_at(0))
            .ok_or("inserted_top")?;
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_formula(
                SheetId(0),
                inserted_top,
                c1,
                "=1+1",
                CrdtValue::number(2.0),
            ),
            t0 + 13,
        )?;

        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: rep.export_delta_since(&sv0)?,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;
        let _ = ws.close(None).await;
        tokio::time::sleep(Duration::from_millis(40)).await;
    }

    // 2. Evict `room_f2` via LRU (`max_rooms = 1`).
    {
        let (mut ws_ev, _) = handshake_client(addr, "room_evictor2", "171717", "Evictor2").await?;
        let _ = ws_ev.close(None).await;
        tokio::time::sleep(Duration::from_millis(40)).await;
    }

    let verify_exported_xlsx = |bytes: &[u8]| -> Result<(), Box<dyn std::error::Error>> {
        let (wb, formulas) = read_xlsx_bytes(bytes, &LoadOptions::default())?;
        let sh = wb.sheet(SheetId(0)).ok_or("sheet")?;
        assert_eq!(sh.rows.len(), 4);
        let vr0 = sh.rows.id_at(0).ok_or("vr0")?;
        let vr1 = sh.rows.id_at(1).ok_or("vr1")?;
        let vr2 = sh.rows.id_at(2).ok_or("vr2")?;
        let vr3 = sh.rows.id_at(3).ok_or("vr3")?;
        let vc0 = sh.cols.id_at(0).ok_or("vc0")?;
        let vc1 = sh.cols.id_at(1).ok_or("vc1")?;
        assert_eq!(cell_number(&wb, SheetId(0), 1, 1), Some(42.0));
        if let Some(vc2) = sh.cols.id_at(2) {
            assert!(sh.get_cell(vr1, vc2).value.is_empty());
        }

        // Exactly 3 formulas must exist:
        // - `(vr0, vc1)` -> `"1+1"` (new CRDT formula on inserted top row)
        // - `(vr2, vc0)` -> `"A2*2"` (shifted baseline formula #1 after InsertRows at 0)
        // - `(vr3, vc0)` -> `"SUM(A2:A3)"` (shifted baseline formula #2 — NEVER swapped to `"A2*2"`!)
        assert_eq!(
            formulas.len(),
            3,
            "expected exact 3 live formulas (0 lost, 0 zombies), got {formulas:?}"
        );
        assert!(
            formulas
                .iter()
                .any(|df| df.coord == CellCoord::new(SheetId(0), vr0, vc1) && df.formula == "1+1"),
            "missing new CRDT formula 1+1 on (vr0, vc1): {formulas:?}"
        );
        assert!(
            formulas
                .iter()
                .any(|df| df.coord == CellCoord::new(SheetId(0), vr2, vc0) && df.formula == "A2*2"),
            "shifted baseline formula A2*2 missing from (vr2, vc0): {formulas:?}"
        );
        assert!(
            formulas.iter().any(
                |df| df.coord == CellCoord::new(SheetId(0), vr3, vc0)
                    && df.formula == "SUM(A2:A3)"
            ),
            "CRITICAL #150 Case 3b: total row (vr3, vc0) lost shifted SUM(A2:A3) or was swapped: {formulas:?}"
        );
        assert!(
            !formulas
                .iter()
                .any(|df| df.formula == "A1+5" || df.formula == "A1*9"),
            "overwritten/cleared baseline formula resurrected as zombie: {formulas:?}"
        );
        Ok(())
    };

    // 3. Reload `room_f2` after LRU eviction and verify exported `.xlsx`.
    {
        let (st, bytes) = raw_http_get(
            addr,
            "/api/rooms/room_f2/export.xlsx",
            &[("X-Room-Pin", "171717")],
        )
        .await?;
        assert_eq!(st, 200);
        verify_exported_xlsx(&bytes)?;
    }

    // 4. Compact WAL explicitly, shut down cleanly, restart server, and verify AGAIN!
    let room = srv.room_manager().get_or_open_room("room_f2")?;
    room.compact_wal(t0 + 200).await?;
    srv.shutdown().await?;

    verify_exported_xlsx(&fs::read(&room_xlsx)?)?;

    let srv2 = CollabServer::start(make_cfg()).await?;
    let (st2, bytes2) = raw_http_get(
        srv2.local_addr(),
        "/api/rooms/room_f2/export.xlsx",
        &[("X-Room-Pin", "171717")],
    )
    .await?;
    assert_eq!(st2, 200);
    verify_exported_xlsx(&bytes2)?;
    srv2.shutdown().await?;

    Ok(())
}

// ============================================================================
// #18 (Audit #150 Case 4): WAL Compaction Quota Failure in
//     `try_evict_idle_room_for_slot` Refuses Eviction Cleanly Without Corrupting Room
// ============================================================================

#[tokio::test]
async fn test_reg_18_eviction_refuses_cleanly_on_wal_compaction_quota_failure_without_corrupting_room()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg18-evict-quota")?;
    let data_dir = tmp.path().join("data");
    fs::create_dir_all(&data_dir)?;
    let victim_xlsx = data_dir.join("victim_room.xlsx");

    // Seed `victim_room.xlsx` with 25 populated rows so a full `CompactedSnapshot` (`RSSN v1`)
    // requires > 700 bytes, whereas a single `RsopDelta` (`InsertRows(1)` + text) takes < 120 bytes!
    {
        let mut seed_wb = Workbook::new();
        let labels: Vec<_> = (0..25)
            .map(|i| seed_wb.strings.intern(&format!("Bút toán gốc số {i:02}")))
            .collect();
        let sh = seed_wb.sheet_mut(SheetId(0)).ok_or("sheet")?;
        let rows = sh.rows.insert_at(0, 25, 0);
        let cols = sh.cols.insert_at(0, 1, 0);
        for (i, &sid) in labels.iter().enumerate() {
            sh.set_cell(rows[i], cols[0], CellValue::Text(sid), None, StyleId::DEFAULT);
        }
        fs::write(
            &victim_xlsx,
            write_xlsx_bytes(&seed_wb, &MapFormulaSource::new())?,
        )?;
    }
    let original_seed_xlsx_bytes = fs::read(&victim_xlsx)?;

    // Configure `max_rooms = 1` and `max_wal_file_bytes = 320`:
    // - Enough for 20-byte WAL header + small `RsopDelta` (`InsertRows(1)` + short text < 150 B).
    // - Too small for `rewrite_compacted_in_dir` (`CompactedSnapshot` of 26 rows > 700 B > 320 B)!
    let tight_cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("181818".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            auto_create_rooms: true,
            max_rooms: 1,
            storage_limits: StorageLimits {
                max_wal_file_bytes: 320,
                ..StorageLimits::default()
            },
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let t0 = unix_now_ms();
    {
        let srv = CollabServer::start(tight_cfg).await?;
        let addr = srv.local_addr();

        // 0. First verify a CLEAN read-only view of the 25-row room (`0` edits) CAN be evicted
        //    cleanly even under `max_wal_file_bytes = 320` without unnecessary WAL compaction!
        {
            let (mut ws_ro, _) = handshake_client(addr, "victim_room", "181818", "Viewer").await?;
            let _ = ws_ro.close(None).await;
            tokio::time::sleep(Duration::from_millis(40)).await;

            let (mut ws_other, _) =
                handshake_client(addr, "clean_other_room", "181818", "Other").await?;
            let _ = ws_other.close(None).await;
            tokio::time::sleep(Duration::from_millis(40)).await;
        }

        // 1. Connect to `victim_room`, insert 1 row at top (`26` rows total), write `"Dòng mới 26"`,
        //    receive durable `ACK_CHECKPOINT`, then disconnect so `victim_room` becomes idle (`0` peers).
        {
            let (mut ws, welcome) =
                handshake_client(addr, "victim_room", "181818", "Accountant").await?;
            let mut wb = Workbook::empty();
            let mut rep = CollabReplica::new(welcome.assigned_peer_id);
            rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;
            assert_eq!(wb.sheet(SheetId(0)).map(|s| s.rows.len()), Some(25));

            let sv0 = rep.encode_state_vector();
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::InsertRows {
                    sheet: SheetId(0),
                    at_visual_idx: 0,
                    count: 1,
                },
                t0 + 10,
            )?;
            let r0 = wb
                .sheet(SheetId(0))
                .and_then(|s| s.rows.id_at(0))
                .ok_or("r0")?;
            let c0 = wb
                .sheet(SheetId(0))
                .and_then(|s| s.cols.id_at(0))
                .ok_or("c0")?;
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::set_cell_value(SheetId(0), r0, c0, "Dòng mới 26"),
                t0 + 11,
            )?;

            send_rsws(
                &mut ws,
                &RswsFrame::OpDelta(OpDeltaFrame {
                    delta: rep.export_delta_since(&sv0)?,
                    origin_peer_id: None,
                    client_seq: Some(1),
                }),
            )
            .await?;
            match recv_next_rsws(&mut ws).await? {
                RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
                other => return Err(format!("expected ACK_CHECKPOINT, got {other:?}").into()),
            }
            let _ = ws.close(None).await;
            tokio::time::sleep(Duration::from_millis(40)).await;
        }

        // 2. Attempt to open `intruder_room` (`max_rooms = 1`), triggering `try_evict_idle_room_for_slot`!
        //    Because `compact_room_state_locked` fails `max_wal_file_bytes = 320`, eviction MUST be
        //    refused (`SERVER_BUSY = 3002`), `victim_room.xlsx` MUST NOT be overwritten, and
        //    `victim_room` MUST remain healthy in RAM with all 26 rows!
        {
            let mut ws_int = connect_ws(addr, "/ws/intruder_room").await?;
            send_rsws(
                &mut ws_int,
                &RswsFrame::ClientHello(ClientHelloFrame {
                    protocol_version: RSWS_PROTOCOL_VERSION,
                    room_id: "intruder_room".to_string(),
                    auth_token_or_pin: "181818".to_string(),
                    state_vector: Vec::new(),
                    display_name: Some("Intruder".to_string()),
                }),
            )
            .await?;
            match recv_next_rsws(&mut ws_int).await? {
                RswsFrame::Error(err) => {
                    assert_eq!(err.error_code, rsws_error_code::SERVER_BUSY);
                }
                other => {
                    return Err(format!(
                        "CRITICAL #150 Case 4: eviction succeeded despite WAL compact quota failure: {other:?}"
                    )
                    .into());
                }
            }
        }

        assert_eq!(
            fs::read(&victim_xlsx)?,
            original_seed_xlsx_bytes,
            "victim_room.xlsx MUST NOT be overwritten when WAL compaction fails during eviction"
        );

        let victim_handle = srv.room_manager().get_or_open_room("victim_room")?;
        let wb_live = victim_handle.snapshot_workbook().await;
        assert_eq!(wb_live.sheet(SheetId(0)).map(|s| s.rows.len()), Some(26));
        assert_eq!(cell_text(&wb_live, SheetId(0), 0, 0), Some("Dòng mới 26"));
        assert_eq!(
            cell_text(&wb_live, SheetId(0), 1, 0),
            Some("Bút toán gốc số 00")
        );

        // Simulate abrupt crash (`drop(srv)`) while quota is still tight, then raise quota & recover!
        drop(srv);
        tokio::time::sleep(Duration::from_millis(60)).await;
    }

    // 3. Restart server with normal `StorageLimits::default()` -> `victim_room` recovers from
    //    un-overwritten 25-row `victim_room.xlsx` + 1 `RsopDelta` in `.rswal` -> exact 26 rows
    //    (ZERO row duplication to 27 rows!) and saves cleanly on shutdown!
    let recovered_srv = CollabServer::start(ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("181818".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            auto_create_rooms: true,
            max_rooms: 2,
            storage_limits: StorageLimits::default(),
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    })
    .await?;

    let room_rec = recovered_srv.room_manager().open_existing_room("victim_room").await?;
    let wb_rec = room_rec.snapshot_workbook().await;
    assert_eq!(
        wb_rec.sheet(SheetId(0)).map(|s| s.rows.len()),
        Some(26),
        "recovered victim_room must have exact 26 rows (never 27)"
    );
    assert_eq!(cell_text(&wb_rec, SheetId(0), 0, 0), Some("Dòng mới 26"));
    assert_eq!(
        cell_text(&wb_rec, SheetId(0), 1, 0),
        Some("Bút toán gốc số 00")
    );
    assert_eq!(
        cell_text(&wb_rec, SheetId(0), 25, 0),
        Some("Bút toán gốc số 24")
    );

    let saved = recovered_srv.shutdown().await?;
    assert_eq!(saved.len(), 1);
    let (final_disk_wb, _) = read_xlsx_bytes(&fs::read(&victim_xlsx)?, &LoadOptions::default())?;
    assert_eq!(
        final_disk_wb.sheet(SheetId(0)).map(|s| s.rows.len()),
        Some(26)
    );

    Ok(())
}

// ============================================================================
// #19 (Audit #161): `xf[0]` (`Normal`) Style Preservation + Excel 365
//     Dynamic Array (`XLDAPR` / `cm="1"` / `<f t="array">`) Preservation Across
//     PRE-EVICT, POST-EVICT, `compact_wal`, `shutdown()` + Restart, and
//     Case 5 (`autosave` + trailing op + Crash -> Restart)
// ============================================================================

fn extract_first_xml_element<'a>(xml: &'a str, tag: &str) -> Option<&'a str> {
    let open_pat = format!("<{tag}");
    let start = xml.find(&open_pat)?;
    let rest = &xml[start..];
    let gt = rest.find('>')?;
    if rest.as_bytes().get(gt.saturating_sub(1)) == Some(&b'/') {
        return Some(&rest[..=gt]);
    }
    let close_pat = format!("</{tag}>");
    let end = rest.find(&close_pat)? + close_pat.len();
    Some(&rest[..end])
}

fn extract_cell_xml_element<'a>(sheet_xml: &'a str, cell_ref: &str) -> Option<&'a str> {
    let needle = format!("<c r=\"{cell_ref}\"");
    let start = sheet_xml.find(&needle)?;
    let rest = &sheet_xml[start..];
    let gt = rest.find('>')?;
    if rest.as_bytes().get(gt.saturating_sub(1)) == Some(&b'/') {
        return Some(&rest[..=gt]);
    }
    let end = rest.find("</c>")? + "</c>".len();
    Some(&rest[..end])
}

fn assert_xlsx_xf0_and_dynamic_arrays(
    stage: &str,
    xlsx_bytes: &[u8],
    header_visual_row: u32,
    expected_da_cells: &[(&str, &str)],
    expected_non_da_formula_cells: &[(&str, &str)],
    expected_plain_cells: &[&str],
) -> Result<(), Box<dyn std::error::Error>> {
    let archive = OpcArchive::read(xlsx_bytes)?;

    // 1. ZERO internal server/roundtrip sidecars may EVER leak into the exported `.xlsx` ZIP!
    for entry_name in archive.entries().keys() {
        assert!(
            !entry_name.starts_with("__rspreadsheet_internal__/"),
            "[{stage}] internal sidecar leaked into exported .xlsx ZIP: {entry_name}"
        );
    }

    // 2. Inspect `xl/styles.xml`: `fonts[0]` & `cellXfs[0]` MUST stay clean `"Times New Roman"` 11pt
    //    (NEVER swapped with header `A1`'s Bold 14pt `#1F4E79` yellow `#FFF2CC` Thin-border style!).
    let styles_xml = std::str::from_utf8(
        archive
            .get("xl/styles.xml")
            .ok_or("missing xl/styles.xml")?,
    )?;
    let fonts_block_start = styles_xml.find("<fonts").ok_or("missing <fonts>")?;
    let fonts_block = &styles_xml[fonts_block_start..];
    let first_font = extract_first_xml_element(fonts_block, "font")
        .ok_or("missing first <font> in xl/styles.xml")?;
    assert!(
        first_font.contains("Times New Roman"),
        "[{stage}] fonts[0] lost default Times New Roman font: {first_font}"
    );
    assert!(
        first_font.contains("sz val=\"11\""),
        "[{stage}] fonts[0] lost default 11pt size: {first_font}"
    );
    assert!(
        !first_font.contains("<b/>")
            && !first_font.contains("<b ")
            && !first_font.contains("1F4E79")
            && !first_font.contains("sz val=\"14\""),
        "[{stage}] CRITICAL #161 regression: header style leaked into fonts[0]: {first_font}"
    );

    let cell_xfs_start = styles_xml.find("<cellXfs").ok_or("missing <cellXfs>")?;
    let cell_xfs_block = &styles_xml[cell_xfs_start..];
    let first_xf = extract_first_xml_element(cell_xfs_block, "xf")
        .ok_or("missing first <xf> in <cellXfs>")?;
    assert!(
        first_xf.contains("fontId=\"0\"")
            && first_xf.contains("fillId=\"0\"")
            && first_xf.contains("borderId=\"0\""),
        "[{stage}] CRITICAL #161 regression: cellXfs[0] corrupted: {first_xf}"
    );
    assert!(
        !first_xf.contains("horizontal=\"center\""),
        "[{stage}] CRITICAL #161 regression: header center alignment leaked into cellXfs[0]: {first_xf}"
    );

    // 3. Inspect `xl/worksheets/sheet1.xml` & `xl/metadata.xml` for Dynamic Array `XLDAPR`/`cm="1"`/`t="array"`.
    let sheet_xml = std::str::from_utf8(
        archive
            .get("xl/worksheets/sheet1.xml")
            .ok_or("missing xl/worksheets/sheet1.xml")?,
    )?;

    if !expected_da_cells.is_empty() {
        let meta_bytes = archive
            .get("xl/metadata.xml")
            .ok_or_else(|| format!("[{stage}] missing xl/metadata.xml for dynamic arrays"))?;
        let meta_xml = std::str::from_utf8(meta_bytes)?;
        assert!(
            meta_xml.contains("XLDAPR"),
            "[{stage}] xl/metadata.xml missing XLDAPR record: {meta_xml}"
        );
    }

    for &(cell_ref, formula_substr) in expected_da_cells {
        let cell_xml = extract_cell_xml_element(sheet_xml, cell_ref)
            .ok_or_else(|| format!("[{stage}] missing DA cell <c r=\"{cell_ref}\"> in sheet1.xml"))?;
        assert!(
            cell_xml.contains("cm=\"1\""),
            "[{stage}] CRITICAL #161 regression: DA cell {cell_ref} lost cm=\"1\": {cell_xml}"
        );
        assert!(
            cell_xml.contains("<f t=\"array\""),
            "[{stage}] CRITICAL #161 regression: DA cell {cell_ref} lost <f t=\"array\">: {cell_xml}"
        );
        assert!(
            cell_xml.contains(formula_substr),
            "[{stage}] DA cell {cell_ref} missing formula {formula_substr}: {cell_xml}"
        );
    }

    for &(cell_ref, formula_substr) in expected_non_da_formula_cells {
        let cell_xml = extract_cell_xml_element(sheet_xml, cell_ref).ok_or_else(|| {
            format!("[{stage}] missing non-DA formula cell <c r=\"{cell_ref}\"> in sheet1.xml")
        })?;
        assert!(
            !cell_xml.contains("cm=\"1\"") && !cell_xml.contains("t=\"array\""),
            "[{stage}] non-DA cell {cell_ref} unexpectedly tagged as dynamic array: {cell_xml}"
        );
        assert!(
            cell_xml.contains(formula_substr),
            "[{stage}] non-DA cell {cell_ref} missing formula {formula_substr}: {cell_xml}"
        );
    }

    for &cell_ref in expected_plain_cells {
        let cell_xml = extract_cell_xml_element(sheet_xml, cell_ref)
            .ok_or_else(|| format!("[{stage}] missing plain cell <c r=\"{cell_ref}\"> in sheet1.xml"))?;
        assert!(
            !cell_xml.contains("<f") && !cell_xml.contains("cm=\"1\""),
            "[{stage}] overwritten plain cell {cell_ref} kept zombie formula or cm=\"1\": {cell_xml}"
        );
    }

    // 4. Parse back via `read_xlsx_bytes` and verify BOTH header style on `A{header_visual_row+1}`
    //    AND `DeferredFormula.is_dynamic_array` flags!
    let (wb, deferred) = read_xlsx_bytes(xlsx_bytes, &LoadOptions::default())?;
    let sh = wb.sheet(SheetId(0)).ok_or("missing sheet 0")?;
    let hdr_rid = sh.rows.id_at(header_visual_row).ok_or("header row")?;
    let col0 = sh.cols.id_at(0).ok_or("col 0")?;
    let hdr_style = wb.styles.get(sh.get_cell(hdr_rid, col0).style);
    assert!(
        hdr_style.bold,
        "[{stage}] header cell lost bold style: {hdr_style:?}"
    );
    assert!(
        (hdr_style.font_size_pt - 14.0).abs() < 0.01,
        "[{stage}] header cell lost 14pt font size: {hdr_style:?}"
    );
    assert_eq!(
        hdr_style.fg_argb,
        Some(0xFF1F_4E79),
        "[{stage}] header cell lost #1F4E79 text color"
    );
    assert_eq!(
        hdr_style.bg_argb,
        Some(0xFFFF_F2CC),
        "[{stage}] header cell lost #FFF2CC yellow fill"
    );
    assert_eq!(
        hdr_style.borders.top.style,
        BorderStyle::Thin,
        "[{stage}] header cell lost Thin top border"
    );
    assert_eq!(
        hdr_style.h_align,
        HorizontalAlign::Center,
        "[{stage}] header cell lost center horizontal alignment"
    );

    let da_count = deferred.iter().filter(|d| d.is_dynamic_array).count();
    assert_eq!(
        da_count,
        expected_da_cells.len(),
        "[{stage}] expected {} dynamic array formulas on re-read, got {}: {deferred:?}",
        expected_da_cells.len(),
        da_count
    );

    Ok(())
}

#[tokio::test]
async fn test_reg_19_xf0_normal_style_and_dynamic_array_metadata_survive_eviction_compact_restart_and_crash()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg19-xf0-dyn-array")?;
    let data_dir = tmp.path().join("data");
    fs::create_dir_all(&data_dir)?;
    let room_xlsx = data_dir.join("room_r3.xlsx");

    // Seed `room_r3.xlsx` with:
    // - Workbook default `xf[0]` = `"Times New Roman"` 11pt (no bold, no fill, no border)
    // - Header `A1`: Bold 14pt `#FF1F4E79`, yellow fill `#FFFFF2CC`, Thin 4-sided borders, Center
    // - `A2 = 40`, `A3 = 100`
    // - `B4` = `=SUM(A2:A3)` (non-DA)
    // - `C4` = `=_xlfn._xlws.FILTER(A2:A3,A2:A3>50)` (`is_dynamic_array = true` -> `cm="1"` + `<f t="array">` + `XLDAPR`)
    {
        let mut seed_wb = Workbook::new();
        let normal_tnr_sid = seed_wb.styles.intern(CellStyle {
            font_family: Some("Times New Roman".to_string()),
            font_size_pt: 11.0,
            ..CellStyle::default()
        });
        seed_wb.unknown_parts.raw_zip_entries.insert(
            "__rspreadsheet_internal__/roundtrip_meta.xml".to_string(),
            std::sync::Arc::from(format!("<roundtripMeta xf0StyleId=\"{}\"/>", normal_tnr_sid.0).into_bytes()),
        );

        let header_sid = seed_wb.styles.intern(CellStyle {
            font_family: Some("Times New Roman".to_string()),
            font_size_pt: 14.0,
            bold: true,
            fg_argb: Some(0xFF1F_4E79),
            bg_argb: Some(0xFFFF_F2CC),
            borders: CellBorders::all(BorderEdge::new(BorderStyle::Thin, Some(0xFF00_0000))),
            h_align: HorizontalAlign::Center,
            ..CellStyle::default()
        });
        let title_str = seed_wb.strings.intern("Báo cáo tài chính Q4");

        let (r3, c1, c2) = {
            let sh = seed_wb.sheet_mut(SheetId(0)).ok_or("sheet")?;
            let rows = sh.rows.insert_at(0, 4, 0);
            let cols = sh.cols.insert_at(0, 6, 0);
            sh.set_cell(rows[0], cols[0], CellValue::Text(title_str), None, header_sid);
            sh.set_cell(rows[1], cols[0], CellValue::Number(40.0), None, StyleId::DEFAULT);
            sh.set_cell(rows[2], cols[0], CellValue::Number(100.0), None, StyleId::DEFAULT);
            sh.set_cell(
                rows[3],
                cols[1],
                CellValue::Number(140.0),
                Some(FormulaId(1)),
                StyleId::DEFAULT,
            );
            sh.set_cell(
                rows[3],
                cols[2],
                CellValue::Number(100.0),
                Some(FormulaId(2)),
                StyleId::DEFAULT,
            );
            (rows[3], cols[1], cols[2])
        };

        let mut fsrc = MapFormulaSource::new();
        fsrc.insert_coord(
            CellCoord::new(SheetId(0), r3, c1),
            FormulaExport {
                xml_formula: "SUM(A2:A3)".to_string(),
                is_dynamic_array: false,
                spill_ref: None,
            },
        );
        fsrc.insert_coord(
            CellCoord::new(SheetId(0), r3, c2),
            FormulaExport {
                xml_formula: "_xlfn._xlws.FILTER(A2:A3,A2:A3>50)".to_string(),
                is_dynamic_array: true,
                spill_ref: None,
            },
        );
        let seed_bytes = write_xlsx_bytes(&seed_wb, &fsrc)?;
        // Sanity check the seed file itself before server opens it.
        assert_xlsx_xf0_and_dynamic_arrays(
            "SEED",
            &seed_bytes,
            0,
            &[("C4", "_xlfn._xlws.FILTER(A2:A3,A2:A3&gt;50)")],
            &[("B4", "SUM(A2:A3)")],
            &[],
        )?;
        fs::write(&room_xlsx, seed_bytes)?;
    }

    let make_cfg = || ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("191919".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            auto_create_rooms: true,
            max_rooms: 1, // Force LRU eviction when opening another room!
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let t0 = unix_now_ms();
    let srv1 = CollabServer::start(make_cfg()).await?;
    let addr1 = srv1.local_addr();

    // 1. PRE-EVICT: Insert 1 row at top (`A1` -> `A2`, `B4` -> `B5`, `C4` -> `C5`), add new CRDT
    //    dynamic-array formula `=UNIQUE(A3:A4)` at `D5` and `@`-suppressed `=@FILTER(A3:A4,A3:A4>0)`
    //    at `E5`. Verify export BEFORE eviction!
    {
        let (mut ws, welcome) = handshake_client(addr1, "room_r3", "191919", "Analyst1").await?;
        let mut wb = Workbook::empty();
        let mut rep = CollabReplica::new(welcome.assigned_peer_id);
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0)?;

        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::InsertRows {
                sheet: SheetId(0),
                at_visual_idx: 0,
                count: 1,
            },
            t0 + 10,
        )?;
        let cur_cols = wb.sheet(SheetId(0)).map(|s| s.cols.len()).unwrap_or(0);
        if cur_cols < 6 {
            rep.try_apply_local_mutation(
                &mut wb,
                LocalMutation::InsertCols {
                    sheet: SheetId(0),
                    at_visual_idx: cur_cols,
                    count: 6 - cur_cols,
                },
                t0 + 11,
            )?;
        }
        let (row4, col3, col4) = {
            let sh = wb.sheet(SheetId(0)).ok_or("sh")?;
            (
                sh.rows.id_at(4).ok_or("row4")?,
                sh.cols.id_at(3).ok_or("col3")?,
                sh.cols.id_at(4).ok_or("col4")?,
            )
        };
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_formula(
                SheetId(0),
                row4,
                col3,
                "=UNIQUE(A3:A4)",
                CrdtValue::number(40.0),
            ),
            t0 + 12,
        )?;
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_formula(
                SheetId(0),
                row4,
                col4,
                "=@FILTER(A3:A4,A3:A4>0)",
                CrdtValue::number(40.0),
            ),
            t0 + 13,
        )?;

        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: rep.export_delta_since(&sv0)?,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;

        let (st, pre_bytes) = raw_http_get(
            addr1,
            "/api/rooms/room_r3/export.xlsx",
            &[("X-Room-Pin", "191919")],
        )
        .await?;
        assert_eq!(st, 200);
        assert_xlsx_xf0_and_dynamic_arrays(
            "PRE-EVICT",
            &pre_bytes,
            1,
            &[
                ("C5", "_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;50)"),
                ("D5", "_xlfn.UNIQUE(A3:A4)"),
            ],
            &[
                ("B5", "SUM(A3:A4)"),
                ("E5", "@_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;0)"),
            ],
            &[],
        )?;

        let _ = ws.close(None).await;
        tokio::time::sleep(Duration::from_millis(40)).await;
    }

    // 2. POST-EVICT: Open `evictor_r3` (`max_rooms = 1`) to force LRU eviction of `room_r3`, then
    //    reload `room_r3` via HTTP `export.xlsx` and inspect raw XML!
    {
        let (mut ws_ev, _) = handshake_client(addr1, "evictor_r3", "191919", "Evictor").await?;
        let _ = ws_ev.close(None).await;
        tokio::time::sleep(Duration::from_millis(40)).await;
    }
    {
        let (st, post_evict_bytes) = raw_http_get(
            addr1,
            "/api/rooms/room_r3/export.xlsx",
            &[("X-Room-Pin", "191919")],
        )
        .await?;
        assert_eq!(st, 200);
        assert_xlsx_xf0_and_dynamic_arrays(
            "POST-EVICT",
            &post_evict_bytes,
            1,
            &[
                ("C5", "_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;50)"),
                ("D5", "_xlfn.UNIQUE(A3:A4)"),
            ],
            &[
                ("B5", "SUM(A3:A4)"),
                ("E5", "@_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;0)"),
            ],
            &[],
        )?;
    }

    // 3. `compact_wal` + `shutdown()` + Restart: verify BOTH on-disk `.xlsx` AND restarted server!
    {
        let room = srv1.room_manager().get_or_open_room("room_r3")?;
        room.compact_wal(t0 + 200).await?;
        srv1.shutdown().await?;
    }
    assert_xlsx_xf0_and_dynamic_arrays(
        "DISK-AFTER-SHUTDOWN",
        &fs::read(&room_xlsx)?,
        1,
        &[
            ("C5", "_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;50)"),
            ("D5", "_xlfn.UNIQUE(A3:A4)"),
        ],
        &[
            ("B5", "SUM(A3:A4)"),
            ("E5", "@_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;0)"),
        ],
        &[],
    )?;

    // 4. Case 5 (`autosave` -> trailing CRDT op overwriting `C5` with plain number `777.5` and
    //    adding `=SORT(A3:A4)` at `F5` -> abrupt crash `drop(srv2)` -> Restart)!
    {
        let srv2 = CollabServer::start(make_cfg()).await?;
        let addr2 = srv2.local_addr();

        let (st, post_restart_bytes) = raw_http_get(
            addr2,
            "/api/rooms/room_r3/export.xlsx",
            &[("X-Room-Pin", "191919")],
        )
        .await?;
        assert_eq!(st, 200);
        assert_xlsx_xf0_and_dynamic_arrays(
            "POST-RESTART",
            &post_restart_bytes,
            1,
            &[
                ("C5", "_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;50)"),
                ("D5", "_xlfn.UNIQUE(A3:A4)"),
            ],
            &[
                ("B5", "SUM(A3:A4)"),
                ("E5", "@_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;0)"),
            ],
            &[],
        )?;

        // Autosave checkpoint (`CompactedSnapshot` + `.xlsx` on disk).
        let _ = srv2.save_all(true).await?;

        // Trailing CRDT op AFTER autosave: overwrite `C5` (FILTER) with plain number `777.5`,
        // and add a new dynamic-array formula `=SORT(A3:A4)` on `F5`!
        let (mut ws, welcome) = handshake_client(addr2, "room_r3", "191919", "Analyst2").await?;
        let mut wb = Workbook::empty();
        let mut rep = CollabReplica::new(welcome.assigned_peer_id);
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0 + 300)?;

        let (row4, col2, col5) = {
            let sh = wb.sheet(SheetId(0)).ok_or("sh")?;
            (
                sh.rows.id_at(4).ok_or("row4")?,
                sh.cols.id_at(2).ok_or("col2")?,
                sh.cols.id_at(5).ok_or("col5")?,
            )
        };
        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), row4, col2, 777.5),
            t0 + 310,
        )?;
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_formula(
                SheetId(0),
                row4,
                col5,
                "=SORT(A3:A4)",
                CrdtValue::number(40.0),
            ),
            t0 + 311,
        )?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: rep.export_delta_since(&sv0)?,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;
        let _ = ws.close(None).await;

        // Abrupt crash (NO `shutdown()`, NO second `save_all`)!
        drop(srv2);
        tokio::time::sleep(Duration::from_millis(60)).await;
    }

    // 5. Recover after Case 5 crash (`CompactedSnapshot` + 1 trailing `RsopDelta`):
    //    - `C5` is now plain `777.5` (`dynamic_array_coords` cleanly removed, no `<f>`, no `cm="1"`)!
    //    - `D5` (`UNIQUE`) and `F5` (`SORT`) retain `cm="1"` + `<f t="array">` + `XLDAPR`!
    //    - `xf[0]` & `fonts[0]` remain clean Times New Roman 11pt; `A2` retains Bold 14pt yellow Thin!
    {
        let srv3 = CollabServer::start(make_cfg()).await?;
        let addr3 = srv3.local_addr();
        let room3 = srv3.room_manager().open_existing_room("room_r3").await?;
        let (rec_entries, trunc_bytes) = room3.recovery_stats().await;
        assert_eq!(
            rec_entries, 2,
            "expected 1 CompactedSnapshot + 1 trailing RsopDelta on Case 5 crash recovery"
        );
        assert_eq!(trunc_bytes, 0);

        let (st, post_crash_bytes) = raw_http_get(
            addr3,
            "/api/rooms/room_r3/export.xlsx",
            &[("X-Room-Pin", "191919")],
        )
        .await?;
        assert_eq!(st, 200);
        assert_xlsx_xf0_and_dynamic_arrays(
            "CASE-5-CRASH-RECOVERY",
            &post_crash_bytes,
            1,
            &[
                ("D5", "_xlfn.UNIQUE(A3:A4)"),
                ("F5", "_xlfn._xlws.SORT(A3:A4)"),
            ],
            &[
                ("B5", "SUM(A3:A4)"),
                ("E5", "@_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;0)"),
            ],
            &["C5"],
        )?;

        // Overwrite ALL remaining DA formulas (`D5`, `F5`) with plain scalars, compact & restart ->
        // verify `dynamic_array_coords` clears 100% to 0!
        let (mut ws, welcome) = handshake_client(addr3, "room_r3", "191919", "Analyst3").await?;
        let mut wb = Workbook::empty();
        let mut rep = CollabReplica::new(welcome.assigned_peer_id);
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, t0 + 400)?;
        let (row4, col3, col5) = {
            let sh = wb.sheet(SheetId(0)).ok_or("sh")?;
            (
                sh.rows.id_at(4).ok_or("row4")?,
                sh.cols.id_at(3).ok_or("col3")?,
                sh.cols.id_at(5).ok_or("col5")?,
            )
        };
        let sv0 = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), row4, col3, 123.0),
            t0 + 410,
        )?;
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), row4, col5, 456.0),
            t0 + 411,
        )?;
        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: rep.export_delta_since(&sv0)?,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;
        let _ = recv_next_rsws(&mut ws).await?;
        let _ = ws.close(None).await;

        room3.compact_wal(t0 + 420).await?;
        srv3.shutdown().await?;
    }

    assert_xlsx_xf0_and_dynamic_arrays(
        "ALL-DA-OVERWRITTEN-FINAL",
        &fs::read(&room_xlsx)?,
        1,
        &[],
        &[
            ("B5", "SUM(A3:A4)"),
            ("E5", "@_xlfn._xlws.FILTER(A3:A4,A3:A4&gt;0)"),
        ],
        &["C5", "D5", "F5"],
    )?;

    Ok(())
}

// ============================================================================
// UTF-8 Credential DoS Regression (auth.rs:777-780)
// ============================================================================

#[tokio::test]
async fn test_utf8_multibyte_credentials_never_panic_or_dos_server() -> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("utf8-auth-dos")?;
    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        rooms: RoomManagerConfig {
            data_dir: tmp.path().to_path_buf(),
            ..RoomManagerConfig::default()
        },
        auth: AuthConfig {
            pin: Some("654321".to_string()),
            bearer_token: Some("valid-lan-token".to_string()),
            max_failed_attempts: 500,
            ..AuthConfig::default()
        },
        ..ServerConfig::default()
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();

    // Percent-encoded UTF-8 credentials landing mid-char on byte offsets 4 (`pin `) and 7 (`bearer `)
    let encoded_query_creds = [
        "%E4%B8%AD%E6%96%87%E5%90%8D%E7%A7%B0",         // "中文名称" (12 B; byte 4 & 7 mid-char!)
        "a%E4%B8%AD%E6%96%87",                           // "a中文" (7 B)
        "%C4%90%C6%A1n%20h%C3%A0ng",                     // "Đơn hàng"
        "a%C4%90%C6%A1n",                                // "aĐơn" (byte 4 mid-char!)
        "a%F0%9F%93%8A%F0%9F%9A%80",                     // "a📊🚀" (byte 4 & 7 mid-char!)
        "%F0%9F%93%8A%F0%9F%9A%80",                      // "📊🚀" (8 B; byte 7 mid-char!)
    ];

    for enc in encoded_query_creds {
        let (code_health, _) = raw_http_get(addr, &format!("/health?token={enc}"), &[]).await?;
        assert_eq!(code_health, 401, "/health with adversarial UTF-8 token must return 401, not abort");

        let (code_room, _) = raw_http_get(addr, &format!("/api/rooms/r1/info?pin={enc}"), &[]).await?;
        assert_eq!(code_room, 401, "/api/rooms/r1/info with adversarial UTF-8 pin must return 401");
    }

    // WebSocket CLIENT_HELLO carrying raw multi-byte UTF-8 auth_token across lengths 1..20
    let ws_creds = [
        "中文名称测试",
        "表格区域",
        "Đơn hàng nhãn mác",
        "aĐơn hàng",
        "a📊🚀🎯",
        "📊🚀",
    ];
    for cred in ws_creds {
        let mut ws = connect_ws(addr, "/ws/r1").await?;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "r1".to_string(),
                auth_token_or_pin: cred.to_string(),
                state_vector: StateVector::default().encode(),
                display_name: Some("Tester".to_string()),
            }),
        )
        .await?;
        let resp = timeout(Duration::from_secs(3), ws.next()).await?;
        match resp {
            Some(Ok(WsMessage::Binary(bytes))) => match decode_rsws_frame(&bytes)? {
                RswsFrame::Error(e) => {
                    assert_eq!(e.error_code, rsws_error_code::AUTH_FAILED);
                }
                other => return Err(format!("expected AUTH_FAILED error frame, got {other:?}").into()),
            },
            other => return Err(format!("expected binary error frame for {cred:?}, got {other:?}").into()),
        }
        let _ = ws.close(None).await;
    }

    // Prove the server stayed 100% alive and accepts a legitimate authenticated client right after
    let (code_ok, _) = raw_http_get(
        addr,
        "/health",
        &[("Authorization", "Bearer valid-lan-token")],
    )
    .await?;
    assert_eq!(code_ok, 200);

    server.shutdown().await?;
    Ok(())
}

// ============================================================================
// #104-1: StyleTable Overflow (65,600 Distinct SetCellStyle Ops) — No Abort / WAL Poison Pill
// ============================================================================

#[tokio::test]
async fn test_reg_104_1_style_table_overflow_65600_ops_no_server_abort_and_wal_replay_clean()
-> Result<(), Box<dyn std::error::Error>> {
    const TOTAL_STYLES: u32 = 65_600;
    const COLS_PER_ROW: u32 = 100;
    const ROWS_NEEDED: u32 = TOTAL_STYLES.div_ceil(COLS_PER_ROW);

    let tmp = TempDirGuard::new("reg104-1-style-cap")?;
    let data_dir = tmp.path().join("wal");
    let xlsx_path = tmp.path().join("styles.xlsx");

    let mut seed_wb = Workbook::empty();
    let mut sheet = rspreadsheet_model::SheetStore::with_dimensions(
        SheetId(0),
        "Sheet1",
        ROWS_NEEDED,
        COLS_PER_ROW,
    );
    let anchor_str = seed_wb.strings.intern("anchor");
    let last_r = sheet.rows.id_at(ROWS_NEEDED - 1).ok_or("last_r")?;
    let last_c = sheet.cols.id_at(COLS_PER_ROW - 1).ok_or("last_c")?;
    sheet.set_cell(
        last_r,
        last_c,
        CellValue::Text(anchor_str),
        None,
        StyleId::DEFAULT,
    );
    seed_wb.push_sheet(sheet)?;
    fs::write(
        &xlsx_path,
        write_xlsx_bytes(&seed_wb, &MapFormulaSource::new())?,
    )?;

    let make_cfg = || ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("104104".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            fixed_room: Some(FixedRoomConfig {
                room_id: "styles".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let t0 = unix_now_ms();

    // Run #1: Authenticated client sends 65,600 distinct `SetCellStyle` ops in a single RSWS frame
    // (< 16 MiB) exceeding `StyleTable::MAX_CAPACITY` (65,536). Server MUST NOT panic/abort!
    {
        let srv1 = CollabServer::start(make_cfg()).await?;
        let (mut ws, welcome) =
            handshake_client(srv1.local_addr(), "styles", "104104", "StyleFuzzer").await?;

        let mut wb_c = Workbook::empty();
        let mut rep_c = CollabReplica::new(welcome.assigned_peer_id);
        rep_c.import_remote_delta(&mut wb_c, &welcome.missing_delta, t0)?;

        let row_ids: Vec<RowId> = wb_c
            .sheet(SheetId(0))
            .ok_or("missing sheet 0")?
            .rows
            .iter()
            .map(|(_, id)| id)
            .collect();
        let col_ids: Vec<ColId> = wb_c
            .sheet(SheetId(0))
            .ok_or("missing sheet 0")?
            .cols
            .iter()
            .map(|(_, id)| id)
            .collect();
        assert!(row_ids.len() >= ROWS_NEEDED as usize);
        assert!(col_ids.len() >= COLS_PER_ROW as usize);

        let mut ops = Vec::with_capacity(TOTAL_STYLES as usize);
        let peer_id = welcome.assigned_peer_id;
        for i in 0..TOTAL_STYLES {
            let r = row_ids[(i / COLS_PER_ROW) as usize];
            let c = col_ids[(i % COLS_PER_ROW) as usize];
            ops.push(CrdtOp {
                id: OpId::new(peer_id, u64::from(i) + 1),
                hlc: Hlc::new(t0 + 10 + u64::from(i / 65_536), (i % 65_536) as u16, peer_id),
                payload: OpPayload::SetCellStyle {
                    coord: CellCoord::new(SheetId(0), r, c),
                    style: CellStyle {
                        fg_argb: Some(0xFF00_0000 | (i + 1)),
                        ..CellStyle::default()
                    },
                },
            });
        }
        let encoded_delta = encode_rsop_delta(&ops);
        assert!(
            encoded_delta.len() < rspreadsheet_collab::MAX_RSWS_FRAME_BYTES,
            "65,600 style ops must fit inside a single RSWS frame"
        );

        send_rsws(
            &mut ws,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: encoded_delta,
                origin_peer_id: None,
                client_seq: Some(1),
            }),
        )
        .await?;

        match recv_next_rsws(&mut ws).await? {
            RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
            other => {
                return Err(format!("expected ACK_CHECKPOINT for 65,600 styles, got {other:?}").into());
            }
        }

        let room1 = srv1.room_manager().open_existing_room("styles").await?;
        assert_eq!(
            room1.snapshot_workbook().await.styles.len(),
            rspreadsheet_model::StyleTable::MAX_CAPACITY
        );

        // Drop WS and shut down WITHOUT saving `.xlsx` first? No, test raw WAL replay by closing
        // WAL directly (simulating crash after WAL commit before `.xlsx` save) so Run #2 replays
        // the exact 65,600-op `RsopDelta` directly from `.rswal`!
        let _ = ws.close(None).await;
        room1.close_wal().await?;
        drop(srv1);
    }

    // Run #2: Restart server against the exact `.rswal` containing all 65,600 style ops!
    // Must replay cleanly with ZERO panic / poison-pill crash loop and allow normal edits!
    {
        let srv2 = CollabServer::start(make_cfg()).await?;
        let room2 = srv2.room_manager().open_existing_room("styles").await?;
        assert_eq!(
            room2.snapshot_workbook().await.styles.len(),
            rspreadsheet_model::StyleTable::MAX_CAPACITY
        );

        let (mut ws2, welcome2) =
            handshake_client(srv2.local_addr(), "styles", "104104", "Survivor").await?;
        let mut wb2 = Workbook::empty();
        let mut rep2 = CollabReplica::new(welcome2.assigned_peer_id);
        rep2.import_remote_delta(&mut wb2, &welcome2.missing_delta, t0 + 100)?;
        let r0 = wb2.sheet(SheetId(0)).and_then(|s| s.rows.id_at(0)).ok_or("r0")?;
        let c0 = wb2.sheet(SheetId(0)).and_then(|s| s.cols.id_at(0)).ok_or("c0")?;
        let sv0 = rep2.encode_state_vector();
        rep2.try_apply_local_mutation(
            &mut wb2,
            LocalMutation::set_cell_value(SheetId(0), r0, c0, "Server survived 65,600 styles"),
            t0 + 200,
        )?;
        let delta2 = rep2.export_delta_since(&sv0)?;
        send_rsws(
            &mut ws2,
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: delta2,
                origin_peer_id: None,
                client_seq: Some(2),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws2).await? {
            RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(2)),
            other => return Err(format!("expected ACK_CHECKPOINT on Run #2, got {other:?}").into()),
        }
        let _ = ws2.close(None).await;
        srv2.shutdown().await?;
    }

    Ok(())
}

// ============================================================================
// #104-2: Concurrent Room Eviction vs Re-Open — Zero Orphaned Handles or Leaked Locks
// ============================================================================

#[tokio::test]
async fn test_reg_104_2_concurrent_eviction_and_reopen_no_orphaned_room_or_leaked_wal_lock()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg104-2-evict-race")?;
    let data_dir = tmp.path().join("wal");

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("104202".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            auto_create_rooms: true,
            max_rooms: 2,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let mgr = server.room_manager().clone();

    let room_names = ["alpha", "beta", "gamma", "delta"];
    let mut join_set = tokio::task::JoinSet::new();
    for worker in 0..6usize {
        let mgr_c = mgr.clone();
        join_set.spawn(async move {
            for round in 0..20usize {
                let target = room_names[(worker + round) % room_names.len()];
                if let Ok(handle) = mgr_c.open_or_create_room(target).await {
                    let _ = handle.info_snapshot().await;
                }
                tokio::task::yield_now().await;
            }
        });
    }
    while let Some(res) = join_set.join_next().await {
        res?;
    }

    // Never exceed `max_rooms` in registry.
    assert!(mgr.room_count() <= 2);

    server.shutdown().await?;

    // Every single `.rswal` file created under `data_dir` MUST have its OS exclusive lock released
    // cleanly — zero orphaned live rooms skipped by `close_all_wals()`!
    for name in room_names {
        let wal_path = data_dir.join(format!("{name}.rswal"));
        if wal_path.exists() {
            let (mut wal, _) =
                WalFile::open_or_recover(&wal_path, StorageLimits::default(), unix_now_ms())?;
            wal.close()?;
        }
    }

    Ok(())
}

// ============================================================================
// #104-3: Graceful Shutdown Drains Active WS Tasks & Never Reopens WAL
// ============================================================================

#[tokio::test]
async fn test_reg_104_3_graceful_shutdown_drains_ws_tasks_and_never_reopens_wal()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("reg104-3-shutdown-drain")?;
    let data_dir = tmp.path().join("wal");
    let xlsx_path = tmp.path().join("drain.xlsx");

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("104303".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: data_dir.clone(),
            fixed_room: Some(FixedRoomConfig {
                room_id: "drain".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let server = CollabServer::start(cfg).await?;
    let addr = server.local_addr();
    let room_handle_clone = server.room_manager().open_existing_room("drain").await?;
    let t0 = unix_now_ms();

    // Open 3 live WebSocket clients and perform an edit right before shutdown WITHOUT closing them.
    let (mut ws1, w1) = handshake_client(addr, "drain", "104303", "Client1").await?;
    let (mut ws2, _w2) = handshake_client(addr, "drain", "104303", "Client2").await?;
    let (mut ws3, _w3) = handshake_client(addr, "drain", "104303", "Client3").await?;

    let mut wb1 = Workbook::empty();
    let mut rep1 = CollabReplica::new(w1.assigned_peer_id);
    rep1.import_remote_delta(&mut wb1, &w1.missing_delta, t0)?;
    let r0 = wb1.sheet(SheetId(0)).and_then(|s| s.rows.id_at(0)).ok_or("r0")?;
    let c0 = wb1.sheet(SheetId(0)).and_then(|s| s.cols.id_at(0)).ok_or("c0")?;
    let sv0 = rep1.encode_state_vector();
    rep1.try_apply_local_mutation(
        &mut wb1,
        LocalMutation::set_cell_value(SheetId(0), r0, c0, "Persisted before WS drain"),
        t0 + 10,
    )?;
    let delta = rep1.export_delta_since(&sv0)?;
    send_rsws(
        &mut ws1,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: delta.clone(),
            origin_peer_id: None,
            client_seq: Some(1),
        }),
    )
    .await?;
    // Wait until ACK_CHECKPOINT arrives (skipping join presence notifications).
    loop {
        match recv_next_rsws(&mut ws1).await? {
            RswsFrame::AckCheckpoint(ack) if ack.acked_client_seq == Some(1) => break,
            RswsFrame::PresenceUpdate(_) => continue,
            other => return Err(format!("unexpected frame before shutdown: {other:?}").into()),
        }
    }

    // Call `shutdown()` while all 3 WS connections are still open!
    let reports = server.shutdown().await?;
    assert_eq!(reports.len(), 1);

    // Verify all 3 active WS clients received a clean shutdown Close (1001) or stream end.
    for (idx, ws) in [&mut ws1, &mut ws2, &mut ws3].into_iter().enumerate() {
        let mut saw_close = false;
        for _ in 0..8 {
            match timeout(Duration::from_secs(2), ws.next()).await? {
                Some(Ok(WsMessage::Close(Some(cf)))) => {
                    assert_eq!(
                        u16::from(cf.code),
                        1001,
                        "client {idx} expected Close 1001 on server shutdown"
                    );
                    saw_close = true;
                    break;
                }
                Some(Ok(WsMessage::Close(None))) | None => {
                    saw_close = true;
                    break;
                }
                Some(Ok(WsMessage::Binary(_)))
                | Some(Ok(WsMessage::Ping(_)))
                | Some(Ok(WsMessage::Pong(_))) => continue,
                Some(Err(_)) => {
                    saw_close = true;
                    break;
                }
                _ => continue,
            }
        }
        assert!(saw_close, "client {idx} did not observe clean WS shutdown");
    }

    // Active peer count MUST be drained to 0 before `shutdown()` returned!
    assert_eq!(room_handle_clone.info_snapshot().await.active_peers, 0);

    // Even if a stale caller attempts `handle_op_delta` on a cloned `RoomHandle` post-shutdown,
    // it MUST NOT reopen `.rswal`!
    let post_shutdown = room_handle_clone
        .handle_op_delta(
            w1.assigned_peer_id,
            OpDeltaFrame {
                delta,
                origin_peer_id: None,
                client_seq: Some(2),
            },
            t0 + 100,
        )
        .await;
    assert!(post_shutdown.is_err());

    // Immediately opening `<room>.rswal` exclusively MUST succeed (0 leaked locks!).
    let wal_path = data_dir.join("drain.rswal");
    let (mut wal, _) = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 200)?;
    wal.close()?;

    let (disk_wb, _) = read_xlsx_bytes(&fs::read(&xlsx_path)?, &LoadOptions::default())?;
    assert_eq!(
        cell_text(&disk_wb, SheetId(0), 0, 0),
        Some("Persisted before WS drain")
    );

    Ok(())
}

// ============================================================================
// #104-5: WebSocket `Origin` Check Hardening (CSWSH + Cross-Origin Lockout Defense)
// ============================================================================

async fn connect_ws_with_origin(
    addr: SocketAddr,
    path: &str,
    origin: Option<&str>,
) -> Result<WsStream, tokio_tungstenite::tungstenite::Error> {
    let uri = format!("ws://{addr}{path}");
    let key = tokio_tungstenite::tungstenite::handshake::client::generate_key();
    let mut builder = HttpRequest::builder()
        .method("GET")
        .uri(&uri)
        .header("Host", addr.to_string())
        .header("Connection", "Upgrade")
        .header("Upgrade", "websocket")
        .header("Sec-WebSocket-Version", "13")
        .header("Sec-WebSocket-Key", key);
    if let Some(orig) = origin {
        builder = builder.header("Origin", orig);
    }
    let req = match builder.body(()) {
        Ok(r) => r,
        Err(e) => return Err(tokio_tungstenite::tungstenite::Error::HttpFormat(e)),
    };
    let (ws, _) = tokio_tungstenite::connect_async(req).await?;
    Ok(ws)
}

#[tokio::test]
async fn test_reg_104_5_ws_origin_check_blocks_cross_origin_cswsh_and_allows_desktop_loopback_lan()
-> Result<(), Box<dyn std::error::Error>> {
    // Part A: `allow_anonymous = true` server blocks cross-origin CSWSH while permitting
    // Desktop WebView, loopback, same-origin, and non-browser clients.
    {
        let tmp = TempDirGuard::new("reg104-5-origin-anon")?;
        let cfg = ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                allow_anonymous: true,
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: tmp.path().join("wal"),
                auto_create_rooms: true,
                ..RoomManagerConfig::default()
            },
            static_dir: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: 0,
            allowed_origins: Vec::new(),
        };
        let srv = CollabServer::start(cfg).await?;
        let addr = srv.local_addr();

        for bad_origin in [
            "https://evil.example",
            "http://attacker.com:8787",
            "http://localhost.evil.com",
            "http://127.0.0.1.evil.com",
            "http://evil.localhost",
            "null",
        ] {
            let err = connect_ws_with_origin(addr, "/ws/public", Some(bad_origin))
                .await
                .err()
                .ok_or_else(|| format!("expected 403 rejection for bad origin {bad_origin:?}"))?;
            match err {
                tokio_tungstenite::tungstenite::Error::Http(resp) => {
                    assert_eq!(
                        resp.status().as_u16(),
                        403,
                        "expected 403 Forbidden for bad origin {bad_origin:?}"
                    );
                }
                other => {
                    return Err(format!(
                        "expected HTTP 403 error for bad origin {bad_origin:?}, got {other:?}"
                    )
                    .into());
                }
            }
        }

        let same_origin = format!("http://{addr}");
        for good_origin in [
            None,
            Some("rspreadsheet://localhost"),
            Some("http://rspreadsheet.localhost"),
            Some("http://127.0.0.1:4173"),
            Some("http://localhost:5173"),
            Some(same_origin.as_str()),
        ] {
            let mut ws = connect_ws_with_origin(addr, "/ws/public", good_origin).await?;
            send_rsws(
                &mut ws,
                &RswsFrame::ClientHello(ClientHelloFrame {
                    protocol_version: RSWS_PROTOCOL_VERSION,
                    room_id: "public".to_string(),
                    auth_token_or_pin: String::new(),
                    state_vector: Vec::new(),
                    display_name: Some("AllowedClient".to_string()),
                }),
            )
            .await?;
            match recv_next_rsws(&mut ws).await? {
                RswsFrame::ServerWelcome(w) => assert!(w.assigned_peer_id >= 1),
                other => {
                    return Err(format!(
                        "expected SERVER_WELCOME for allowed origin {good_origin:?}, got {other:?}"
                    )
                    .into());
                }
            }
            let _ = ws.close(None).await;
        }

        srv.shutdown().await?;
    }

    // Part B: PIN-authenticated server rejects cross-origin `/ws?pin=000000` with 403 BEFORE
    // brute-force accounting so untrusted web tabs CANNOT lock out `127.0.0.1`!
    {
        let tmp = TempDirGuard::new("reg104-5-origin-pin")?;
        let cfg = ServerConfig {
            bind_addr: ephemeral_loopback(),
            auth: AuthConfig {
                pin: Some("104505".to_string()),
                max_failed_attempts: 3,
                brute_force_lockout_ms: 30_000,
                ..AuthConfig::default()
            },
            rooms: RoomManagerConfig {
                data_dir: tmp.path().join("wal"),
                auto_create_rooms: true,
                ..RoomManagerConfig::default()
            },
            static_dir: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: 0,
            allowed_origins: Vec::new(),
        };
        let srv = CollabServer::start(cfg).await?;
        let addr = srv.local_addr();

        // 6 cross-origin upgrade attempts carrying wrong PIN query param must ALL return 403
        // and MUST NOT lock out legitimate `127.0.0.1` clients!
        for _ in 0..6 {
            let err = connect_ws_with_origin(
                addr,
                "/ws/private?pin=000000",
                Some("https://evil.example"),
            )
            .await
            .err()
            .ok_or("expected 403 for cross-origin /ws?pin=000000")?;
            match err {
                tokio_tungstenite::tungstenite::Error::Http(resp) => {
                    assert_eq!(resp.status().as_u16(), 403);
                }
                other => return Err(format!("expected HTTP 403, got {other:?}").into()),
            }
        }

        // Legitimate local Desktop / browser client with valid PIN still connects cleanly (not 429)!
        let mut ws = connect_ws_with_origin(
            addr,
            "/ws/private",
            Some("rspreadsheet://localhost"),
        )
        .await?;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "private".to_string(),
                auth_token_or_pin: "104505".to_string(),
                state_vector: Vec::new(),
                display_name: Some("DesktopHost".to_string()),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::ServerWelcome(w) => assert!(w.assigned_peer_id >= 1),
            other => return Err(format!("expected SERVER_WELCOME after blocked CSWSH, got {other:?}").into()),
        }
        let _ = ws.close(None).await;
        srv.shutdown().await?;
    }

    Ok(())
}

async fn connect_ws_with_host_and_origin(
    addr: SocketAddr,
    path: &str,
    host: &str,
    origin: Option<&str>,
) -> Result<WsStream, tokio_tungstenite::tungstenite::Error> {
    let uri = format!("ws://{addr}{path}");
    let key = tokio_tungstenite::tungstenite::handshake::client::generate_key();
    let mut builder = HttpRequest::builder()
        .method("GET")
        .uri(&uri)
        .header("Host", host)
        .header("Connection", "Upgrade")
        .header("Upgrade", "websocket")
        .header("Sec-WebSocket-Version", "13")
        .header("Sec-WebSocket-Key", key);
    if let Some(orig) = origin {
        builder = builder.header("Origin", orig);
    }
    let req = match builder.body(()) {
        Ok(r) => r,
        Err(e) => return Err(tokio_tungstenite::tungstenite::Error::HttpFormat(e)),
    };
    let (ws, _) = tokio_tungstenite::connect_async(req).await?;
    Ok(ws)
}

#[tokio::test]
async fn test_bug2_ws_origin_winforms_and_lan_matrix() -> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("bug2-origin-matrix")?;
    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("246810".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("wal"),
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };
    let srv = CollabServer::start(cfg).await?;
    let addr = srv.local_addr();

    // Missing Origin header -> allowed (101)
    let mut ws_no_origin =
        connect_ws_with_host_and_origin(addr, "/ws/room1", &addr.to_string(), None).await?;
    let _ = ws_no_origin.close(None).await;

    // Origin: null -> rejected (403)
    match connect_ws_with_host_and_origin(addr, "/ws/room1", &addr.to_string(), Some("null")).await
    {
        Err(tokio_tungstenite::tungstenite::Error::Http(resp)) => {
            assert_eq!(resp.status().as_u16(), 403, "Origin: null must be 403");
        }
        other => return Err(format!("expected 403 for Origin: null, got {other:?}").into()),
    }

    // Origin: https://evil.example -> rejected (403)
    match connect_ws_with_host_and_origin(
        addr,
        "/ws/room1",
        &addr.to_string(),
        Some("https://evil.example"),
    )
    .await
    {
        Err(tokio_tungstenite::tungstenite::Error::Http(resp)) => {
            assert_eq!(resp.status().as_u16(), 403, "evil.example must be 403");
        }
        other => return Err(format!("expected 403 for evil.example, got {other:?}").into()),
    }

    // Origin: http://maychu:3000 with Host: maychu:8787 -> 403 by default
    match connect_ws_with_host_and_origin(
        addr,
        "/ws/room1",
        "maychu:8787",
        Some("http://maychu:3000"),
    )
    .await
    {
        Err(tokio_tungstenite::tungstenite::Error::Http(resp)) => {
            assert_eq!(
                resp.status().as_u16(),
                403,
                "unconfigured maychu:3000 must be 403"
            );
        }
        other => return Err(format!("expected 403 for unconfigured maychu:3000, got {other:?}").into()),
    }

    // Origin: http://192.168.1.10:3000 with Host: 192.168.1.20:8787 -> 403 by default
    match connect_ws_with_host_and_origin(
        addr,
        "/ws/room1",
        "192.168.1.20:8787",
        Some("http://192.168.1.10:3000"),
    )
    .await
    {
        Err(tokio_tungstenite::tungstenite::Error::Http(resp)) => {
            assert_eq!(
                resp.status().as_u16(),
                403,
                "unconfigured 192.168.1.10:3000 must be 403"
            );
        }
        other => {
            return Err(format!(
                "expected 403 for unconfigured 192.168.1.10:3000, got {other:?}"
            )
            .into());
        }
    }

    // Origin: https://rspreadsheet.local (WinForms WebView2) -> MUST be allowed (101)
    let mut ws_winforms = connect_ws_with_host_and_origin(
        addr,
        "/ws/room1",
        &addr.to_string(),
        Some("https://rspreadsheet.local"),
    )
    .await?;
    send_rsws(
        &mut ws_winforms,
        &RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: "room1".to_string(),
            auth_token_or_pin: "246810".to_string(),
            state_vector: Vec::new(),
            display_name: Some("WinFormsClient".to_string()),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws_winforms).await? {
        RswsFrame::ServerWelcome(w) => assert!(w.assigned_peer_id >= 1),
        other => return Err(format!("expected SERVER_WELCOME for WinForms, got {other:?}").into()),
    }
    let _ = ws_winforms.close(None).await;

    // Negative lookalikes of https://rspreadsheet.local MUST stay 403
    for lookalike in [
        "http://rspreadsheet.local",
        "https://rspreadsheet.local:8443",
        "https://rspreadsheet.local:443",
        "https://evil-rspreadsheet.local",
    ] {
        match connect_ws_with_host_and_origin(addr, "/ws/room1", &addr.to_string(), Some(lookalike))
            .await
        {
            Err(tokio_tungstenite::tungstenite::Error::Http(resp)) => {
                assert_eq!(
                    resp.status().as_u16(),
                    403,
                    "lookalike origin {lookalike:?} must stay 403"
                );
            }
            other => {
                return Err(
                    format!("expected 403 for lookalike {lookalike:?}, got {other:?}").into(),
                );
            }
        }
    }

    srv.shutdown().await?;

    // Wildcard '*' MUST be rejected at ServerConfig startup
    let wildcard_err = CollabServer::start(ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("246810".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("wal-wild"),
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        allowed_origins: vec!["*".to_string()],
        ..ServerConfig::default()
    })
    .await;
    assert!(
        matches!(wildcard_err, Err(ServerError::InvalidConfig(_))),
        "wildcard '*' in allowed_origins must fail with InvalidConfig, got {wildcard_err:?}"
    );

    // Configured --allowed-origin allowlist permits exact scheme+host+port LAN origins
    let srv_allowed = CollabServer::start(ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("246810".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("wal-allowed"),
            auto_create_rooms: true,
            ..RoomManagerConfig::default()
        },
        save_interval_secs: 0,
        allowed_origins: vec![
            "http://maychu:3000".to_string(),
            "http://192.168.1.10:3000".to_string(),
        ],
        ..ServerConfig::default()
    })
    .await?;
    let addr2 = srv_allowed.local_addr();

    for (host, origin) in [
        ("maychu:8787", "http://maychu:3000"),
        ("192.168.1.20:8787", "http://192.168.1.10:3000"),
    ] {
        let mut ws = connect_ws_with_host_and_origin(addr2, "/ws/room1", host, Some(origin)).await?;
        send_rsws(
            &mut ws,
            &RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "room1".to_string(),
                auth_token_or_pin: "246810".to_string(),
                state_vector: Vec::new(),
                display_name: Some("LanClient".to_string()),
            }),
        )
        .await?;
        match recv_next_rsws(&mut ws).await? {
            RswsFrame::ServerWelcome(w) => assert!(w.assigned_peer_id >= 1),
            other => {
                return Err(
                    format!("expected SERVER_WELCOME for allowed {origin:?}, got {other:?}").into(),
                );
            }
        }
        let _ = ws.close(None).await;
    }

    // Mismatched scheme/port/host and evil/null origins stay 403 even with allowlist
    for (host, bad_origin) in [
        ("maychu:8787", "https://maychu:3000"),
        ("maychu:8787", "http://maychu:3001"),
        ("192.168.1.20:8787", "http://192.168.1.10:4000"),
        ("maychu:8787", "https://evil.example"),
        ("maychu:8787", "null"),
    ] {
        match connect_ws_with_host_and_origin(addr2, "/ws/room1", host, Some(bad_origin)).await {
            Err(tokio_tungstenite::tungstenite::Error::Http(resp)) => {
                assert_eq!(
                    resp.status().as_u16(),
                    403,
                    "expected 403 for {bad_origin:?} against {host:?}"
                );
            }
            other => {
                return Err(
                    format!("expected 403 for {bad_origin:?}, got {other:?}").into(),
                );
            }
        }
    }

    srv_allowed.shutdown().await?;
    Ok(())
}
