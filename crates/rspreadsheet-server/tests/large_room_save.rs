//! Regression & acceptance tests for Bug 3:
//! - Large collaboration rooms (320,000 & 800,000 cells) persisting `.xlsx` reliably via autosave.
//! - New peer joining a 320,000-cell and 800,000-cell room cleanly over real WebSocket frames.
//! - `.xlsx` saving decoupled from WAL snapshot limit (forced snapshot-limit failure still writes `.xlsx`).
//! - Forced `.xlsx` write failure notifies all connected peers in the room via `SAVE_FAILED (4001)`.
//! - Compaction failure exponential backoff prevents retrying compaction on every edit.

use std::env;
use std::fs;
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU64, Ordering};
use std::time::{Duration, Instant};

use futures_util::{SinkExt, StreamExt};
use rspreadsheet_collab::{
    ClientHelloFrame, CollabReplica, LocalMutation, MAX_RSWS_FRAME_BYTES, OpDeltaFrame,
    RSWS_PROTOCOL_VERSION, RswsFrame, ServerWelcomeFrame, decode_rsws_frame, encode_rsws_frame,
    is_retryable_rsws_error_code, rsws_error_code,
};
use rspreadsheet_model::{CellValue, SheetId, SheetStore, StyleId, Workbook};
use rspreadsheet_server::{
    AuthConfig, CollabServer, DEFAULT_COMPACT_FAILURE_INITIAL_BACKOFF_MS, FixedRoomConfig,
    RateLimitConfig, RoomManager, RoomManagerConfig, RoomRole, ServerConfig, StorageLimits,
    WalFile, WalRecordKind, unix_now_ms,
};
use rspreadsheet_xlsx::{LoadOptions, MapFormulaSource, read_xlsx_bytes, write_xlsx_bytes};
use tokio::time::timeout;
use tokio_tungstenite::tungstenite::Message as WsMessage;
use tokio_tungstenite::tungstenite::protocol::WebSocketConfig;

static TEST_COUNTER: AtomicU64 = AtomicU64::new(1);

struct TempDirGuard {
    path: PathBuf,
}

impl TempDirGuard {
    fn new(prefix: &str) -> Result<Self, Box<dyn std::error::Error>> {
        let seq = TEST_COUNTER.fetch_add(1, Ordering::Relaxed);
        let dir = env::temp_dir().join(format!(
            "rspreadsheet-bug3-{prefix}-{}-{}-{seq}",
            std::process::id(),
            unix_now_ms()
        ));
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

async fn recv_next_rsws(
    ws: &mut WsStream,
    wait: Duration,
) -> Result<RswsFrame, Box<dyn std::error::Error>> {
    loop {
        let next_opt = timeout(wait, ws.next())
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
    pin: &str,
    display_name: &str,
) -> Result<(WsStream, ServerWelcomeFrame), Box<dyn std::error::Error>> {
    let mut ws = connect_ws(addr, &format!("/ws/{room_id}")).await?;
    send_rsws(
        &mut ws,
        &RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: room_id.to_string(),
            auth_token_or_pin: pin.to_string(),
            state_vector: Vec::new(),
            display_name: Some(display_name.to_string()),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws, Duration::from_secs(60)).await? {
        RswsFrame::ServerWelcome(w) => Ok((ws, w)),
        RswsFrame::Error(e) => {
            Err(format!("handshake rejected ({}): {}", e.error_code, e.reason).into())
        }
        other => Err(format!("expected SERVER_WELCOME, got {other:?}").into()),
    }
}

/// Joins a room, drains all chunked catch-up `OP_DELTA` frames (verifying every wire frame fits
/// within the `16 MiB` `RSWS v1` ceiling), and returns the converged client replica & workbook.
async fn join_and_catch_up(
    addr: SocketAddr,
    room_id: &str,
    pin: &str,
    display_name: &str,
    now_ms: u64,
) -> Result<(WsStream, CollabReplica, Workbook, usize), Box<dyn std::error::Error>> {
    let (mut ws, welcome) = handshake_client(addr, room_id, pin, display_name).await?;
    let mut wb = Workbook::empty();
    let mut rep = CollabReplica::new(welcome.assigned_peer_id);
    let mut frames_received = 1usize;
    if !welcome.missing_delta.is_empty() {
        rep.import_remote_delta(&mut wb, &welcome.missing_delta, now_ms)?;
    }
    loop {
        match timeout(Duration::from_millis(750), ws.next()).await {
            Ok(Some(Ok(WsMessage::Binary(b)))) => {
                assert!(
                    b.len() <= rspreadsheet_collab::MAX_RSWS_FRAME_BYTES,
                    "catch-up WS frame {} exceeded 16 MiB limit",
                    b.len()
                );
                frames_received += 1;
                match decode_rsws_frame(&b)? {
                    RswsFrame::OpDelta(op) => {
                        rep.import_remote_delta(&mut wb, &op.delta, now_ms)?;
                    }
                    RswsFrame::PresenceUpdate(_) => {}
                    RswsFrame::Error(err) => {
                        return Err(format!(
                            "unexpected error frame during join catch-up ({}): {}",
                            err.error_code, err.reason
                        )
                        .into());
                    }
                    other => {
                        return Err(format!("unexpected catch-up frame: {other:?}").into());
                    }
                }
            }
            Ok(Some(Ok(WsMessage::Ping(_) | WsMessage::Pong(_)))) => continue,
            Ok(Some(Ok(WsMessage::Close(c)))) => {
                return Err(format!("WebSocket closed during catch-up: {c:?}").into());
            }
            Ok(Some(Err(e))) => return Err(e.into()),
            Ok(None) => return Err("WebSocket ended unexpectedly during catch-up".into()),
            Err(_idle) => break,
            _ => break,
        }
    }
    Ok((ws, rep, wb, frames_received))
}

fn build_large_workbook(rows: u32, cols: u32) -> Result<Workbook, Box<dyn std::error::Error>> {
    let mut wb = Workbook::empty();
    let seed_label = wb.strings.intern("ORIGINAL-SEED");
    let mut sheet = SheetStore::with_dimensions(SheetId(0), "Data", rows, cols);
    let row_ids: Vec<_> = sheet.rows.iter().map(|(_, id)| id).collect();
    let col_ids: Vec<_> = sheet.cols.iter().map(|(_, id)| id).collect();
    for (r_idx, &rid) in row_ids.iter().enumerate() {
        for (c_idx, &cid) in col_ids.iter().enumerate() {
            let val = if r_idx == 0 && c_idx == 0 {
                CellValue::Text(seed_label)
            } else {
                CellValue::Number((r_idx * 100 + c_idx) as f64)
            };
            sheet.set_cell(rid, cid, val, None, StyleId::DEFAULT);
        }
    }
    wb.push_sheet(sheet)?;
    Ok(wb)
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

async fn run_large_room_autosave_and_joiner_acceptance(
    prefix: &str,
    rows: u32,
    cols: u32,
    edited_text: &str,
) -> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new(prefix)?;
    let xlsx_path = tmp.path().join(format!("{prefix}.xlsx"));
    let seed_wb = build_large_workbook(rows, cols)?;
    fs::write(&xlsx_path, write_xlsx_bytes(&seed_wb, &MapFormulaSource::new())?)?;

    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("320800".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("wal"),
            fixed_room: Some(FixedRoomConfig {
                room_id: prefix.to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 1,
        allowed_origins: Vec::new(),
    };

    let srv = CollabServer::start(cfg).await?;
    let addr = srv.local_addr();
    let t0 = unix_now_ms();

    // 1. Peer A joins, receives multi-frame catch-up, and edits cell A1.
    let (mut ws_a, mut rep_a, mut wb_a, frames_a) =
        join_and_catch_up(addr, prefix, "320800", "EditorA", t0).await?;
    assert!(
        frames_a >= 2,
        "{prefix}: expected chunked multi-frame catch-up, got {frames_a} frame(s)"
    );
    assert_eq!(cell_text(&wb_a, SheetId(0), 0, 0), Some("ORIGINAL-SEED"));

    let r0 = wb_a
        .sheet(SheetId(0))
        .and_then(|s| s.rows.id_at(0))
        .ok_or("missing row 0")?;
    let c0 = wb_a
        .sheet(SheetId(0))
        .and_then(|s| s.cols.id_at(0))
        .ok_or("missing col 0")?;

    let sv0 = rep_a.encode_state_vector();
    rep_a.try_apply_local_mutation(
        &mut wb_a,
        LocalMutation::set_cell_value(SheetId(0), r0, c0, edited_text),
        t0 + 100,
    )?;
    let delta = rep_a.export_delta_since(&sv0)?;
    send_rsws(
        &mut ws_a,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta,
            origin_peer_id: None,
            client_seq: Some(1),
        }),
    )
    .await?;

    match recv_next_rsws(&mut ws_a, Duration::from_secs(15)).await? {
        RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
        other => return Err(format!("expected ACK_CHECKPOINT, got {other:?}").into()),
    }

    // 2. Wait for background autosave (`save_interval_secs = 1`) to persist `.xlsx` cleanly.
    let room = srv.room_manager().open_existing_room(prefix).await?;
    let deadline = Instant::now() + Duration::from_secs(60);
    while Instant::now() < deadline {
        if !room.info_snapshot().await.dirty_since_save {
            break;
        }
        tokio::time::sleep(Duration::from_millis(250)).await;
    }
    assert!(
        !room.info_snapshot().await.dirty_since_save,
        "{prefix}: background autosave must clear dirty_since_save"
    );

    // 3. Re-read `.xlsx` directly from disk and assert the new value is present!
    let (disk_wb, _) = read_xlsx_bytes(&fs::read(&xlsx_path)?, &LoadOptions::default())?;
    assert_eq!(
        cell_text(&disk_wb, SheetId(0), 0, 0),
        Some(edited_text),
        "{prefix}: re-read .xlsx after autosave must observe edited cell value"
    );

    // 4. Brand-new Peer B joins over real WebSocket and receives the edited value cleanly
    //    within RSWS/WS frame limits.
    let (mut ws_b, _rep_b, wb_b, frames_b) =
        join_and_catch_up(addr, prefix, "320800", "NewJoinerB", t0 + 500).await?;
    assert!(frames_b >= 2);
    assert_eq!(
        cell_text(&wb_b, SheetId(0), 0, 0),
        Some(edited_text),
        "{prefix}: new WebSocket joiner must observe edited value after chunked catch-up"
    );

    let _ = ws_a.close(None).await;
    let _ = ws_b.close(None).await;
    srv.shutdown().await?;

    // 5. Verify the compacted >16 MiB `CompactedSnapshot` in `.rswal` recovers cleanly on reopen!
    let wal_path = tmp.path().join("wal").join(format!("{prefix}.rswal"));
    let (mut wal, rec) = WalFile::open_or_recover(&wal_path, StorageLimits::default(), t0 + 1000)?;
    assert_eq!(rec.entries.len(), 1);
    assert_eq!(rec.entries[0].kind, WalRecordKind::CompactedSnapshot);
    assert!(
        rec.entries[0].payload.len() > MAX_RSWS_FRAME_BYTES,
        "{prefix}: expected compacted snapshot ({} B) to exceed 16 MiB frame limit",
        rec.entries[0].payload.len()
    );
    wal.close()?;
    Ok(())
}

#[tokio::test]
async fn test_bug3_320k_cell_room_autosave_persists_edit_to_xlsx()
-> Result<(), Box<dyn std::error::Error>> {
    run_large_room_autosave_and_joiner_acceptance(
        "room_320k",
        16_000,
        20,
        "EDITED-320K-SAVED",
    )
    .await
}

#[tokio::test]
async fn test_bug3_800k_cell_room_autosave_persists_edit_to_xlsx()
-> Result<(), Box<dyn std::error::Error>> {
    run_large_room_autosave_and_joiner_acceptance(
        "room_800k",
        40_000,
        20,
        "EDITED-800K-SAVED",
    )
    .await
}

#[tokio::test]
async fn test_bug3_forced_snapshot_limit_failure_still_saves_xlsx_cleanly()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("snap-decoupled")?;
    let xlsx_path = tmp.path().join("decoupled.xlsx");
    let seed_wb = build_large_workbook(50, 10)?;
    fs::write(&xlsx_path, write_xlsx_bytes(&seed_wb, &MapFormulaSource::new())?)?;

    // Deliberately set `max_wal_snapshot_bytes = 256` (way smaller than 500-cell RSSN v2 snapshot!)
    // while `max_wal_record_bytes` and `max_xlsx_file_bytes` remain generous.
    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("112233".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("wal"),
            fixed_room: Some(FixedRoomConfig {
                room_id: "decoupled".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            storage_limits: StorageLimits {
                max_wal_snapshot_bytes: 256,
                ..StorageLimits::default()
            },
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 1,
        allowed_origins: Vec::new(),
    };

    let srv = CollabServer::start(cfg).await?;
    let addr = srv.local_addr();
    let t0 = unix_now_ms();

    let (mut ws, mut rep, mut wb, _) =
        join_and_catch_up(addr, "decoupled", "112233", "Author", t0).await?;
    let r0 = wb.sheet(SheetId(0)).and_then(|s| s.rows.id_at(0)).ok_or("r0")?;
    let c0 = wb.sheet(SheetId(0)).and_then(|s| s.cols.id_at(0)).ok_or("c0")?;

    let sv0 = rep.encode_state_vector();
    rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::set_cell_value(SheetId(0), r0, c0, "SAVED-DESPITE-SNAP-LIMIT"),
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
    match recv_next_rsws(&mut ws, Duration::from_secs(5)).await? {
        RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
        other => return Err(format!("expected ACK_CHECKPOINT, got {other:?}").into()),
    }

    let room = srv.room_manager().open_existing_room("decoupled").await?;
    let deadline = Instant::now() + Duration::from_secs(6);
    while Instant::now() < deadline {
        if !room.info_snapshot().await.dirty_since_save {
            break;
        }
        tokio::time::sleep(Duration::from_millis(100)).await;
    }

    assert!(
        !room.info_snapshot().await.dirty_since_save,
        "autosave must still persist .xlsx even when snapshot compaction hits max_wal_snapshot_bytes"
    );
    let (attempts, failures, retry_after) = room.compaction_stats().await;
    assert!(attempts >= 1 && failures >= 1 && retry_after > 0);

    let (disk_wb, _) = read_xlsx_bytes(&fs::read(&xlsx_path)?, &LoadOptions::default())?;
    assert_eq!(
        cell_text(&disk_wb, SheetId(0), 0, 0),
        Some("SAVED-DESPITE-SNAP-LIMIT")
    );

    let _ = ws.close(None).await;
    srv.shutdown().await?;
    Ok(())
}

#[tokio::test]
async fn test_bug3_xlsx_save_failure_notifies_all_connected_peers_in_room()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("save-notify")?;
    let xlsx_path = tmp.path().join("notify.xlsx");
    let seed_wb = build_large_workbook(10, 5)?;
    fs::write(&xlsx_path, write_xlsx_bytes(&seed_wb, &MapFormulaSource::new())?)?;

    // Force `atomic_save_xlsx` to fail via `max_xlsx_file_bytes = 64`.
    let cfg = ServerConfig {
        bind_addr: ephemeral_loopback(),
        auth: AuthConfig {
            pin: Some("445566".to_string()),
            ..AuthConfig::default()
        },
        rooms: RoomManagerConfig {
            data_dir: tmp.path().join("wal"),
            fixed_room: Some(FixedRoomConfig {
                room_id: "notify".to_string(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            auto_create_rooms: false,
            storage_limits: StorageLimits {
                max_xlsx_file_bytes: 64,
                ..StorageLimits::default()
            },
            ..RoomManagerConfig::default()
        },
        static_dir: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: 0,
        allowed_origins: Vec::new(),
    };

    let srv = CollabServer::start(cfg).await?;
    let addr = srv.local_addr();
    let t0 = unix_now_ms();

    let (mut ws_a, mut rep_a, mut wb_a, _) =
        join_and_catch_up(addr, "notify", "445566", "PeerA", t0).await?;
    let (mut ws_b, _rep_b, _wb_b, _) =
        join_and_catch_up(addr, "notify", "445566", "PeerB", t0 + 10).await?;

    // Drain B's join presence on A.
    let _ = timeout(Duration::from_millis(300), ws_a.next()).await;

    let r0 = wb_a.sheet(SheetId(0)).and_then(|s| s.rows.id_at(0)).ok_or("r0")?;
    let c0 = wb_a.sheet(SheetId(0)).and_then(|s| s.cols.id_at(0)).ok_or("c0")?;
    let sv0 = rep_a.encode_state_vector();
    rep_a.try_apply_local_mutation(
        &mut wb_a,
        LocalMutation::set_cell_value(SheetId(0), r0, c0, "Triggers save failure"),
        t0 + 20,
    )?;
    send_rsws(
        &mut ws_a,
        &RswsFrame::OpDelta(OpDeltaFrame {
            delta: rep_a.export_delta_since(&sv0)?,
            origin_peer_id: None,
            client_seq: Some(1),
        }),
    )
    .await?;
    match recv_next_rsws(&mut ws_a, Duration::from_secs(5)).await? {
        RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
        other => return Err(format!("expected ACK_CHECKPOINT, got {other:?}").into()),
    }
    // Drain broadcasted OP_DELTA on B.
    let _ = recv_next_rsws(&mut ws_b, Duration::from_secs(5)).await?;

    // Trigger save -> must return Err AND broadcast `SAVE_FAILED (4001)` to BOTH peers!
    assert_eq!(rsws_error_code::SAVE_FAILED, 4001);
    assert!(!is_retryable_rsws_error_code(rsws_error_code::SAVE_FAILED));
    let save_res = srv.save_all(false).await;
    assert!(save_res.is_err(), "expected .xlsx save to fail under 64B limit");

    for (label, ws) in [("PeerA", &mut ws_a), ("PeerB", &mut ws_b)] {
        match recv_next_rsws(ws, Duration::from_secs(5)).await? {
            RswsFrame::Error(err) => {
                assert_eq!(
                    err.error_code,
                    rsws_error_code::SAVE_FAILED,
                    "{label} must receive SAVE_FAILED (4001)"
                );
                assert!(
                    err.reason.contains("notify"),
                    "{label} error reason must identify room: {}",
                    err.reason
                );
            }
            other => {
                return Err(format!("{label}: expected SAVE_FAILED ErrorFrame, got {other:?}").into());
            }
        }
    }

    // Room must remain dirty and peers remain connected (can still edit).
    let room = srv.room_manager().open_existing_room("notify").await?;
    assert!(room.info_snapshot().await.dirty_since_save);
    assert_eq!(room.info_snapshot().await.active_peers, 2);

    let _ = ws_a.close(None).await;
    let _ = ws_b.close(None).await;
    let _ = srv.shutdown().await;
    Ok(())
}

#[tokio::test]
async fn test_bug3_compaction_failure_backs_off_exponentially_instead_of_retrying_every_edit()
-> Result<(), Box<dyn std::error::Error>> {
    let tmp = TempDirGuard::new("compact-backoff")?;
    let mgr = RoomManager::new_async(RoomManagerConfig {
        data_dir: tmp.path().join("wal"),
        auto_create_rooms: true,
        auto_compact_oplog_threshold: 1, // Would otherwise compact on EVERY single edit!
        storage_limits: StorageLimits {
            max_wal_snapshot_bytes: 32, // Force every compaction attempt to fail cleanly.
            ..StorageLimits::default()
        },
        ..RoomManagerConfig::default()
    })
    .await?;

    let room = mgr.open_or_create_room("backoff_room").await?;
    let joined = room
        .join_peer(RoomRole::ReadWrite, &[], Some("FastTypist".to_string()))
        .await?;

    let t0 = 1_750_000_000_000u64;
    let mut wb = Workbook::empty();
    let mut rep = CollabReplica::new(joined.peer_id);
    rep.import_remote_delta(&mut wb, &joined.welcome_frame.missing_delta, t0)?;
    let r0 = wb.sheet(SheetId(0)).and_then(|s| s.rows.id_at(0)).ok_or("r0")?;
    let c0 = wb.sheet(SheetId(0)).and_then(|s| s.cols.id_at(0)).ok_or("c0")?;

    // Send 10 rapid edits within 100 ms: ONLY the 1st edit may attempt compaction!
    for i in 1..=10u64 {
        let sv = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), r0, c0, format!("edit-{i}")),
            t0 + i * 10,
        )?;
        let delta = rep.export_delta_since(&sv)?;
        room.handle_op_delta(
            joined.peer_id,
            OpDeltaFrame {
                delta,
                origin_peer_id: None,
                client_seq: Some(i),
            },
            t0 + i * 10,
        )
        .await
        .map_err(|e| format!("edit {i} rejected: {e:?}"))?;
    }

    let (attempts1, failures1, retry_after1) = room.compaction_stats().await;
    assert_eq!(
        attempts1, 1,
        "10 edits inside backoff window must attempt compaction only ONCE, got {attempts1}"
    );
    assert_eq!(failures1, 1);
    assert_eq!(
        retry_after1,
        t0 + 10 + DEFAULT_COMPACT_FAILURE_INITIAL_BACKOFF_MS
    );

    // Advance past first backoff (`5,000 ms`) and send 5 more rapid edits -> only 1 more attempt,
    // and next backoff doubles to `10,000 ms`!
    let t_retry = retry_after1;
    for j in 0..5u64 {
        let ts = t_retry + j * 10;
        let sv = rep.encode_state_vector();
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(SheetId(0), r0, c0, format!("retry-edit-{j}")),
            ts,
        )?;
        let delta = rep.export_delta_since(&sv)?;
        room.handle_op_delta(
            joined.peer_id,
            OpDeltaFrame {
                delta,
                origin_peer_id: None,
                client_seq: Some(100 + j),
            },
            ts,
        )
        .await
        .map_err(|e| format!("retry edit {j} rejected: {e:?}"))?;
    }

    let (attempts2, failures2, retry_after2) = room.compaction_stats().await;
    assert_eq!(
        attempts2, 2,
        "5 edits after first backoff window must attempt compaction only ONCE more, got {attempts2}"
    );
    assert_eq!(failures2, 2);
    assert_eq!(
        retry_after2,
        t_retry + DEFAULT_COMPACT_FAILURE_INITIAL_BACKOFF_MS * 2
    );

    mgr.close_all_wals().await;
    Ok(())
}
