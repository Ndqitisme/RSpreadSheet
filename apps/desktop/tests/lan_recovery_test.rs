//! Integration tests for leftover LAN collaboration session WAL recovery and safe cleanup.

mod common;

use std::fs;
use std::time::Duration;

use common::PersistentTestDir;
use futures_util::{SinkExt, StreamExt};
use rspreadsheet_collab::{
    ClientHelloFrame, CollabReplica, CrdtValue, LocalMutation, OpDeltaFrame, RSWS_PROTOCOL_VERSION,
    RswsFrame, decode_rsws_frame, encode_rsws_frame,
};
use rspreadsheet_desktop::document_manager::prepare_lan_reload_from_disk;
use rspreadsheet_desktop::ipc_router::{IpcResponse, IpcRouter, LanReload, encode_base64};
use rspreadsheet_model::{CellValue, SheetId, StyleId, Workbook};
use rspreadsheet_server::{StorageLimits, WalFile, WalRecordKind};
use rspreadsheet_xlsx::{EmptyFormulaSource, LoadOptions, read_xlsx_bytes, write_xlsx_bytes};
use serde_json::{Value, json};
use tokio_tungstenite::tungstenite::Message as WsMessage;

fn make_text_xlsx(a1_text: &str) -> Vec<u8> {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("Sheet1").unwrap();
    let tid = wb.strings.intern(a1_text);
    {
        let sh = wb.sheet_mut(sid).unwrap();
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        sh.set_cell(r0, c0, CellValue::Text(tid), None, StyleId::DEFAULT);
    }
    write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap()
}

fn read_a1_text(xlsx_bytes: &[u8]) -> String {
    let (wb, _) = read_xlsx_bytes(xlsx_bytes, &LoadOptions::default()).unwrap();
    match wb.sheets[0].get_value_at(0, 0) {
        CellValue::Text(sid) => wb.strings.get(sid).to_string(),
        other => format!("{other:?}"),
    }
}

fn rpc_call(router: &mut IpcRouter, id: &str, method: &str, params: Value) -> IpcResponse {
    let raw = json!({
        "requestId": id,
        "method": method,
        "params": params,
    })
    .to_string();
    router
        .handle_raw_json(&raw)
        .immediate_response
        .expect("immediate IPC response")
}

fn apply_peer_text_edit_over_ws(ws_url: &str, room_id: &str, pin: &str, new_a1: &str) {
    let rt = tokio::runtime::Builder::new_current_thread()
        .enable_all()
        .build()
        .unwrap();
    rt.block_on(async {
        let (mut ws, _) = tokio_tungstenite::connect_async(ws_url)
            .await
            .expect("WS connect");
        let hello = RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: room_id.to_string(),
            auth_token_or_pin: pin.to_string(),
            state_vector: Vec::new(),
            display_name: Some("Colleague".to_string()),
        });
        ws.send(WsMessage::Binary(encode_rsws_frame(&hello).unwrap().into()))
            .await
            .unwrap();

        let welcome_bin = match tokio::time::timeout(Duration::from_secs(3), ws.next())
            .await
            .unwrap()
            .unwrap()
            .unwrap()
        {
            WsMessage::Binary(b) => b,
            other => panic!("expected binary ServerWelcome, got {other:?}"),
        };
        let welcome = match decode_rsws_frame(&welcome_bin).unwrap() {
            RswsFrame::ServerWelcome(w) => w,
            other => panic!("expected ServerWelcome, got {other:?}"),
        };

        let mut peer_wb = Workbook::empty();
        let mut replica = CollabReplica::new(welcome.assigned_peer_id);
        let now_ms = 1_798_490_000_000u64;
        if !welcome.missing_delta.is_empty() {
            replica
                .import_remote_delta(&mut peer_wb, &welcome.missing_delta, now_ms)
                .unwrap();
        }
        let sv_before = replica.encode_state_vector();
        let sid = peer_wb.sheets.first().map(|s| s.id).unwrap_or(SheetId(0));
        let (r0, c0) = peer_wb
            .sheet_mut(sid)
            .unwrap()
            .ensure_cell_ids(0, 0)
            .unwrap();
        replica
            .try_apply_local_mutation(
                &mut peer_wb,
                LocalMutation::SetCell {
                    sheet: sid,
                    row: r0,
                    col: c0,
                    value: CrdtValue::Text(new_a1.to_string()),
                    formula: None,
                },
                now_ms + 50,
            )
            .unwrap();
        let delta = replica.export_delta_since(&sv_before).unwrap();
        let op_frame = RswsFrame::OpDelta(OpDeltaFrame {
            client_seq: Some(1),
            delta,
            origin_peer_id: None,
        });
        ws.send(WsMessage::Binary(
            encode_rsws_frame(&op_frame).unwrap().into(),
        ))
        .await
        .unwrap();

        loop {
            let msg = tokio::time::timeout(Duration::from_secs(3), ws.next())
                .await
                .unwrap()
                .unwrap()
                .unwrap();
            if let WsMessage::Binary(b) = msg {
                match decode_rsws_frame(&b).unwrap() {
                    RswsFrame::AckCheckpoint(_) => break,
                    RswsFrame::Error(e) => panic!("unexpected server error: {e:?}"),
                    _ => {}
                }
            }
        }
        let _ = ws.close(None).await;
    });
}

fn decode_base64(input: &str) -> Vec<u8> {
    fn val(b: u8) -> Option<u8> {
        match b {
            b'A'..=b'Z' => Some(b - b'A'),
            b'a'..=b'z' => Some(b - b'a' + 26),
            b'0'..=b'9' => Some(b - b'0' + 52),
            b'+' => Some(62),
            b'/' => Some(63),
            _ => None,
        }
    }
    let clean: Vec<u8> = input
        .bytes()
        .filter(|b| !b.is_ascii_whitespace())
        .collect();
    let mut out = Vec::with_capacity(clean.len() * 3 / 4);
    for chunk in clean.chunks(4) {
        if chunk.len() < 4 {
            break;
        }
        let a = val(chunk[0]).unwrap_or(0);
        let b = val(chunk[1]).unwrap_or(0);
        out.push((a << 2) | (b >> 4));
        if chunk[2] != b'=' {
            let c = val(chunk[2]).unwrap_or(0);
            out.push((b << 4) | (c >> 2));
            if chunk[3] != b'=' {
                let d = val(chunk[3]).unwrap_or(0);
                out.push((c << 6) | d);
            }
        }
    }
    out
}

#[test]
fn leftover_lan_session_wal_is_listed_restored_to_new_tab_without_overwriting_original_and_cleaned()
{
    let root = PersistentTestDir::new("lan-recovery-restore");
    let app_data = root.path().join("appdata");
    let orig_xlsx = root.path().join("bao-cao.xlsx");
    fs::write(&orig_xlsx, make_text_xlsx("Gốc")).unwrap();

    // 1. Open original workbook, start LAN share, apply a real colleague edit over RSWS,
    //    then simulate an abrupt crash by dropping the router WITHOUT calling lan.stop/shutdown.
    let session_dir_name: String;
    {
        let mut router = IpcRouter::new(&app_data, None, false).unwrap();

        let opened = rpc_call(
            &mut router,
            "open-1",
            "file.openRecent",
            json!({ "path": orig_xlsx.to_string_lossy() }),
        );
        assert!(opened.ok, "file.openRecent failed: {:?}", opened.error);
        let tab_id = opened.result.unwrap()["tab"]["tabId"].as_u64().unwrap();

        let started = rpc_call(
            &mut router,
            "lan-1",
            "lan.start",
            json!({ "tabId": tab_id, "loopbackOnly": true }),
        );
        assert!(started.ok, "lan.start failed: {:?}", started.error);
        let lan_res = started.result.unwrap();
        let ws_url = lan_res["localWsUrl"].as_str().unwrap().to_string();
        let room_id = lan_res["roomId"].as_str().unwrap().to_string();
        let pin = lan_res["pin"].as_str().unwrap().to_string();

        apply_peer_text_edit_over_ws(&ws_url, &room_id, &pin, "Đồng nghiệp sửa");

        // Record the session dir created under lan-collab/
        let dirs: Vec<String> = fs::read_dir(app_data.join("lan-collab"))
            .unwrap()
            .filter_map(Result::ok)
            .filter(|e| e.file_type().map(|t| t.is_dir()).unwrap_or(false))
            .map(|e| e.file_name().to_string_lossy().into_owned())
            .collect();
        assert_eq!(dirs.len(), 1, "expected 1 active LAN session dir");
        session_dir_name = dirs[0].clone();
        assert!(session_dir_name.starts_with("sess-"));

        // Snapshot the live session dir right after colleague ACK (simulating sudden power loss
        // before lan.stop/autosave can flush to `bao-cao.xlsx` or clean `sess-*`).
        let live_session_dir = app_data.join("lan-collab").join(&session_dir_name);
        let crash_backup_dir = root.path().join("crash-backup-sess");
        fs::create_dir_all(&crash_backup_dir).unwrap();
        for entry in fs::read_dir(&live_session_dir).unwrap() {
            let entry = entry.unwrap();
            if entry.file_type().unwrap().is_file() {
                fs::copy(entry.path(), crash_backup_dir.join(entry.file_name())).unwrap();
            }
        }

        router.shutdown();

        // Restore pre-crash disk state: original `bao-cao.xlsx` still holds "Gốc", while the
        // crashed `sess-*` dir with `.rswal` (and metadata) remains in `lan-collab/`.
        fs::write(&orig_xlsx, make_text_xlsx("Gốc")).unwrap();
        fs::create_dir_all(&live_session_dir).unwrap();
        for entry in fs::read_dir(&crash_backup_dir).unwrap() {
            let entry = entry.unwrap();
            fs::copy(entry.path(), live_session_dir.join(entry.file_name())).unwrap();
        }
    }

    // Original file on disk must STILL contain "Gốc" (crash happened before lan.stop/autosave).
    assert_eq!(
        read_a1_text(&fs::read(&orig_xlsx).unwrap()),
        "Gốc",
        "original workbook must remain unmodified after crash"
    );

    // 2. Also plant a legacy `room-legacy_sheet` directory containing a valid `.rswal` snapshot
    //    without a `lan-session.json` metadata file.
    let legacy_dir = app_data.join("lan-collab").join("room-legacy_sheet");
    fs::create_dir_all(&legacy_dir).unwrap();
    {
        let mut legacy_wb = Workbook::empty();
        let sid = legacy_wb.add_sheet("Sheet1").unwrap();
        let tid = legacy_wb.strings.intern("Bản cũ");
        {
            let sh = legacy_wb.sheet_mut(sid).unwrap();
            let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
            sh.set_cell(r0, c0, CellValue::Text(tid), None, StyleId::DEFAULT);
        }
        let mut replica = CollabReplica::new(1);
        replica.bootstrap_from_workbook(&legacy_wb, 1_798_490_000_000);
        let snap = replica.export_compacted_snapshot(&legacy_wb);
        let (mut wal, _) = WalFile::open_or_recover(
            &legacy_dir.join("legacy_sheet.rswal"),
            StorageLimits::default(),
            1_798_490_000_000,
        )
        .unwrap();
        wal.append_and_sync(
            WalRecordKind::CompactedSnapshot,
            &snap,
            1_798_490_000_100,
        )
        .unwrap();
        wal.close().unwrap();
    }

    // 3. Restart a fresh IpcRouter: startup must NOT auto-delete leftover LAN WALs, and app.getEnv
    //    must expose both crashed `sess-*` and legacy `room-*` in `recoverableLanSessions`.
    let mut router = IpcRouter::new(&app_data, None, false).unwrap();

    let env_resp = rpc_call(&mut router, "env-1", "app.getEnv", json!({}));
    assert!(env_resp.ok, "app.getEnv failed: {:?}", env_resp.error);
    let env_val = env_resp.result.unwrap();
    let lan_sessions = env_val["recoverableLanSessions"]
        .as_array()
        .expect("app.getEnv must return recoverableLanSessions array");

    assert!(
        lan_sessions
            .iter()
            .any(|s| s["sessionId"].as_str() == Some(session_dir_name.as_str())
                && s["corrupt"].as_bool() == Some(false)),
        "crashed sess-* must be listed in recoverableLanSessions: {lan_sessions:?}"
    );
    assert!(
        lan_sessions
            .iter()
            .any(|s| s["sessionId"].as_str() == Some("room-legacy_sheet")
                && s["corrupt"].as_bool() == Some(false)),
        "legacy room-* must be listed in recoverableLanSessions: {lan_sessions:?}"
    );

    // 4. Restore crashed `sess-*`: must create a NEW unsaved tab with colleague's edit,
    //    NEVER overwrite `bao-cao.xlsx`, and clean `sess-*` after restore succeeds.
    let restored = rpc_call(
        &mut router,
        "restore-1",
        "lanRecovery.restore",
        json!({ "sessionId": session_dir_name }),
    );
    assert!(
        restored.ok,
        "lanRecovery.restore failed: {:?}",
        restored.error
    );
    let restored_val = restored.result.unwrap();
    let tab = &restored_val["tab"];
    assert!(
        tab["filePath"].is_null(),
        "restored LAN session must open as a new unsaved tab (filePath == null), got: {tab}"
    );
    assert_eq!(tab["requiresSaveAs"].as_bool(), Some(true));
    assert_eq!(tab["dirty"].as_bool(), Some(true));

    let restored_bytes = decode_base64(restored_val["xlsxBase64"].as_str().unwrap());
    assert_eq!(
        read_a1_text(&restored_bytes),
        "Đồng nghiệp sửa",
        "restored tab must contain colleague's edit from .rswal"
    );
    assert_eq!(
        read_a1_text(&fs::read(&orig_xlsx).unwrap()),
        "Gốc",
        "original file on disk must NEVER be overwritten by LAN recovery"
    );
    assert!(
        !app_data.join("lan-collab").join(&session_dir_name).exists(),
        "recovered sess-* directory must be cleaned after successful restore"
    );

    // 5. Restore legacy `room-legacy_sheet` without `lan-session.json`.
    let legacy_restored = rpc_call(
        &mut router,
        "restore-2",
        "lanRecovery.restore",
        json!({ "sessionId": "room-legacy_sheet" }),
    );
    assert!(
        legacy_restored.ok,
        "legacy lanRecovery.restore failed: {:?}",
        legacy_restored.error
    );
    let legacy_val = legacy_restored.result.unwrap();
    assert!(legacy_val["tab"]["filePath"].is_null());
    assert_eq!(legacy_val["tab"]["requiresSaveAs"].as_bool(), Some(true));
    assert_eq!(legacy_val["tab"]["dirty"].as_bool(), Some(true));
    let legacy_bytes = decode_base64(legacy_val["xlsxBase64"].as_str().unwrap());
    assert_eq!(read_a1_text(&legacy_bytes), "Bản cũ");
    assert!(!legacy_dir.exists());

    // After both restores, list must be empty.
    let after_list = rpc_call(&mut router, "list-after", "lanRecovery.list", json!({}));
    assert!(after_list.ok);
    assert_eq!(
        after_list.result.unwrap()["sessions"]
            .as_array()
            .unwrap()
            .len(),
        0
    );

    router.shutdown();
}

#[test]
fn discard_lan_session_removes_scoped_dir_and_rejects_traversal_or_active_session() {
    let root = PersistentTestDir::new("lan-recovery-discard");
    let app_data = root.path().join("appdata");
    let mut router = IpcRouter::new(&app_data, None, false).unwrap();

    // Plant recovery/ marker to ensure discard can never escape lan-collab/
    let recovery_marker = app_data.join("recovery").join("precious.recovery.json");
    fs::write(&recovery_marker, b"{}").unwrap();

    // Plant two leftover dirs (one sess-* and one room-*)
    let leftover_sess = app_data
        .join("lan-collab")
        .join("sess-demo-tab-1-1000-0000000000000001");
    let leftover_room = app_data.join("lan-collab").join("room-old_demo");
    fs::create_dir_all(&leftover_sess).unwrap();
    fs::create_dir_all(&leftover_room).unwrap();
    fs::write(leftover_sess.join("demo.rswal"), b"STALE").unwrap();
    fs::write(leftover_room.join("old_demo.rswal"), b"STALE").unwrap();

    // Start a live LAN session on a new blank tab to ensure active session is protected.
    let created = rpc_call(&mut router, "new-1", "tab.new", json!({}));
    assert!(created.ok, "tab.new failed: {:?}", created.error);
    let active_tab_id = created.result.unwrap()["tab"]["tabId"].as_u64().unwrap();
    let started = rpc_call(
        &mut router,
        "lan-start",
        "lan.start",
        json!({ "tabId": active_tab_id, "loopbackOnly": true }),
    );
    assert!(started.ok, "lan.start failed: {:?}", started.error);

    let active_dir_name = fs::read_dir(app_data.join("lan-collab"))
        .unwrap()
        .filter_map(Result::ok)
        .filter(|e| e.file_type().map(|t| t.is_dir()).unwrap_or(false))
        .map(|e| e.file_name().to_string_lossy().into_owned())
        .find(|name| {
            name != "sess-demo-tab-1-1000-0000000000000001" && name != "room-old_demo"
        })
        .expect("active LAN session dir must exist");

    // Active session must NOT be listed in recoverableLanSessions.
    let listed = rpc_call(&mut router, "list-1", "lanRecovery.list", json!({}));
    assert!(listed.ok);
    let sessions = listed.result.unwrap()["sessions"]
        .as_array()
        .unwrap()
        .clone();
    assert!(
        !sessions
            .iter()
            .any(|s| s["sessionId"].as_str() == Some(active_dir_name.as_str())),
        "active running LAN session must not appear in recoverable list"
    );

    // Path traversal & invalid names must be rejected.
    for bad in ["../recovery", "..\\recovery", "sess-a/b", "not-scoped", ""] {
        let res = rpc_call(
            &mut router,
            "bad-discard",
            "lanRecovery.discard",
            json!({ "sessionId": bad }),
        );
        assert!(!res.ok, "expected discard to reject '{bad}'");
    }
    assert!(
        recovery_marker.exists(),
        "recovery/ must remain intact after traversal attempts"
    );

    // Discarding active session must be rejected.
    let active_discard = rpc_call(
        &mut router,
        "active-discard",
        "lanRecovery.discard",
        json!({ "sessionId": active_dir_name }),
    );
    assert!(
        !active_discard.ok,
        "discard must reject active running LAN session"
    );
    assert!(app_data.join("lan-collab").join(&active_dir_name).exists());

    // Discarding leftover sess-* and room-* succeeds cleanly.
    let d1 = rpc_call(
        &mut router,
        "d1",
        "lanRecovery.discard",
        json!({ "sessionId": "sess-demo-tab-1-1000-0000000000000001" }),
    );
    assert!(d1.ok, "discard sess-* failed: {:?}", d1.error);
    assert!(!leftover_sess.exists());

    let d2 = rpc_call(
        &mut router,
        "d2",
        "lanRecovery.discard",
        json!({ "sessionId": "room-old_demo" }),
    );
    assert!(d2.ok, "discard room-* failed: {:?}", d2.error);
    assert!(!leftover_room.exists());

    router.shutdown();
}

#[test]
fn readonly_stale_lan_session_lock_does_not_block_recovery() {
    let root = PersistentTestDir::new("lan-recovery-readonly-lock");
    let app_data = root.path().join("appdata");
    let sess_dir = app_data
        .join("lan-collab")
        .join("sess-readonly-tab-1-1000-0000000000000001");
    fs::create_dir_all(&sess_dir).unwrap();
    let lock_path = sess_dir.join(rspreadsheet_desktop::document_manager::LAN_SESSION_LOCK_FILE);
    fs::write(&lock_path, b"").unwrap();
    let mut perms = fs::metadata(&lock_path).unwrap().permissions();
    perms.set_readonly(true);
    fs::set_permissions(&lock_path, perms).unwrap();

    assert!(
        !rspreadsheet_desktop::document_manager::is_lan_session_locked(&sess_dir),
        "stale ReadOnly lock file without an active holder must not block crash recovery"
    );
}

/// Starts sharing an untitled workbook on this computer and returns its tab.
fn share_untitled_tab(router: &mut IpcRouter) -> u64 {
    let created = rpc_call(router, "new", "tab.new", json!({ "title": "Chung.xlsx" }));
    let tab_id = created.result.unwrap()["tab"]["tabId"].as_u64().unwrap();
    let started = rpc_call(
        router,
        "lan-start",
        "lan.start",
        json!({ "tabId": tab_id, "loopbackOnly": true, "xlsxBase64": encode_base64(&make_text_xlsx("Chung")) }),
    );
    assert!(started.ok, "lan.start failed: {:?}", started.error);
    tab_id
}

#[test]
fn staged_lan_workbook_is_kept_until_its_recovery_checkpoint_is_on_disk() {
    let workspace = PersistentTestDir::new("lan-staged-kept");
    let app_data = workspace.path().join("AppData");
    let mut router = IpcRouter::new(&app_data, None, false).unwrap();

    for checkpoint_fails in [false, true] {
        let tab_id = share_untitled_tab(&mut router);
        let recovery_dir = router.docs.recovery_dir().to_path_buf();
        let staged = recovery_dir.join(format!("lan-tab-{tab_id}.xlsx"));
        assert!(staged.is_file());
        let checkpoint = recovery_dir.join(format!("tab-{tab_id}.recovery.xlsx"));
        if checkpoint_fails {
            // A folder in the place of the checkpoint makes its write fail.
            let _ = fs::remove_file(&checkpoint);
            fs::create_dir_all(&checkpoint).unwrap();
        }
        let stopped = rpc_call(&mut router, "lan-stop", "lan.stop", json!({}));
        assert!(stopped.ok);
        assert_eq!(stopped.result.unwrap()["tab"]["tabId"], json!(tab_id));
        assert_eq!(staged.is_file(), checkpoint_fails);

        // Without a checkpoint, only the log of the session can bring the workbook back.
        let next_start = IpcRouter::new(&app_data, None, false).unwrap();
        assert_eq!(next_start.docs.list_recoverable_lan_sessions(None).unwrap().len(), usize::from(checkpoint_fails));
    }
}

#[test]
fn lan_session_log_is_kept_when_its_workbook_cannot_be_reloaded() {
    let workspace = PersistentTestDir::new("lan-reload-failed");
    let mut router = IpcRouter::new(&workspace.path().join("AppData"), None, false).unwrap();
    let log_dir = router.docs.lan_collab_dir().join("sess-test");

    for (reload_fails, tab_id) in [(true, 9999), (false, 1)] {
        fs::create_dir_all(&log_dir).unwrap();
        let saved = workspace.path().join("saved.xlsx");
        if reload_fails {
            fs::write(&saved, b"not a workbook").unwrap();
        } else {
            fs::write(&saved, make_text_xlsx("OK")).unwrap();
            rpc_call(&mut router, "new", "tab.new", json!({}));
        }
        let prepared = prepare_lan_reload_from_disk(&saved).map(Box::new);
        let outcome = router.finish_lan_reload(Some((tab_id, prepared)), Some(log_dir.clone()));
        assert_eq!(matches!(outcome, LanReload::Failed), reload_fails);
        assert_eq!(log_dir.is_dir(), reload_fails);

        let answer = router.build_lan_stop_outcome_for_host("stop".into(), 1, outcome);
        let result = answer.immediate_response.unwrap().result.unwrap();
        assert_eq!(result["reloadFailed"] == json!(true), reload_fails);
    }
}
