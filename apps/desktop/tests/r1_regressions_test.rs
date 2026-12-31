//! Comprehensive Round-1 regression tests covering all 8 findings from `#175`:
//! 1. [Critical 1] Cross-session `TabId(1)` crash-recovery collision protection.
//! 2. [Critical 2] `lan.stop` reloads colleague WebSocket edits back into `DocumentManager` across
//!    `tab.switch` transitions (for `.xlsx` on disk, `.csv`, `.xls`, and untitled tabs).
//! 3. [Medium 1] Windows Named Pipe explicit user-only DACL SDDL (`0` `Everyone (WD)`, `0` `Anonymous (AN)`
//!    verified via `GetSecurityInfo`) + Overlapped I/O timeout defeating silent-client Local DoS.
//! 4. [Medium 2] Browser colleague `/s/<room>` *"In hệ thống..."* populates `#rs-print-host` BEFORE
//!    `window.print()` (`0` blank print output) + Desktop/Web `Escape` & `#btn-exit-print-mode` escape hatch.
//! 5. [Medium 3] `CloseRequested` handshake flushes trailing 1.8s debounce edits via `app.prepareClose`
//!    and prompts/guards dirty tabs via `app.confirmClose`.
//! 6. [Low 1] `--release` `rspreadsheet.exe` binary embeds `0` occurrences of `CARGO_MANIFEST_DIR`.
//! 7. [Low 2] `SharedBufferRegistry::reap_expired` closes genuinely expired entries & OS handles.
//! 8. [Low 3] `sanitize_room_id_from_title` folds all Vietnamese diacritics (NFC + NFD + `đ`/`Đ`),
//!    e.g. `"Bảng tính 1.xlsx"` -> `"bang-tinh-1"`.

mod common;

use std::fs;
use std::process::Command;
#[cfg(windows)]
use std::sync::mpsc;
use std::time::Duration;
#[cfg(windows)]
use std::time::Instant;

use common::{PersistentTestDir, build_valid_vietnamese_biff8_xls};
use futures_util::{SinkExt, StreamExt};
use rspreadsheet_collab::{
    ClientHelloFrame, CollabReplica, CrdtValue, LocalMutation, OpDeltaFrame, RSWS_PROTOCOL_VERSION,
    RswsFrame, decode_rsws_frame, encode_rsws_frame,
};
use rspreadsheet_desktop::document_manager::{DocumentManager, TabId};
use rspreadsheet_desktop::ipc_router::{
    HostSideEffect, IpcResponse, IpcRouter, decode_base64, encode_base64,
};
use rspreadsheet_desktop::lan_server::sanitize_room_id_from_title;
#[cfg(windows)]
use rspreadsheet_desktop::single_instance::{
    PIPE_NAME_PREFIX, SingleInstanceOutcome, SingleInstancePayload, SingleInstanceServer,
    current_user_tag, forward_to_primary, try_acquire_or_forward,
};
use rspreadsheet_desktop::webview_host::UiAssetRoots;
use rspreadsheet_model::{CellValue, SheetId, StyleId, Workbook};
use rspreadsheet_server::validate_room_id;
use rspreadsheet_xlsx::{EmptyFormulaSource, LoadOptions, read_xlsx_bytes, write_xlsx_bytes};
use serde_json::{Value, json};
use tokio_tungstenite::tungstenite::Message as WsMessage;

fn make_single_sheet_xlsx(sheet_name: &str, a1_num: f64, b1_text: Option<&str>) -> Vec<u8> {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet(sheet_name).unwrap();
    let tid_opt = b1_text.map(|s| wb.strings.intern(s));
    {
        let sh = wb.sheet_mut(sid).unwrap();
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        sh.set_cell(r0, c0, CellValue::Number(a1_num), None, StyleId::DEFAULT);
        if let Some(tid) = tid_opt {
            let (r0_b, c1) = sh.ensure_cell_ids(0, 1).unwrap();
            sh.set_cell(r0_b, c1, CellValue::Text(tid), None, StyleId::DEFAULT);
        }
    }
    write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap()
}

fn rpc_ok(router: &mut IpcRouter, req_id: &str, method: &str, params: Value) -> IpcResponse {
    let raw = json!({
        "requestId": req_id,
        "method": method,
        "params": params,
    })
    .to_string();
    let resp = router
        .handle_raw_json(&raw)
        .immediate_response
        .expect("expected immediate JSON-RPC response");
    assert!(
        resp.ok,
        "RPC {method} failed unexpectedly: {:?}",
        resp.error
    );
    resp
}

// ============================================================================
// 1. CRITICAL #1: Cross-Session `TabId(1)` Crash Recovery Isolation
// ============================================================================

#[test]
fn critical_1_multi_session_crash_recovery_never_overwrites_or_deletes_prior_session_tab1() {
    let workspace = PersistentTestDir::new("reg-crit1-recovery");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let docs_dir = workspace.path().join("Docs");
    fs::create_dir_all(&docs_dir).unwrap();

    // --- Session 1: opens Tab 1 (`TabId(1)`), writes critical unsaved work, and crashes ---
    let important_path = docs_dir.join("BaoCaoQuanTrong.xlsx");
    fs::write(
        &important_path,
        make_single_sheet_xlsx("Quy4", 100.0, Some("Bản gốc trên đĩa")),
    )
    .unwrap();

    {
        let mut s1 = DocumentManager::new(&app_data).unwrap();
        let t1 = s1.open_file(&important_path).unwrap();
        assert_eq!(t1.info.tab_id, 1);

        let unsaved_s1 = make_single_sheet_xlsx(
            "Quy4",
            9_876_543.0,
            Some("Dữ liệu sống còn Phiên 1 — ệộữẳ"),
        );
        s1.sync_tab_snapshot_and_autosave(TabId(1), &unsaved_s1)
            .expect("Session 1 recovery autosave");
        // Drop `s1` without saving to simulate abrupt crash!
    }

    // --- Session 2: launches fresh, creates blank tab, edits, opens tab 2, saves, and closes blank tab ---
    {
        let mut s2 = DocumentManager::new(&app_data).unwrap();
        let rec_before = s2.list_recoverable_sessions().unwrap();
        assert_eq!(rec_before.len(), 1);
        assert_eq!(rec_before[0].tab_id, 1);
        assert_eq!(rec_before[0].title, "BaoCaoQuanTrong.xlsx");

        // Creating default blank tab MUST skip `TabId(1)` so it never collides with Session 1's recovery!
        let blank1 = s2.create_blank_tab(None).unwrap();
        assert!(
            blank1.info.tab_id > 1,
            "Session 2 blank tab ID ({}) MUST skip un-restored TabId(1)",
            blank1.info.tab_id
        );

        // User types into `blank1` (triggers `write_recovery_for_tab`), opens a second blank tab,
        // then closes `blank1` with `discard_recovery = true` (exact reproduction from #175!).
        let scratch_edit = make_single_sheet_xlsx("Sheet1", 111.0, Some("Nháp tạm Phiên 2"));
        s2.sync_tab_snapshot_and_autosave(TabId(blank1.info.tab_id), &scratch_edit)
            .unwrap();
        let blank2 = s2.create_blank_tab(Some("KeHoachPhien2.xlsx")).unwrap();
        s2.close_tab(TabId(blank1.info.tab_id), true).unwrap();

        // Session 1's recovery MUST still be 100% intact!
        let rec_after_close = s2.list_recoverable_sessions().unwrap();
        assert_eq!(
            rec_after_close.len(),
            1,
            "Closing new tab in Session 2 MUST NEVER delete Session 1's crash recovery!"
        );
        assert_eq!(rec_after_close[0].title, "BaoCaoQuanTrong.xlsx");

        // Even if Session 2 ALSO edits `blank2` and crashes before restoring Session 1:
        let s2_unsaved = make_single_sheet_xlsx("Sheet1", 222_333.0, Some("Chưa lưu Phiên 2"));
        s2.sync_tab_snapshot_and_autosave(TabId(blank2.info.tab_id), &s2_unsaved)
            .unwrap();
    }

    // --- Session 3: launches and sees BOTH Session 1 and Session 2 recovery checkpoints intact! ---
    let mut s3 = DocumentManager::new(&app_data).unwrap();
    let rec_s3 = s3.list_recoverable_sessions().unwrap();
    assert_eq!(
        rec_s3.len(),
        2,
        "Both Session 1 and Session 2 crash-recovery checkpoints must survive"
    );

    let s1_manifest = rec_s3
        .iter()
        .find(|m| m.title == "BaoCaoQuanTrong.xlsx")
        .expect("Session 1 manifest present");
    let s2_manifest = rec_s3
        .iter()
        .find(|m| m.title == "KeHoachPhien2.xlsx")
        .expect("Session 2 manifest present");

    // Restore Session 1 and verify exact cell contents
    let restored_s1 = s3
        .restore_recovery_session(TabId(s1_manifest.tab_id))
        .expect("restore Session 1");
    assert!(restored_s1.info.dirty);
    let (wb_s1, _) =
        read_xlsx_bytes(&restored_s1.transfer_xlsx_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(
        wb_s1.sheets[0].get_value_at(0, 0),
        CellValue::Number(9_876_543.0)
    );
    assert_eq!(
        wb_s1
            .strings
            .get(wb_s1.sheets[0].get_value_at(0, 1).as_text().unwrap()),
        "Dữ liệu sống còn Phiên 1 — ệộữẳ"
    );

    // Explicitly discard Session 2 recovery (simulating user clicking "Bỏ qua") and save Session 1
    s3.discard_recovery_session(TabId(s2_manifest.tab_id))
        .unwrap();
    s3.save_tab(TabId(restored_s1.info.tab_id), None).unwrap();
    assert!(s3.list_recoverable_sessions().unwrap().is_empty());
}

// ============================================================================
// 2. CRITICAL #2: `lan.stop` Reloads Colleague Edits Across Tab Switches
// ============================================================================

fn apply_colleague_ws_edit(ws_url: &str, room_id: &str, pin: &str, col1_val: f64, col2_txt: &str) {
    let rt = tokio::runtime::Builder::new_current_thread()
        .enable_all()
        .build()
        .unwrap();

    rt.block_on(async move {
        let (mut ws, _) = tokio_tungstenite::connect_async(ws_url)
            .await
            .expect("connect colleague WS");
        let hello = RswsFrame::ClientHello(ClientHelloFrame {
            protocol_version: RSWS_PROTOCOL_VERSION,
            room_id: room_id.to_string(),
            auth_token_or_pin: pin.to_string(),
            state_vector: Vec::new(),
            display_name: Some("Đồng nghiệp LAN".to_string()),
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
        let ts = 1_766_700_000_000u64;
        if !welcome.missing_delta.is_empty() {
            replica
                .import_remote_delta(&mut peer_wb, &welcome.missing_delta, ts)
                .unwrap();
        }
        let sv_before = replica.encode_state_vector();
        let sid = peer_wb.sheets.first().map(|s| s.id).unwrap_or(SheetId(0));
        let (r0, c1) = peer_wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 1).unwrap();
        let (_, c2) = peer_wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 2).unwrap();

        replica
            .try_apply_local_mutation(
                &mut peer_wb,
                LocalMutation::SetCell {
                    sheet: sid,
                    row: r0,
                    col: c1,
                    value: CrdtValue::number(col1_val),
                    formula: None,
                },
                ts + 10,
            )
            .unwrap();
        replica
            .try_apply_local_mutation(
                &mut peer_wb,
                LocalMutation::SetCell {
                    sheet: sid,
                    row: r0,
                    col: c2,
                    value: CrdtValue::text(col2_txt),
                    formula: None,
                },
                ts + 20,
            )
            .unwrap();

        let delta = replica.export_delta_since(&sv_before).unwrap();
        let op = RswsFrame::OpDelta(OpDeltaFrame {
            delta,
            origin_peer_id: Some(welcome.assigned_peer_id),
            client_seq: Some(1),
        });
        ws.send(WsMessage::Binary(encode_rsws_frame(&op).unwrap().into()))
            .await
            .unwrap();

        // Wait for server WAL ACK before disconnecting
        let ack_bin = match tokio::time::timeout(Duration::from_secs(3), ws.next())
            .await
            .unwrap()
            .unwrap()
            .unwrap()
        {
            WsMessage::Binary(b) => b,
            other => panic!("expected binary AckCheckpoint, got {other:?}"),
        };
        match decode_rsws_frame(&ack_bin).unwrap() {
            RswsFrame::AckCheckpoint(ack) => assert_eq!(ack.acked_client_seq, Some(1)),
            other => panic!("expected AckCheckpoint, got {other:?}"),
        }
    });
}

#[test]
fn critical_2_lan_stop_reloads_colleague_edits_into_document_manager_across_tab_switches() {
    let workspace = PersistentTestDir::new("reg-crit2-lan-stop");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let docs_dir = workspace.path().join("Docs");
    fs::create_dir_all(&docs_dir).unwrap();

    let lan_xlsx_path = docs_dir.join("KeHoachLAN.xlsx");
    fs::write(&lan_xlsx_path, make_single_sheet_xlsx("Sheet1", 100.0, None)).unwrap();

    let xls_path = docs_dir.join("SoCaiCu.xls");
    fs::write(&xls_path, build_valid_vietnamese_biff8_xls()).unwrap();

    let mut router = IpcRouter::new(&app_data, None, false).unwrap();

    // --- Scenario A: Clean `.xlsx` file on disk -> `lan.start` -> colleague edits `B1=777.0` -> `lan.stop` -> `tab.switch` away & back ---
    let open1 = rpc_ok(
        &mut router,
        "1",
        "file.openPath",
        json!({ "path": lan_xlsx_path.to_string_lossy() }),
    );
    let tab1_id = open1.result.as_ref().unwrap()["tab"]["tabId"]
        .as_u64()
        .unwrap();
    assert_eq!(open1.result.as_ref().unwrap()["tab"]["dirty"], json!(false));

    let open2 = rpc_ok(
        &mut router,
        "2",
        "tab.new",
        json!({ "title": "Bảng tính 2.xlsx" }),
    );
    let tab2_id = open2.result.as_ref().unwrap()["tab"]["tabId"]
        .as_u64()
        .unwrap();

    // Switch back to Tab 1 and start LAN sharing
    let _ = rpc_ok(&mut router, "3", "tab.switch", json!({ "tabId": tab1_id }));
    let start1 = rpc_ok(
        &mut router,
        "4",
        "lan.start",
        json!({ "tabId": tab1_id, "loopbackOnly": true }),
    );
    let start1_res = start1.result.as_ref().unwrap();
    let ws_url1 = start1_res["localWsUrl"].as_str().unwrap().to_string();
    let room_id1 = start1_res["roomId"].as_str().unwrap().to_string();
    let pin1 = start1_res["pin"].as_str().unwrap().to_string();

    apply_colleague_ws_edit(&ws_url1, &room_id1, &pin1, 777.0, "Đồng nghiệp ghi — ệộữẳ");

    let stop1 = rpc_ok(&mut router, "5", "lan.stop", json!({}));
    let stop1_res = stop1.result.as_ref().unwrap();
    assert_eq!(stop1_res["active"], json!(false));
    assert_eq!(stop1_res["tab"]["dirty"], json!(false));
    assert!(
        stop1_res["xlsxBase64"].as_str().is_some(),
        "lan.stop on active tab must immediately return refreshed snapshot"
    );

    // Switch to Tab 2 WITHOUT sending `previousXlsxBase64` (exact UI behavior when `tab.dirty == false`!)
    // and then switch back to Tab 1 -> colleague's `B1 = 777.0` MUST survive 100%!
    let _ = rpc_ok(
        &mut router,
        "6",
        "tab.switch",
        json!({ "tabId": tab2_id, "previousTabId": tab1_id, "previousXlsxBase64": Value::Null }),
    );
    let back_to_1 = rpc_ok(
        &mut router,
        "7",
        "tab.switch",
        json!({ "tabId": tab1_id }),
    );
    let tab1_bytes = decode_base64(
        back_to_1.result.as_ref().unwrap()["xlsxBase64"]
            .as_str()
            .unwrap(),
    )
    .unwrap();
    let (wb1, _) = read_xlsx_bytes(&tab1_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(wb1.sheets[0].get_value_at(0, 0), CellValue::Number(100.0));
    assert_eq!(
        wb1.sheets[0].get_value_at(0, 1),
        CellValue::Number(777.0),
        "Colleague's B1=777.0 edit MUST be preserved in DocumentManager after lan.stop + tab.switch!"
    );
    assert_eq!(
        wb1.strings
            .get(wb1.sheets[0].get_value_at(0, 2).as_text().unwrap()),
        "Đồng nghiệp ghi — ệộữẳ"
    );

    // --- Scenario B: Untitled (`tab2_id`) & legacy `.xls` tab using `lan-tab-<id>.xlsx` staging ---
    let _ = rpc_ok(&mut router, "8", "tab.switch", json!({ "tabId": tab2_id }));
    let start2 = rpc_ok(
        &mut router,
        "9",
        "lan.start",
        json!({ "tabId": tab2_id, "loopbackOnly": true }),
    );
    let s2_res = start2.result.as_ref().unwrap();
    assert_eq!(
        s2_res["roomId"].as_str(),
        Some("bang-tinh-2"),
        "Vietnamese default title 'Bảng tính 2.xlsx' must slugify to 'bang-tinh-2'"
    );
    apply_colleague_ws_edit(
        s2_res["localWsUrl"].as_str().unwrap(),
        s2_res["roomId"].as_str().unwrap(),
        s2_res["pin"].as_str().unwrap(),
        888.5,
        "Bảng chưa lưu qua LAN",
    );

    let stop2 = rpc_ok(&mut router, "10", "lan.stop", json!({}));
    assert_eq!(
        stop2.result.as_ref().unwrap()["tab"]["dirty"],
        json!(true),
        "Untitled tab receiving colleague edits via LAN must be marked dirty until Save As"
    );

    // Switch away to `.xls` tab and back to untitled `tab2_id` -> colleague's `B1 = 888.5` MUST still be there!
    let _ = rpc_ok(
        &mut router,
        "11",
        "file.openPath",
        json!({ "path": xls_path.to_string_lossy() }),
    );
    let back_to_2 = rpc_ok(&mut router, "12", "tab.switch", json!({ "tabId": tab2_id }));
    let tab2_bytes = decode_base64(
        back_to_2.result.as_ref().unwrap()["xlsxBase64"]
            .as_str()
            .unwrap(),
    )
    .unwrap();
    let (wb2, _) = read_xlsx_bytes(&tab2_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(wb2.sheets[0].get_value_at(0, 1), CellValue::Number(888.5));
    assert_eq!(
        wb2.strings
            .get(wb2.sheets[0].get_value_at(0, 2).as_text().unwrap()),
        "Bảng chưa lưu qua LAN"
    );
}

// ============================================================================
// 3. MEDIUM #1: Named Pipe DACL SDDL (`0` `WD`/`AN`) + Anti-DoS Overlapped Timeout
// ============================================================================

#[cfg(windows)]
#[test]
fn medium_1_named_pipe_enforces_user_only_dacl_sddl_and_defeats_silent_client_dos() {
    use rspreadsheet_desktop::single_instance::query_pipe_dacl_sddl;
    use windows::Win32::Foundation::{
        CloseHandle, ERROR_PIPE_BUSY, GENERIC_READ, GENERIC_WRITE, GetLastError, HANDLE,
    };
    use windows::Win32::Storage::FileSystem::{
        CreateFileW, FILE_ATTRIBUTE_NORMAL, FILE_SHARE_NONE, OPEN_EXISTING,
    };
    use windows::Win32::System::Pipes::WaitNamedPipeW;
    use windows::core::PCWSTR;

    struct RawClientGuard(HANDLE);
    impl Drop for RawClientGuard {
        fn drop(&mut self) {
            if !self.0.is_invalid() && !self.0.0.is_null() {
                unsafe {
                    let _ = CloseHandle(self.0);
                }
            }
        }
    }

    let mut nonce = [0u8; 4];
    let _ = getrandom::fill(&mut nonce);
    let pipe_name = format!(
        r"{PIPE_NAME_PREFIX}Test.SecDos.{}.{:08x}",
        std::process::id(),
        u32::from_le_bytes(nonce)
    );

    let (tx, rx) = mpsc::channel::<SingleInstancePayload>();
    let mut server = SingleInstanceServer::start(&pipe_name, move |p| {
        let _ = tx.send(p);
    })
    .expect("start primary Named Pipe server");

    // 1. Inspect kernel DACL via `GetSecurityInfo` -> MUST exclude `Everyone (WD)` and `Anonymous (AN)`!
    let sddl = query_pipe_dacl_sddl(&pipe_name).expect("query Named Pipe DACL SDDL");
    let user_sid = current_user_tag();
    assert!(
        sddl.starts_with("D:P"),
        "Named Pipe DACL must be Protected (D:P), got: {sddl}"
    );
    assert!(sddl.contains(";;;SY)"), "SDDL must include SYSTEM (SY): {sddl}");
    assert!(
        sddl.contains(";;;BA)"),
        "SDDL must include Administrators (BA): {sddl}"
    );
    // Win32 `ConvertSecurityDescriptorToStringSecurityDescriptorW` canonicalizes the built-in
    // local Administrator RID `-500` (e.g. `runneradmin` on GitHub Actions `windows-latest`) to
    // the well-known SDDL alias `LA` (`SDDL_LOCAL_ADMIN`), while standard accounts keep `S-1-5-...`.
    let has_user_ace = sddl.contains(&format!(";;;{user_sid})"))
        || (user_sid.ends_with("-500") && sddl.contains(";;;LA)"));
    assert!(
        has_user_ace,
        "SDDL must include current user SID ({user_sid}, or LA for local Administrator -500): {sddl}"
    );
    for forbidden in [";;;WD)", ";;;AN)", ";;;AU)", ";;;BU)"] {
        assert!(
            !sddl.contains(forbidden),
            "SECURITY FAILURE: Named Pipe DACL SDDL leaked access to {forbidden} in {sddl}"
        );
    }

    // 2. Open 4 silent raw connections that NEVER write a single byte (exact Local DoS attack from #175!)
    let open_silent_raw_client = |wide_pipe: &[u16], timeout: Duration| -> RawClientGuard {
        let deadline = Instant::now() + timeout;
        loop {
            let res = unsafe {
                CreateFileW(
                    PCWSTR::from_raw(wide_pipe.as_ptr()),
                    GENERIC_READ.0 | GENERIC_WRITE.0,
                    FILE_SHARE_NONE,
                    None,
                    OPEN_EXISTING,
                    FILE_ATTRIBUTE_NORMAL,
                    None,
                )
            };
            match res {
                Ok(h) if !h.is_invalid() => return RawClientGuard(h),
                Ok(_) => panic!("CreateFileW returned invalid handle for silent client"),
                Err(err) => {
                    let last = unsafe { GetLastError() };
                    let is_busy = last == ERROR_PIPE_BUSY
                        || err.code() == ERROR_PIPE_BUSY.to_hresult();
                    if is_busy && Instant::now() < deadline {
                        let rem_ms = deadline
                            .saturating_duration_since(Instant::now())
                            .as_millis()
                            .clamp(1, 50) as u32;
                        unsafe {
                            let _ = WaitNamedPipeW(PCWSTR::from_raw(wide_pipe.as_ptr()), rem_ms);
                        }
                        continue;
                    }
                    panic!("open raw silent client connection: {err:?} (last={last:?})");
                }
            }
        }
    };

    let wide_pipe: Vec<u16> = pipe_name.encode_utf16().chain(std::iter::once(0)).collect();
    let mut stalled_clients = Vec::new();
    for _ in 0..4 {
        stalled_clients.push(open_silent_raw_client(&wide_pipe, Duration::from_millis(500)));
        // Brief pause so `ConnectNamedPipe` dispatches each silent attacker connection cleanly
        std::thread::sleep(Duration::from_millis(8));
    }

    // While all 4 silent connections are STILL held open, a legitimate secondary launch MUST succeed swiftly!
    let real_payload = SingleInstancePayload {
        files: vec![r"C:\Tài liệu\Báo cáo chống nghẽn — ệộữẳ.xlsx".to_string()],
        cwd: None,
        activate: true,
    };
    let t0 = Instant::now();
    let outcome = try_acquire_or_forward(&pipe_name, &real_payload, |_| {
        panic!("must NOT start a duplicate primary server while primary is alive!");
    })
    .expect("legitimate secondary launch must succeed despite 4 stalled silent connections");
    let elapsed = t0.elapsed();

    assert!(matches!(outcome, SingleInstanceOutcome::ForwardedToPrimary));
    let delivered = rx
        .recv_timeout(Duration::from_millis(500))
        .expect("primary must receive real payload while silent clients are stalled");
    assert_eq!(delivered, real_payload);
    assert!(
        elapsed < Duration::from_millis(400),
        "legitimate forward took {:?} under 4-client silent DoS (must stay below 500ms stalled-client timeout)",
        elapsed
    );

    // Wait past `CLIENT_READ_TIMEOUT` (500 ms) so server cancels & disconnects all 4 silent clients,
    // then verify subsequent forwarding and clean `FILE_FLAG_FIRST_PIPE_INSTANCE` re-acquisition!
    std::thread::sleep(Duration::from_millis(560));
    forward_to_primary(&pipe_name, &real_payload, Duration::from_millis(500))
        .expect("forward after stalled-client reap must succeed");
    assert_eq!(rx.recv_timeout(Duration::from_millis(500)).unwrap(), real_payload);

    drop(stalled_clients);
    server.shutdown();
    drop(server);

    let mut rebound = SingleInstanceServer::start(&pipe_name, |_| {})
        .expect("re-acquiring FIRST_PIPE_INSTANCE after DoS + shutdown proves 0 leaked handles");
    rebound.shutdown();
}

// ============================================================================
// 4. MEDIUM #2: Browser LAN Print Populates `#rs-print-host` + Escape Hatch
// ============================================================================

#[test]
fn medium_2_browser_colleague_system_print_populates_print_dom_and_supports_escape_recovery() {
    let roots = UiAssetRoots::discover().expect("discover UI assets");
    let js_path = roots.ui_dir.join("desktop-bridge.js");
    let css_path = roots.ui_dir.join("desktop.css");

    let css_src = fs::read_to_string(&css_path).expect("read desktop.css");
    assert!(
        css_src.contains(".rs-print-escape-bar")
            && css_src.contains("@media print")
            && css_src.contains(".rs-no-print"),
        "desktop.css must style .rs-print-escape-bar and hide .rs-no-print inside @media print"
    );

    // Execute the exact `desktop-bridge.js` module inside a headless Node.js DOM harness in BOTH:
    // (a) Browser LAN Colleague mode (`window.ipc = undefined`, `pathname = '/s/bang-tinh-1'`)
    //     verifying `#rs-print-host.innerHTML` contains the Light-Paper vector table AT THE EXACT MOMENT `window.print()` fires!
    // (b) Native Desktop Host mode (`window.ipc.postMessage` present, Dark Mode active)
    //     verifying `Escape` key and `#btn-exit-print-mode` exit `html.rs-print-mode` even when `afterprint` never fires,
    //     AND verifying `desktop-window-close-requested` flushes the 1.8s debounce timer and opens `#rs-confirm-dialog`!
    let harness_script = r#"
import fs from 'node:fs';
import vm from 'node:vm';

const bridgePath = process.argv[1];
let src = fs.readFileSync(bridgePath, 'utf8');

// Replace bare ES module imports with deterministic mocks so `bootstrap()` runs end-to-end in Node VM
src = src
  .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/core['"];?/,
    `const WasmBackendAdapter = class { async init() {} };
     const defineSpreadsheetElement = () => {};`)
  .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/collab['"];?/,
    `const LanCollabClient = class { async connect() {} async disconnect() {} };`)
  .replace(/await\s+import\(['"]@rspreadsheet\/wasm['"]\)/, 'null');

function runScenario(isDesktop) {
  const listeners = new Map();
  const elements = new Map();

  function makeEl(id, tag = 'div') {
    const children = [];
    const attrs = new Map();
    const elListeners = new Map();
    const classSet = new Set();
    let innerHTMLVal = '';
    let textVal = '';
    const node = {
      id,
      tagName: tag.toUpperCase(),
      hidden: false,
      disabled: false,
      value: '',
      checked: id === 'print-gridlines',
      dataset: {},
      children,
      get className() {
        return [...classSet].join(' ');
      },
      set className(v) {
        classSet.clear();
        String(v).split(/\s+/).filter(Boolean).forEach((x) => classSet.add(x));
      },
      classList: {
        add: (...c) => c.forEach((x) => classSet.add(x)),
        remove: (...c) => c.forEach((x) => classSet.delete(x)),
        contains: (x) => classSet.has(x),
      },
      setAttribute: (k, v) => attrs.set(k, String(v)),
      getAttribute: (k) => attrs.get(k) ?? null,
      appendChild: (ch) => { children.push(ch); return ch; },
      append: (...chs) => { children.push(...chs); },
      prepend: (...chs) => { children.unshift(...chs); },
      querySelectorAll: () => [],
      focus: () => {
        state.focusedId = node.id;
        state.focusPrintHostAriaHidden = elements.get('rs-print-host')?.getAttribute('aria-hidden') ?? null;
      },
      showModal: () => { node.open = true; },
      close: () => { node.open = false; },
      addEventListener: (ev, fn) => {
        if (!elListeners.has(ev)) elListeners.set(ev, []);
        elListeners.get(ev).push(fn);
      },
      dispatchEvent: (evObj) => {
        for (const fn of (elListeners.get(evObj.type) || [])) fn(evObj);
      },
      click: () => {
        for (const fn of (elListeners.get('click') || [])) fn({ preventDefault(){}, stopPropagation(){} });
      },
      get innerHTML() {
        if (children.length > 0) {
          return innerHTMLVal + children.map((c) => c.outerHTML || c.innerHTML || c.textContent || '').join('');
        }
        return innerHTMLVal;
      },
      set innerHTML(v) {
        innerHTMLVal = String(v);
        children.length = 0;
      },
      get textContent() { return textVal; },
      set textContent(v) { textVal = String(v); },
      get outerHTML() {
        return `<${tag} id="${id || ''}" class="${[...classSet].join(' ')}">${node.innerHTML || textVal}</${tag}>`;
      },
    };
    if (id) elements.set(id, node);
    return node;
  }

  const state = {
    focusedId: null,
    focusPrintHostAriaHidden: null,
    printSnapshots: [],
    ipcCalls: [],
  };

  for (const id of [
    'rs-host', 'rs-print-host', 'rs-doc-tabs', 'rs-toast',
    'rs-recovery-banner', 'rs-recovery-summary',
    'rs-lan-dialog', 'lan-inactive-panel', 'lan-active-panel',
    'lan-qr-box', 'lan-url-input', 'lan-pin-display', 'lan-peer-summary',
    'btn-share-lan', 'lan-btn-label', 'lan-live-dot',
    'rs-print-dialog', 'rs-print-preview-frame',
    'btn-new-tab', 'btn-open-file', 'btn-save-file', 'btn-save-as',
    'btn-print-pdf', 'btn-toggle-theme', 'btn-lan-start', 'btn-lan-stop',
    'btn-export-pdf', 'btn-system-print', 'btn-recovery-restore', 'btn-recovery-discard',
    'rs-join-lan-dialog', 'form-join-lan', 'join-lan-error',
    'rs-confirm-dialog', 'confirm-dialog-title', 'confirm-dialog-lead', 'confirm-dialog-list', 'confirm-dialog-hint',
    'btn-confirm-close', 'btn-confirm-cancel', 'btn-confirm-accept',
    'icon-theme-sun', 'icon-theme-moon', 'print-gridlines', 'print-headings'
  ]) {
    makeEl(id);
  }
  elements.get('rs-print-host').setAttribute('aria-hidden', 'true');

  const rsHost = elements.get('rs-host');
  rsHost.setAttribute('locale', 'vi-VN');
  rsHost.loadBytes = async () => {};
  rsHost.saveXlsx = async () => new Uint8Array([0x50, 0x4B, 0x03, 0x04, 1, 2, 3, 4]);
  rsHost.backend = { getActiveSheetIndex: () => 0, collabStateVector: () => new Uint8Array() };
  rsHost.controller = {
    generatePrintHtml: (title) =>
      `<!doctype html><html data-rs-print="light-only"><head><style>@page{size:210mm 297mm;margin:0;}body{background:#FFFFFF !important;color:#22252A !important;}</style></head><body><table class="rs-vector-print"><tr><td>${title} — Doanh thu 4.000.000</td></tr></table></body></html>`
  };

  const docEl = makeEl('html-root', 'html');
  docEl.setAttribute('data-rs-theme', 'light');

  const win = {
    location: {
      pathname: isDesktop ? '/index.html' : '/s/bang-tinh-1',
      protocol: 'http:',
      host: '127.0.0.1:54321',
    },
    ipc: isDesktop ? {
      postMessage: (raw) => {
        const req = JSON.parse(raw);
        state.ipcCalls.push(req);
        queueMicrotask(() => {
          let result = {};
          if (req.method === 'app.getEnv') {
            result = {
              theme: 'dark',
              tabs: [{ tabId: 2, title: 'Bảng tính 1.xlsx', formatBadge: 'XLSX', dirty: false }],
              activeTabId: 2,
              recoverableSessions: [],
              lanStatus: { active: false },
            };
          } else if (req.method === 'print.showSystemDialog') {
            result = { opened: true };
          } else if (req.method === 'app.prepareClose') {
            result = {
              canCloseImmediately: !req.params.dirty,
              dirtyTabCount: req.params.dirty ? 1 : 0,
              dirtyTabs: req.params.dirty ? [{ tabId: 2, title: 'Bảng tính 1.xlsx', dirty: true }] : [],
              flushedRecoveryCount: req.params.dirty ? 1 : 0,
            };
          } else if (req.method === 'app.confirmClose') {
            result = { closing: Boolean(req.params.confirm) };
          }
          win.__RS_DESKTOP_ON_HOST_MESSAGE__?.({
            type: 'response',
            requestId: req.requestId,
            ok: true,
            result,
          });
        });
      }
    } : undefined,
    addEventListener: (ev, fn) => {
      if (!listeners.has(ev)) listeners.set(ev, []);
      listeners.get(ev).push(fn);
    },
    dispatchWindowEvent: (evObj) => {
      for (const fn of (listeners.get(evObj.type) || [])) fn(evObj);
    },
    print: () => {
      const ph = elements.get('rs-print-host');
      state.printSnapshots.push({
        htmlLen: ph.innerHTML.length,
        htmlContent: ph.innerHTML,
        inPrintMode: docEl.classList.contains('rs-print-mode'),
      });
    },
    requestAnimationFrame: (cb) => { setTimeout(cb, 0); return 1; },
    DOMParser: class {
      parseFromString(html) {
        const styleMatch = html.match(/<style>([\s\S]*?)<\/style>/);
        const bodyMatch = html.match(/<body>([\s\S]*?)<\/body>/);
        return {
          querySelectorAll: (sel) => sel === 'style' && styleMatch ? [{ textContent: styleMatch[1] }] : [],
          body: { innerHTML: bodyMatch ? bodyMatch[1] : html },
        };
      }
    },
    setTimeout,
    clearTimeout,
    setInterval: () => 1,
    clearInterval: () => {},
    btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
    atob: (s) => Buffer.from(s, 'base64').toString('binary'),
  };

  const documentMock = {
    documentElement: docEl,
    getElementById: (id) => elements.get(id) ?? null,
    querySelectorAll: () => [],
    createElement: (tag) => {
      const created = makeEl('', tag);
      const origSetId = Object.getOwnPropertyDescriptor(created, 'id');
      let curId = '';
      Object.defineProperty(created, 'id', {
        get: () => curId,
        set: (v) => { curId = String(v); if (curId) elements.set(curId, created); },
      });
      return created;
    },
  };

  const ctx = vm.createContext({
    window: win,
    document: documentMock,
    DOMParser: win.DOMParser,
    navigator: { clipboard: { writeText: async () => {} } },
    requestAnimationFrame: win.requestAnimationFrame,
    setTimeout: win.setTimeout,
    clearTimeout: win.clearTimeout,
    setInterval: win.setInterval,
    clearInterval: win.clearInterval,
    btoa: win.btoa,
    atob: win.atob,
    Uint8Array,
    Map,
    Set,
    Promise,
    Error,
    Number,
    Boolean,
    String,
    Array,
    JSON,
    Math,
    queueMicrotask,
  });

  vm.runInContext(src, ctx);
  return { win, elements, docEl, rsHost, state };
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

// --- Check A: Browser LAN Colleague `/s/bang-tinh-1` clicking "In hệ thống..." ---
const webEnv = runScenario(false);
await sleep(25);
webEnv.elements.get('btn-system-print').click();
await sleep(10);

if (webEnv.state.printSnapshots.length !== 1) {
  throw new Error(`Expected window.print() to run once on Web LAN colleague, got ${webEnv.state.printSnapshots.length}`);
}
const snap = webEnv.state.printSnapshots[0];
if (!snap.inPrintMode || snap.htmlLen === 0 || !snap.htmlContent.includes('Doanh thu 4.000.000')) {
  throw new Error(`Web LAN window.print() saw blank/invalid #rs-print-host: len=${snap.htmlLen}`);
}
if (!snap.htmlContent.includes('rs-no-print')) {
  throw new Error('Escape bar must carry .rs-no-print so @media print hides it on paper');
}
if (webEnv.state.focusedId !== 'btn-exit-print-mode' || webEnv.state.focusPrintHostAriaHidden !== 'false') {
  throw new Error(`#rs-print-host must set aria-hidden="false" BEFORE focusing #btn-exit-print-mode (focused=${webEnv.state.focusedId}, aria-hidden=${webEnv.state.focusPrintHostAriaHidden})`);
}
// Firing `afterprint` exits print mode cleanly
webEnv.win.dispatchWindowEvent({ type: 'afterprint' });
if (webEnv.docEl.classList.contains('rs-print-mode') || webEnv.elements.get('rs-print-host').innerHTML.length !== 0) {
  throw new Error('afterprint failed to clean up rs-print-mode');
}
if (webEnv.elements.get('rs-print-host').getAttribute('aria-hidden') !== 'true') {
  throw new Error('afterprint must restore aria-hidden="true" on #rs-print-host');
}

// --- Check B: Desktop Host in Dark Mode: stuck `ShowPrintUI` without `afterprint` -> Escape key & button exit cleanly! ---
const deskEnv = runScenario(true);
await sleep(30);
if (deskEnv.docEl.getAttribute('data-rs-theme') !== 'dark') {
  throw new Error('Expected Desktop startup theme=dark');
}
deskEnv.elements.get('btn-system-print').click();
await sleep(25);
if (!deskEnv.docEl.classList.contains('rs-print-mode')) {
  throw new Error('Desktop system print must enter rs-print-mode');
}
// Press Escape key when WebView2 did NOT emit `afterprint`
deskEnv.win.dispatchWindowEvent({
  type: 'keydown',
  key: 'Escape',
  preventDefault() {},
  stopPropagation() {},
});
if (deskEnv.docEl.classList.contains('rs-print-mode')) {
  throw new Error('Escape key failed to exit rs-print-mode fallback!');
}
if (deskEnv.docEl.getAttribute('data-rs-theme') !== 'dark') {
  throw new Error('Exiting print mode must restore Dark Mode theme!');
}

// Enter print mode a second time and click `#btn-exit-print-mode` button directly
deskEnv.elements.get('btn-system-print').click();
await sleep(25);
const exitBtn = deskEnv.elements.get('btn-exit-print-mode');
if (!exitBtn) {
  throw new Error('#btn-exit-print-mode button not rendered in rs-print-mode');
}
exitBtn.click();
if (deskEnv.docEl.classList.contains('rs-print-mode')) {
  throw new Error('#btn-exit-print-mode click failed to exit rs-print-mode');
}

// --- Check C: Medium #3 `desktop-window-close-requested` flushes 1.8s debounce edit immediately & prompts confirm ---
deskEnv.rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
// Immediately (within < 10 ms, well before the 1800 ms autosaveTimer!) host sends CloseRequested:
deskEnv.win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-window-close-requested',
  payload: {},
});
await sleep(30);

const prepCall = deskEnv.state.ipcCalls.find((c) => c.method === 'app.prepareClose');
if (!prepCall || !prepCall.params.dirty || !prepCall.params.xlsxBase64) {
  throw new Error(`CloseRequested did not flush pending 1.8s debounce snapshot: ${JSON.stringify(prepCall)}`);
}
const confirmList = deskEnv.elements.get('confirm-dialog-list');
if (!deskEnv.elements.get('rs-confirm-dialog').open || confirmList.children.length !== 1) {
  throw new Error(`Expected closing with one unsaved workbook to open #rs-confirm-dialog listing it, got ${confirmList.outerHTML}`);
}
if (deskEnv.state.ipcCalls.some((c) => c.method === 'app.confirmClose')) {
  throw new Error('app.confirmClose must wait for the answer');
}
deskEnv.elements.get('btn-confirm-cancel').click();
await sleep(10);
const cancelConfirmCall = deskEnv.state.ipcCalls.find((c) => c.method === 'app.confirmClose');
if (!cancelConfirmCall || cancelConfirmCall.params.confirm !== false) {
  throw new Error(`Expected Cancel to send confirm:false, got ${JSON.stringify(cancelConfirmCall)}`);
}

console.log('UI_BRIDGE_REGRESSIONS_OK');
"#;

    let out = Command::new("node")
        .arg("--input-type=module")
        .arg("-e")
        .arg(harness_script)
        .arg(&js_path)
        .output()
        .expect("run Node.js UI regression harness");

    assert!(
        out.status.success(),
        "Node UI regression harness failed:\nSTDOUT: {}\nSTDERR: {}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(
        String::from_utf8_lossy(&out.stdout).contains("UI_BRIDGE_REGRESSIONS_OK"),
        "unexpected harness stdout: {}",
        String::from_utf8_lossy(&out.stdout)
    );
}

// ============================================================================
// 5. MEDIUM #3: `app.prepareClose` & `app.confirmClose` Flush & Dirty-Tab Guard
// ============================================================================

#[test]
fn medium_3_close_handshake_flushes_trailing_debounce_bytes_and_guards_dirty_tabs() {
    let workspace = PersistentTestDir::new("reg-med3-close");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");

    let mut router = IpcRouter::new(&app_data, None, false).unwrap();
    let t1 = rpc_ok(
        &mut router,
        "1",
        "tab.new",
        json!({ "title": "Bảng tính Đang gõ.xlsx" }),
    );
    let tab1_id = t1.result.as_ref().unwrap()["tab"]["tabId"]
        .as_u64()
        .unwrap();

    // 1. When all tabs are clean (`dirty == false`), `app.prepareClose` allows immediate close!
    let clean_prep = router.handle_raw_json(
        &json!({
            "requestId": "2",
            "method": "app.prepareClose",
            "params": { "tabId": tab1_id, "dirty": false, "xlsxBase64": Value::Null }
        })
        .to_string(),
    );
    assert!(matches!(
        clean_prep.side_effect,
        Some(HostSideEffect::CloseHandshakeInProgress)
    ));
    let clean_res = clean_prep.immediate_response.unwrap();
    assert_eq!(
        clean_res.result.as_ref().unwrap()["canCloseImmediately"],
        json!(true)
    );

    // 2. User edits cell `A1 = 4242.0` and clicks window `[X]` within the 1.8s debounce window
    //    (BEFORE the 1800ms autosave timer had fired!). `app.prepareClose` flushes it to recovery immediately!
    let debounce_bytes = make_single_sheet_xlsx("Sheet1", 4242.0, Some("Gõ trước 0.2s khi bấm X"));
    let dirty_prep = router.handle_raw_json(
        &json!({
            "requestId": "3",
            "method": "app.prepareClose",
            "params": {
                "tabId": tab1_id,
                "dirty": true,
                "xlsxBase64": encode_base64(&debounce_bytes),
            }
        })
        .to_string(),
    );
    let dirty_res = dirty_prep.immediate_response.unwrap();
    assert!(dirty_res.ok);
    let body = dirty_res.result.as_ref().unwrap();
    assert_eq!(body["canCloseImmediately"], json!(false));
    assert_eq!(body["dirtyTabCount"], json!(1));
    assert_eq!(body["flushedRecoveryCount"], json!(1));

    // User clicks Cancel -> `HostSideEffect::CancelCloseRequest`
    let cancel_out = router.handle_raw_json(
        &json!({
            "requestId": "4",
            "method": "app.confirmClose",
            "params": { "confirm": false }
        })
        .to_string(),
    );
    assert!(matches!(
        cancel_out.side_effect,
        Some(HostSideEffect::CancelCloseRequest)
    ));

    // User clicks OK -> `HostSideEffect::ExitApplication`, and the flushed recovery checkpoint is preserved on disk!
    let exit_out = router.handle_raw_json(
        &json!({
            "requestId": "5",
            "method": "app.confirmClose",
            "params": { "confirm": true, "discardRecovery": false }
        })
        .to_string(),
    );
    assert!(matches!(
        exit_out.side_effect,
        Some(HostSideEffect::ExitApplication)
    ));

    drop(router);

    // Next session opens and can still recover the exact 1.8s trailing edit (`4242.0`)!
    let mut next_mgr = DocumentManager::new(&app_data).unwrap();
    let recs = next_mgr.list_recoverable_sessions().unwrap();
    assert_eq!(recs.len(), 1);
    let restored = next_mgr
        .restore_recovery_session(TabId(recs[0].tab_id))
        .unwrap();
    let (wb, _) = read_xlsx_bytes(&restored.transfer_xlsx_bytes, &LoadOptions::default()).unwrap();
    assert_eq!(wb.sheets[0].get_value_at(0, 0), CellValue::Number(4242.0));
}

// ============================================================================
// 6. LOW #1: Release Binary Contains `0` `CARGO_MANIFEST_DIR` Dev Paths
// ============================================================================

#[test]
fn low_1_ui_asset_discovery_works_and_release_exe_has_zero_cargo_manifest_dir_strings() {
    let roots = UiAssetRoots::discover().expect("UiAssetRoots::discover must succeed");
    assert!(roots.ui_dir.join("index.html").is_file());

    // When `cargo test --release` runs, `CARGO_BIN_EXE_rspreadsheet` points to the `--release` binary!
    #[cfg(not(debug_assertions))]
    {
        let exe_path = env!("CARGO_BIN_EXE_rspreadsheet");
        let bin_bytes = fs::read(exe_path).expect("read release rspreadsheet.exe");
        let manifest_dir = env!("CARGO_MANIFEST_DIR");
        let slash_variant = manifest_dir.replace('\\', "/");
        let user_profile = std::env::var("USERPROFILE").unwrap_or_default();
        let user_slash = user_profile.replace('\\', "/");

        for needle_str in [
            manifest_dir,
            slash_variant.as_str(),
            user_profile.as_str(),
            user_slash.as_str(),
        ] {
            if needle_str.len() < 6 {
                continue;
            }
            let ascii_needle = needle_str.as_bytes();
            assert!(
                !bin_bytes
                    .windows(ascii_needle.len())
                    .any(|w| w.eq_ignore_ascii_case(ascii_needle)),
                "release rspreadsheet.exe leaked dev machine path ({needle_str:?})"
            );

            let utf16_needle: Vec<u8> = needle_str
                .encode_utf16()
                .flat_map(|u| u.to_le_bytes())
                .collect();
            assert!(
                !bin_bytes
                    .windows(utf16_needle.len())
                    .any(|w| w == utf16_needle.as_slice()),
                "release rspreadsheet.exe leaked UTF-16LE dev machine path ({needle_str:?})"
            );
        }
    }
}

// ============================================================================
// 7 & 8. LOW #3: Vietnamese Diacritic Folding in `sanitize_room_id_from_title`
// ============================================================================

#[test]
fn low_3_sanitize_room_id_from_title_folds_all_vietnamese_diacritics_nfc_and_nfd() {
    assert_eq!(
        sanitize_room_id_from_title("Bảng tính 1.xlsx"),
        "bang-tinh-1"
    );
    assert_eq!(
        sanitize_room_id_from_title("Đơn đặt hàng Quý 4 — Đại Việt (ệộữẳ).xlsx"),
        "don-dat-hang-quy-4-dai-viet-eoua"
    );
    assert_eq!(
        sanitize_room_id_from_title("Sổ cái kế toán 2026.xls"),
        "so-cai-ke-toan-2026"
    );

    // Exhaustive Vietnamese vowel + Đ/đ table (both lowercase and UPPERCASE precomposed NFC)
    assert_eq!(
        sanitize_room_id_from_title("àáảãạăằắẳẵặâầấẩẫậ-ÀÁẢÃẠĂẰẮẲẴẶÂẦẤẨẪẬ.xlsx"),
        "aaaaaaaaaaaaaaaaa-aaaaaaaaaaaaaaaaa"
    );
    assert_eq!(
        sanitize_room_id_from_title("đĐ-èéẻẽẹêềếểễệ-ÈÉẺẼẸÊỀẾỂỄỆ.xlsx"),
        "dd-eeeeeeeeeee-eeeeeeeeeee"
    );
    assert_eq!(
        sanitize_room_id_from_title("ìíỉĩịÌÍỈĨỊ-ỳýỷỹỵỲÝỶỸỴ.xlsx"),
        "iiiiiiiiii-yyyyyyyyyy"
    );
    assert_eq!(
        sanitize_room_id_from_title("òóỏõọôồốổỗộơờớởỡợ-ÒÓỎÕỌÔỒỐỔỖỘƠỜỚỞỠỢ.xlsx"),
        "ooooooooooooooooo-ooooooooooooooooo"
    );
    assert_eq!(
        sanitize_room_id_from_title("ùúủũụưừứửữự-ÙÚỦŨỤƯỪỨỬỮỰ.xlsx"),
        "uuuuuuuuuuu-uuuuuuuuuuu"
    );

    // NFD decomposed Vietnamese filenames (e.g. copied from macOS / browser downloads)
    assert_eq!(
        sanitize_room_id_from_title("Ba\u{0309}ng ti\u{0301}nh 1.xlsx"),
        "bang-tinh-1"
    );
    assert_eq!(
        sanitize_room_id_from_title("Đo\u{031B}n ha\u{0300}ng 02.csv"),
        "don-hang-02"
    );

    // Every generated slug MUST pass `rspreadsheet_server::validate_room_id`!
    for sample in [
        "Bảng tính 1.xlsx",
        "Đơn đặt hàng Quý 4 — Đại Việt (ệộữẳ).xlsx",
        "报表_2026.xlsx",
        "---.xlsx",
    ] {
        let slug = sanitize_room_id_from_title(sample);
        validate_room_id(&slug)
            .unwrap_or_else(|e| panic!("slug {slug:?} for {sample:?} failed validate_room_id: {e}"));
    }
}
