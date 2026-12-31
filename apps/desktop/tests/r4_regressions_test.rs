//! RED-FIRST regression tests for Loop 4 Desktop Rust findings (`L4-1`, `L4-5`, `L4-7`, `L4-8`).

mod common;

use std::fs;
use std::time::Duration;

use common::PersistentTestDir;
use futures_util::{SinkExt, StreamExt};
use rspreadsheet_collab::{
    ClientHelloFrame, CollabReplica, CrdtValue, LocalMutation, OpDeltaFrame, RSWS_PROTOCOL_VERSION,
    RswsFrame, decode_rsws_frame, encode_rsws_frame,
};
use rspreadsheet_desktop::document_manager::{DocumentError, DocumentManager, TabId, prepare_file_for_open};
use rspreadsheet_desktop::ipc_router::{
    HostSideEffect, IpcResponse, IpcRouter, document_error_code_and_details, encode_base64,
};
use rspreadsheet_desktop::print_bridge::{DesktopPrintSetup, default_footer_template_for_locale};
use rspreadsheet_desktop::webview_host::{AsyncOpenTracker, is_manual_tab_focus_ipc_method};
use rspreadsheet_model::{CellValue, SheetId, StyleId, Workbook};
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
            display_name: Some("Peer".to_string()),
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
        let op = RswsFrame::OpDelta(OpDeltaFrame {
            delta,
            origin_peer_id: Some(welcome.assigned_peer_id),
            client_seq: Some(1),
        });
        ws.send(WsMessage::Binary(encode_rsws_frame(&op).unwrap().into()))
            .await
            .unwrap();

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

// ============================================================================
// L4-1: Desktop LAN Share must NEVER replay stale `.rswal` across unrelated
//       files sharing filename/tab_id OR wipe single-user edits after `lan.stop`.
// ============================================================================
#[test]
fn l4_1_lan_share_never_bleeds_across_files_or_wipes_single_user_edits() {
    let workspace = PersistentTestDir::new("l4-1-lan-isolation");
    let app_data = workspace.path().join("AppData");
    let proj_a_dir = workspace.path().join("ProjectA");
    let proj_b_dir = workspace.path().join("ProjectB");
    fs::create_dir_all(&proj_a_dir).unwrap();
    fs::create_dir_all(&proj_b_dir).unwrap();

    let proj_a_file = proj_a_dir.join("Report.xlsx");
    let proj_b_file = proj_b_dir.join("Report.xlsx");
    fs::write(&proj_a_file, make_text_xlsx("CONFIDENTIAL_PROJECT_A")).unwrap();
    fs::write(&proj_b_file, make_text_xlsx("CLEAN_PROJECT_B")).unwrap();

    // --- Part (a): Session 1 shares ProjectA/Report.xlsx on Tab 1, peer writes LEAKED_FROM_PROJECT_A ---
    {
        let mut router1 = IpcRouter::new(&app_data, None, false).unwrap();
        let open_a = rpc_call(
            &mut router1,
            "1",
            "file.openPath",
            json!({ "path": proj_a_file.to_string_lossy() }),
        );
        assert!(open_a.ok);
        let tab_a_id = open_a.result.as_ref().unwrap()["tab"]["tabId"]
            .as_u64()
            .unwrap();
        assert_eq!(tab_a_id, 1);

        let start_a = rpc_call(
            &mut router1,
            "2",
            "lan.start",
            json!({ "tabId": tab_a_id, "loopbackOnly": true }),
        );
        assert!(start_a.ok);
        let res_a = start_a.result.as_ref().unwrap();
        apply_peer_text_edit_over_ws(
            res_a["localWsUrl"].as_str().unwrap(),
            res_a["roomId"].as_str().unwrap(),
            res_a["pin"].as_str().unwrap(),
            "LEAKED_FROM_PROJECT_A",
        );

        let stop_a = rpc_call(&mut router1, "3", "lan.stop", json!({}));
        assert!(stop_a.ok);
        assert_eq!(
            read_a1_text(&fs::read(&proj_a_file).unwrap()),
            "LEAKED_FROM_PROJECT_A"
        );
    }

    // --- Session 2 opens ProjectB/Report.xlsx (also assigned tabId = 1!), starts & stops LAN Share ---
    {
        let mut router2 = IpcRouter::new(&app_data, None, false).unwrap();
        let open_b = rpc_call(
            &mut router2,
            "10",
            "file.openPath",
            json!({ "path": proj_b_file.to_string_lossy() }),
        );
        assert!(open_b.ok);
        let tab_b_id = open_b.result.as_ref().unwrap()["tab"]["tabId"]
            .as_u64()
            .unwrap();
        assert_eq!(tab_b_id, 1);

        let start_b = rpc_call(
            &mut router2,
            "11",
            "lan.start",
            json!({ "tabId": tab_b_id, "loopbackOnly": true }),
        );
        assert!(start_b.ok);

        let stop_b = rpc_call(&mut router2, "12", "lan.stop", json!({}));
        assert!(stop_b.ok);
        assert_eq!(
            read_a1_text(&fs::read(&proj_b_file).unwrap()),
            "CLEAN_PROJECT_B",
            "L4-1(a): ProjectB/Report.xlsx must NEVER be overwritten with ProjectA's stale .rswal!"
        );

        // --- Part (b): Single-user edit after `lan.stop` -> save -> second `lan.start`/`lan.stop` ---
        let start_b2 = rpc_call(
            &mut router2,
            "13",
            "lan.start",
            json!({ "tabId": tab_b_id, "loopbackOnly": true }),
        );
        assert!(start_b2.ok);
        let res_b2 = start_b2.result.as_ref().unwrap();
        apply_peer_text_edit_over_ws(
            res_b2["localWsUrl"].as_str().unwrap(),
            res_b2["roomId"].as_str().unwrap(),
            res_b2["pin"].as_str().unwrap(),
            "LAN_PEER_EDIT_B",
        );
        assert!(rpc_call(&mut router2, "14", "lan.stop", json!({})).ok);
        assert_eq!(
            read_a1_text(&fs::read(&proj_b_file).unwrap()),
            "LAN_PEER_EDIT_B"
        );

        // Single-user local edit saved via `file.save` -> followed by another `lan.start` + `lan.stop`!
        let single_user_bytes = make_text_xlsx("USER_NEW_SINGLE_USER_EDIT");
        let save_local = rpc_call(
            &mut router2,
            "15",
            "file.save",
            json!({
                "tabId": tab_b_id,
                "xlsxBase64": encode_base64(&single_user_bytes),
            }),
        );
        assert!(save_local.ok);
        assert_eq!(
            read_a1_text(&fs::read(&proj_b_file).unwrap()),
            "USER_NEW_SINGLE_USER_EDIT"
        );

        assert!(
            rpc_call(
                &mut router2,
                "16",
                "lan.start",
                json!({ "tabId": tab_b_id, "loopbackOnly": true }),
            )
            .ok
        );
        assert!(rpc_call(&mut router2, "17", "lan.stop", json!({})).ok);
        assert_eq!(
            read_a1_text(&fs::read(&proj_b_file).unwrap()),
            "USER_NEW_SINGLE_USER_EDIT",
            "L4-1(b): Second LAN share must preserve single-user edits made after first lan.stop!"
        );

        // Verify zero leftover `sess-*` directories remain inside `lan-collab/` after clean `lan.stop`.
        let leftover_dirs: Vec<_> = fs::read_dir(router2.docs.lan_collab_dir())
            .unwrap()
            .filter_map(Result::ok)
            .filter(|e| e.file_type().map(|t| t.is_dir()).unwrap_or(false))
            .collect();
        assert!(
            leftover_dirs.is_empty(),
            "expected 0 leftover LAN session dirs after lan.stop, found {leftover_dirs:?}"
        );
    }

    // --- Part (c): Startup keeps the logs of sessions that crashed or could not be saved: they may
    //               hold the only copy of what colleagues typed. `recovery/` stays untouched too. ---
    {
        let lan_collab = app_data.join("lan-collab");
        let stale_room = lan_collab.join("room-report-tab-1");
        let stale_sess = lan_collab.join("sess-report-tab-1-999-deadbeef");
        fs::create_dir_all(&stale_room).unwrap();
        fs::create_dir_all(&stale_sess).unwrap();
        fs::write(stale_room.join("stale.rswal"), b"STALE").unwrap();
        fs::write(stale_sess.join("stale.rswal"), b"STALE").unwrap();

        let recovery_marker = app_data.join("recovery").join("tab-77.json");
        fs::create_dir_all(app_data.join("recovery")).unwrap();
        fs::write(&recovery_marker, b"{}").unwrap();

        let dm = DocumentManager::new(&app_data).unwrap();
        assert!(stale_room.join("stale.rswal").exists());
        assert!(stale_sess.join("stale.rswal").exists());
        assert!(
            dm.recovery_dir().join("tab-77.json").exists(),
            "recovery/ directory must remain untouched by LAN startup cleanup"
        );
    }
}

// ============================================================================
// L4-5: `AsyncOpenTracker`, background `commit_prepared_file_with_activation`,
//       and `from_async_open` transfer tagging prevent out-of-order focus steal
//       and keep `desktop-load-start`/`end` balanced 1:1.
// ============================================================================
#[test]
fn l4_5_async_open_tracker_and_background_commit_prevent_stale_focus_steal() {
    // 1. Out-of-order async open generations: Open 1 (slow) vs Open 2 (fast)
    let mut tracker = AsyncOpenTracker::default();
    let gen_slow_file_1 = tracker.begin_async_open();
    let gen_fast_file_2 = tracker.begin_async_open();
    assert!(
        tracker.should_activate(gen_fast_file_2),
        "newest async open generation must activate"
    );
    assert!(
        !tracker.should_activate(gen_slow_file_1),
        "earlier slow async open generation must NOT steal focus once newer open started"
    );

    // 2. Manual user tab focus actions supersede in-flight async file open activation
    let gen_file_3 = tracker.begin_async_open();
    assert!(tracker.should_activate(gen_file_3));
    for method in ["tab.new", "tab.switch", "tab.close", "recovery.restore"] {
        assert!(is_manual_tab_focus_ipc_method(method));
    }
    assert!(!is_manual_tab_focus_ipc_method("lan.status"));
    tracker.notify_manual_tab_focus_change();
    assert!(
        !tracker.should_activate(gen_file_3),
        "manual tab switch/new/close/restore must prevent in-flight async open from stealing focus"
    );

    // 2b. A second click on a file that is still being read joins that read instead of starting another
    let report = std::path::PathBuf::from("C:\\Data\\Report.xlsx");
    let gen_report = tracker.begin_async_open();
    tracker.track_paths(gen_report, std::slice::from_ref(&report));
    let gen_other = tracker.begin_async_open();
    assert!(!tracker.should_activate(gen_report));
    assert!(tracker.join_in_flight(std::path::Path::new("c:/data/REPORT.xlsx")));
    assert!(
        tracker.should_activate(gen_report) && !tracker.should_activate(gen_other),
        "the file clicked last takes the focus"
    );
    assert!(tracker.begin_async_open() > gen_other, "generations are never reused");
    tracker.finish_async_open(gen_report);
    assert!(!tracker.join_in_flight(&report), "a finished read cannot be joined");

    // 3. `commit_prepared_file_with_activation(..., activate = false)` adds tab in background
    //    without changing `active_tab_id`, and `SendSharedBuffer.from_async_open` distinguishes
    //    async file opens (`true`) from synchronous tab switches (`false`).
    let workspace = PersistentTestDir::new("l4-5-async-open-order");
    let app_data = workspace.path().join("AppData");
    let files_dir = workspace.path().join("Files");
    fs::create_dir_all(&files_dir).unwrap();

    let slow_path = files_dir.join("SlowLarge1.xlsx");
    let fast_path = files_dir.join("FastSmall2.xlsx");
    fs::write(&slow_path, make_text_xlsx("SLOW_FILE_1")).unwrap();
    fs::write(&fast_path, make_text_xlsx("FAST_FILE_2")).unwrap();

    let mut router = IpcRouter::new(&app_data, None, true).unwrap();
    // Initial blank tab created at startup (tab 1)
    let blank_info = router.docs.create_blank_tab(None).unwrap();
    assert_eq!(blank_info.info.tab_id, 1);

    // Both files prepared concurrently off the UI thread; FastSmall2 finishes FIRST (`activate = true`)
    let prep_slow = prepare_file_for_open(&slow_path).unwrap();
    let prep_fast = prepare_file_for_open(&fast_path).unwrap();

    let opened_fast = router
        .docs
        .commit_prepared_file_with_activation(prep_fast, true, true);
    let fast_tab_id = opened_fast.info.tab_id;
    assert_eq!(router.docs.active_tab_id(), Some(TabId(fast_tab_id)));

    let fast_outcome = router.build_opened_tab_outcome_for_host("req-fast".to_string(), opened_fast);
    match fast_outcome.side_effect {
        Some(HostSideEffect::SendSharedBuffer {
            tab_id,
            from_async_open,
            ..
        }) => {
            assert_eq!(tab_id, fast_tab_id);
            assert!(
                from_async_open,
                "async file open transfer must set from_async_open = true"
            );
        }
        other => panic!("expected SendSharedBuffer for fast async open, got {other:?}"),
    }

    // Now SlowLarge1 finishes AFTER FastSmall2 (`activate = false`):
    // must commit into `list_tabs()` WITHOUT stealing `active_tab_id` from FastSmall2!
    let opened_slow = router
        .docs
        .commit_prepared_file_with_activation(prep_slow, false, false);
    let slow_tab_id = opened_slow.info.tab_id;
    assert_ne!(slow_tab_id, fast_tab_id);
    assert_eq!(
        router.docs.active_tab_id(),
        Some(TabId(fast_tab_id)),
        "GD5: late background open must NOT steal active_tab_id from newer active tab!"
    );
    assert_eq!(router.docs.list_tabs().len(), 2);

    // Synchronous `tab.switch` to `slow_tab_id` must carry `from_async_open == false` so it
    // never underflows or interferes with `pendingAsyncLoads`!
    let switch_raw = json!({
        "requestId": "req-switch",
        "method": "tab.switch",
        "params": { "tabId": slow_tab_id },
    })
    .to_string();
    let switch_outcome = router.handle_raw_json(&switch_raw);
    match switch_outcome.side_effect {
        Some(HostSideEffect::SendSharedBuffer {
            tab_id,
            from_async_open,
            ..
        }) => {
            assert_eq!(tab_id, slow_tab_id);
            assert!(
                !from_async_open,
                "synchronous tab.switch must set from_async_open = false"
            );
        }
        other => panic!("expected SendSharedBuffer on tab.switch, got {other:?}"),
    }
}

// ============================================================================
// L4-7: Print bridge localizes default footer (`Trang` / `Page` / `第 ... 页`)
//       and `<html lang="...">` across `vi-VN`, `en-US`, and `zh-CN`.
// ============================================================================
#[test]
fn l4_7_print_bridge_localizes_default_footer_for_vi_en_zh() {
    assert_eq!(default_footer_template_for_locale(""), "Page &P / &N");
    assert_eq!(
        default_footer_template_for_locale("vi-VN"),
        "Trang &P / &N"
    );
    assert_eq!(
        default_footer_template_for_locale("en-US"),
        "Page &P / &N"
    );
    assert_eq!(
        default_footer_template_for_locale("zh-CN"),
        "第 &P / &N 页"
    );
    assert_eq!(
        default_footer_template_for_locale("ja-JP"),
        "&P / &N ページ"
    );
    assert_eq!(
        default_footer_template_for_locale("de-DE"),
        "Seite &P / &N"
    );

    let workspace = PersistentTestDir::new("l4-7-print-locale");
    let app_data = workspace.path().join("AppData");
    let files_dir = workspace.path().join("Files");
    fs::create_dir_all(&files_dir).unwrap();
    let sample = files_dir.join("PrintLocale.xlsx");
    fs::write(&sample, make_text_xlsx("HELLO_PRINT")).unwrap();

    let mut router = IpcRouter::new(&app_data, None, false).unwrap();
    let opened = rpc_call(
        &mut router,
        "1",
        "file.openPath",
        json!({ "path": sample.to_string_lossy() }),
    );
    let tab_id = opened.result.unwrap()["tab"]["tabId"].as_u64().unwrap();

    for (locale, expected_footer, expected_lang) in [
        ("vi-VN", "Trang 1 / 1", "<html lang=\"vi\" data-rs-print=\"light-only\">"),
        ("en-US", "Page 1 / 1", "<html lang=\"en\" data-rs-print=\"light-only\">"),
        ("zh-CN", "第 1 / 1 页", "<html lang=\"zh-CN\" data-rs-print=\"light-only\">"),
    ] {
        // 1. Default setup (no headerTemplate/footerTemplate) MUST default to "Không in" (no header/footer rendered)
        let res_default = rpc_call(
            &mut router,
            locale,
            "print.generateHtml",
            json!({
                "tabId": tab_id,
                "setup": { "locale": locale },
            }),
        );
        assert!(res_default.ok, "default print.generateHtml failed for {locale}: {res_default:?}");
        let default_html = res_default.result.as_ref().unwrap()["html"].as_str().unwrap();
        assert!(
            !default_html.contains(expected_footer),
            "default setup for {locale} must NOT emit footer {expected_footer:?}"
        );
        assert!(
            default_html.contains(expected_lang),
            "expected {expected_lang} for {locale}"
        );

        // 2. Selecting the built-in page-number footer preset localizes cleanly across vi-VN / en-US / zh-CN
        let res = rpc_call(
            &mut router,
            locale,
            "print.generateHtml",
            json!({
                "tabId": tab_id,
                "setup": {
                    "locale": locale,
                    "footerTemplate": "Trang &P / &N",
                },
            }),
        );
        assert!(res.ok, "print.generateHtml failed for {locale}: {res:?}");
        let html = res.result.as_ref().unwrap()["html"].as_str().unwrap();
        assert!(
            html.contains(expected_footer),
            "expected localized footer {expected_footer:?} for {locale}, got HTML snippet: {}",
            &html[html.len().saturating_sub(400)..]
        );
        assert!(
            html.contains(expected_lang),
            "expected {expected_lang} for {locale}"
        );
    }

    // Explicit custom `footerTemplate` override still wins over locale default
    let custom_setup = DesktopPrintSetup {
        locale: Some("en-US".to_string()),
        footer_template: Some("Confidential &P/&N".to_string()),
        ..DesktopPrintSetup::default()
    };
    assert_eq!(
        custom_setup.resolved_footer_template(),
        Some("Confidential &P/&N")
    );
    // And both `None` (default) and `Some("")` ("Không in") normalize to `None` so 0 mm is reserved
    let none_setup = DesktopPrintSetup {
        locale: Some("en-US".to_string()),
        footer_template: None,
        ..DesktopPrintSetup::default()
    };
    assert_eq!(none_setup.resolved_footer_template(), None);
    let empty_setup = DesktopPrintSetup {
        locale: Some("en-US".to_string()),
        footer_template: Some(String::new()),
        ..DesktopPrintSetup::default()
    };
    assert_eq!(empty_setup.resolved_footer_template(), None);
}

// ============================================================================
// L4-8: Structured `DocumentError` / IPC error codes & sub-reasons for 3-locale UI
// ============================================================================
#[test]
fn l4_8_document_error_codes_include_structured_subreasons() {
    let workspace = PersistentTestDir::new("l4-8-error-codes");
    let app_data = workspace.path().join("AppData");
    let files_dir = workspace.path().join("Files");
    fs::create_dir_all(&files_dir).unwrap();

    let mut router = IpcRouter::new(&app_data, None, false).unwrap();

    // 1. Empty 0-byte file -> SPREADSHEET_FORMAT_ERROR + reason = "empty"
    let empty_path = files_dir.join("Empty.xlsx");
    fs::write(&empty_path, b"").unwrap();
    let r_empty = rpc_call(
        &mut router,
        "1",
        "file.openPath",
        json!({ "path": empty_path.to_string_lossy() }),
    );
    assert!(!r_empty.ok);
    let err_empty = r_empty.error.unwrap();
    assert_eq!(err_empty.code, "SPREADSHEET_FORMAT_ERROR");
    assert_eq!(
        err_empty.details.as_ref().and_then(|d| d["reason"].as_str()),
        Some("empty")
    );

    // 2. Corrupt ZIP `.xlsx` -> SPREADSHEET_FORMAT_ERROR + reason = "corrupt"
    let corrupt_path = files_dir.join("Corrupt.xlsx");
    fs::write(&corrupt_path, b"PK\x03\x04\x14\x00\xFF\xFFbadzip").unwrap();
    let r_corrupt = rpc_call(
        &mut router,
        "2",
        "file.openPath",
        json!({ "path": corrupt_path.to_string_lossy() }),
    );
    let err_corrupt = r_corrupt.error.unwrap();
    assert_eq!(err_corrupt.code, "SPREADSHEET_FORMAT_ERROR");
    assert_eq!(
        err_corrupt
            .details
            .as_ref()
            .and_then(|d| d["reason"].as_str()),
        Some("corrupt")
    );

    // 3. Password-protected / encrypted OLE2 `.xlsx` -> SPREADSHEET_FORMAT_ERROR + reason = "encrypted"
    let enc_path = files_dir.join("Encrypted.xlsx");
    let mut ole2_enc = vec![0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
    ole2_enc.extend_from_slice(b"E\0n\0c\0r\0y\0p\0t\0e\0d\0P\0a\0c\0k\0a\0g\0e\0");
    ole2_enc.resize(512, 0);
    fs::write(&enc_path, &ole2_enc).unwrap();
    let r_enc = rpc_call(
        &mut router,
        "3",
        "file.openPath",
        json!({ "path": enc_path.to_string_lossy() }),
    );
    let err_enc = r_enc.error.unwrap();
    assert_eq!(err_enc.code, "SPREADSHEET_FORMAT_ERROR");
    assert_eq!(
        err_enc.details.as_ref().and_then(|d| d["reason"].as_str()),
        Some("encrypted")
    );

    // 4. Missing file -> FILE_IO_ERROR + details.fileName
    let missing_path = files_dir.join("DoesNotExist.xlsx");
    let r_io = rpc_call(
        &mut router,
        "4",
        "file.openPath",
        json!({ "path": missing_path.to_string_lossy() }),
    );
    let err_io = r_io.error.unwrap();
    assert_eq!(err_io.code, "FILE_IO_ERROR");
    assert_eq!(
        err_io.details.as_ref().and_then(|d| d["fileName"].as_str()),
        Some("DoesNotExist.xlsx")
    );

    // 5. Untitled tab `file.save` -> SAVE_AS_REQUIRED + details.format = "untitled"
    let blank = rpc_call(&mut router, "5", "tab.new", json!({}));
    let blank_id = blank.result.unwrap()["tab"]["tabId"].as_u64().unwrap();
    let r_save_untitled = rpc_call(&mut router, "6", "file.save", json!({ "tabId": blank_id }));
    let err_save = r_save_untitled.error.unwrap();
    assert_eq!(err_save.code, "SAVE_AS_REQUIRED");
    assert_eq!(
        err_save.details.as_ref().and_then(|d| d["format"].as_str()),
        Some("untitled")
    );

    // 6. Unknown tab -> TAB_NOT_FOUND + details.tabId
    let r_not_found = rpc_call(&mut router, "7", "tab.switch", json!({ "tabId": 9999 }));
    let err_nf = r_not_found.error.unwrap();
    assert_eq!(err_nf.code, "TAB_NOT_FOUND");
    assert_eq!(
        err_nf.details.as_ref().and_then(|d| d["tabId"].as_u64()),
        Some(9999)
    );

    // 7. Legacy `.xls` SaveAsRequired, CorruptRecovery, and ForbiddenTempDirectory structured details
    let (code_xls, details_xls) = document_error_code_and_details(&DocumentError::SaveAsRequired {
        tab_id: 42,
        reason: "Định dạng .xls cũ chỉ hỗ trợ mở đọc; dùng 'Lưu thành (.xlsx)'.".to_string(),
    });
    assert_eq!(code_xls, "SAVE_AS_REQUIRED");
    assert_eq!(
        details_xls.as_ref().and_then(|d| d["format"].as_str()),
        Some("xls")
    );
    assert_eq!(
        details_xls.as_ref().and_then(|d| d["tabId"].as_u64()),
        Some(42)
    );

    let (code_rec, details_rec) =
        document_error_code_and_details(&DocumentError::CorruptRecovery {
            tab_id: 7,
            detail: "corrupt manifest".to_string(),
        });
    assert_eq!(code_rec, "CORRUPT_RECOVERY");
    assert_eq!(
        details_rec.as_ref().and_then(|d| d["tabId"].as_u64()),
        Some(7)
    );

    let (code_tmp, details_tmp) =
        document_error_code_and_details(&DocumentError::ForbiddenTempDirectory {
            path: std::env::temp_dir(),
            reason: "temp".to_string(),
        });
    assert_eq!(code_tmp, "FORBIDDEN_TEMP_DIR");
    assert!(details_tmp.is_none());
}
