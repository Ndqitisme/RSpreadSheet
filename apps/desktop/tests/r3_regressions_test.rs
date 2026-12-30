//! Round-3 regression tests covering all 7 Desktop findings from `#43`, `#44`, and `#45`:
//! - `#44-3`: `DialogLifecycleGuard` + `CloseRequested` permanent close deadlock & 100% CPU watchdog busy-loop.
//! - `#44-4`: Cross-channel race between `POST /__ipc/recovery-save?tabId=...&seq=...` and `file.save` / `app.prepareClose` / `tab.switch`,
//!   plus in-flight upload abort/await and strictly monotonic `tabSavedContentVersion`.
//! - `#44-5`: `print.generateHtml` drains `RecoveryWriteQueue` before synchronous snapshot writes, preserving CRC-32.
//! - `#44-8`: Closed tab on `POST /__ipc/recovery-save` returns HTTP `410` + `error.code: "TAB_NOT_FOUND"` and stops wasted Base64 fallback.
//! - `#44-9a`: Explicit-`outputPath` `ExportPdf` busy gating, `pdf_export_in_flight` refcount (`usize`), and `FileDialogCompletionGuard` panic unwind safety.
//! - `#45-2`: Narrow Desktop (`700x500`) multi-tab strip auto-scroll (`scrollIntoView`) + compact CSS rules.
//! - `#43`: `apps/desktop/installer/windows-inno.iss` default `StageDir` 3-level ancestor path.

mod common;

use std::fs;
use std::path::PathBuf;
use std::process::Command;
use std::sync::mpsc;
use std::time::{Duration, Instant};

use common::PersistentTestDir;
use http::{HeaderMap, HeaderValue, Method, StatusCode};
use rspreadsheet_desktop::document_manager::TabId;
use rspreadsheet_desktop::ipc_router::{BinaryRecoveryOutcome, IpcRouter, encode_base64};
use rspreadsheet_desktop::print_bridge::DesktopPrintSetup;
use rspreadsheet_desktop::webview_host::{
    CloseWatchdogDecision, DialogLifecycleGuard, FileDialogCompletionGuard, FileDialogOutcome,
    IPC_TOKEN_HEADER, UiAssetRoots, apply_close_handshake_in_progress,
    build_binary_recovery_http_response, check_explicit_pdf_export_allowed,
    evaluate_close_watchdog, evaluate_exit_application, next_close_watchdog_deadline,
    try_begin_file_dialog_guarded, validate_binary_recovery_request_with_seq,
};
use rspreadsheet_model::{CellValue, StyleId, Workbook};
use rspreadsheet_xlsx::{EmptyFormulaSource, LoadOptions, read_xlsx_bytes, write_xlsx_bytes};
use serde_json::{Value, json};

fn make_xlsx(a1_num: f64, b1_text: &str) -> Vec<u8> {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("Sheet1").unwrap();
    let tid = wb.strings.intern(b1_text);
    {
        let sh = wb.sheet_mut(sid).unwrap();
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        let (_, c1) = sh.ensure_cell_ids(0, 1).unwrap();
        sh.set_cell(r0, c0, CellValue::Number(a1_num), None, StyleId::DEFAULT);
        sh.set_cell(r0, c1, CellValue::Text(tid), None, StyleId::DEFAULT);
    }
    write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap()
}

// ============================================================================
// #44-3: DialogLifecycleGuard + CloseRequested Permanent Deadlock & CPU Loop
// ============================================================================

#[test]
fn r3_44_3_exit_application_while_dialog_in_flight_resets_close_state_no_deadlock() {
    let mut lifecycle = DialogLifecycleGuard::default();
    let now = Instant::now();
    let mut close_state: Option<Option<Instant>> = Some(Some(now + Duration::from_secs(4)));

    // 1. Opening a new file dialog while a close handshake is already active MUST be rejected.
    let dialog_err = try_begin_file_dialog_guarded(&mut lifecycle, close_state)
        .expect_err("new dialog must be rejected while close handshake is active");
    assert_eq!(dialog_err.0, "CLOSE_IN_PROGRESS");
    assert!(!lifecycle.is_dialog_in_flight());

    // 2. Exact `#44-3` deadlock scenario: dialog is in flight while `CloseHandshakeInProgress`
    //    or `ExitApplication` arrives -> `close_state` MUST be reset to `None` so subsequent
    //    `CloseRequested` / `Alt+F4` after the dialog closes is NEVER permanently ignored!
    close_state = None;
    assert!(try_begin_file_dialog_guarded(&mut lifecycle, close_state).is_ok());
    assert!(!lifecycle.can_accept_close_request());

    // Simulate close_state having entered `Some(None)` (awaiting confirm) while dialog is active
    close_state = Some(None);
    apply_close_handshake_in_progress(&lifecycle, &mut close_state);
    assert!(
        close_state.is_none(),
        "CloseHandshakeInProgress while dialog is in flight must clear close_state"
    );

    // Even if `ExitApplication` arrives while `close_state = Some(None)` & `dialog_in_flight = true`:
    close_state = Some(None);
    let can_exit = evaluate_exit_application(&lifecycle, &mut close_state);
    assert!(
        !can_exit,
        "ExitApplication must NOT tear down owner_hwnd while COM dialog is open"
    );
    assert!(
        close_state.is_none(),
        "deferred ExitApplication MUST reset close_state to None to avoid permanent close deadlock"
    );

    // After the user closes the COM dialog, next CloseRequested starts a clean handshake and exits!
    lifecycle.end_file_dialog();
    assert!(lifecycle.can_accept_close_request());
    close_state = Some(Some(now + Duration::from_secs(4)));
    apply_close_handshake_in_progress(&lifecycle, &mut close_state);
    assert_eq!(close_state, Some(None));
    assert!(evaluate_exit_application(&lifecycle, &mut close_state));
    assert!(close_state.is_none());
}

#[test]
fn r3_44_3_watchdog_past_or_dialog_blocked_never_spins_wait_until_or_surprise_kills() {
    let mut lifecycle = DialogLifecycleGuard::default();
    let now = Instant::now();
    let past_dl = now.checked_sub(Duration::from_secs(2)).unwrap_or(now);
    let future_dl = now + Duration::from_secs(4);

    // 1. Exact `#44-3` 100% CPU busy-loop + surprise-kill scenario:
    //    dialog_in_flight == true AND close_state == Some(Some(past_dl)).
    assert!(lifecycle.begin_file_dialog());
    let mut close_state: Option<Option<Instant>> = Some(Some(past_dl));

    // Scheduling MUST NOT return `Some(past_dl)` (which would spin ControlFlow::WaitUntil at 100% CPU),
    // and MUST clear `close_state` to `None`!
    assert_eq!(
        next_close_watchdog_deadline(&lifecycle, &mut close_state, now),
        None
    );
    assert!(close_state.is_none());

    // Even if `evaluate_close_watchdog` runs first on ResumeTimeReached with a past OR future deadline
    // while `dialog_in_flight == true`, it MUST defer & clear `close_state` (NOT ForceExit)!
    close_state = Some(Some(past_dl));
    assert_eq!(
        evaluate_close_watchdog(&lifecycle, &mut close_state, now),
        CloseWatchdogDecision::DeferredAndCleared
    );
    assert!(close_state.is_none());

    // Once the user closes the dialog, app MUST NOT be surprise-killed!
    lifecycle.end_file_dialog();
    assert_eq!(
        evaluate_close_watchdog(&lifecycle, &mut close_state, now + Duration::from_secs(1)),
        CloseWatchdogDecision::Pending
    );
    assert_eq!(
        next_close_watchdog_deadline(&lifecycle, &mut close_state, now + Duration::from_secs(1)),
        None
    );

    // 2. Without a dialog: future deadline schedules WaitUntil(future_dl); past deadline NEVER schedules
    //    WaitUntil(past_dl) and triggers ForceExit on evaluation!
    close_state = Some(Some(future_dl));
    assert_eq!(
        next_close_watchdog_deadline(&lifecycle, &mut close_state, now),
        Some(future_dl)
    );
    assert_eq!(
        evaluate_close_watchdog(&lifecycle, &mut close_state, now),
        CloseWatchdogDecision::Pending
    );

    // At/past deadline: next_close_watchdog_deadline NEVER returns a past Instant,
    // and evaluate_close_watchdog returns ForceExit + clears close_state.
    let expired_now = future_dl + Duration::from_millis(10);
    assert_eq!(
        next_close_watchdog_deadline(&lifecycle, &mut close_state, expired_now),
        None
    );
    assert_eq!(
        evaluate_close_watchdog(&lifecycle, &mut close_state, expired_now),
        CloseWatchdogDecision::ForceExit
    );
    assert!(close_state.is_none());
}

// ============================================================================
// #44-4 & #44-8: Cross-Channel Sequence Rejection & HTTP 410 TAB_NOT_FOUND
// ============================================================================

#[test]
fn r3_44_4_and_44_8_binary_recovery_seq_validation_stale_rejection_and_410_gone() {
    let workspace = PersistentTestDir::new("r3-44-4-44-8");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let docs_dir = workspace.path().join("Docs");
    fs::create_dir_all(&docs_dir).unwrap();

    let mut router = IpcRouter::new(&app_data, None, false).unwrap();
    let token = router.ipc_token().to_string();
    let mut headers = HeaderMap::new();
    headers.insert(IPC_TOKEN_HEADER, HeaderValue::from_str(&token).unwrap());

    // 1. Validate query param parsing for `seq`
    assert_eq!(
        validate_binary_recovery_request_with_seq(
            &Method::POST,
            "rspreadsheet://localhost/__ipc/recovery-save?tabId=7&seq=12",
            &headers,
            &token,
            256
        ),
        Ok((TabId(7), Some(12)))
    );
    assert_eq!(
        validate_binary_recovery_request_with_seq(
            &Method::POST,
            "rspreadsheet://localhost/__ipc/recovery-save?tabId=7",
            &headers,
            &token,
            256
        ),
        Ok((TabId(7), None))
    );
    assert_eq!(
        validate_binary_recovery_request_with_seq(
            &Method::POST,
            "rspreadsheet://localhost/__ipc/recovery-save?tabId=7&seq=0",
            &headers,
            &token,
            256
        )
        .unwrap_err()
        .0,
        StatusCode::BAD_REQUEST
    );
    assert_eq!(
        validate_binary_recovery_request_with_seq(
            &Method::POST,
            "rspreadsheet://localhost/__ipc/recovery-save?tabId=7&seq=abc",
            &headers,
            &token,
            256
        )
        .unwrap_err()
        .0,
        StatusCode::BAD_REQUEST
    );

    // 2. Open a file, then simulate cross-channel race:
    //    `file.save` with `S2` (seq=2) lands BEFORE stale `POST /__ipc/recovery-save` `S1` (seq=1)!
    let file_path = docs_dir.join("Budget.xlsx");
    let s0 = make_xlsx(100.0, "Initial");
    fs::write(&file_path, &s0).unwrap();
    let opened = router.docs.open_file(&file_path).unwrap();
    let tab_id = TabId(opened.info.tab_id);

    let s1 = make_xlsx(111.0, "StaleAutosave-S1");
    let s2 = make_xlsx(222.0, "SavedByUser-S2");
    let s3 = make_xlsx(333.0, "NextEdit-S3");

    // `file.save` commits S2 at snapshotSeq = 2
    let save_resp = router
        .handle_raw_json(
            &json!({
                "requestId": "save-2",
                "method": "file.save",
                "params": {
                    "tabId": tab_id.0,
                    "xlsxBase64": encode_base64(&s2),
                    "snapshotSeq": 2
                }
            })
            .to_string(),
        )
        .immediate_response
        .unwrap();
    assert!(save_resp.ok);
    assert!(!router.docs.tab_info(tab_id).unwrap().dirty);
    assert_eq!(router.latest_snapshot_seq(tab_id), Some(2));

    // Late stale binary recovery S1 (seq = 1) arrives -> MUST be ignored without reverting S2 or flipping dirty=true!
    let stale_http = build_binary_recovery_http_response(&mut router, tab_id, Some(1), &s1);
    assert_eq!(stale_http.status(), StatusCode::OK);
    let stale_body: Value = serde_json::from_slice(stale_http.body()).unwrap();
    assert_eq!(stale_body["ok"], json!(true));
    assert_eq!(stale_body["staleIgnored"], json!(true));
    assert_eq!(stale_body["receivedSeq"], json!(1));
    assert_eq!(stale_body["latestSeq"], json!(2));

    router.drain_pending_recovery_writes();
    assert!(
        !router.docs.tab_info(tab_id).unwrap().dirty,
        "stale binary recovery MUST NOT flip saved clean tab back to dirty"
    );
    assert!(
        router.docs.list_recoverable_sessions().unwrap().is_empty(),
        "stale binary recovery MUST NOT write stale .recovery.xlsx to disk"
    );
    let (wb_after_stale, _, _, _) = router.docs.tab_workbook_snapshot(tab_id).unwrap();
    assert_eq!(
        wb_after_stale.sheets[0].get_value_at(0, 0),
        CellValue::Number(222.0),
        "cached tab snapshot MUST remain S2 (222), never reverted to S1 (111)"
    );

    // Same for stale JSON-RPC `recovery.save` (seq = 2 <= latest 2)
    let stale_rpc = router
        .handle_raw_json(
            &json!({
                "requestId": "rec-stale",
                "method": "recovery.save",
                "params": {
                    "tabId": tab_id.0,
                    "xlsxBase64": encode_base64(&s1),
                    "snapshotSeq": 2
                }
            })
            .to_string(),
        )
        .immediate_response
        .unwrap();
    assert!(stale_rpc.ok);
    assert_eq!(stale_rpc.result.unwrap()["staleIgnored"], json!(true));
    assert!(!router.docs.tab_info(tab_id).unwrap().dirty);

    // Newer binary recovery S3 (seq = 3 > 2) MUST be accepted cleanly!
    assert!(matches!(
        router
            .handle_binary_recovery_save_with_seq(tab_id, &s3, Some(3))
            .unwrap(),
        BinaryRecoveryOutcome::Accepted(_)
    ));
    router.drain_pending_recovery_writes();
    assert!(router.docs.tab_info(tab_id).unwrap().dirty);
    assert_eq!(router.latest_snapshot_seq(tab_id), Some(3));
    let (wb_after_s3, _, _, _) = router.docs.tab_workbook_snapshot(tab_id).unwrap();
    assert_eq!(wb_after_s3.sheets[0].get_value_at(0, 0), CellValue::Number(333.0));

    // `app.prepareClose` with snapshotSeq = 5 advances high-water mark so late seq = 4 is rejected!
    let s5 = make_xlsx(555.0, "PrepareClose-S5");
    let prep_resp = router
        .handle_raw_json(
            &json!({
                "requestId": "prep-5",
                "method": "app.prepareClose",
                "params": {
                    "tabId": tab_id.0,
                    "dirty": true,
                    "xlsxBase64": encode_base64(&s5),
                    "snapshotSeq": 5
                }
            })
            .to_string(),
        )
        .immediate_response
        .unwrap();
    assert!(prep_resp.ok);
    assert_eq!(
        router
            .handle_binary_recovery_save_with_seq(tab_id, &s1, Some(4))
            .unwrap(),
        BinaryRecoveryOutcome::StaleIgnored {
            received_seq: 4,
            latest_seq: 5
        }
    );

    // 3. `#44-8`: Close tab -> late `POST /__ipc/recovery-save` returns HTTP `410 GONE`
    //    with structured `{ ok: false, error: { code: "TAB_NOT_FOUND", ... } }`!
    let close_resp = router
        .handle_raw_json(
            &json!({
                "requestId": "close-1",
                "method": "tab.close",
                "params": { "tabId": tab_id.0, "discardRecovery": true }
            })
            .to_string(),
        )
        .immediate_response
        .unwrap();
    assert!(close_resp.ok);

    let gone_http = build_binary_recovery_http_response(&mut router, tab_id, Some(6), &s3);
    assert_eq!(
        gone_http.status(),
        StatusCode::GONE,
        "closed tab MUST return HTTP 410 GONE instead of 404"
    );
    let gone_body: Value = serde_json::from_slice(gone_http.body()).unwrap();
    assert_eq!(gone_body["ok"], json!(false));
    assert_eq!(gone_body["error"]["code"], json!("TAB_NOT_FOUND"));
}

// ============================================================================
// #44-5: `print.generateHtml` Drains `RecoveryWriteQueue` & Preserves CRC-32
// ============================================================================

#[test]
fn r3_44_5_print_generate_html_drains_recovery_queue_and_preserves_crc32() {
    let workspace = PersistentTestDir::new("r3-44-5-print-drain");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let mut router = IpcRouter::new(&app_data, None, false).unwrap();

    let created = router
        .handle_raw_json(
            &json!({ "requestId": "new-1", "method": "tab.new", "params": { "title": "PrintRace.xlsx" } })
                .to_string(),
        )
        .immediate_response
        .unwrap();
    let tab_id = TabId(created.result.unwrap()["tab"]["tabId"].as_u64().unwrap());

    // Flood 20 async FIFO recovery writes immediately before `print.generateHtml` with a newer snapshot!
    // Without `drain_pending_recovery_writes()` at the start of `print.generateHtml`, the background
    // worker could overwrite the printed snapshot or interleave `.recovery.xlsx` / `.recovery.json` CRC-32.
    for v in 1..=20u64 {
        let old_bytes = make_xlsx(v as f64, &format!("AsyncQueued-{v}"));
        router
            .handle_binary_recovery_save_with_seq(tab_id, &old_bytes, Some(v))
            .unwrap();
    }

    let printed_bytes = make_xlsx(9999.0, "FinalPrintedSnapshot");
    let print_resp = router
        .handle_raw_json(
            &json!({
                "requestId": "print-21",
                "method": "print.generateHtml",
                "params": {
                    "tabId": tab_id.0,
                    "xlsxBase64": encode_base64(&printed_bytes),
                    "snapshotSeq": 21
                }
            })
            .to_string(),
        )
        .immediate_response
        .unwrap();
    assert!(print_resp.ok);
    assert!(
        print_resp.result.unwrap()["html"]
            .as_str()
            .unwrap()
            .contains("FinalPrintedSnapshot")
    );

    // Wait for worker idle & verify recovery files on disk pass strict CRC-32 AND match `9999.0`!
    router
        .drain_and_check_recovery_writes()
        .expect("0 disk write errors");
    let sessions = router.docs.list_recoverable_sessions().unwrap();
    assert_eq!(
        sessions.len(),
        1,
        "recovery checkpoint must pass CRC-32 verification and never be corrupted by concurrent writes"
    );
    assert_eq!(sessions[0].tab_id, tab_id.0);
    assert_eq!(sessions[0].xlsx_byte_len, printed_bytes.len());

    let disk_xlsx = fs::read(
        router
            .docs
            .recovery_dir()
            .join(format!("tab-{}.recovery.xlsx", tab_id.0)),
    )
    .unwrap();
    let (wb, _) = read_xlsx_bytes(&disk_xlsx, &LoadOptions::default()).unwrap();
    assert_eq!(
        wb.sheets[0].get_value_at(0, 0),
        CellValue::Number(9999.0),
        "older async FIFO writes must NEVER overwrite the newer print.generateHtml snapshot"
    );

    // Stale async binary upload seq=20 arriving after print.generateHtml (seq=21) is rejected!
    let stale_after_print = make_xlsx(1.0, "LateAfterPrint");
    assert_eq!(
        router
            .handle_binary_recovery_save_with_seq(tab_id, &stale_after_print, Some(20))
            .unwrap(),
        BinaryRecoveryOutcome::StaleIgnored {
            received_seq: 20,
            latest_seq: 21
        }
    );
}

// ============================================================================
// #44-9a: Explicit-Path `ExportPdf` Busy Gating, Counter & Unwind Drop Guard
// ============================================================================

#[test]
fn r3_44_9a_pdf_export_gating_refcount_and_dialog_thread_unwind_guard() {
    let mut lifecycle = DialogLifecycleGuard::default();
    let mut close_state: Option<Option<Instant>> = None;

    // 1. Explicit-`outputPath` `ExportPdf` is allowed when idle, rejected when dialog/PDF/close active
    assert!(check_explicit_pdf_export_allowed(&lifecycle, close_state).is_ok());

    assert!(lifecycle.begin_file_dialog());
    assert_eq!(
        check_explicit_pdf_export_allowed(&lifecycle, close_state).unwrap_err().0,
        "EXPORT_BUSY"
    );
    lifecycle.end_file_dialog();

    // Overlapping PDF export counter (`usize`): 2 starts -> 1st completion keeps busy!
    lifecycle.begin_pdf_export();
    assert_eq!(lifecycle.pdf_export_in_flight_count(), 1);
    assert_eq!(
        check_explicit_pdf_export_allowed(&lifecycle, close_state).unwrap_err().0,
        "EXPORT_BUSY"
    );
    lifecycle.begin_pdf_export();
    assert_eq!(lifecycle.pdf_export_in_flight_count(), 2);
    assert!(
        lifecycle
            .queue_or_pass_files(true, vec![PathBuf::from("during-pdf.xlsx")])
            .is_none()
    );

    lifecycle.end_pdf_export();
    assert_eq!(lifecycle.pdf_export_in_flight_count(), 1);
    assert!(
        lifecycle.is_pdf_export_in_flight(),
        "first overlapping PDF completion must NOT clear pdf_export_in_flight while second is active"
    );
    assert!(lifecycle.is_busy_for_tab_mutation());
    assert!(lifecycle.drain_ready(true).0.is_empty());

    lifecycle.end_pdf_export();
    assert_eq!(lifecycle.pdf_export_in_flight_count(), 0);
    assert!(!lifecycle.is_pdf_export_in_flight());
    assert!(!lifecycle.is_busy_for_tab_mutation());
    assert_eq!(
        lifecycle.drain_ready(true).0,
        vec![PathBuf::from("during-pdf.xlsx")]
    );

    // Extra end_pdf_export saturates safely at 0 (no underflow)
    lifecycle.end_pdf_export();
    assert_eq!(lifecycle.pdf_export_in_flight_count(), 0);

    // Close handshake active also gates explicit-path ExportPdf
    close_state = Some(Some(Instant::now() + Duration::from_secs(4)));
    assert_eq!(
        check_explicit_pdf_export_allowed(&lifecycle, close_state).unwrap_err().0,
        "CLOSE_IN_PROGRESS"
    );

    // 2. RAII `FileDialogCompletionGuard` delivers cancelled outcome even on thread panic/unwind!
    let (tx_open, rx_open) = mpsc::channel::<FileDialogOutcome>();
    let handle_open = std::thread::spawn(move || {
        let _guard = FileDialogCompletionGuard::new(
            FileDialogOutcome::OpenFiles {
                request_id: "panic-open".to_string(),
                paths: Vec::new(),
            },
            move |out| {
                let _ = tx_open.send(out);
            },
        );
        panic!("simulated COM panic in OpenFileDialog");
    });
    assert!(handle_open.join().is_err());
    match rx_open
        .recv_timeout(Duration::from_secs(2))
        .expect("guard MUST send cancelled OpenFiles on unwind")
    {
        FileDialogOutcome::OpenFiles { request_id, paths } => {
            assert_eq!(request_id, "panic-open");
            assert!(paths.is_empty());
        }
        other => panic!("unexpected outcome: {other:?}"),
    }

    let (tx_save, rx_save) = mpsc::channel::<FileDialogOutcome>();
    let handle_save = std::thread::spawn(move || {
        let _guard = FileDialogCompletionGuard::new(
            FileDialogOutcome::SaveFile {
                request_id: "panic-save".to_string(),
                tab_id: 9,
                xlsx_bytes: None,
                snapshot_seq: Some(4),
                chosen_path: None,
            },
            move |out| {
                let _ = tx_save.send(out);
            },
        );
        panic!("simulated COM panic in SaveFileDialog");
    });
    assert!(handle_save.join().is_err());
    match rx_save
        .recv_timeout(Duration::from_secs(2))
        .expect("guard MUST send cancelled SaveFile on unwind")
    {
        FileDialogOutcome::SaveFile {
            request_id,
            tab_id,
            chosen_path,
            ..
        } => {
            assert_eq!(request_id, "panic-save");
            assert_eq!(tab_id, 9);
            assert!(chosen_path.is_none());
        }
        other => panic!("unexpected outcome: {other:?}"),
    }

    let (tx_pdf, rx_pdf) = mpsc::channel::<FileDialogOutcome>();
    let handle_pdf = std::thread::spawn(move || {
        let guard = FileDialogCompletionGuard::new(
            FileDialogOutcome::ExportPdf {
                request_id: "normal-pdf".to_string(),
                setup: Box::new(DesktopPrintSetup::default()),
                chosen_path: None,
            },
            move |out| {
                let _ = tx_pdf.send(out);
            },
        );
        // Normal path sends chosen path ONCE (drop fallback is disarmed!)
        guard.complete(FileDialogOutcome::ExportPdf {
            request_id: "normal-pdf".to_string(),
            setup: Box::new(DesktopPrintSetup::default()),
            chosen_path: Some(PathBuf::from("out.pdf")),
        });
    });
    handle_pdf.join().unwrap();
    match rx_pdf.recv_timeout(Duration::from_secs(2)).unwrap() {
        FileDialogOutcome::ExportPdf {
            request_id,
            chosen_path,
            ..
        } => {
            assert_eq!(request_id, "normal-pdf");
            assert_eq!(chosen_path, Some(PathBuf::from("out.pdf")));
        }
        other => panic!("unexpected outcome: {other:?}"),
    }
    assert!(
        rx_pdf.try_recv().is_err(),
        "normal complete() must disarm drop fallback and emit strictly 1 event"
    );
}

// ============================================================================
// #44-4, #44-8, #45-2: JS Bridge Races, Closed-Tab No-Fallback & Tab Auto-Scroll
// ============================================================================

#[test]
fn r3_44_4_44_8_45_2_desktop_bridge_races_tab_not_found_and_narrow_tab_autoscroll() {
    let roots = UiAssetRoots::discover().expect("discover UI assets");
    let css_src = fs::read_to_string(roots.ui_dir.join("desktop.css")).unwrap();
    let js_path = roots.ui_dir.join("desktop-bridge.js");

    // `#45-2` CSS verification: scrollable `.rs-doc-tabs` with `min-width: 0` + narrow `<= 760px` collapse
    assert!(
        css_src.contains(".rs-doc-tabs {") && css_src.contains("min-width: 0;"),
        ".rs-doc-tabs must set min-width: 0 for proper flex overflow scrolling"
    );
    assert!(
        css_src.contains("@media (max-width: 760px)")
            && css_src.contains(".rs-lan-btn #lan-btn-label")
            && css_src.contains("max-width: 176px;"),
        "desktop.css must collapse #lan-btn-label and cap tab width below 760px so 700x500 shows active 2nd tab unclipped"
    );

    let harness = r#"
import fs from 'node:fs';
import vm from 'node:vm';

const bridgePath = process.argv[1];
let src = fs.readFileSync(bridgePath, 'utf8');
src = src
  .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/core['"];?/,
    `const WasmBackendAdapter = class { async init() {} };
     const defineSpreadsheetElement = () => {};`)
  .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/collab['"];?/,
    `const LanCollabClient = class { async connect() {} async disconnect() {} };`)
  .replace(/await\s+import\(['"]@rspreadsheet\/wasm['"]\)/, 'null');

const elements = new Map();
const winListeners = new Map();
const scrollCalls = [];

function makeEl(id, tag = 'div') {
  const elListeners = new Map();
  const classSet = new Set();
  const attrs = new Map();
  const children = [];
  const node = {
    id,
    tagName: tag.toUpperCase(),
    hidden: false,
    disabled: false,
    open: false,
    value: '',
    checked: false,
    dataset: {},
    innerHTML: '',
    textContent: '',
    className: '',
    children,
    classList: {
      add: (...c) => c.forEach((x) => classSet.add(x)),
      remove: (...c) => c.forEach((x) => classSet.delete(x)),
      contains: (x) => classSet.has(x),
    },
    setAttribute: (k, v) => attrs.set(k, String(v)),
    getAttribute: (k) => attrs.get(k) ?? null,
    removeAttribute: (k) => attrs.delete(k),
    appendChild: (ch) => { children.push(ch); return ch; },
    append: (...chs) => { children.push(...chs); },
    querySelectorAll: () => [],
    focus: () => {},
    scrollIntoView: (opts) => {
      scrollCalls.push({ tabId: node.dataset.tabId, selected: attrs.get('aria-selected'), opts });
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
  };
  if (id) elements.set(id, node);
  return node;
}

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
  'icon-theme-sun', 'icon-theme-moon', 'print-gridlines', 'print-headings'
]) makeEl(id);

let contentVer = 1;
let fetchMode = 'ok';
let inFlightFetchAbortCount = 0;
const fetchLog = [];
const rpcLog = [];
let pendingFetchResolve = null;

const rsHost = elements.get('rs-host');
rsHost.setAttribute('locale', 'vi-VN');
rsHost.setAnimationsPaused = () => {};
rsHost.loadBytes = async () => {};
rsHost.saveXlsx = async () => new Uint8Array([0x50, 0x4B, 0x03, 0x04, contentVer, 1, 2, 3]);
rsHost.backend = {
  getActiveSheetIndex: () => 0,
  collabStateVector: () => new Uint8Array(),
  getContentVersion: () => contentVer,
};
rsHost.controller = {
  generatePrintHtml: () => '<!doctype html><html><body></body></html>',
};

const docEl = makeEl('html-root', 'html');
docEl.setAttribute('data-rs-theme', 'light');

const win = {
  location: { pathname: '/index.html', protocol: 'http:', host: 'rspreadsheet.localhost' },
  ipc: {
    postMessage: (raw) => {
      const req = JSON.parse(raw);
      rpcLog.push(req);
      queueMicrotask(() => {
        let result = {};
        if (req.method === 'app.getEnv') {
          result = {
            theme: 'light',
            ipcToken: 'r3token1234567890abcdef',
            tabs: [{ tabId: 1, title: 'Bảng tính 1.xlsx', formatBadge: 'XLSX', dirty: false }],
            activeTabId: 1,
            recoverableSessions: [],
            lanStatus: { active: false },
          };
        } else if (req.method === 'tab.new') {
          result = {
            tabs: [
              { tabId: 1, title: 'Bảng tính 1.xlsx', formatBadge: 'XLSX', dirty: false },
              { tabId: 2, title: 'Bảng tính 2.xlsx', formatBadge: 'XLSX', dirty: false },
            ],
            activeTabId: 2,
            delivery: 'inline-base64',
            xlsxBase64: Buffer.from([0x50, 0x4B, 0x03, 0x04]).toString('base64'),
          };
        } else if (req.method === 'file.save') {
          result = {
            saved: true,
            tab: { tabId: req.params.tabId, title: 'Bảng tính 2.xlsx', formatBadge: 'XLSX', dirty: false },
            tabs: [
              { tabId: 1, title: 'Bảng tính 1.xlsx', formatBadge: 'XLSX', dirty: false },
              { tabId: 2, title: 'Bảng tính 2.xlsx', formatBadge: 'XLSX', dirty: false },
            ],
          };
        } else if (req.method === 'tab.switch') {
          result = {
            tabs: [
              { tabId: 1, title: 'Bảng tính 1.xlsx', formatBadge: 'XLSX', dirty: false },
              { tabId: 2, title: 'Bảng tính 2.xlsx', formatBadge: 'XLSX', dirty: true },
            ],
            activeTabId: req.params.tabId,
            delivery: 'inline-base64',
            xlsxBase64: Buffer.from([0x50, 0x4B, 0x03, 0x04]).toString('base64'),
          };
        } else if (req.method === 'app.prepareClose') {
          result = { canCloseImmediately: true, dirtyTabs: [] };
        } else if (req.method === 'app.confirmClose') {
          result = { closing: true };
        } else if (req.method === 'recovery.save') {
          result = { staleIgnored: false, recovery: { tabId: req.params.tabId } };
        }
        win.__RS_DESKTOP_ON_HOST_MESSAGE__({
          type: 'response',
          requestId: req.requestId,
          ok: true,
          result,
        });
      });
    },
  },
  addEventListener: (ev, fn) => {
    if (!winListeners.has(ev)) winListeners.set(ev, []);
    winListeners.get(ev).push(fn);
  },
  dispatchWindowEvent: (evObj) => {
    for (const fn of (winListeners.get(evObj.type) || [])) fn(evObj);
  },
  confirm: () => true,
  requestAnimationFrame: (cb) => { setTimeout(cb, 0); return 1; },
  requestIdleCallback: (cb) => setTimeout(() => cb({ didTimeout: false, timeRemaining: () => 50 }), 0),
  cancelIdleCallback: (id) => clearTimeout(id),
  DOMParser: class { parseFromString(html) { return { querySelectorAll: () => [], body: { innerHTML: html } }; } },
  setTimeout,
  clearTimeout,
  setInterval: () => 1,
  clearInterval: () => {},
  btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
  atob: (s) => Buffer.from(s, 'base64').toString('binary'),
};

const fetchMock = (url, opts) => {
  fetchLog.push({ url, hasSignal: Boolean(opts?.signal), abortedAtStart: Boolean(opts?.signal?.aborted) });
  if (fetchMode === 'hang-until-abort') {
    return new Promise((resolve, reject) => {
      pendingFetchResolve = resolve;
      if (opts?.signal) {
        opts.signal.addEventListener('abort', () => {
          inFlightFetchAbortCount += 1;
          const e = new Error('Aborted');
          e.name = 'AbortError';
          reject(e);
        });
      }
    });
  }
  if (fetchMode === '410-tab-not-found') {
    return Promise.resolve({
      ok: false,
      status: 410,
      json: async () => ({ ok: false, error: { code: 'TAB_NOT_FOUND', message: 'Tab closed' } }),
    });
  }
  if (fetchMode === '404-tab-not-found-json') {
    return Promise.resolve({
      ok: false,
      status: 404,
      json: async () => ({ ok: false, error: { code: 'TAB_NOT_FOUND', message: 'Tab closed' } }),
    });
  }
  if (fetchMode === '404-missing-endpoint') {
    return Promise.resolve({
      ok: false,
      status: 404,
      json: async () => { throw new Error('plain text 404'); },
    });
  }
  if (fetchMode === 'stale-ignored') {
    return Promise.resolve({
      ok: true,
      status: 200,
      json: async () => ({ ok: true, staleIgnored: true, receivedSeq: 1, latestSeq: 99 }),
    });
  }
  return Promise.resolve({ ok: true, status: 200, json: async () => ({ ok: true, staleIgnored: false }) });
};

const ctx = vm.createContext({
  window: win,
  document: {
    documentElement: docEl,
    getElementById: (id) => elements.get(id) ?? null,
    querySelectorAll: () => [],
    createElement: (tag) => makeEl('', tag),
  },
  DOMParser: win.DOMParser,
  AbortController,
  fetch: fetchMock,
  performance: { now: () => 10 },
  navigator: { clipboard: { writeText: async () => {} } },
  requestAnimationFrame: win.requestAnimationFrame,
  setTimeout,
  clearTimeout,
  setInterval: win.setInterval,
  clearInterval: win.clearInterval,
  btoa: win.btoa,
  atob: win.atob,
  encodeURIComponent,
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
  Date,
  queueMicrotask,
});

// Make debounce instant for deterministic testing of in-flight autosave abort
const origSetTimeout = setTimeout;
ctx.setTimeout = (fn, ms, ...args) => origSetTimeout(fn, ms >= 1000 ? 15 : ms, ...args);
win.setTimeout = ctx.setTimeout;

vm.runInContext(src, ctx);
const sleep = (ms) => new Promise((r) => origSetTimeout(r, ms));
await sleep(30);

// 1. `#45-2`: Creating a 2nd tab MUST call `scrollIntoView({ block: 'nearest', inline: 'nearest' })` on Tab 2!
scrollCalls.length = 0;
elements.get('btn-new-tab').click();
await sleep(30);
const lastScroll = scrollCalls.at(-1);
if (
  !lastScroll ||
  lastScroll.tabId !== '2' ||
  lastScroll.selected !== 'true' ||
  lastScroll.opts?.block !== 'nearest' ||
  lastScroll.opts?.inline !== 'nearest'
) {
  throw new Error(`Expected active 2nd tab scrollIntoView({block:'nearest', inline:'nearest'}), got ${JSON.stringify(scrollCalls)}`);
}

// 2. `#44-4`: Start hanging autosave fetch on Tab 2 -> press Ctrl+S (`file.save`) -> MUST abort in-flight fetch,
//    NOT fall back to Base64 `recovery.save`, and send strictly higher `snapshotSeq` on `file.save`!
fetchMode = 'hang-until-abort';
fetchLog.length = 0;
rpcLog.length = 0;
contentVer = 10;
rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
await sleep(45);
if (fetchLog.length !== 1 || !fetchLog[0].hasSignal) {
  throw new Error(`Expected 1 in-flight binary upload with AbortSignal, got ${JSON.stringify(fetchLog)}`);
}
const autosaveSeqMatch = fetchLog[0].url.match(/[?&]seq=(\d+)/);
if (!autosaveSeqMatch) {
  throw new Error(`Binary recovery URL must carry &seq=<n>, got ${fetchLog[0].url}`);
}
const autosaveSeq = Number(autosaveSeqMatch[1]);

contentVer = 11;
elements.get('btn-save-file').click();
await sleep(40);
if (inFlightFetchAbortCount !== 1) {
  throw new Error(`Expected Ctrl+S to abort in-flight recovery upload, abortCount=${inFlightFetchAbortCount}`);
}
if (rpcLog.some((r) => r.method === 'recovery.save')) {
  throw new Error(`Aborted fetch MUST NOT fall back to Base64 recovery.save RPC: ${JSON.stringify(rpcLog)}`);
}
const saveCall = rpcLog.find((r) => r.method === 'file.save');
if (!saveCall || !(saveCall.params.snapshotSeq > autosaveSeq)) {
  throw new Error(`file.save must carry snapshotSeq > autosaveSeq (${autosaveSeq}), got ${JSON.stringify(saveCall)}`);
}

// 3. `#44-8`: HTTP 410 TAB_NOT_FOUND AND HTTP 404 with error.code === 'TAB_NOT_FOUND'
//    MUST NOT fall back to Base64 `recovery.save` RPC!
for (const mode of ['410-tab-not-found', '404-tab-not-found-json']) {
  fetchMode = mode;
  rpcLog.length = 0;
  contentVer += 1;
  rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
  await sleep(45);
  if (rpcLog.some((r) => r.method === 'recovery.save')) {
    throw new Error(`Mode ${mode} MUST NOT trigger wasted Base64 recovery.save fallback!`);
  }
}

// 4. `#44-8` control: plain non-JSON HTTP 404 (endpoint genuinely absent) DOES still fall back cleanly!
fetchMode = '404-missing-endpoint';
rpcLog.length = 0;
contentVer += 1;
rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
await sleep(45);
const fallbackRpc = rpcLog.find((r) => r.method === 'recovery.save');
if (!fallbackRpc || !(fallbackRpc.params.snapshotSeq > 0)) {
  throw new Error(`Missing endpoint 404 should fall back to sequenced recovery.save, got ${JSON.stringify(rpcLog)}`);
}

// 5. `#44-4`: `tab.switch` aborts stale in-flight upload when content changed, flushes newer seq,
//    and passes `previousTabId` + `previousSnapshotSeq` to Rust!
fetchMode = 'hang-until-abort';
inFlightFetchAbortCount = 0;
fetchLog.length = 0;
rpcLog.length = 0;
contentVer += 1;
rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
await sleep(45);
if (fetchLog.length !== 1) {
  throw new Error(`Expected hanging upload before tab.switch, got ${JSON.stringify(fetchLog)}`);
}
// Edit again before switching tabs so the hanging upload is stale and MUST be aborted!
fetchMode = 'ok';
contentVer += 1;
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'Tab', preventDefault: () => {} });
await sleep(50);
if (inFlightFetchAbortCount !== 1) {
  throw new Error(`tab.switch with newer edit must abort stale in-flight upload, got ${inFlightFetchAbortCount}`);
}
if (fetchLog.length < 2) {
  throw new Error(`tab.switch must upload latest snapshot after aborting stale one, got ${JSON.stringify(fetchLog)}`);
}
const switchCall = rpcLog.find((r) => r.method === 'tab.switch');
if (!switchCall || switchCall.params.previousTabId !== 2 || !(switchCall.params.previousSnapshotSeq > 0)) {
  throw new Error(`tab.switch must report previousTabId & previousSnapshotSeq, got ${JSON.stringify(switchCall)}`);
}

// 6. `#44-4`: `app.prepareClose` aborts in-flight upload and passes strictly monotonic `snapshotSeq`!
fetchMode = 'hang-until-abort';
inFlightFetchAbortCount = 0;
rpcLog.length = 0;
contentVer += 1;
rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
await sleep(45);
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-window-close-requested',
  payload: {},
});
await sleep(45);
if (inFlightFetchAbortCount !== 1) {
  throw new Error(`prepareClose must abort in-flight recovery upload, got abortCount=${inFlightFetchAbortCount}`);
}
const prepCall = rpcLog.find((r) => r.method === 'app.prepareClose');
if (!prepCall || !(prepCall.params.snapshotSeq > 0)) {
  throw new Error(`app.prepareClose must send monotonic snapshotSeq, got ${JSON.stringify(prepCall)}`);
}

// 7. `#44-4`: `staleIgnored: true` response must NOT falsely advance `tabSavedContentVersion`,
//    so a subsequent tab switch still flushes the dirty version cleanly!
fetchMode = 'stale-ignored';
fetchLog.length = 0;
contentVer = 40;
rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
await sleep(45);
if (fetchLog.length !== 1) {
  throw new Error(`Expected 1 stale-ignored autosave fetch, got ${fetchLog.length}`);
}
fetchMode = 'ok';
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'Tab', preventDefault: () => {} });
await sleep(50);
if (fetchLog.length !== 2) {
  throw new Error(`After staleIgnored upload, tab switch must still flush version 40, got fetchLog=${JSON.stringify(fetchLog)}`);
}

console.log('R3_DESKTOP_UI_BRIDGE_OK');
"#;

    let out = Command::new("node")
        .arg("--input-type=module")
        .arg("-e")
        .arg(harness)
        .arg(&js_path)
        .output()
        .expect("run Node.js R3 UI bridge regression harness");

    assert!(
        out.status.success(),
        "Node R3 UI harness failed:\nSTDOUT: {}\nSTDERR: {}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(
        String::from_utf8_lossy(&out.stdout).contains("R3_DESKTOP_UI_BRIDGE_OK"),
        "unexpected stdout: {}",
        String::from_utf8_lossy(&out.stdout)
    );
}

// ============================================================================
// #43: Inno Setup Default `StageDir` Path Matches 3-Level Ancestor Repo Root
// ============================================================================

#[test]
fn r3_43_inno_setup_default_stage_dir_points_to_repo_target_release() {
    let manifest_dir = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
    let iss_path = manifest_dir.join("installer").join("windows-inno.iss");
    let iss_src = fs::read_to_string(&iss_path).expect("read windows-inno.iss");

    assert!(
        iss_src.contains(
            r#"#define StageDir "..\..\..\target\release\dist-portable\RSpreadsheet-Portable""#
        ),
        "windows-inno.iss default StageDir must walk 3 levels up to repo target\\release\\dist-portable\\RSpreadsheet-Portable"
    );
    assert!(
        !iss_src.contains(
            r#"#define StageDir "..\..\target\release\dist-portable\RSpreadsheet-Portable""#
        ),
        "broken 2-level StageDir path must be removed"
    );
    assert!(
        iss_src.contains(r#"LicenseFile=..\..\..\LICENSE-MIT"#),
        "LicenseFile sanity check (same 3-level depth)"
    );
}
