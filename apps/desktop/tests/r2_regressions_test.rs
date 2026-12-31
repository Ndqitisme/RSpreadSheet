//! Round-2 regression tests covering all Desktop findings from `#24`, `#26`, and `#29`:
//! - `#24-4`: Strictly FIFO async recovery writer (no stale-over-new reordering) + disk error surfacing.
//! - `#24-5`: COM dialog & PDF export lifecycle guard (`CloseRequested` safety + `SingleInstanceWake`/drop queuing).
//! - `#24-6`: Fast OpenXML header validation (rejects corrupt ZIP / non-OpenXML ZIP) + `sheet_names` & `activeTab` preservation for CSV export.
//! - `#24-10`: `ProtocolAssetCache` query-stripped normalization, `Arc<[u8]>`, `.wasm` exclusion, byte cap, and dev-mode bypass.
//! - `#29-2b`: Binary recovery upload (`POST /__ipc/recovery-save?tabId=<id>` + `X-RS-IPC-Token`), `lastSavedContentVersion` skip, adaptive debounce.
//! - `#26-1..7`: `hide-app-actions flat`, `rs-print-request` single-dialog `Ctrl+P`, `--rs-bg-subtle` tab seam,
//!   Marching Ants modal/focus pause, 800×600 print dialog scroll, `(pointer: coarse)` narrow topbar, industrial copy.

mod common;

use std::fs;
use std::path::PathBuf;
use std::process::Command;
use std::sync::Arc;

use common::PersistentTestDir;
use http::{HeaderMap, HeaderValue, Method, Response, StatusCode, header};
use rspreadsheet_desktop::document_manager::{DocumentError, DocumentManager, TabId};
use rspreadsheet_desktop::ipc_router::{IpcRouter, encode_base64};
use rspreadsheet_desktop::single_instance::SingleInstancePayload;
use rspreadsheet_desktop::webview_host::{
    BINARY_RECOVERY_SAVE_PATH, DialogLifecycleGuard, IPC_TOKEN_HEADER, ProtocolAssetCache,
    UiAssetRoots, UiSource, is_binary_recovery_save_uri, normalize_protocol_path,
    validate_binary_recovery_request,
};
use rspreadsheet_model::{CellValue, StyleId, Workbook};
use rspreadsheet_xlsx::{
    EmptyFormulaSource, LoadOptions, OpcWriter, ZipCompression, read_xlsx_bytes, write_xlsx_bytes,
};
use serde_json::{Value, json};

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

fn make_three_sheet_xlsx_active_tab_2() -> Vec<u8> {
    let mut wb = Workbook::empty();
    let s1 = wb.add_sheet("Doanh thu").unwrap();
    let s2 = wb.add_sheet("Chi phí").unwrap();
    let s3 = wb.add_sheet("Tổng hợp").unwrap();
    wb.active_sheet = s3;

    let t1 = wb.strings.intern("Trang 1 — Doanh thu");
    let t2 = wb.strings.intern("Trang 2 — Chi phí");
    let t3 = wb.strings.intern("Trang 3 — Tổng hợp Quý 4");

    for (sid, txt, num) in [(s1, t1, 111.0), (s2, t2, 222.0), (s3, t3, 98_765.0)] {
        let sh = wb.sheet_mut(sid).unwrap();
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        let (_, c1) = sh.ensure_cell_ids(0, 1).unwrap();
        sh.set_cell(r0, c0, CellValue::Text(txt), None, StyleId::DEFAULT);
        sh.set_cell(r0, c1, CellValue::Number(num), None, StyleId::DEFAULT);
    }

    write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap()
}

// ============================================================================
// #24-6: Fast OpenXML Validation, `sheet_names` & `activeTab = 2` Preservation
// ============================================================================

#[test]
fn r2_24_6_rejects_corrupt_zip_and_non_xlsx_zip_and_preserves_multisheet_active_tab_for_csv() {
    let workspace = PersistentTestDir::new("r2-24-6-openxml");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let docs_dir = workspace.path().join("Docs");
    fs::create_dir_all(&docs_dir).unwrap();

    let mut mgr = DocumentManager::new(&app_data).unwrap();

    // 1. Corrupt ZIP with BOTH local header magic (`PK\x03\x04`) and fake EOCD (`PK\x05\x06`)
    //    (which previously fooled `has_zip_eocd`!) MUST be rejected BEFORE creating any tab!
    let mut fake_eocd = Vec::from(b"PK\x03\x04corrupted-body-not-valid-zip".as_slice());
    fake_eocd.extend_from_slice(b"PK\x05\x06");
    fake_eocd.extend_from_slice(&[0u8; 18]);
    let corrupt_path = docs_dir.join("FakeEocd.xlsx");
    fs::write(&corrupt_path, &fake_eocd).unwrap();

    assert!(
        matches!(
            mgr.open_from_bytes("FakeEocd.xlsx", &fake_eocd),
            Err(DocumentError::Format { .. })
        ),
        "corrupt ZIP with fake PK\\x05\\x06 MUST be rejected"
    );
    assert!(
        matches!(mgr.open_file(&corrupt_path), Err(DocumentError::Format { .. })),
        "open_file on corrupt ZIP MUST be rejected"
    );
    assert_eq!(mgr.tab_count(), 0, "rejected corrupt ZIP must not create a broken tab");

    // 2. Valid non-OpenXML ZIP (contains `hello.txt`, zero `xl/workbook.xml`) MUST be rejected!
    let mut non_xlsx_writer = OpcWriter::new();
    non_xlsx_writer
        .add_entry("hello.txt", b"not a spreadsheet", ZipCompression::Stored)
        .unwrap();
    let non_xlsx_zip = non_xlsx_writer.finish();
    let renamed_zip_path = docs_dir.join("PlainZipRenamed.xlsx");
    fs::write(&renamed_zip_path, &non_xlsx_zip).unwrap();

    assert!(
        matches!(
            mgr.open_from_bytes("PlainZipRenamed.xlsx", &non_xlsx_zip),
            Err(DocumentError::Format { .. })
        ),
        "valid non-OpenXML ZIP renamed .xlsx MUST be rejected"
    );
    assert!(
        matches!(
            mgr.open_file(&renamed_zip_path),
            Err(DocumentError::Format { .. })
        ),
        "open_file on non-OpenXML ZIP MUST be rejected"
    );
    assert_eq!(mgr.tab_count(), 0, "non-OpenXML ZIP must not create a broken tab");

    // Non-OpenXML ZIP placed inside `recovery/` with matching CRC-32 manifest must ALSO be ignored
    // by `list_recoverable_sessions`!
    let bogus_xlsx = mgr.recovery_dir().join("tab-999.recovery.xlsx");
    let bogus_json = mgr.recovery_dir().join("tab-999.recovery.json");
    fs::write(&bogus_xlsx, &non_xlsx_zip).unwrap();
    fs::write(
        &bogus_json,
        serde_json::to_vec(&json!({
            "tabId": 999,
            "title": "Bogus.xlsx",
            "originalPath": Value::Null,
            "originalFormat": "xlsx",
            "savedUnixMs": 1_766_700_000_000u64,
            "xlsxByteLen": non_xlsx_zip.len(),
            "xlsxCrc32": crc32fast::hash(&non_xlsx_zip),
        }))
        .unwrap(),
    )
    .unwrap();
    assert!(
        mgr.list_recoverable_sessions().unwrap().is_empty(),
        "list_recoverable_sessions must reject non-OpenXML ZIP payloads"
    );
    let _ = fs::remove_file(&bogus_xlsx);
    let _ = fs::remove_file(&bogus_json);

    // 3. Multi-sheet `.xlsx` with `activeTab = 2` (Sheet 3 active) MUST populate real `sheet_names`
    //    and `active_sheet_index == 2`, and immediate `Save As CSV` MUST export Sheet 3!
    let multi_bytes = make_three_sheet_xlsx_active_tab_2();
    let multi_path = docs_dir.join("MultiSheetActive3.xlsx");
    fs::write(&multi_path, &multi_bytes).unwrap();

    let opened = mgr.open_file(&multi_path).expect("open 3-sheet xlsx");
    assert_eq!(
        opened.info.sheet_names,
        vec![
            "Doanh thu".to_string(),
            "Chi phí".to_string(),
            "Tổng hợp".to_string()
        ]
    );
    assert_eq!(
        opened.info.active_sheet_index, 2,
        "active_sheet_index must reflect xl/workbook.xml activeTab=2"
    );

    let csv_out = docs_dir.join("ActiveSheet3.csv");
    mgr.save_tab_as(TabId(opened.info.tab_id), &csv_out, None)
        .expect("Save As CSV immediately after open");
    let csv_text = fs::read_to_string(&csv_out).unwrap();
    assert!(
        csv_text.contains("Trang 3 — Tổng hợp Quý 4") && csv_text.contains("98765"),
        "Save As CSV must export Sheet 3 (activeTab=2), got: {csv_text:?}"
    );
    assert!(
        !csv_text.contains("Trang 1 — Doanh thu"),
        "Save As CSV must NOT erroneously export Sheet 1 when activeTab=2: {csv_text:?}"
    );
}

// ============================================================================
// #24-4: Strictly FIFO Recovery Writer + Disk Write Error Tracking
// ============================================================================

#[test]
fn r2_24_4_fifo_recovery_writer_preserves_latest_order_and_surfaces_disk_errors() {
    let workspace = PersistentTestDir::new("r2-24-4-fifo");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");

    let mut router = IpcRouter::new(&app_data, None, false).unwrap();
    let t1 = router
        .handle_raw_json(
            &json!({ "requestId": "1", "method": "tab.new", "params": { "title": "FIFO-A.xlsx" } })
                .to_string(),
        )
        .immediate_response
        .unwrap();
    let tab1_id = t1.result.unwrap()["tab"]["tabId"].as_u64().unwrap();

    let t2 = router
        .handle_raw_json(
            &json!({ "requestId": "2", "method": "tab.new", "params": { "title": "FIFO-B.xlsx" } })
                .to_string(),
        )
        .immediate_response
        .unwrap();
    let tab2_id = t2.result.unwrap()["tab"]["tabId"].as_u64().unwrap();

    // Rapidly enqueue 25 consecutive snapshots for Tab 1 (mixing JSON RPC & binary path)
    // and 15 for Tab 2 -> strictly FIFO worker guarantees final disk snapshot is ALWAYS the last one!
    for v in 1..=25u32 {
        let bytes = make_single_sheet_xlsx("Sheet1", f64::from(v), Some(&format!("Rev-{v}")));
        if v % 2 == 0 {
            router
                .handle_binary_recovery_save(TabId(tab1_id), &bytes)
                .expect("binary recovery save");
        } else {
            let resp = router
                .handle_raw_json(
                    &json!({
                        "requestId": format!("rec-{v}"),
                        "method": "recovery.save",
                        "params": { "tabId": tab1_id, "xlsxBase64": encode_base64(&bytes) }
                    })
                    .to_string(),
                )
                .immediate_response
                .unwrap();
            assert!(resp.ok);
        }
        if v <= 15 {
            let b2 = make_single_sheet_xlsx("Sheet1", f64::from(v * 10), None);
            router
                .handle_binary_recovery_save(TabId(tab2_id), &b2)
                .expect("tab2 binary recovery save");
        }
    }

    router
        .drain_and_check_recovery_writes()
        .expect("all valid FIFO writes must succeed with 0 errors");

    let disk_t1 = fs::read(
        router
            .docs
            .recovery_dir()
            .join(format!("tab-{tab1_id}.recovery.xlsx")),
    )
    .unwrap();
    let (wb1, _) = read_xlsx_bytes(&disk_t1, &LoadOptions::default()).unwrap();
    assert_eq!(
        wb1.sheets[0].get_value_at(0, 0),
        CellValue::Number(25.0),
        "latest snapshot (v25) must NEVER be overwritten by an older queued snapshot"
    );

    let disk_t2 = fs::read(
        router
            .docs
            .recovery_dir()
            .join(format!("tab-{tab2_id}.recovery.xlsx")),
    )
    .unwrap();
    let (wb2, _) = read_xlsx_bytes(&disk_t2, &LoadOptions::default()).unwrap();
    assert_eq!(wb2.sheets[0].get_value_at(0, 0), CellValue::Number(150.0));

    // Disk write error surfacing: replace `tab-<tab1_id>.recovery.xlsx` with a directory so
    // `atomic_write_file` rename fails deterministically -> error MUST be recorded & surfaced!
    let target_xlsx = router
        .docs
        .recovery_dir()
        .join(format!("tab-{tab1_id}.recovery.xlsx"));
    fs::remove_file(&target_xlsx).unwrap();
    fs::create_dir(&target_xlsx).unwrap();

    let failing_bytes = make_single_sheet_xlsx("Sheet1", 999.0, None);
    router
        .handle_binary_recovery_save(TabId(tab1_id), &failing_bytes)
        .expect("staging succeeds before worker hits disk failure");

    let check_res = router.drain_and_check_recovery_writes();
    assert!(
        check_res.is_err(),
        "drain_and_check_recovery_writes MUST report disk failure instead of swallowing it"
    );
    assert!(
        router.last_recovery_write_error(TabId(tab1_id)).is_some(),
        "last_recovery_write_error must record failure for failed tab"
    );

    let list_resp = router
        .handle_raw_json(
            &json!({ "requestId": "list-err", "method": "app.getEnv", "params": {} }).to_string(),
        )
        .immediate_response
        .unwrap();
    assert!(
        list_resp.result.as_ref().unwrap()["recoveryWriteErrors"]
            .get(tab1_id.to_string())
            .and_then(Value::as_str)
            .is_some(),
        "app.getEnv must surface recorded recovery write errors per tab"
    );

    // Clear obstacle -> subsequent write succeeds and clears the tab's recorded error!
    fs::remove_dir(&target_xlsx).unwrap();
    let recovered_bytes = make_single_sheet_xlsx("Sheet1", 1000.0, None);
    router
        .handle_binary_recovery_save(TabId(tab1_id), &recovered_bytes)
        .unwrap();
    router
        .drain_and_check_recovery_writes()
        .expect("error must clear once subsequent write succeeds");
    assert!(router.last_recovery_write_error(TabId(tab1_id)).is_none());
}

// ============================================================================
// #24-5: Cross-Thread COM Dialog & PDF Export Lifecycle Guard
// ============================================================================

#[test]
fn r2_24_5_dialog_lifecycle_guard_blocks_close_and_queues_wake_and_drops() {
    let mut guard = DialogLifecycleGuard::default();
    assert!(guard.can_accept_close_request());
    assert!(!guard.is_busy_for_tab_mutation());

    // Enter modal COM dialog -> CloseRequested blocked, duplicate dialog blocked
    assert!(guard.begin_file_dialog());
    assert!(!guard.begin_file_dialog());
    assert!(
        !guard.can_accept_close_request(),
        "CloseRequested MUST be blocked while COM modal dialog holds owner_hwnd"
    );
    assert!(guard.is_busy_for_tab_mutation());

    // Incoming DroppedFile & SingleInstanceWake MUST be queued while dialog is open
    assert!(
        guard
            .queue_or_pass_files(true, vec![PathBuf::from("dropped.xlsx")])
            .is_none()
    );
    let wake = SingleInstancePayload {
        files: vec!["woken.xlsx".to_string()],
        cwd: None,
        activate: true,
    };
    assert!(guard.queue_or_pass_wake(true, wake.clone()).is_none());
    assert_eq!(guard.pending_file_count(), 1);
    assert_eq!(guard.pending_wake_count(), 1);

    let (files_during, wakes_during) = guard.drain_ready(true);
    assert!(files_during.is_empty() && wakes_during.is_empty());

    // Simulate ExportPdf dialog finishing and transitioning straight into async WebView2 PrintToPdf:
    // CloseRequested is allowed again (modal dialog exited), but tab mutation stays deferred until PDF finishes!
    guard.end_file_dialog();
    guard.begin_pdf_export();
    assert!(guard.can_accept_close_request());
    assert!(guard.is_busy_for_tab_mutation());
    let (files_pdf, wakes_pdf) = guard.drain_ready(true);
    assert!(
        files_pdf.is_empty() && wakes_pdf.is_empty(),
        "queued events must stay deferred while PrintToPdf Light-Paper DOM is active"
    );

    // Once PDF export finishes, all queued events drain cleanly in FIFO order!
    guard.end_pdf_export();
    let (files_done, wakes_done) = guard.drain_ready(true);
    assert_eq!(files_done, vec![PathBuf::from("dropped.xlsx")]);
    assert_eq!(wakes_done, vec![wake]);
    assert_eq!(guard.pending_file_count(), 0);
    assert_eq!(guard.pending_wake_count(), 0);
}

// ============================================================================
// #24-10: Hardened `ProtocolAssetCache`
// ============================================================================

#[test]
fn r2_24_10_protocol_asset_cache_normalizes_query_caps_bytes_skips_wasm_and_bypasses_dev() {
    assert_eq!(
        normalize_protocol_path("rspreadsheet://localhost/desktop-bridge.js?v=1#sec"),
        "/desktop-bridge.js"
    );
    assert_eq!(
        normalize_protocol_path("http://rspreadsheet.localhost/__ipc/recovery-save?tabId=9"),
        BINARY_RECOVERY_SAVE_PATH
    );

    // Files read from the repository are never cached
    let dev_ui = UiSource::Workspace(UiAssetRoots {
        ui_dir: PathBuf::from("ui"),
        repo_packages_dir: Some(PathBuf::from("packages")),
    });
    let dev_cache = ProtocolAssetCache::for_source(&dev_ui);
    assert!(!dev_cache.is_enabled());

    let js_resp = Response::builder()
        .status(StatusCode::OK)
        .header(header::CONTENT_TYPE, "text/javascript; charset=utf-8")
        .header(header::CACHE_CONTROL, "public, max-age=86400, immutable")
        .body(b"console.log('ok');".to_vec())
        .unwrap();
    assert!(!dev_cache.insert_if_cacheable("rspreadsheet://localhost/a.js?v=1", &js_resp));
    assert!(dev_cache.get("rspreadsheet://localhost/a.js").is_none());

    // Prod mode: query-stripped key, Arc<[u8]> sharing, skips `.wasm`, enforces byte cap
    let prod_cache = ProtocolAssetCache::with_limits(true, 1024, 1500);
    assert!(prod_cache.insert_if_cacheable("rspreadsheet://localhost/a.js?v=1", &js_resp));
    assert!(prod_cache.insert_if_cacheable("rspreadsheet://localhost/a.js?v=2#hash", &js_resp));
    assert_eq!(
        prod_cache.entry_count(),
        1,
        "distinct ?query strings must collapse onto one normalized path key"
    );

    let hit1 = prod_cache
        .get("rspreadsheet://localhost/a.js?v=99")
        .expect("cache hit across query string");
    let hit2 = prod_cache
        .get("rspreadsheet://localhost/a.js")
        .expect("cache hit");
    assert!(
        Arc::ptr_eq(&hit1.body_arc(), &hit2.body_arc()),
        "cache hits must share zero-copy Arc<[u8]> backing buffer"
    );

    // Multi-MB `.wasm` is NEVER pinned in Rust RAM
    let wasm_resp = Response::builder()
        .status(StatusCode::OK)
        .header(header::CONTENT_TYPE, "application/wasm")
        .header(header::CACHE_CONTROL, "public, max-age=86400, immutable")
        .body(b"\0asm\x01\0\0\0".to_vec())
        .unwrap();
    assert!(!prod_cache.insert_if_cacheable(
        "rspreadsheet://localhost/assets/wasm/pkg/rspreadsheet_wasm_bg.wasm",
        &wasm_resp
    ));

    // Per-asset and total-bytes limits strictly enforced
    let big_js = Response::builder()
        .status(StatusCode::OK)
        .header(header::CONTENT_TYPE, "text/javascript; charset=utf-8")
        .header(header::CACHE_CONTROL, "public, max-age=86400, immutable")
        .body(vec![b'a'; 1025])
        .unwrap();
    assert!(!prod_cache.insert_if_cacheable("rspreadsheet://localhost/big.js", &big_js));

    let med_js = Response::builder()
        .status(StatusCode::OK)
        .header(header::CONTENT_TYPE, "text/javascript; charset=utf-8")
        .header(header::CACHE_CONTROL, "public, max-age=86400, immutable")
        .body(vec![b'b'; 900])
        .unwrap();
    assert!(prod_cache.insert_if_cacheable("rspreadsheet://localhost/m1.js", &med_js));
    assert!(
        !prod_cache.insert_if_cacheable("rspreadsheet://localhost/m2.js", &med_js),
        "second 900B entry must be rejected when exceeding 1500B total cap"
    );
    assert!(prod_cache.total_cached_bytes() <= 1500);
}

// ============================================================================
// #29-2b: Binary Recovery Upload Endpoint Validation & `X-RS-IPC-Token`
// ============================================================================

#[test]
fn r2_29_2b_binary_recovery_upload_token_and_request_validation() {
    let workspace = PersistentTestDir::new("r2-29-2b-token");
    let app_data1 = workspace.path().join("AppData1").join("RSpreadsheet");
    let app_data2 = workspace.path().join("AppData2").join("RSpreadsheet");

    let mut r1 = IpcRouter::new(&app_data1, None, false).unwrap();
    let r2 = IpcRouter::new(&app_data2, None, false).unwrap();

    assert_eq!(r1.ipc_token().len(), 64);
    assert_ne!(
        r1.ipc_token(),
        r2.ipc_token(),
        "each launch must mint a fresh random X-RS-IPC-Token"
    );

    let env_resp = r1
        .handle_raw_json(&json!({ "requestId": "env", "method": "app.getEnv", "params": {} }).to_string())
        .immediate_response
        .unwrap();
    assert_eq!(
        env_resp.result.unwrap()["ipcToken"].as_str(),
        Some(r1.ipc_token())
    );

    let token = r1.ipc_token();
    let valid_uri = "rspreadsheet://localhost/__ipc/recovery-save?tabId=42";
    assert!(is_binary_recovery_save_uri(valid_uri));
    assert!(!is_binary_recovery_save_uri("rspreadsheet://localhost/index.html"));

    let mut good_headers = HeaderMap::new();
    good_headers.insert(IPC_TOKEN_HEADER, HeaderValue::from_str(token).unwrap());

    assert_eq!(
        validate_binary_recovery_request(&Method::POST, valid_uri, &good_headers, token, 512),
        Ok(TabId(42))
    );
    assert_eq!(
        validate_binary_recovery_request(&Method::GET, valid_uri, &good_headers, token, 512)
            .unwrap_err()
            .0,
        StatusCode::METHOD_NOT_ALLOWED
    );
    assert_eq!(
        validate_binary_recovery_request(&Method::POST, valid_uri, &HeaderMap::new(), token, 512)
            .unwrap_err()
            .0,
        StatusCode::UNAUTHORIZED
    );
    let mut bad_headers = HeaderMap::new();
    bad_headers.insert(IPC_TOKEN_HEADER, HeaderValue::from_static("wrong-token"));
    assert_eq!(
        validate_binary_recovery_request(&Method::POST, valid_uri, &bad_headers, token, 512)
            .unwrap_err()
            .0,
        StatusCode::UNAUTHORIZED
    );
    assert_eq!(
        validate_binary_recovery_request(
            &Method::POST,
            "rspreadsheet://localhost/__ipc/recovery-save",
            &good_headers,
            token,
            512
        )
        .unwrap_err()
        .0,
        StatusCode::BAD_REQUEST
    );
    assert_eq!(
        validate_binary_recovery_request(&Method::POST, valid_uri, &good_headers, token, 0)
            .unwrap_err()
            .0,
        StatusCode::BAD_REQUEST
    );
    assert_eq!(
        validate_binary_recovery_request(
            &Method::POST,
            valid_uri,
            &good_headers,
            token,
            512 * 1024 * 1024 + 1
        )
        .unwrap_err()
        .0,
        StatusCode::PAYLOAD_TOO_LARGE
    );
}

// ============================================================================
// #26-1..7 & #29-2b: HTML, CSS, Industrial Copy, and JS Bridge Regressions
// ============================================================================

#[test]
fn r2_26_desktop_ui_html_css_copy_and_bridge_regressions() {
    let roots = UiAssetRoots::discover().expect("discover UI assets");
    let html_src = fs::read_to_string(roots.ui_dir.join("index.html")).unwrap();
    let css_src = fs::read_to_string(roots.ui_dir.join("desktop.css")).unwrap();
    let bundle_dir = common::PersistentTestDir::new("bridge");
    let js_path = common::bundle_bridge(&roots.ui_dir, bundle_dir.path());

    // 1. Desktop HTML mounts `<r-spreadsheet id="rs-host" ... hide-app-actions host-actions is-share-lan flat>`
    //    with 0 duplicate Save/Open/Print/LAN buttons inside `#rs-desktop-topbar`.
    assert!(
        html_src.contains(r#"<r-spreadsheet id="rs-host" theme="light" mode="sheet" hide-app-actions host-actions is-share-lan flat>"#),
        "apps/desktop/ui/index.html must set hide-app-actions host-actions is-share-lan flat on <r-spreadsheet id=\"rs-host\"> without hardcoding locale"
    );
    for removed_dup in ["btn-open-file", "btn-save-file", "btn-save-as", "btn-print-pdf", "btn-share-lan"] {
        assert!(
            !html_src.contains(&format!("id=\"{removed_dup}\"")),
            "Tier 1 #rs-desktop-topbar must not duplicate Tier 2 Ribbon action {removed_dup}"
        );
    }

    // 1b. R6 About & Support Author dialog lives ONLY in `apps/desktop/ui/` with the exact 5
    //     Wise/Remitly lines and STRICTLY ZERO branch name, province/city, or SWIFT code.
    assert!(
        html_src.contains(r#"id="btn-start-donate""#) && html_src.contains(r#"id="rs-donate-dialog""#),
        "Desktop Start Screen and modal layer must include #btn-start-donate and #rs-donate-dialog"
    );
    for required_line in [
        "Donate via Wise / Remitly (Vietnam Bank Transfer)",
        "Recipient's Currency:",
        "VND",
        "(Vietnamese Dong)",
        "Account Holder Name:",
        "NGUYEN DUC QUI",
        "Bank Name:",
        "VietinBank",
        "(Vietnam Joint Stock Commercial Bank for Industry and Trade)",
        "Account Number:",
        "106875866606",
        "Reference / Message:",
        "Your name or message",
    ] {
        assert!(
            html_src.contains(required_line),
            "apps/desktop/ui/index.html #rs-donate-dialog missing required verbatim line: {required_line}"
        );
    }
    let html_lower = html_src.to_ascii_lowercase();
    for forbidden in [
        "swift",
        "icbvvnvx",
        "bic code",
        "branch",
        "chi nhánh",
        "chi nhanh",
        "province",
        "hanoi",
        "ha noi",
        "ho chi minh",
        "saigon",
    ] {
        assert!(
            !html_lower.contains(forbidden),
            "apps/desktop/ui/index.html must contain ZERO branch/city/SWIFT strings (found {forbidden})"
        );
    }

    // Verify @rspreadsheet/core, @rspreadsheet/viewer, and dotnet stay 100% free of donate/bank strings.
    if let Some(repo_root) = roots.ui_dir.parent().and_then(|p| p.parent()).and_then(|p| p.parent()) {
        for clean_dir in [
            repo_root.join("packages").join("core").join("src"),
            repo_root.join("packages").join("viewer").join("src"),
            repo_root.join("dotnet"),
        ] {
            if !clean_dir.is_dir() {
                continue;
            }
            let mut stack = vec![clean_dir];
            while let Some(dir) = stack.pop() {
                for entry in fs::read_dir(&dir).unwrap().flatten() {
                    let path = entry.path();
                    if path.is_dir() {
                        let name = path.file_name().and_then(|n| n.to_str()).unwrap_or("");
                        if !matches!(name, "bin" | "obj" | "dist" | "node_modules") {
                            stack.push(path);
                        }
                    } else if matches!(
                        path.extension().and_then(|e| e.to_str()),
                        Some("ts" | "js" | "cs")
                    ) {
                        let content = fs::read_to_string(&path).unwrap_or_default();
                        for leaked in ["106875866606", "NGUYEN DUC QUI", "VietinBank", "VietQR"] {
                            assert!(
                                !content.contains(leaked),
                                "{} must remain 100% free of Desktop donate/bank string {leaked}",
                                path.display()
                            );
                        }
                    }
                }
            }
        }
    }

    // 2. Vanilla HTML example also sets `hide-app-actions flat` & `rs-print-request`
    if let Some(repo_root) = roots.ui_dir.parent().and_then(|p| p.parent()).and_then(|p| p.parent()) {
        let example_html = repo_root.join("examples").join("vanilla-html").join("index.html");
        if example_html.is_file() {
            let ex_src = fs::read_to_string(&example_html).unwrap();
            assert!(ex_src.contains("hide-app-actions flat"));
            assert!(ex_src.contains("rs-print-request"));
        }
    }

    // 3. CSS checks (#26-3, #26-4, #26-6)
    assert!(
        css_src.contains(".rs-doc-tab[aria-selected=\"true\"]")
            && css_src.contains("background-color: var(--rs-bg-subtle);"),
        "active desktop tab and ::after seam must match --rs-bg-subtle"
    );
    assert!(
        css_src.contains(".rs-print-layout") && css_src.contains("overflow-y: auto;"),
        ".rs-print-layout must enable vertical scrolling for 800x600 viewports"
    );
    assert!(
        css_src.contains("min-height: 220px;"),
        ".rs-print-preview-pane must shrink to min-height: 220px under max-width: 900px"
    );
    assert!(
        css_src.contains("@media (max-width: 768px) and (pointer: coarse)"),
        "touch sizing inflation must be scoped to (pointer: coarse) so desktop 700x500 stays crisp"
    );
    assert!(
        !css_src.contains("@media (max-width: 768px) {"),
        "unscoped @media (max-width: 768px) must not remain in desktop.css"
    );

    // 4. Industrial copy check (#26-7): zero colloquial "Vui lòng" in webview_host.rs
    let host_rs = fs::read_to_string(
        roots
            .ui_dir
            .parent()
            .unwrap()
            .join("src")
            .join("webview_host.rs"),
    )
    .unwrap();
    assert!(
        !host_rs.contains("Vui lòng"),
        "colloquial 'Vui lòng' must be replaced with industrial voice in webview_host.rs"
    );
    assert!(host_rs.contains("Đóng phiên cũ hoặc mở lại sau vài giây."));

    // 5. Execute `desktop-bridge.js` inside Node VM to verify:
    //    - `rs-print-request` calls `preventDefault()` & opens `#rs-print-dialog` ONCE (no double Ctrl+P)
    //    - `setAnimationsPaused(true/false)` around Open/Save/ExportPDF & `window.__rsHostSetFocused`
    //    - `lastSavedContentVersion` skips redundant export on unchanged workbook
    //    - Binary `POST /__ipc/recovery-save?tabId=...` with `X-RS-IPC-Token` & raw `Uint8Array`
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

function makeEl(id, tag = 'div') {
  const elListeners = new Map();
  const classSet = new Set();
  const attrs = new Map();
  let showModalCount = 0;
  const node = {
    id,
    tagName: tag.toUpperCase(),
    hidden: false,
    disabled: false,
    open: false,
    value: '',
    checked: id === 'print-gridlines',
    dataset: {},
    innerHTML: '',
    textContent: '',
    className: '',
    classList: {
      add: (...c) => c.forEach((x) => classSet.add(x)),
      remove: (...c) => c.forEach((x) => classSet.delete(x)),
      contains: (x) => classSet.has(x),
    },
    setAttribute: (k, v) => attrs.set(k, String(v)),
    getAttribute: (k) => attrs.get(k) ?? null,
    removeAttribute: (k) => attrs.delete(k),
    appendChild: (ch) => ch,
    append: () => {},
    querySelectorAll: () => [],
    focus: () => {},
    showModal: () => {
      if (node.open) throw new Error('InvalidStateError: dialog already open');
      showModalCount += 1;
      node.open = true;
    },
    close: () => { node.open = false; },
    get showModalCount() { return showModalCount; },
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
  'rs-print-dialog', 'rs-print-preview-frame',
  'btn-new-tab',
  'btn-toggle-theme', 'btn-lan-start', 'btn-lan-stop',
  'btn-export-pdf', 'btn-system-print', 'btn-recovery-restore', 'btn-recovery-discard',
  'rs-join-lan-dialog', 'form-join-lan', 'join-lan-error',
  'icon-theme-sun', 'icon-theme-moon', 'print-gridlines', 'print-headings',
  'btn-start-donate', 'rs-donate-dialog', 'donate-vietqr-box', 'rs-about-version',
  'btn-copy-donate-holder', 'btn-copy-donate-account'
]) makeEl(id);

let contentVer = 1;
let saveXlsxCalls = 0;
const pauseLog = [];
const fetchCalls = [];
const rpcCalls = [];
let resolveOpenDialog = null;

const rsHost = elements.get('rs-host');
rsHost.setAttribute('locale', 'vi-VN');
rsHost.setAnimationsPaused = (paused) => { pauseLog.push(Boolean(paused)); };
rsHost.loadBytes = async () => {};
rsHost.saveXlsx = async () => {
  saveXlsxCalls += 1;
  return new Uint8Array([0x50, 0x4B, 0x03, 0x04, 9, 8, 7, 6]);
};
rsHost.backend = {
  getActiveSheetIndex: () => 0,
  collabStateVector: () => new Uint8Array(),
  getContentVersion: () => contentVer,
};
rsHost.controller = {
  generatePrintHtml: () => '<!doctype html><html><head><style></style></head><body><table></table></body></html>',
};

const docEl = makeEl('html-root', 'html');
docEl.setAttribute('data-rs-theme', 'light');

const win = {
  location: { pathname: '/index.html', protocol: 'http:', host: 'rspreadsheet.localhost' },
  ipc: {
    postMessage: (raw) => {
      const req = JSON.parse(raw);
      rpcCalls.push(req);
      if (req.method === 'file.openDialog') {
        resolveOpenDialog = () => {
          win.__RS_DESKTOP_ON_HOST_MESSAGE__({
            type: 'response',
            requestId: req.requestId,
            ok: true,
            result: { cancelled: true, openedCount: 0 },
          });
        };
        return;
      }
      queueMicrotask(() => {
        let result = {};
        if (req.method === 'app.getEnv') {
          result = {
            version: '0.1.0',
            theme: 'light',
            ipcToken: 'deadbeef0123456789abcdef',
            donateVietQrSvg: '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 41 41"><rect width="41" height="41" fill="white"/></svg>',
            tabs: [
              { tabId: 1, title: 'Tab1.xlsx', formatBadge: 'XLSX', dirty: false },
              { tabId: 2, title: 'Tab2.xlsx', formatBadge: 'XLSX', dirty: false },
            ],
            activeTabId: 1,
            recoverableSessions: [],
            lanStatus: { active: false },
          };
        } else if (req.method === 'tab.switch') {
          result = {
            tabs: [
              { tabId: 1, title: 'Tab1.xlsx', formatBadge: 'XLSX', dirty: true },
              { tabId: 2, title: 'Tab2.xlsx', formatBadge: 'XLSX', dirty: false },
            ],
            activeTabId: req.params.tabId,
            delivery: 'inline-base64',
            xlsxBase64: Buffer.from([0x50, 0x4B, 0x03, 0x04]).toString('base64'),
          };
        } else if (req.method === 'file.save' || req.method === 'file.saveAs') {
          result = {
            saved: true,
            tab: { tabId: 1, title: 'Tab1.xlsx', formatBadge: 'XLSX', dirty: false },
            tabs: [
              { tabId: 1, title: 'Tab1.xlsx', formatBadge: 'XLSX', dirty: false },
              { tabId: 2, title: 'Tab2.xlsx', formatBadge: 'XLSX', dirty: false },
            ],
          };
        } else if (req.method === 'print.exportPdf') {
          result = { exported: true, path: 'C:\\out.pdf' };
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
  requestAnimationFrame: (cb) => { setTimeout(cb, 0); return 1; },
  requestIdleCallback: (cb) => setTimeout(() => cb({ didTimeout: false, timeRemaining: () => 50 }), 0),
  cancelIdleCallback: (id) => clearTimeout(id),
  DOMParser: class {
    parseFromString(html) {
      return { querySelectorAll: () => [], body: { innerHTML: html } };
    }
  },
  setTimeout,
  clearTimeout,
  setInterval: () => 1,
  clearInterval: () => {},
  btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
  atob: (s) => Buffer.from(s, 'base64').toString('binary'),
};

const fetchMock = async (url, opts) => {
  fetchCalls.push({ url, opts });
  return { ok: true, status: 200, json: async () => ({ ok: true }) };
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
  fetch: fetchMock,
  performance: { now: () => 100 },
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

vm.runInContext(src, ctx);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
await sleep(30);

// (a) `rs-print-request` prevents default and opens `#rs-print-dialog` ONCE; bubbling Ctrl+P doesn't double-open!
let printReqPrevented = false;
rsHost.dispatchEvent({ type: 'rs-print-request', preventDefault: () => { printReqPrevented = true; } });
if (!printReqPrevented) throw new Error('rs-print-request listener must call preventDefault()');
const printDlg = elements.get('rs-print-dialog');
if (!printDlg.open || printDlg.showModalCount !== 1) {
  throw new Error(`Expected printDialog open once, got open=${printDlg.open} count=${printDlg.showModalCount}`);
}
let keyPrevented = false;
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'p', preventDefault: () => { keyPrevented = true; } });
if (!keyPrevented || printDlg.showModalCount !== 1) {
  throw new Error(`Ctrl+P while dialog open must preventDefault without re-opening (count=${printDlg.showModalCount})`);
}
printDlg.close();

// (b) Marching Ants pause around Open File Dialog (Ribbon `rs-host-action`) + `window.__rsHostSetFocused`
pauseLog.length = 0;
let hostOpenPrevented = false;
rsHost.dispatchEvent({
  type: 'rs-host-action',
  detail: { action: 'open-file' },
  preventDefault: () => { hostOpenPrevented = true; },
});
if (!hostOpenPrevented) throw new Error('rs-host-action listener must call preventDefault()');
await sleep(10);
if (pauseLog.at(-1) !== true) {
  throw new Error(`Expected setAnimationsPaused(true) while Open dialog in flight, log=${JSON.stringify(pauseLog)}`);
}
// Native focus true while dialog still open MUST keep animations paused!
win.__rsHostSetFocused(true);
if (pauseLog.at(-1) !== true) {
  throw new Error('Focus event must not unpause animations while modal dialog is still in flight');
}
resolveOpenDialog();
await sleep(20);
if (pauseLog.at(-1) !== false) {
  throw new Error(`Expected setAnimationsPaused(false) after dialog closed, log=${JSON.stringify(pauseLog)}`);
}

// Native focus loss without dialog pauses, regaining focus resumes!
win.__rsHostSetFocused(false);
if (pauseLog.at(-1) !== true) throw new Error('__rsHostSetFocused(false) must pause animations');
win.__rsHostSetFocused(true);
if (pauseLog.at(-1) !== false) throw new Error('__rsHostSetFocused(true) must resume animations');

// Save As and Export PDF also pause animations around dialogInFlight and resume in finally!
pauseLog.length = 0;
rsHost.dispatchEvent({ type: 'rs-host-action', detail: { action: 'save-as' }, preventDefault() {} });
await sleep(25);
if (!pauseLog.includes(true) || pauseLog.at(-1) !== false) {
  throw new Error(`Expected Save As to pause then resume animations, log=${JSON.stringify(pauseLog)}`);
}
pauseLog.length = 0;
elements.get('btn-export-pdf').click();
await sleep(40);
if (!pauseLog.includes(true) || pauseLog.at(-1) !== false) {
  throw new Error(`Expected Export PDF to pause then resume animations, log=${JSON.stringify(pauseLog)}`);
}

// (c) Simulate initial load of Tab 1 (version = 1), then edit (version = 2), then switch tab twice:
//     First edit flushes ONCE via binary POST `/__ipc/recovery-save?tabId=1` with `X-RS-IPC-Token`;
//     Unchanged tab switch skips redundant `saveXlsx()`!
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tab-bytes',
  payload: { tabId: 1, xlsxBase64: Buffer.from([0x50, 0x4B, 0x03, 0x04]).toString('base64') },
});
await sleep(20);
saveXlsxCalls = 0;
fetchCalls.length = 0;

// Edit bumps content version to 2
contentVer = 2;
rsHost.dispatchEvent({ type: 'rs-cell-change', detail: { kind: 'edit' } });
await sleep(10);

// Trigger tab switch to Tab 2 (via Ctrl+Tab) -> exports ONCE & streams binary Uint8Array with X-RS-IPC-Token!
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'Tab', preventDefault: () => {} });
await sleep(40);
if (saveXlsxCalls !== 1) {
  throw new Error(`Expected exactly 1 saveXlsx export on dirty tab switch (no double export!), got ${saveXlsxCalls}`);
}
if (fetchCalls.length !== 1) {
  throw new Error(`Expected 1 binary fetch upload, got ${fetchCalls.length}`);
}
const up = fetchCalls[0];
if (
  !/^\/__ipc\/recovery-save\?tabId=1&seq=[1-9]\d*$/.test(up.url) ||
  up.opts.method !== 'POST' ||
  up.opts.headers['X-RS-IPC-Token'] !== 'deadbeef0123456789abcdef' ||
  !(up.opts.body instanceof Uint8Array)
) {
  throw new Error(`Invalid binary upload request: ${JSON.stringify({ url: up.url, method: up.opts.method, headers: up.opts.headers, isU8: up.opts.body instanceof Uint8Array })}`);
}
const jsonRecCalls = rpcCalls.filter((c) => c.method === 'recovery.save');
if (jsonRecCalls.length !== 0) {
  throw new Error(`Expected 0 Base64 JSON recovery.save calls when binary endpoint succeeds, got ${jsonRecCalls.length}`);
}

// Now switch back from Tab 2 (unchanged, version still 2) -> MUST call saveXlsx 0 additional times!
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'Tab', preventDefault: () => {} });
await sleep(40);
if (saveXlsxCalls !== 1) {
  throw new Error(`Unchanged tab switch must NOT call saveXlsx again, got total ${saveXlsxCalls}`);
}

// (d) Verify Tier 2 File menu host slot (`about-donate`) + offline VietQR SVG injection + modal open
if (!Array.isArray(rsHost.hostFileMenuItems) || rsHost.hostFileMenuItems[0]?.action !== 'about-donate') {
  throw new Error(`Expected rsHost.hostFileMenuItems to register about-donate, got ${JSON.stringify(rsHost.hostFileMenuItems)}`);
}
if (!elements.get('donate-vietqr-box').innerHTML.startsWith('<svg')) {
  throw new Error('Expected app.getEnv donateVietQrSvg to populate #donate-vietqr-box');
}
const donateDlg = elements.get('rs-donate-dialog');
rsHost.dispatchEvent({
  type: 'rs-host-action',
  detail: { action: 'about-donate' },
  preventDefault: () => {},
});
if (!donateDlg.open || donateDlg.showModalCount !== 1) {
  throw new Error(`Expected about-donate host action to open #rs-donate-dialog once, got open=${donateDlg.open} count=${donateDlg.showModalCount}`);
}
donateDlg.close();

console.log('R2_DESKTOP_UI_BRIDGE_OK');
"#;

    let out = Command::new("node")
        .arg("--input-type=module")
        .arg("-e")
        .arg(harness)
        .arg(&js_path)
        .output()
        .expect("run Node.js R2 UI bridge regression harness");

    assert!(
        out.status.success(),
        "Node R2 UI harness failed:\nSTDOUT: {}\nSTDERR: {}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(
        String::from_utf8_lossy(&out.stdout).contains("R2_DESKTOP_UI_BRIDGE_OK"),
        "unexpected stdout: {}",
        String::from_utf8_lossy(&out.stdout)
    );
}
