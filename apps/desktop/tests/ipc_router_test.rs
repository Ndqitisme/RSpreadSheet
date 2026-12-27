//! Headless end-to-end integration tests for `ipc_router`, custom protocol asset serving (`0 file://`),
//! `SharedBufferRegistry`, and `rspreadsheet.exe` headless CLI flags (`--version`, `--help`, `--check-env` -> `EXIT 0`, 0 GUI popups!).

mod common;

use std::fs;
use std::process::Command;

use common::{PersistentTestDir, build_valid_vietnamese_biff8_xls};
use http::StatusCode;
use rspreadsheet_desktop::file_assoc::InMemoryRegistryBackend;
use rspreadsheet_desktop::ipc_router::{
    HostSideEffect, IpcResponse, IpcRouter, decode_base64, encode_base64,
};
use rspreadsheet_desktop::webview_host::{
    UiAssetRoots, decode_ico_dib_rgba, resolve_custom_protocol_asset,
};
use rspreadsheet_desktop::win_webview2::SharedBufferRegistry;
use rspreadsheet_xlsx::{LoadOptions, read_xlsx_bytes};
use serde_json::{Value, json};

fn call_json(router: &mut IpcRouter, id: &str, method: &str, params: Value) -> IpcResponse {
    let raw = json!({
        "requestId": id,
        "method": method,
        "params": params,
    })
    .to_string();
    router
        .handle_raw_json(&raw)
        .immediate_response
        .expect("expected immediate JSON-RPC response")
}

#[test]
fn ipc_router_handles_all_commands_tabs_open_save_xls_convert_lan_print_and_errors() {
    let workspace = PersistentTestDir::new("ipc-router");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let docs_dir = workspace.path().join("Spreadsheets");
    fs::create_dir_all(&docs_dir).unwrap();

    let mut router = IpcRouter::new(&app_data, None, false).expect("init IpcRouter");

    // 1. `tab.new` + `app.getEnv` + `app.setTheme`
    let r_new = call_json(&mut router, "1", "tab.new", json!({ "title": "Bảng tạm 1.xlsx" }));
    assert!(r_new.ok);
    let tab1_id = r_new.result.as_ref().unwrap()["tab"]["tabId"]
        .as_u64()
        .unwrap();

    let r_env = call_json(&mut router, "2", "app.getEnv", json!({}));
    assert!(r_env.ok);
    assert_eq!(r_env.result.as_ref().unwrap()["tabs"].as_array().unwrap().len(), 1);

    let theme_out = router.handle_raw_json(
        &json!({ "requestId": "3", "method": "app.setTheme", "params": { "theme": "dark" } })
            .to_string(),
    );
    assert!(theme_out.immediate_response.unwrap().ok);
    assert!(matches!(
        theme_out.side_effect,
        Some(HostSideEffect::SetWindowTheme { .. })
    ));

    // 2. `file.convertXlsBase64` (BIFF8 -> `.xlsx` in-memory fast path)
    let xls_bytes = build_valid_vietnamese_biff8_xls();
    let r_conv = call_json(
        &mut router,
        "4",
        "file.convertXlsBase64",
        json!({ "base64": encode_base64(&xls_bytes) }),
    );
    assert!(r_conv.ok);
    let conv_xlsx = decode_base64(
        r_conv.result.as_ref().unwrap()["xlsxBase64"]
            .as_str()
            .unwrap(),
    )
    .unwrap();
    let (conv_wb, _) = read_xlsx_bytes(&conv_xlsx, &LoadOptions::default()).unwrap();
    assert_eq!(conv_wb.sheets[0].name, "Tổng hợp kế toán");

    // 3. `file.openPath` (`.xls` + `.csv`) & `tab.switch` & `file.save` / `file.saveAs`
    let xls_file = docs_dir.join("KeToan97.xls");
    fs::write(&xls_file, &xls_bytes).unwrap();
    let r_open_xls = call_json(
        &mut router,
        "5",
        "file.openPath",
        json!({ "path": xls_file.to_string_lossy() }),
    );
    assert!(r_open_xls.ok);
    let xls_tab_id = r_open_xls.result.as_ref().unwrap()["tab"]["tabId"]
        .as_u64()
        .unwrap();

    // Direct `file.save` on `.xls` without `promptIfSaveAsRequired` returns `SAVE_AS_REQUIRED`
    let r_save_xls = call_json(
        &mut router,
        "6",
        "file.save",
        json!({ "tabId": xls_tab_id }),
    );
    assert!(!r_save_xls.ok);
    assert_eq!(
        r_save_xls.error.as_ref().unwrap().code,
        "SAVE_AS_REQUIRED"
    );

    // `file.saveAs` upgrades `.xls` to `.xlsx` cleanly
    let upgraded_xlsx = docs_dir.join("KeToan_Upgraded.xlsx");
    let r_save_as = call_json(
        &mut router,
        "7",
        "file.saveAs",
        json!({
            "tabId": xls_tab_id,
            "path": upgraded_xlsx.to_string_lossy(),
        }),
    );
    assert!(r_save_as.ok);
    assert!(upgraded_xlsx.is_file());

    // Subsequent `file.save` on the upgraded `.xlsx` tab succeeds directly!
    let r_save_ok = call_json(
        &mut router,
        "8",
        "file.save",
        json!({ "tabId": xls_tab_id }),
    );
    assert!(r_save_ok.ok);

    // `tab.switch` back to `tab1_id`, `tab.markDirty`, `recovery.save`, `recovery.list`
    let r_sw = call_json(&mut router, "9", "tab.switch", json!({ "tabId": tab1_id }));
    assert!(r_sw.ok);
    let r_dirty = call_json(
        &mut router,
        "10",
        "tab.markDirty",
        json!({ "tabId": tab1_id, "dirty": true }),
    );
    assert!(r_dirty.ok);
    let r_rec = call_json(&mut router, "11", "recovery.save", json!({ "tabId": tab1_id }));
    assert!(r_rec.ok);
    let r_rec_list = call_json(&mut router, "12", "recovery.list", json!({}));
    assert_eq!(
        r_rec_list.result.as_ref().unwrap()["sessions"]
            .as_array()
            .unwrap()
            .len(),
        1
    );

    // 4. `print.generateHtml` while router is in Dark Mode -> still emits `#FFFFFF` Light Paper!
    let r_print = call_json(
        &mut router,
        "13",
        "print.generateHtml",
        json!({ "tabId": xls_tab_id }),
    );
    assert!(r_print.ok);
    let print_html = r_print.result.as_ref().unwrap()["html"].as_str().unwrap();
    assert!(print_html.contains("data-rs-print=\"light-only\""));
    assert!(print_html.contains("background:#FFFFFF !important"));
    assert!(print_html.contains("Công ty TNHH Đại Việt — ệộữẳ"));

    // Deferred host effects: `print.exportPdf`, `print.showSystemDialog`, `file.ackSharedBuffer`
    let pdf_eff = router.handle_raw_json(
        &json!({ "requestId": "13b", "method": "print.exportPdf", "params": { "tabId": xls_tab_id } })
            .to_string(),
    );
    assert!(matches!(pdf_eff.side_effect, Some(HostSideEffect::ExportPdf { .. })));

    let sys_print_eff = router.handle_raw_json(
        &json!({ "requestId": "13c", "method": "print.showSystemDialog", "params": {} }).to_string(),
    );
    assert!(matches!(
        sys_print_eff.side_effect,
        Some(HostSideEffect::ShowSystemPrintDialog { .. })
    ));

    let ack_eff = router.handle_raw_json(
        &json!({ "requestId": "13d", "method": "file.ackSharedBuffer", "params": { "transferId": "sb-1" } })
            .to_string(),
    );
    assert!(ack_eff.immediate_response.unwrap().ok);
    assert!(matches!(
        ack_eff.side_effect,
        Some(HostSideEffect::CloseSharedBuffer { .. })
    ));

    // 5. `lan.status` -> `lan.start` (loopback) -> `lan.stop`
    let r_lan0 = call_json(&mut router, "14", "lan.status", json!({}));
    assert_eq!(r_lan0.result.as_ref().unwrap()["active"], json!(false));

    let r_lan_start = call_json(
        &mut router,
        "15",
        "lan.start",
        json!({ "tabId": xls_tab_id, "loopbackOnly": true }),
    );
    assert!(r_lan_start.ok);
    assert_eq!(r_lan_start.result.as_ref().unwrap()["active"], json!(true));
    assert_eq!(
        r_lan_start.result.as_ref().unwrap()["pin"]
            .as_str()
            .unwrap()
            .len(),
        6
    );

    let r_lan_stop = call_json(&mut router, "16", "lan.stop", json!({}));
    assert!(r_lan_stop.ok);
    assert_eq!(r_lan_stop.result.as_ref().unwrap()["active"], json!(false));

    // 6. `tab.close` & safe in-memory `file_assoc` routing
    let r_close = call_json(&mut router, "17", "tab.close", json!({ "tabId": tab1_id }));
    assert!(r_close.ok);

    let mut mem_reg = InMemoryRegistryBackend::new();
    let assoc_resp = router.handle_file_assoc_with_backend(
        &mut mem_reg,
        true,
        std::path::Path::new(r"C:\Apps\rspreadsheet.exe"),
    );
    assert!(assoc_resp.ok);
    assert!(mem_reg.has_key(r"Software\Classes\RSpreadsheet.XLSX"));

    // 7. Error handling: malformed JSON, unknown method, missing parameter, missing file
    let bad_json = router
        .handle_raw_json("{not valid json")
        .immediate_response
        .unwrap();
    assert!(!bad_json.ok);
    assert_eq!(bad_json.error.unwrap().code, "INVALID_JSON");

    let unk = call_json(&mut router, "18", "nonexistent.method", json!({}));
    assert!(!unk.ok);
    assert_eq!(unk.error.unwrap().code, "UNKNOWN_METHOD");

    let miss_param = call_json(&mut router, "19", "file.openPath", json!({}));
    assert!(!miss_param.ok);
    assert_eq!(miss_param.error.unwrap().code, "MISSING_PARAM");

    let miss_file = call_json(
        &mut router,
        "20",
        "file.openPath",
        json!({ "path": docs_dir.join("khong-ton-tai.xlsx").to_string_lossy() }),
    );
    assert!(!miss_file.ok);
    assert_eq!(miss_file.error.unwrap().code, "FILE_IO_ERROR");
}

#[test]
fn custom_protocol_serves_ui_and_wasm_assets_and_blocks_path_traversal() {
    let roots = UiAssetRoots::discover().expect("discover ui/ and packages/*/dist");

    let html_resp = resolve_custom_protocol_asset(&roots, "rspreadsheet://localhost/index.html");
    assert_eq!(html_resp.status(), StatusCode::OK);
    assert_eq!(
        html_resp.headers().get("cache-control").unwrap(),
        "no-cache",
        "HTML entry document must stay no-cache"
    );
    let html_body = String::from_utf8_lossy(html_resp.body());
    assert!(html_body.contains("<r-spreadsheet"));
    assert!(!html_body.contains("file://"));
    assert!(html_body.contains("href=\"/favicon.svg\""));
    assert!(html_body.contains("href=\"/favicon.ico\""));
    assert!(html_body.contains("In tiêu đề dòng/cột"));
    assert!(!html_body.contains("In tiêu đề hàng/cột"));

    let js_resp = resolve_custom_protocol_asset(&roots, "rspreadsheet://localhost/desktop-bridge.js");
    assert_eq!(js_resp.status(), StatusCode::OK);
    assert_eq!(
        js_resp.headers().get("cache-control").unwrap(),
        "public, max-age=86400, immutable"
    );

    let fav_svg_resp = resolve_custom_protocol_asset(&roots, "rspreadsheet://localhost/favicon.svg");
    assert_eq!(fav_svg_resp.status(), StatusCode::OK);
    assert_eq!(
        fav_svg_resp.headers().get("content-type").unwrap(),
        "image/svg+xml"
    );
    assert_eq!(
        fav_svg_resp.headers().get("cache-control").unwrap(),
        "public, max-age=86400, immutable"
    );
    assert!(String::from_utf8_lossy(fav_svg_resp.body()).contains("#C2410C"));

    let fav_ico_resp = resolve_custom_protocol_asset(&roots, "rspreadsheet://localhost/favicon.ico");
    assert_eq!(fav_ico_resp.status(), StatusCode::OK);
    assert_eq!(
        fav_ico_resp.headers().get("content-type").unwrap(),
        "image/x-icon"
    );
    assert_eq!(
        fav_ico_resp.headers().get("cache-control").unwrap(),
        "public, max-age=86400, immutable"
    );

    // Multi-resolution ICO decoder must parse every DIB size cleanly from rspreadsheet.ico
    for expected_sz in [16u32, 24, 32, 48] {
        let (rgba, w, h) = decode_ico_dib_rgba(fav_ico_resp.body(), expected_sz)
            .expect("decode embedded ICO DIB entry");
        assert_eq!((w, h), (expected_sz, expected_sz));
        assert_eq!(rgba.len(), (w * h * 4) as usize);
        let has_rust_pixel = rgba
            .as_chunks::<4>()
            .0
            .iter()
            .any(|p| p[3] == 255 && p[0] > 150 && p[1] < 110 && p[2] < 60);
        assert!(has_rust_pixel, "ICO {expected_sz}x{expected_sz} must contain Warm Rust pixels");
    }

    let core_resp =
        resolve_custom_protocol_asset(&roots, "rspreadsheet://localhost/assets/core/index.js");
    assert_eq!(core_resp.status(), StatusCode::OK);

    let wasm_resp = resolve_custom_protocol_asset(
        &roots,
        "rspreadsheet://localhost/assets/wasm/pkg/rspreadsheet_wasm_bg.wasm",
    );
    assert_eq!(wasm_resp.status(), StatusCode::OK);
    assert_eq!(
        wasm_resp.headers().get("content-type").unwrap(),
        "application/wasm"
    );
    assert_eq!(
        wasm_resp.headers().get("cache-control").unwrap(),
        "public, max-age=86400, immutable"
    );
    assert!(wasm_resp.body().starts_with(b"\0asm"));

    let xls_wasm_resp = resolve_custom_protocol_asset(
        &roots,
        "rspreadsheet://localhost/assets/wasm-xls/pkg/rspreadsheet_xls_bg.wasm",
    );
    assert_eq!(xls_wasm_resp.status(), StatusCode::OK);
    assert_eq!(
        xls_wasm_resp.headers().get("content-type").unwrap(),
        "application/wasm"
    );
    assert!(xls_wasm_resp.body().starts_with(b"\0asm"));

    // Path traversal attempts MUST be rejected with 400 Bad Request
    for attack in [
        "rspreadsheet://localhost/../Cargo.toml",
        "rspreadsheet://localhost/%2e%2e/Cargo.toml",
        "rspreadsheet://localhost/assets/%2e%2e/%2e%2e/Cargo.toml",
        "rspreadsheet://localhost/..\\Cargo.toml",
    ] {
        let resp = resolve_custom_protocol_asset(&roots, attack);
        assert_eq!(
            resp.status(),
            StatusCode::BAD_REQUEST,
            "traversal URI {attack} must return 400"
        );
    }
}

#[test]
fn rspreadsheet_exe_headless_cli_flags_exit_zero_without_opening_gui_window() {
    let exe = env!("CARGO_BIN_EXE_rspreadsheet");

    #[cfg(windows)]
    {
        let exe_dir = std::path::Path::new(exe)
            .parent()
            .expect("rspreadsheet.exe parent directory");
        let loader_dll = exe_dir.join("WebView2Loader.dll");
        assert!(
            loader_dll.is_file(),
            "build.rs must stage WebView2Loader.dll next to rspreadsheet.exe at {:?}",
            loader_dll
        );
    }

    // 1. `--version`
    let out_ver = Command::new(exe)
        .arg("--version")
        .output()
        .expect("spawn rspreadsheet --version");
    assert!(out_ver.status.success(), "stderr: {}", String::from_utf8_lossy(&out_ver.stderr));
    let ver_str = String::from_utf8_lossy(&out_ver.stdout);
    assert!(ver_str.contains("rspreadsheet-desktop 0.1.0"), "got: {ver_str}");

    // 2. `--help`
    let out_help = Command::new(exe)
        .arg("--help")
        .output()
        .expect("spawn rspreadsheet --help");
    assert!(out_help.status.success());
    let help_str = String::from_utf8_lossy(&out_help.stdout);
    assert!(help_str.contains("--register-files"));
    assert!(help_str.contains("--unregister-files"));
    assert!(help_str.contains("--check-env"));

    // 3. `--check-env` (validates JSON environment report without popping up any GUI window!)
    let out_env = Command::new(exe)
        .arg("--check-env")
        .output()
        .expect("spawn rspreadsheet --check-env");
    assert!(out_env.status.success(), "stderr: {}", String::from_utf8_lossy(&out_env.stderr));
    let env_json: Value =
        serde_json::from_slice(&out_env.stdout).expect("--check-env stdout must be valid JSON");
    assert_eq!(env_json["name"], json!("rspreadsheet-desktop"));
    assert_eq!(env_json["tempDirectoryBlocked"], json!(true));
    assert_eq!(env_json["lanServerDefaultActive"], json!(false));
    assert!(
        !env_json["appDataDir"]
            .as_str()
            .unwrap()
            .to_ascii_lowercase()
            .contains("\\temp"),
        "appDataDir must never point inside %TEMP%"
    );

    // 4. Unknown flag MUST exit non-zero (code 2) without opening GUI
    let out_bad = Command::new(exe)
        .arg("--unknown-flag-xyz")
        .output()
        .expect("spawn rspreadsheet --unknown-flag-xyz");
    assert_eq!(out_bad.status.code(), Some(2));
}

#[test]
fn shared_buffer_registry_tracks_and_closes_ids_deterministically() {
    use std::sync::Arc;
    use std::sync::atomic::{AtomicUsize, Ordering};
    use std::time::{Duration, Instant};
    use rspreadsheet_desktop::win_webview2::DEFAULT_SHARED_BUFFER_TTL;

    let mut reg = SharedBufferRegistry::new();
    assert_eq!(reg.active_count(), 0);

    let expired_closes = Arc::new(AtomicUsize::new(0));
    let fresh_closes = Arc::new(AtomicUsize::new(0));
    let drop_closes = Arc::new(AtomicUsize::new(0));

    // Insert 1 genuinely expired entry (older than 30s TTL) backed by a real Win32 kernel Event HANDLE on Windows
    let c_exp = Arc::clone(&expired_closes);
    #[cfg(windows)]
    let os_handle_1 = unsafe {
        windows::Win32::System::Threading::CreateEventW(
            None,
            true,
            false,
            windows::core::PCWSTR::null(),
        )
        .expect("create real Win32 kernel event handle #1")
    };
    let id_expired = reg.register_with_closer(
        Instant::now() - DEFAULT_SHARED_BUFFER_TTL - Duration::from_secs(5),
        move || {
            #[cfg(windows)]
            unsafe {
                windows::Win32::Foundation::CloseHandle(os_handle_1)
                    .expect("CloseHandle on expired OS handle must succeed");
            }
            c_exp.fetch_add(1, Ordering::SeqCst);
        },
    );

    // Insert 1 fresh entry (within TTL)
    let c_fresh = Arc::clone(&fresh_closes);
    #[cfg(windows)]
    let os_handle_2 = unsafe {
        windows::Win32::System::Threading::CreateEventW(
            None,
            true,
            false,
            windows::core::PCWSTR::null(),
        )
        .expect("create real Win32 kernel event handle #2")
    };
    let id_fresh = reg.register_with_closer(Instant::now(), move || {
        #[cfg(windows)]
        unsafe {
            windows::Win32::Foundation::CloseHandle(os_handle_2)
                .expect("CloseHandle on fresh OS handle must succeed");
        }
        c_fresh.fetch_add(1, Ordering::SeqCst);
    });

    assert_eq!(id_expired, "sb-1");
    assert_eq!(id_fresh, "sb-2");
    assert_eq!(reg.active_count(), 2);

    // Reap with 30s TTL MUST close ONLY the expired entry (`reaped == 1`) and keep the fresh one alive!
    let reaped = reg.reap_expired(DEFAULT_SHARED_BUFFER_TTL);
    assert_eq!(reaped, 1, "must reap exactly 1 expired SharedBuffer entry");
    assert_eq!(expired_closes.load(Ordering::SeqCst), 1);
    assert_eq!(fresh_closes.load(Ordering::SeqCst), 0);
    assert_eq!(reg.active_count(), 1);
    assert!(!reg.close_transfer(&id_expired), "already-reaped entry must return false");

    // Explicit JS ACK closes the fresh entry once
    assert!(reg.close_transfer(&id_fresh));
    assert_eq!(fresh_closes.load(Ordering::SeqCst), 1);
    assert_eq!(reg.active_count(), 0);
    assert!(!reg.close_transfer(&id_fresh), "closing twice must be idempotent");

    // Remaining unclosed entry MUST be closed automatically on `Drop`
    let c_drop = Arc::clone(&drop_closes);
    let _id_drop = reg.register_with_closer(Instant::now(), move || {
        c_drop.fetch_add(1, Ordering::SeqCst);
    });
    assert_eq!(reg.active_count(), 1);
    drop(reg);
    assert_eq!(drop_closes.load(Ordering::SeqCst), 1);
}

#[test]
fn bug5_desktop_prechecks_oversized_file_before_read_and_emits_structured_error() {
    use rspreadsheet_desktop::document_manager::{
        DocumentError, MAX_DESKTOP_OPEN_FILE_BYTES, prepare_file_for_open,
    };

    let workspace = PersistentTestDir::new("bug5-oversized-precheck");
    let big_path = workspace.path().join("oversized_361mib.xlsx");
    // Create a 130 MiB file via `set_len` (instant, zero RAM allocation) to verify metadata pre-check!
    let target_len = MAX_DESKTOP_OPEN_FILE_BYTES + 2 * 1024 * 1024;
    let f = fs::File::create(&big_path).expect("create big test file");
    f.set_len(target_len).expect("set_len 130 MiB");
    drop(f);

    let prep_err = prepare_file_for_open(&big_path).unwrap_err();
    match prep_err {
        DocumentError::FileTooLarge {
            actual_bytes,
            max_bytes,
            ..
        } => {
            assert_eq!(actual_bytes, target_len);
            assert_eq!(max_bytes, MAX_DESKTOP_OPEN_FILE_BYTES);
        }
        other => panic!("expected DocumentError::FileTooLarge, got {other:?}"),
    }

    let mut router = IpcRouter::new(&workspace.path().join("AppData").join("RSpreadsheet"), None, false).expect("router");
    let resp = call_json(
        &mut router,
        "bug5-big",
        "file.openPath",
        json!({ "path": big_path.to_string_lossy() }),
    );
    assert!(!resp.ok);
    let err = resp.error.expect("structured error payload");
    assert_eq!(err.code, "FILE_TOO_LARGE");
    assert_eq!(
        err.details
            .as_ref()
            .and_then(|d| d.get("actualBytes"))
            .and_then(|v| v.as_u64()),
        Some(target_len)
    );
    assert_eq!(
        err.details
            .as_ref()
            .and_then(|d| d.get("maxBytes"))
            .and_then(|v| v.as_u64()),
        Some(MAX_DESKTOP_OPEN_FILE_BYTES)
    );
    assert!(
        !err.message.contains("ZIP decompression limit"),
        "must not leak raw English error: {}",
        err.message
    );
}
