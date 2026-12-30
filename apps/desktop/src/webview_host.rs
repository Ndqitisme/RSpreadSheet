//! Single-Window / Single-`CoreWebView2Environment` Desktop Shell (`tao 0.38` + `wry 0.58`),
//! Custom Protocol Asset Server (`rspreadsheet://localhost/` — `0 file://`), Multi-File Explorer
//! Drag-and-Drop, and Single-Instance Named Pipe wakeup integration.

use std::cell::RefCell;
use std::collections::HashMap;
use std::env;
use std::fmt;
use std::fs;
use std::path::{Component, Path, PathBuf};
use std::rc::Rc;
use std::sync::{Arc, RwLock};
use std::time::{Duration, Instant};

use http::{HeaderMap, Method, Response, StatusCode, header};
use serde_json::json;
use tao::dpi::{LogicalSize, Size};
use tao::event::{Event, StartCause, WindowEvent};
use tao::event_loop::{ControlFlow, EventLoopBuilder, EventLoopClosed, EventLoopProxy};
use tao::window::{Icon, Theme as TaoTheme, Window, WindowBuilder};
use wry::raw_window_handle::{HasWindowHandle, RawWindowHandle};
use wry::{
    DragDropEvent, NewWindowResponse, RequestAsyncResponder, WebContext, WebView, WebViewBuilder,
};

use crate::document_manager::{
    CompletedDiskSave, CompletedLanRecovery, CompletedRecoveryRestore, DocumentError,
    MAX_DESKTOP_OPEN_FILE_BYTES, PreparedFileOpen, PreparedLanReload, TabId, execute_disk_save,
    execute_lan_session_restore, execute_recovery_restore, prepare_file_for_open,
    prepare_file_for_open_hydrated, prepare_lan_reload_from_disk, resolve_default_app_data_dir,
    same_file_path,
};
use crate::ipc_router::{
    BinaryRecoveryOutcome, HostSideEffect, IpcDispatchOutcome, IpcResponse, IpcRouter,
    document_error_code_and_details,
};
use crate::lan_server::{LanShareError, LanShareStatus};
use crate::print_bridge::{
    ActiveUiTheme, DesktopPrintSetup, GeneratedPrintDocument, PrintBridgeError,
    generate_vector_print_document,
};
use crate::single_instance::{
    SingleInstanceOutcome, SingleInstancePayload, default_pipe_name, try_acquire_or_forward,
};
use crate::win_webview2::{
    DEFAULT_SHARED_BUFFER_TTL, MAX_SHARED_BUFFER_BYTES, SHARED_BUFFER_REAP_INTERVAL,
    SharedBufferRegistry, focus_window_or_active_popup, open_address, pick_open_spreadsheet_files,
    pick_save_file, post_json_to_webview, restore_and_focus_window, show_system_print_dialog,
    trim_host_process_memory,
};

/// Embedded multi-resolution brand icon (`16/24/32/48` DIB + `256` PNG) kept in strict single-source sync
/// with PE resource `1 ICON` (`build.rs`) and `@rspreadsheet/theme`'s `BRAND_LOGO_SVG`.
const EMBEDDED_APP_ICON_ICO: &[u8] = include_bytes!("../assets/rspreadsheet.ico");

/// Maximum wait time for the WebView UI to acknowledge `WindowEvent::CloseRequested` before
/// fallback native recovery flush & exit kicks in (preventing stuck windows if WebView crashes).
const CLOSE_HANDSHAKE_WATCHDOG: Duration = Duration::from_secs(4);

/// Custom URI scheme serving all Desktop UI & `@rspreadsheet/*` ES/WASM modules (`0 file://`).
pub const CUSTOM_PROTOCOL_NAME: &str = "rspreadsheet";

/// Entry URL loaded into the single `WebView` (`wry` maps this to `http://rspreadsheet.localhost/index.html` on Windows).
pub const CUSTOM_PROTOCOL_ENTRY_URL: &str = "rspreadsheet://localhost/index.html";

/// Binary custom-protocol IPC endpoint for zero-Base64 crash-recovery uploads (`POST ?tabId=<id>`).
pub const BINARY_RECOVERY_SAVE_PATH: &str = "/__ipc/recovery-save";

/// Binary custom-protocol IPC endpoint staging raw `RSWB\x01`/`.xlsx` bytes for `file.save` / `lan.start` (`0` Base64).
pub const BINARY_STAGE_PAYLOAD_PATH: &str = "/__ipc/stage-payload";

/// Streamlined WebView2 browser arguments combining `wry 0.58`'s defaults (`msWebOOUI`, `msPdfOOUI`,
/// `msSmartScreenProtection`, `autoplay-policy`) with safe single-window low-RAM flags while keeping
/// hardware Direct2D/D3D11 GPU compositing ENABLED by default for 60fps Canvas 2D rendering:
/// - `--renderer-process-limit=1 --process-per-site`: consolidates the single-window shell & hidden
///   print iframe into 1 renderer process and prevents idle spare-renderer spawning (`~40–60 MiB` saved).
/// - Disables unused background browser services (`SpareRendererForSitePerProcess`, `BackForwardCache`,
///   `Translate`, `OptimizationHints`, `MediaRouter`, `DialMediaRouteProvider`, background networking/sync)
///   while preserving 100% of V8 WebAssembly Liftoff/TurboFan JIT, `PrintToPdf`, Clipboard & `SharedBuffer`.
/// - Software fallback (`--disable-gpu --disable-gpu-compositing --disable-software-rasterizer`) is only
///   appended when `RSPREADSHEET_DISABLE_GPU=1` is set in the environment.
pub const WRY_DEFAULT_WEBVIEW2_ARGS: &str = concat!(
    "--disable-features=msWebOOUI,msPdfOOUI,msSmartScreenProtection,",
    "SpareRendererForSitePerProcess,BackForwardCache,Translate,OptimizationHints,",
    "MediaRouter,DialMediaRouteProvider,CalculateNativeWinOcclusion ",
    "--autoplay-policy=no-user-gesture-required ",
    "--renderer-process-limit=1 ",
    "--process-per-site ",
    "--js-flags=--expose-gc ",
    "--disable-background-networking ",
    "--disable-component-update ",
    "--disable-domain-reliability ",
    "--disable-sync ",
    "--no-pings"
);

/// Extra WebView2 flags appended only when `RSPREADSHEET_DISABLE_GPU=1` is explicitly enabled.
pub const WEBVIEW2_DISABLE_GPU_ARGS: &str =
    "--disable-gpu --disable-gpu-compositing --disable-software-rasterizer";

/// Returns `true` when an environment flag string explicitly opts in (`1`, `true`, `yes`, `on`).
#[inline]
pub fn env_flag_truthy(raw: &str) -> bool {
    matches!(
        raw.trim().to_ascii_lowercase().as_str(),
        "1" | "true" | "yes" | "on"
    )
}

/// Builds the runtime WebView2 `AdditionalBrowserArguments` string, keeping hardware GPU compositing
/// active by default and appending [`WEBVIEW2_DISABLE_GPU_ARGS`] only when `disable_gpu == true`.
pub fn resolve_webview2_browser_args(disable_gpu: bool, debug_cdp_raw: Option<&str>) -> String {
    #[cfg(debug_assertions)]
    let mut args = debug_cdp_raw
        .and_then(parse_debug_cdp_browser_args)
        .unwrap_or_else(|| WRY_DEFAULT_WEBVIEW2_ARGS.to_string());
    #[cfg(not(debug_assertions))]
    let mut args = {
        let _ = debug_cdp_raw;
        WRY_DEFAULT_WEBVIEW2_ARGS.to_string()
    };
    if disable_gpu {
        args.push(' ');
        args.push_str(WEBVIEW2_DISABLE_GPU_ARGS);
    }
    args
}

/// Strictly validates a debug-only `WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS` value of the exact form
/// `--remote-debugging-port=<1..=65535>` (whitespace-trimmed, rejecting port `0`, leading zeros,
/// overflow, non-digit characters, or any extra/injected flags) and returns the full WebView2
/// `AdditionalBrowserArguments` string preserving [`WRY_DEFAULT_WEBVIEW2_ARGS`].
///
/// Compiled out of release builds (`#[cfg(debug_assertions)]`) so production binaries never enable
/// remote debugging via environment variables.
#[cfg(debug_assertions)]
pub fn parse_debug_cdp_browser_args(raw: &str) -> Option<String> {
    let trimmed = raw.trim();
    let port_str = trimmed.strip_prefix("--remote-debugging-port=")?;
    if port_str.is_empty()
        || port_str.starts_with('0')
        || !port_str.bytes().all(|b| b.is_ascii_digit())
    {
        return None;
    }
    let port: u16 = port_str.parse().ok()?;
    if port == 0 {
        return None;
    }
    Some(format!(
        "{WRY_DEFAULT_WEBVIEW2_ARGS} --remote-debugging-port={port}"
    ))
}

/// Per-launch random bearer token HTTP header gating [`BINARY_RECOVERY_SAVE_PATH`].
pub const IPC_TOKEN_HEADER: &str = "x-rs-ipc-token";

/// Maximum individual asset size held in Rust RAM by [`ProtocolAssetCache`] (`512 KiB`).
/// Multi-MB `.wasm` binaries are intentionally skipped here because WebView2 already caches them
/// via `Cache-Control: public, max-age=86400, immutable` without duplicating 3–4 MB in Rust heap.
pub const MAX_CACHEABLE_ASSET_BYTES: usize = 512 * 1024;

/// Hard upper bound on total bytes stored across all entries in [`ProtocolAssetCache`] (`4 MiB`).
pub const MAX_TOTAL_PROTOCOL_CACHE_BYTES: usize = 4 * 1024 * 1024;

/// Resolved filesystem roots for serving `/index.html`, `/desktop.css`, `/desktop-bridge.js`,
/// and `/assets/{theme,plugin-sdk,collab,core,wasm,wasm-xls}/...` in both Portable/Installed and Dev layouts.
#[derive(Clone, Debug)]
pub struct UiAssetRoots {
    /// Directory containing `index.html`, `desktop.css`, `desktop-bridge.js` (and `assets/*` when packaged).
    pub ui_dir: PathBuf,
    /// Optional monorepo `packages/` root used in local `cargo run` / `cargo test` dev mode.
    pub repo_packages_dir: Option<PathBuf>,
}

impl UiAssetRoots {
    /// Automatically discovers the UI assets directory relative to `current_exe()` (Portable / Installed),
    /// runtime relative workspace paths, or (in debug builds only) `CARGO_MANIFEST_DIR`.
    pub fn discover() -> Result<Self, String> {
        let exe_dir_opt = env::current_exe()
            .ok()
            .and_then(|p| p.parent().map(Path::to_path_buf));

        // 1. Packaged Portable / Installed layout (`<exe_dir>/ui/index.html`)
        if let Some(ref exe_dir) = exe_dir_opt {
            let packaged_ui = exe_dir.join("ui");
            if packaged_ui.join("index.html").is_file() {
                let repo_pkgs = find_repo_packages_ancestor(exe_dir);
                return Ok(Self {
                    ui_dir: packaged_ui,
                    repo_packages_dir: repo_pkgs,
                });
            }
        }

        // 2. Debug-only compile-time workspace fallback (strictly compiled OUT of `--release` binaries so
        // zero developer machine paths ever leak into `rspreadsheet.exe`!).
        #[cfg(debug_assertions)]
        {
            let manifest_dir = PathBuf::from(env!("CARGO_MANIFEST_DIR"));
            let dev_ui = manifest_dir.join("ui");
            if dev_ui.join("index.html").is_file() {
                let repo_packages = find_repo_packages_ancestor(&manifest_dir);
                return Ok(Self {
                    ui_dir: dev_ui,
                    repo_packages_dir: repo_packages,
                });
            }
        }

        // 3. Zero-hardcoded-path runtime relative discovery (supports `cargo test --release` & local workspace runs)
        let mut search_bases: Vec<PathBuf> = Vec::with_capacity(8);
        if let Ok(cwd) = env::current_dir() {
            search_bases.push(cwd);
        }
        if let Some(ref exe_dir) = exe_dir_opt {
            for anc in exe_dir.ancestors().take(6) {
                search_bases.push(anc.to_path_buf());
            }
        }
        for base in search_bases {
            for candidate_ui in [
                base.join("ui"),
                base.join("apps").join("desktop").join("ui"),
            ] {
                if candidate_ui.join("index.html").is_file() {
                    let repo_pkgs = find_repo_packages_ancestor(&candidate_ui);
                    return Ok(Self {
                        ui_dir: candidate_ui,
                        repo_packages_dir: repo_pkgs,
                    });
                }
            }
        }

        let expected = exe_dir_opt
            .map(|d| d.join("ui").join("index.html"))
            .unwrap_or_else(|| PathBuf::from("ui/index.html"));
        Err(format!(
            "Không tìm thấy thư mục tài nguyên giao diện tại {:?}. Giữ thư mục 'ui/' nằm cạnh rspreadsheet.exe.",
            expected
        ))
    }

    /// Returns a self-contained static directory suitable for `CollabServer` (`--static-dir`) when
    /// `ui_dir/assets/core/index.js` exists (Portable / Installed layout).
    pub fn packaged_static_dir(&self) -> Option<PathBuf> {
        if self.ui_dir.join("assets").join("core").join("index.js").is_file() {
            Some(self.ui_dir.clone())
        } else {
            None
        }
    }
}

fn find_repo_packages_ancestor(start: &Path) -> Option<PathBuf> {
    start.ancestors().take(6).find_map(|anc| {
        let cand = anc.join("packages");
        cand.join("core")
            .join("dist")
            .join("index.js")
            .is_file()
            .then_some(cand)
    })
}

/// Strips scheme, authority, `?query`, and `#hash` from a custom-protocol URI to obtain a normalized path.
pub fn normalize_protocol_path(raw_uri: &str) -> &str {
    let path_with_query = if let Some((_, after_scheme)) = raw_uri.split_once("://") {
        match after_scheme.find('/') {
            Some(slash_idx) => &after_scheme[slash_idx..],
            None => "/",
        }
    } else {
        raw_uri
    };
    let no_frag = path_with_query.split('#').next().unwrap_or("/");
    let no_query = no_frag.split('?').next().unwrap_or("/");
    if no_query.is_empty() { "/" } else { no_query }
}

/// Returns `true` when `raw_uri` targets the binary recovery upload endpoint (`/__ipc/recovery-save`).
#[inline]
pub fn is_binary_recovery_save_uri(raw_uri: &str) -> bool {
    normalize_protocol_path(raw_uri) == BINARY_RECOVERY_SAVE_PATH
}

/// Returns `true` when `raw_uri` targets the binary payload staging endpoint (`/__ipc/stage-payload`).
#[inline]
pub fn is_binary_stage_payload_uri(raw_uri: &str) -> bool {
    normalize_protocol_path(raw_uri) == BINARY_STAGE_PAYLOAD_PATH
}

fn constant_time_eq(a: &[u8], b: &[u8]) -> bool {
    if a.len() != b.len() {
        return false;
    }
    let mut diff = 0u8;
    for (&x, &y) in a.iter().zip(b.iter()) {
        diff |= x ^ y;
    }
    diff == 0
}

fn validate_binary_ipc_request_with_limit(
    method: &Method,
    raw_uri: &str,
    headers: &HeaderMap,
    expected_token: &str,
    body_len: usize,
    max_body_bytes: usize,
) -> Result<(TabId, Option<u64>), (StatusCode, &'static str)> {
    if *method != Method::POST {
        return Err((
            StatusCode::METHOD_NOT_ALLOWED,
            "Phương thức không hợp lệ; chỉ chấp nhận POST.",
        ));
    }
    if expected_token.is_empty() {
        return Err((
            StatusCode::UNAUTHORIZED,
            "Thiếu mã xác thực phiên X-RS-IPC-Token.",
        ));
    }
    let provided_token = headers
        .get(IPC_TOKEN_HEADER)
        .and_then(|v| v.to_str().ok())
        .unwrap_or("");
    if !constant_time_eq(provided_token.as_bytes(), expected_token.as_bytes()) {
        return Err((
            StatusCode::UNAUTHORIZED,
            "Sai hoặc thiếu mã xác thực X-RS-IPC-Token.",
        ));
    }

    let query = raw_uri
        .split('#')
        .next()
        .unwrap_or("")
        .split_once('?')
        .map(|(_, q)| q)
        .unwrap_or("");
    let mut tab_id_val: Option<u64> = None;
    let mut seq_val: Option<u64> = None;
    for pair in query.split('&') {
        let Some((k, v)) = pair.split_once('=') else {
            continue;
        };
        if k == "tabId" {
            tab_id_val = v.parse::<u64>().ok();
        } else if k == "seq" {
            match v.parse::<u64>() {
                Ok(n) if n > 0 => seq_val = Some(n),
                _ => {
                    return Err((
                        StatusCode::BAD_REQUEST,
                        "Tham số truy vấn 'seq' không hợp lệ.",
                    ));
                }
            }
        }
    }
    let Some(tab_id) = tab_id_val else {
        return Err((
            StatusCode::BAD_REQUEST,
            "Thiếu hoặc sai tham số truy vấn 'tabId'.",
        ));
    };

    if body_len == 0 {
        return Err((
            StatusCode::BAD_REQUEST,
            "Nội dung bản sao phục hồi rỗng (0 byte).",
        ));
    }
    if body_len > max_body_bytes {
        return Err((
            StatusCode::PAYLOAD_TOO_LARGE,
            "Bản sao phục hồi vượt quá giới hạn kích thước an toàn.",
        ));
    }

    Ok((TabId(tab_id), seq_val))
}

/// Validates an incoming binary custom-protocol recovery upload request
/// (`POST /__ipc/recovery-save?tabId=<id>[&seq=<n>]`) against method, per-launch `X-RS-IPC-Token`,
/// `tabId` and optional monotonic `seq` query parameters, and the `128 MiB` compressed `.xlsx` cap.
pub fn validate_binary_recovery_request_with_seq(
    method: &Method,
    raw_uri: &str,
    headers: &HeaderMap,
    expected_token: &str,
    body_len: usize,
) -> Result<(TabId, Option<u64>), (StatusCode, &'static str)> {
    validate_binary_ipc_request_with_limit(
        method,
        raw_uri,
        headers,
        expected_token,
        body_len,
        MAX_DESKTOP_OPEN_FILE_BYTES as usize,
    )
}

/// Validates an incoming binary custom-protocol payload upload (`/recovery-save` or `/stage-payload`),
/// permitting verified internal flat hydrated `RSWB\x01` bundles up to `MAX_SHARED_BUFFER_BYTES` (`768 MiB`)
/// while keeping non-RSWB raw `.xlsx` payloads capped at `MAX_DESKTOP_OPEN_FILE_BYTES` (`128 MiB`).
pub fn validate_binary_ipc_payload_header(
    method: &Method,
    raw_uri: &str,
    headers: &HeaderMap,
    expected_token: &str,
    body_prefix: &[u8],
    body_len: usize,
) -> Result<(TabId, Option<u64>), (StatusCode, &'static str)> {
    let max_bytes = if body_prefix.starts_with(&rspreadsheet_xlsx::RSWB_MAGIC) {
        MAX_SHARED_BUFFER_BYTES
    } else {
        MAX_DESKTOP_OPEN_FILE_BYTES as usize
    };
    validate_binary_ipc_request_with_limit(
        method,
        raw_uri,
        headers,
        expected_token,
        body_len,
        max_bytes,
    )
}

/// Validates a full binary IPC payload slice (`/recovery-save` or `/stage-payload`).
pub fn validate_binary_ipc_payload_request(
    method: &Method,
    raw_uri: &str,
    headers: &HeaderMap,
    expected_token: &str,
    body: &[u8],
) -> Result<(TabId, Option<u64>), (StatusCode, &'static str)> {
    let prefix_len = body.len().min(rspreadsheet_xlsx::RSWB_MAGIC.len());
    validate_binary_ipc_payload_header(
        method,
        raw_uri,
        headers,
        expected_token,
        &body[..prefix_len],
        body.len(),
    )
}

/// Validates an incoming binary custom-protocol recovery upload request (`POST /__ipc/recovery-save?tabId=<id>`)
/// and returns its validated [`TabId`].
pub fn validate_binary_recovery_request(
    method: &Method,
    raw_uri: &str,
    headers: &HeaderMap,
    expected_token: &str,
    body_len: usize,
) -> Result<TabId, (StatusCode, &'static str)> {
    validate_binary_recovery_request_with_seq(method, raw_uri, headers, expected_token, body_len)
        .map(|(tab_id, _)| tab_id)
}

/// Processes a validated binary recovery upload through [`IpcRouter`] and builds its HTTP JSON response:
/// - `200 OK` `{ ok: true, staleIgnored: false, recovery, previousWriteError }` when accepted
/// - `200 OK` `{ ok: true, staleIgnored: true, receivedSeq, latestSeq }` when superseded
/// - `410 GONE` `{ ok: false, error: { code: "TAB_NOT_FOUND", message } }` when tab was closed
/// - `400`/`500` with structured `error.code` for format / I/O failures.
pub fn build_binary_recovery_http_response(
    router: &mut IpcRouter,
    tab_id: TabId,
    seq: Option<u64>,
    xlsx_bytes: &[u8],
) -> Response<Vec<u8>> {
    let prev_err = router.last_recovery_write_error(tab_id);
    format_binary_recovery_outcome_http(
        router.handle_binary_recovery_save_with_seq(tab_id, xlsx_bytes, seq),
        prev_err,
    )
}

/// Zero-copy / off-thread CRC variant of [`build_binary_recovery_http_response`] invoked from the
/// Win32 `tao` event loop (`DesktopUserEvent::BinaryRecoverySave`) so 115+ MB `RSWB\x01` checkpoints
/// complete in `< 0.05 ms` on the Win32 UI thread (`0` `.xlsx` DEFLATE, `0` buffer clone, `0` CRC stall).
pub fn build_binary_recovery_http_response_owned_fast(
    router: &mut IpcRouter,
    tab_id: TabId,
    seq: Option<u64>,
    xlsx_bytes: Vec<u8>,
) -> Response<Vec<u8>> {
    let prev_err = router.last_recovery_write_error(tab_id);
    format_binary_recovery_outcome_http(
        router.handle_binary_recovery_save_owned_fast(tab_id, xlsx_bytes, seq),
        prev_err,
    )
}

fn format_binary_recovery_outcome_http(
    outcome: Result<BinaryRecoveryOutcome, DocumentError>,
    prev_err: Option<String>,
) -> Response<Vec<u8>> {
    match outcome {
        Ok(BinaryRecoveryOutcome::Accepted(manifest)) => build_http_response(
            StatusCode::OK,
            "application/json; charset=utf-8",
            json!({
                "ok": true,
                "staleIgnored": false,
                "recovery": manifest,
                "previousWriteError": prev_err,
            })
            .to_string()
            .into_bytes(),
        ),
        Ok(BinaryRecoveryOutcome::StaleIgnored {
            received_seq,
            latest_seq,
        }) => build_http_response(
            StatusCode::OK,
            "application/json; charset=utf-8",
            json!({
                "ok": true,
                "staleIgnored": true,
                "receivedSeq": received_seq,
                "latestSeq": latest_seq,
                "previousWriteError": prev_err,
            })
            .to_string()
            .into_bytes(),
        ),
        Err(err) => {
            let (status, code) = match err {
                DocumentError::TabNotFound(_) => (StatusCode::GONE, "TAB_NOT_FOUND"),
                DocumentError::Format { .. } => {
                    (StatusCode::BAD_REQUEST, "SPREADSHEET_FORMAT_ERROR")
                }
                DocumentError::CorruptRecovery { .. } => {
                    (StatusCode::BAD_REQUEST, "CORRUPT_RECOVERY")
                }
                DocumentError::Io { .. } => (StatusCode::INTERNAL_SERVER_ERROR, "FILE_IO_ERROR"),
                _ => (StatusCode::INTERNAL_SERVER_ERROR, "RECOVERY_SAVE_FAILED"),
            };
            build_http_response(
                status,
                "application/json; charset=utf-8",
                json!({
                    "ok": false,
                    "error": {
                        "code": code,
                        "message": err.to_string(),
                    }
                })
                .to_string()
                .into_bytes(),
            )
        }
    }
}

/// Stages a raw binary workbook payload (`RSWB\x01` or `.xlsx`) into [`IpcRouter`] and builds its HTTP JSON response.
pub fn build_binary_stage_payload_http_response(
    router: &mut IpcRouter,
    tab_id: TabId,
    seq: Option<u64>,
    payload_bytes: Vec<u8>,
) -> Response<Vec<u8>> {
    let byte_len = payload_bytes.len();
    match router.stage_client_payload(tab_id, seq, payload_bytes) {
        Ok(()) => build_http_response(
            StatusCode::OK,
            "application/json; charset=utf-8",
            json!({
                "ok": true,
                "stagedBytes": byte_len,
            })
            .to_string()
            .into_bytes(),
        ),
        Err(err) => {
            let (status, code) = match err {
                DocumentError::TabNotFound(_) => (StatusCode::GONE, "TAB_NOT_FOUND"),
                _ => (StatusCode::INTERNAL_SERVER_ERROR, "STAGE_PAYLOAD_FAILED"),
            };
            build_http_response(
                status,
                "application/json; charset=utf-8",
                json!({
                    "ok": false,
                    "error": {
                        "code": code,
                        "message": err.to_string(),
                    }
                })
                .to_string()
                .into_bytes(),
            )
        }
    }
}

/// Pure, headless-testable HTTP responder for `rspreadsheet://localhost/<path>` requests.
/// Enforces strict path-traversal protection (`..`, `%2e%2e`, `\`, NUL, drive prefixes) and exact MIME types.
pub fn resolve_custom_protocol_asset(
    roots: &UiAssetRoots,
    raw_uri: &str,
) -> Response<Vec<u8>> {
    let raw_path = normalize_protocol_path(raw_uri);

    if raw_path.contains('\\') || raw_path.contains('\0') {
        return build_http_response(
            StatusCode::BAD_REQUEST,
            "text/plain; charset=utf-8",
            b"Rejected unsafe URI characters.".to_vec(),
        );
    }

    let Some(decoded) = percent_decode_path(raw_path) else {
        return build_http_response(
            StatusCode::BAD_REQUEST,
            "text/plain; charset=utf-8",
            b"Malformed percent-encoding in URI.".to_vec(),
        );
    };

    if decoded.contains('\\') || decoded.contains('\0') || decoded.contains(':') {
        return build_http_response(
            StatusCode::BAD_REQUEST,
            "text/plain; charset=utf-8",
            b"Rejected unsafe decoded path.".to_vec(),
        );
    }

    let mut clean_segments: Vec<&str> = Vec::new();
    for seg in decoded.split('/') {
        if seg.is_empty() || seg == "." {
            continue;
        }
        if seg == ".." {
            return build_http_response(
                StatusCode::BAD_REQUEST,
                "text/plain; charset=utf-8",
                b"Path traversal rejected.".to_vec(),
            );
        }
        clean_segments.push(seg);
    }

    let rel_segments: Vec<&str> = if clean_segments.is_empty()
        || (clean_segments.len() == 2 && clean_segments[0] == "s")
    {
        vec!["index.html"]
    } else {
        clean_segments
    };

    // Map either into `<ui_dir>/<rel>` OR (in dev workspace mode) `/assets/<pkg>/<rest>` -> `<repo>/packages/<pkg>/dist/<rest>`
    let candidate_file = resolve_target_file(roots, &rel_segments);
    let Some(file_path) = candidate_file else {
        return build_http_response(
            StatusCode::NOT_FOUND,
            "text/plain; charset=utf-8",
            b"Asset not found.".to_vec(),
        );
    };

    match fs::read(&file_path) {
        Ok(bytes) => {
            let mime = mime_for_path(&file_path);
            let cache_ctrl = cache_control_for_path(&file_path);
            build_http_response_with_cache(StatusCode::OK, mime, cache_ctrl, bytes)
        }
        Err(_) => build_http_response(
            StatusCode::NOT_FOUND,
            "text/plain; charset=utf-8",
            b"Asset unreadable.".to_vec(),
        ),
    }
}

/// Shared immutable asset entry stored in [`ProtocolAssetCache`] using `Arc<[u8]>` so cache
/// hits avoid copying multi-kilobyte buffers under the read lock.
#[derive(Clone, Debug)]
pub struct CachedProtocolAsset {
    pub mime: &'static str,
    pub cache_control: &'static str,
    body: Arc<[u8]>,
}

impl CachedProtocolAsset {
    /// Returns a zero-copy clone of the underlying shared byte slice.
    #[inline]
    pub fn body_arc(&self) -> Arc<[u8]> {
        Arc::clone(&self.body)
    }

    /// Builds an HTTP 200 response from this cached asset.
    pub fn into_http_response(self) -> Response<Vec<u8>> {
        build_http_response_with_cache(
            StatusCode::OK,
            self.mime,
            self.cache_control,
            self.body.to_vec(),
        )
    }
}

#[derive(Default)]
struct ProtocolAssetCacheInner {
    entries: HashMap<String, CachedProtocolAsset>,
    total_bytes: usize,
}

/// Bounded in-memory cache for small immutable static assets (`.js`, `.css`, `.svg`, `.ico`, `.png`, `.woff2`)
/// served over `rspreadsheet://localhost/`:
/// - Keyed by normalized path stripped of `?query` / `#hash` (preventing query-string cache-busting leaks).
/// - Stores `Arc<[u8]>` with a hard per-asset & total-bytes cap (skipping multi-MB `.wasm` already cached by WebView2 HTTP cache).
/// - Disabled automatically in dev workspace mode (`roots.repo_packages_dir.is_some()`) so rebuilds never serve stale assets.
#[derive(Clone)]
pub struct ProtocolAssetCache {
    enabled: bool,
    max_asset_bytes: usize,
    max_total_bytes: usize,
    inner: Arc<RwLock<ProtocolAssetCacheInner>>,
}

impl ProtocolAssetCache {
    /// Creates a cache configured from discovered [`UiAssetRoots`] (bypassed automatically in dev mode).
    pub fn for_roots(roots: &UiAssetRoots) -> Self {
        Self::with_limits(
            roots.repo_packages_dir.is_none(),
            MAX_CACHEABLE_ASSET_BYTES,
            MAX_TOTAL_PROTOCOL_CACHE_BYTES,
        )
    }

    /// Creates a cache with explicit enable flag and byte limits (also used by unit tests).
    pub fn with_limits(enabled: bool, max_asset_bytes: usize, max_total_bytes: usize) -> Self {
        Self {
            enabled,
            max_asset_bytes,
            max_total_bytes,
            inner: Arc::new(RwLock::new(ProtocolAssetCacheInner::default())),
        }
    }

    #[inline]
    pub fn is_enabled(&self) -> bool {
        self.enabled
    }

    pub fn entry_count(&self) -> usize {
        self.inner
            .read()
            .map(|g| g.entries.len())
            .unwrap_or(0)
    }

    pub fn total_cached_bytes(&self) -> usize {
        self.inner
            .read()
            .map(|g| g.total_bytes)
            .unwrap_or(0)
    }

    /// Looks up a cached entry by normalized path (stripped of `?query`/`#hash`), returning a
    /// zero-copy [`CachedProtocolAsset`] (`Arc<[u8]>`).
    pub fn get(&self, raw_uri: &str) -> Option<CachedProtocolAsset> {
        if !self.enabled {
            return None;
        }
        let key = normalize_protocol_path(raw_uri);
        let guard = self.inner.read().ok()?;
        guard.entries.get(key).cloned()
    }

    /// Inserts a small, immutable, non-WASM HTTP 200 asset under its normalized path key if within byte caps.
    /// Returns `true` when stored in cache, `false` when skipped/bypassed.
    pub fn insert_if_cacheable(&self, raw_uri: &str, resp: &Response<Vec<u8>>) -> bool {
        if !self.enabled || resp.status() != StatusCode::OK {
            return false;
        }
        let cache_hdr = resp
            .headers()
            .get(header::CACHE_CONTROL)
            .and_then(|v| v.to_str().ok())
            .unwrap_or("no-cache");
        if cache_hdr == "no-cache" {
            return false;
        }
        // Skip multi-MB `application/wasm` binaries here so Rust RAM never permanently pins 3–4 MB
        // copies that WebView2's HTTP cache already serves directly via `Cache-Control: immutable`.
        let mime = match resp
            .headers()
            .get(header::CONTENT_TYPE)
            .and_then(|v| v.to_str().ok())
            .unwrap_or("application/octet-stream")
        {
            "text/css; charset=utf-8" => "text/css; charset=utf-8",
            "text/javascript; charset=utf-8" => "text/javascript; charset=utf-8",
            "image/svg+xml" => "image/svg+xml",
            "image/x-icon" => "image/x-icon",
            "image/png" => "image/png",
            "font/woff2" => "font/woff2",
            _ => return false,
        };
        let body_len = resp.body().len();
        if body_len == 0 || body_len > self.max_asset_bytes {
            return false;
        }
        let static_cache = if cache_hdr.contains("immutable") {
            "public, max-age=86400, immutable"
        } else {
            "public, max-age=3600"
        };
        let key = normalize_protocol_path(raw_uri).to_string();
        if let Ok(mut guard) = self.inner.write() {
            let prev_len = guard.entries.get(&key).map_or(0, |e| e.body.len());
            let next_total = guard.total_bytes.saturating_sub(prev_len).saturating_add(body_len);
            if next_total > self.max_total_bytes {
                return false;
            }
            guard.total_bytes = next_total;
            guard.entries.insert(
                key,
                CachedProtocolAsset {
                    mime,
                    cache_control: static_cache,
                    body: Arc::<[u8]>::from(resp.body().as_slice()),
                },
            );
            return true;
        }
        false
    }
}

/// Coordinates cross-thread COM file dialogs (`IFileOpenDialog` / `IFileSaveDialog`) and async
/// `PrintToPdf` exports with `CloseRequested`, `SingleInstanceWake`, and file-drop events:
/// - Blocks window destruction while `rs-file-dialog` holds `owner_hwnd` inside `dialog.Show(owner_hwnd)`.
/// - Tracks overlapping async PDF exports with a reference count (`usize`) so one completion never clears another.
/// - Queues incoming `SingleInstanceWake` & dropped files until the modal dialog (and any Light-Paper
///   PDF export DOM mode) completes, preventing mid-dialog tab/DOM corruption.
#[derive(Default, Debug)]
pub struct DialogLifecycleGuard {
    dialog_in_flight: bool,
    pdf_export_in_flight: usize,
    queued_files: Vec<PathBuf>,
    queued_wakes: Vec<SingleInstancePayload>,
}

impl DialogLifecycleGuard {
    #[inline]
    pub fn is_dialog_in_flight(&self) -> bool {
        self.dialog_in_flight
    }

    #[inline]
    pub fn is_pdf_export_in_flight(&self) -> bool {
        self.pdf_export_in_flight > 0
    }

    #[inline]
    pub fn pdf_export_in_flight_count(&self) -> usize {
        self.pdf_export_in_flight
    }

    /// Returns `true` when opening new tabs or switching `active_tab_id` must be deferred.
    #[inline]
    pub fn is_busy_for_tab_mutation(&self) -> bool {
        self.dialog_in_flight || self.pdf_export_in_flight > 0
    }

    /// Returns `false` while a Win32 COM modal dialog holds `owner_hwnd`, preventing use-after-free HWND teardown.
    #[inline]
    pub fn can_accept_close_request(&self) -> bool {
        !self.dialog_in_flight
    }

    /// Attempts to enter modal dialog state; returns `false` if a dialog is already active.
    pub fn begin_file_dialog(&mut self) -> bool {
        if self.dialog_in_flight {
            return false;
        }
        self.dialog_in_flight = true;
        true
    }

    pub fn end_file_dialog(&mut self) {
        self.dialog_in_flight = false;
    }

    pub fn begin_pdf_export(&mut self) {
        self.pdf_export_in_flight = self.pdf_export_in_flight.saturating_add(1);
    }

    pub fn end_pdf_export(&mut self) {
        self.pdf_export_in_flight = self.pdf_export_in_flight.saturating_sub(1);
    }

    /// Returns `Some(paths)` when safe to open immediately; otherwise queues them FIFO until idle.
    pub fn queue_or_pass_files(
        &mut self,
        ui_ready: bool,
        paths: Vec<PathBuf>,
    ) -> Option<Vec<PathBuf>> {
        if paths.is_empty() {
            return None;
        }
        if ui_ready && !self.is_busy_for_tab_mutation() {
            Some(paths)
        } else {
            self.queued_files.extend(paths);
            None
        }
    }

    /// Returns `Some(wake)` when safe to process immediately; otherwise queues it FIFO until idle.
    pub fn queue_or_pass_wake(
        &mut self,
        ui_ready: bool,
        wake: SingleInstancePayload,
    ) -> Option<SingleInstancePayload> {
        if ui_ready && !self.is_busy_for_tab_mutation() {
            Some(wake)
        } else {
            self.queued_wakes.push(wake);
            None
        }
    }

    /// Drains all deferred file drops and single-instance wakes once UI is ready and no dialog/PDF export is active.
    pub fn drain_ready(&mut self, ui_ready: bool) -> (Vec<PathBuf>, Vec<SingleInstancePayload>) {
        if !ui_ready || self.is_busy_for_tab_mutation() {
            return (Vec::new(), Vec::new());
        }
        (
            std::mem::take(&mut self.queued_files),
            std::mem::take(&mut self.queued_wakes),
        )
    }

    #[inline]
    pub fn pending_file_count(&self) -> usize {
        self.queued_files.len()
    }

    #[inline]
    pub fn pending_wake_count(&self) -> usize {
        self.queued_wakes.len()
    }
}

/// Monotonic generation tracker for asynchronous background file opens.
///
/// Ensures a slower earlier background open finishing after a newer open or manual tab switch
/// commits its tab in the background (`activate = false`) without stealing `active_tab_id`.
#[derive(Default, Debug, Clone)]
pub struct AsyncOpenTracker {
    latest_gen: u64,
    last_issued_gen: u64,
    /// Files being read right now, by the generation that reads them.
    in_flight: Vec<(u64, PathBuf)>,
}

impl AsyncOpenTracker {
    /// Allocates a new generation token when starting an async background file open.
    #[inline]
    pub fn begin_async_open(&mut self) -> u64 {
        self.last_issued_gen = self.last_issued_gen.saturating_add(1);
        self.latest_gen = self.last_issued_gen;
        self.latest_gen
    }

    /// Records the files that `open_gen` is reading, until [`Self::finish_async_open`].
    pub fn track_paths(&mut self, open_gen: u64, paths: &[PathBuf]) {
        self.in_flight
            .extend(paths.iter().map(|path| (open_gen, path.clone())));
    }

    /// When `path` is already being read, gives the focus back to that read and returns `true`: a
    /// second click must not read the file twice.
    pub fn join_in_flight(&mut self, path: &Path) -> bool {
        let joined = self
            .in_flight
            .iter()
            .find(|(_, reading)| same_file_path(reading, path))
            .map(|(open_gen, _)| *open_gen);
        if let Some(open_gen) = joined {
            self.latest_gen = open_gen;
        }
        joined.is_some()
    }

    pub fn finish_async_open(&mut self, open_gen: u64) {
        self.in_flight.retain(|(reading, _)| *reading != open_gen);
    }

    /// Invalidates activation for any in-flight async file opens when the user explicitly
    /// creates, switches, closes, or restores a tab before those opens complete.
    #[inline]
    pub fn notify_manual_tab_focus_change(&mut self) -> u64 {
        self.begin_async_open()
    }

    /// Returns `true` iff `open_gen` is still the most recent focus-claiming action.
    #[inline]
    pub fn should_activate(&self, open_gen: u64) -> bool {
        open_gen > 0 && open_gen == self.latest_gen
    }

    #[inline]
    pub fn latest_gen(&self) -> u64 {
        self.latest_gen
    }
}

/// Returns `true` when `method` is an explicit user-initiated tab focus transition that supersedes
/// activation of older in-flight background file opens.
#[inline]
pub fn is_manual_tab_focus_ipc_method(method: &str) -> bool {
    matches!(
        method,
        "tab.new" | "tab.switch" | "tab.close" | "recovery.restore" | "lanRecovery.restore"
    )
}

fn extract_ipc_method_name(raw_json: &str) -> Option<String> {
    serde_json::from_str::<serde_json::Value>(raw_json)
        .ok()?
        .get("method")?
        .as_str()
        .map(str::to_owned)
}

/// Decision produced when evaluating the `CloseRequested` watchdog timer at `now`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum CloseWatchdogDecision {
    /// No close handshake active, or watchdog deadline is still in the future.
    Pending,
    /// A modal COM dialog is holding `owner_hwnd`; close handshake state was cleared so the event loop
    /// never spins at 100% CPU on a past deadline and never surprise-exits when the dialog closes.
    DeferredAndCleared,
    /// Watchdog expired with no blocking dialog; host must flush recovery and exit cleanly.
    ForceExit,
}

/// Evaluates the `CloseRequested` watchdog state at `now`:
/// - Clears `*close_state = None` whenever a COM dialog is in flight (`!can_accept_close_request()`).
/// - Clears `*close_state = None` and returns [`CloseWatchdogDecision::ForceExit`] when `now >= dl`.
pub fn evaluate_close_watchdog(
    lifecycle: &DialogLifecycleGuard,
    close_state: &mut Option<Option<Instant>>,
    now: Instant,
) -> CloseWatchdogDecision {
    match *close_state {
        None => CloseWatchdogDecision::Pending,
        Some(_) if !lifecycle.can_accept_close_request() => {
            *close_state = None;
            CloseWatchdogDecision::DeferredAndCleared
        }
        Some(Some(dl)) if now >= dl => {
            *close_state = None;
            CloseWatchdogDecision::ForceExit
        }
        Some(_) => CloseWatchdogDecision::Pending,
    }
}

/// Computes the next `ControlFlow::WaitUntil` deadline for an active close watchdog.
/// Never returns a past deadline (`dl <= now`) or a dialog-blocked deadline (clearing `close_state`
/// when a dialog is in flight so the event loop parks in `ControlFlow::Wait` at 0% CPU).
pub fn next_close_watchdog_deadline(
    lifecycle: &DialogLifecycleGuard,
    close_state: &mut Option<Option<Instant>>,
    now: Instant,
) -> Option<Instant> {
    if !lifecycle.can_accept_close_request() {
        *close_state = None;
        return None;
    }
    match *close_state {
        Some(Some(dl)) if dl > now => Some(dl),
        _ => None,
    }
}

/// Resolves `HostSideEffect::ExitApplication` against `lifecycle` and `close_state`.
/// Always resets `*close_state = None` (even when deferred due to `dialog_in_flight`) so subsequent
/// `CloseRequested` / `Alt+F4` events are never permanently ignored after the dialog closes.
pub fn evaluate_exit_application(
    lifecycle: &DialogLifecycleGuard,
    close_state: &mut Option<Option<Instant>>,
) -> bool {
    *close_state = None;
    lifecycle.can_accept_close_request()
}

/// Resolves `HostSideEffect::CloseHandshakeInProgress` (`app.prepareClose`): disarms the watchdog
/// while user confirmation is displayed, or clears `close_state` if a modal COM dialog is active.
pub fn apply_close_handshake_in_progress(
    lifecycle: &DialogLifecycleGuard,
    close_state: &mut Option<Option<Instant>>,
) {
    if !lifecycle.can_accept_close_request() {
        *close_state = None;
        return;
    }
    if close_state.is_some() {
        *close_state = Some(None);
    }
}

/// Gates entering a Win32 COM file dialog against both an already-active close handshake
/// and an already-open modal dialog.
pub fn try_begin_file_dialog_guarded(
    lifecycle: &mut DialogLifecycleGuard,
    close_state: Option<Option<Instant>>,
) -> Result<(), (&'static str, &'static str)> {
    if close_state.is_some() {
        return Err((
            "CLOSE_IN_PROGRESS",
            "Ứng dụng đang trong quá trình đóng cửa sổ. Hủy đóng trước khi mở hộp thoại tệp.",
        ));
    }
    if !lifecycle.begin_file_dialog() {
        return Err((
            "DIALOG_BUSY",
            "Một hộp thoại chọn tệp khác đang mở. Hoàn tất hoặc đóng hộp thoại hiện tại trước.",
        ));
    }
    Ok(())
}

/// Gates starting an explicit-`outputPath` `ExportPdf` request against active close handshakes,
/// open COM dialogs, and in-flight PDF exports.
pub fn check_explicit_pdf_export_allowed(
    lifecycle: &DialogLifecycleGuard,
    close_state: Option<Option<Instant>>,
) -> Result<(), (&'static str, &'static str)> {
    if close_state.is_some() {
        return Err((
            "CLOSE_IN_PROGRESS",
            "Ứng dụng đang trong quá trình đóng cửa sổ. Hủy đóng trước khi xuất PDF.",
        ));
    }
    if lifecycle.is_busy_for_tab_mutation() {
        return Err((
            "EXPORT_BUSY",
            "Một hộp thoại tệp hoặc tiến trình xuất PDF khác đang chạy. Đợi hoàn tất trước khi xuất lại.",
        ));
    }
    Ok(())
}

/// RAII unwind drop guard for dedicated COM file-dialog worker threads (`rs-file-dialog`).
/// Guarantees a cancelled [`FileDialogOutcome`] is always delivered to the UI event loop even if the
/// COM dialog call panics/unwinds, preventing permanent `dialog_in_flight` deadlock.
pub struct FileDialogCompletionGuard<F: FnOnce(FileDialogOutcome)> {
    sender: Option<F>,
    cancelled_outcome: Option<FileDialogOutcome>,
}

impl<F: FnOnce(FileDialogOutcome)> FileDialogCompletionGuard<F> {
    pub fn new(cancelled_outcome: FileDialogOutcome, sender: F) -> Self {
        Self {
            sender: Some(sender),
            cancelled_outcome: Some(cancelled_outcome),
        }
    }

    /// Sends the normal dialog outcome and disarms the panic-unwind fallback.
    pub fn complete(mut self, outcome: FileDialogOutcome) {
        self.cancelled_outcome = None;
        if let Some(sender) = self.sender.take() {
            sender(outcome);
        }
    }
}

impl<F: FnOnce(FileDialogOutcome)> Drop for FileDialogCompletionGuard<F> {
    fn drop(&mut self) {
        if let (Some(sender), Some(cancelled)) =
            (self.sender.take(), self.cancelled_outcome.take())
        {
            sender(cancelled);
        }
    }
}

fn cache_control_for_path(path: &Path) -> &'static str {
    match path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase()
        .as_str()
    {
        "wasm" | "js" | "mjs" | "css" | "svg" | "ico" | "png" | "woff2" => {
            "public, max-age=86400, immutable"
        }
        _ => "no-cache",
    }
}

fn resolve_target_file(roots: &UiAssetRoots, segments: &[&str]) -> Option<PathBuf> {
    // 1. Direct lookup inside `ui_dir`
    let mut direct = roots.ui_dir.clone();
    for seg in segments {
        if Path::new(seg)
            .components()
            .any(|c| !matches!(c, Component::Normal(_)))
        {
            return None;
        }
        direct.push(seg);
    }
    if is_safe_file_inside(&direct, &roots.ui_dir) {
        return Some(direct);
    }

    // 2. Monorepo dev fallback for `/assets/{theme,plugin-sdk,collab,core,wasm,wasm-xls}/...`
    if segments.len() >= 3 && segments[0] == "assets" {
        let pkg_name = segments[1];
        if matches!(
            pkg_name,
            "theme" | "plugin-sdk" | "collab" | "core" | "wasm" | "wasm-xls"
        ) {
            if let Some(ref pkgs_root) = roots.repo_packages_dir {
                let pkg_dist = pkgs_root.join(pkg_name).join("dist");
                let mut target = pkg_dist.clone();
                for seg in &segments[2..] {
                    target.push(seg);
                }
                if is_safe_file_inside(&target, &pkg_dist) {
                    return Some(target);
                }
            }
        }
    }

    None
}

fn is_safe_file_inside(candidate: &Path, allowed_root: &Path) -> bool {
    let Ok(canon_root) = dunce::canonicalize(allowed_root) else {
        return false;
    };
    let Ok(canon_file) = dunce::canonicalize(candidate) else {
        return false;
    };
    canon_file.is_file() && canon_file.starts_with(&canon_root)
}

fn percent_decode_path(raw: &str) -> Option<String> {
    let bytes = raw.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'%' {
            if i + 2 >= bytes.len() {
                return None;
            }
            let hi = hex_nibble(bytes[i + 1])?;
            let lo = hex_nibble(bytes[i + 2])?;
            out.push((hi << 4) | lo);
            i += 3;
        } else {
            out.push(bytes[i]);
            i += 1;
        }
    }
    String::from_utf8(out).ok()
}

fn hex_nibble(b: u8) -> Option<u8> {
    match b {
        b'0'..=b'9' => Some(b - b'0'),
        b'a'..=b'f' => Some(b - b'a' + 10),
        b'A'..=b'F' => Some(b - b'A' + 10),
        _ => None,
    }
}

fn mime_for_path(path: &Path) -> &'static str {
    match path
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or("")
        .to_ascii_lowercase()
        .as_str()
    {
        "html" | "htm" => "text/html; charset=utf-8",
        "css" => "text/css; charset=utf-8",
        "js" | "mjs" => "text/javascript; charset=utf-8",
        "wasm" => "application/wasm",
        "json" => "application/json; charset=utf-8",
        "svg" => "image/svg+xml",
        "ico" => "image/x-icon",
        "png" => "image/png",
        "woff2" => "font/woff2",
        _ => "application/octet-stream",
    }
}

fn build_http_response(
    status: StatusCode,
    content_type: &'static str,
    body: Vec<u8>,
) -> Response<Vec<u8>> {
    build_http_response_with_cache(status, content_type, "no-cache", body)
}

fn build_http_response_with_cache(
    status: StatusCode,
    content_type: &'static str,
    cache_control: &'static str,
    body: Vec<u8>,
) -> Response<Vec<u8>> {
    Response::builder()
        .status(status)
        .header(header::CONTENT_TYPE, content_type)
        .header(header::ACCESS_CONTROL_ALLOW_ORIGIN, "*")
        .header(header::CACHE_CONTROL, cache_control)
        .header("X-Content-Type-Options", "nosniff")
        .body(body)
        .unwrap_or_else(|_| Response::new(Vec::new()))
}

/// Completed result from a native COM file dialog executed on a dedicated STA worker thread.
#[derive(Debug)]
pub enum FileDialogOutcome {
    OpenFiles {
        request_id: String,
        paths: Vec<PathBuf>,
    },
    SaveFile {
        request_id: String,
        tab_id: u64,
        xlsx_bytes: Option<Vec<u8>>,
        snapshot_seq: Option<u64>,
        chosen_path: Option<PathBuf>,
    },
    ExportPdf {
        request_id: String,
        setup: Box<DesktopPrintSetup>,
        chosen_path: Option<PathBuf>,
    },
}

/// Completed result of a background Tokio / `spawn_blocking` host operation dispatched off the UI thread.
pub enum AsyncHostOpOutcome {
    LanStatus {
        request_id: String,
        status: Box<LanShareStatus>,
    },
    LanStart {
        request_id: String,
        session_wal_dir: PathBuf,
        prev_reload: Option<(u64, Box<PreparedLanReload>)>,
        prev_wal_dir: Option<PathBuf>,
        result: Result<Box<LanShareStatus>, LanShareError>,
    },
    LanStop {
        request_id: String,
        prev_reload: Option<(u64, Box<PreparedLanReload>)>,
        prev_wal_dir: Option<PathBuf>,
        result: Result<usize, LanShareError>,
    },
    TabCloseWithLanStop {
        request_id: String,
        tab_id: u64,
        discard_recovery: bool,
        client_loaded_tabs: Vec<TabId>,
        client_creates_blank: bool,
        prev_reload: Option<(u64, Box<PreparedLanReload>)>,
        prev_wal_dir: Option<PathBuf>,
    },
    LanRecoveryRestore {
        request_id: String,
        result: Result<Box<CompletedLanRecovery>, DocumentError>,
    },
    RecoveryRestore {
        request_id: String,
        result: Result<Box<CompletedRecoveryRestore>, DocumentError>,
    },
    FileSave {
        request_id: String,
        tab_id: u64,
        snapshot_seq: Option<u64>,
        from_save_dialog: bool,
        result: Result<CompletedDiskSave, DocumentError>,
    },
    PrintGenerateHtml {
        request_id: String,
        result: Result<GeneratedPrintDocument, PrintBridgeError>,
    },
}

/// Custom user events pumped into the `tao` UI event loop.
pub enum DesktopUserEvent {
    /// Raw JSON-RPC request string posted from JavaScript `window.ipc.postMessage(...)`.
    IpcMessage(String),
    /// Raw binary `.xlsx` / `RSWB\x01` recovery upload via `POST rspreadsheet://localhost/__ipc/recovery-save?tabId=<id>[&seq=<n>]`.
    BinaryRecoverySave {
        tab_id: TabId,
        seq: Option<u64>,
        xlsx_bytes: Vec<u8>,
        responder: RequestAsyncResponder,
    },
    /// Raw binary `RSWB\x01` / `.xlsx` payload staging via `POST rspreadsheet://localhost/__ipc/stage-payload?tabId=<id>[&seq=<n>]`.
    StageBinaryPayload {
        tab_id: TabId,
        seq: Option<u64>,
        payload_bytes: Vec<u8>,
        responder: RequestAsyncResponder,
    },
    /// Files dropped onto the window from Windows Explorer.
    FilesDropped(Vec<PathBuf>),
    /// Secondary process forwarded file paths over the Single-Instance Named Pipe.
    SingleInstanceWake(SingleInstancePayload),
    /// Async completion callback from dedicated STA worker thread hosting `IFileOpenDialog` / `IFileSaveDialog`.
    FileDialogCompleted(FileDialogOutcome),
    /// Async completion callback from Tokio `spawn_blocking` after reading/validating external files off the UI thread.
    ExternalFilesPrepared {
        open_gen: u64,
        request_id: Option<String>,
        is_open_path_rpc: bool,
        replace_clean_initial_blank: bool,
        results: Vec<(PathBuf, Result<PreparedFileOpen, DocumentError>)>,
    },
    /// Async completion callback from off-thread LAN / save / print / WAL recovery operations.
    AsyncHostOpCompleted(Box<AsyncHostOpOutcome>),
    /// Async completion callback from WebView2 `PrintToPdf`.
    PdfExportCompleted {
        request_id: String,
        output_path: PathBuf,
        result: Result<(), String>,
    },
}

impl fmt::Debug for DesktopUserEvent {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::IpcMessage(s) => f.debug_tuple("IpcMessage").field(&s.len()).finish(),
            Self::BinaryRecoverySave {
                tab_id,
                seq,
                xlsx_bytes,
                ..
            } => f
                .debug_struct("BinaryRecoverySave")
                .field("tab_id", tab_id)
                .field("seq", seq)
                .field("byte_len", &xlsx_bytes.len())
                .finish(),
            Self::StageBinaryPayload {
                tab_id,
                seq,
                payload_bytes,
                ..
            } => f
                .debug_struct("StageBinaryPayload")
                .field("tab_id", tab_id)
                .field("seq", seq)
                .field("byte_len", &payload_bytes.len())
                .finish(),
            Self::FilesDropped(paths) => f.debug_tuple("FilesDropped").field(paths).finish(),
            Self::SingleInstanceWake(wake) => {
                f.debug_tuple("SingleInstanceWake").field(wake).finish()
            }
            Self::FileDialogCompleted(out) => {
                f.debug_tuple("FileDialogCompleted").field(out).finish()
            }
            Self::ExternalFilesPrepared {
                open_gen,
                request_id,
                is_open_path_rpc,
                replace_clean_initial_blank,
                results,
            } => f
                .debug_struct("ExternalFilesPrepared")
                .field("open_gen", open_gen)
                .field("request_id", request_id)
                .field("is_open_path_rpc", is_open_path_rpc)
                .field("replace_clean_initial_blank", replace_clean_initial_blank)
                .field("count", &results.len())
                .finish(),
            Self::AsyncHostOpCompleted(_) => f.debug_tuple("AsyncHostOpCompleted").finish(),
            Self::PdfExportCompleted {
                request_id,
                output_path,
                result,
            } => f
                .debug_struct("PdfExportCompleted")
                .field("request_id", request_id)
                .field("output_path", output_path)
                .field("result", result)
                .finish(),
        }
    }
}

/// Launches the standalone Desktop GUI (or forwards CLI files to an already-running primary window
/// in `< 15 ms` and exits `0`).
pub fn run_desktop_gui(initial_files: Vec<PathBuf>) -> Result<(), String> {
    let pipe_name = default_pipe_name();
    let payload = SingleInstancePayload::from_paths(
        initial_files
            .iter()
            .map(|p| p.to_string_lossy().into_owned())
            .collect(),
    );

    let event_loop = EventLoopBuilder::<DesktopUserEvent>::with_user_event().build();
    let proxy = event_loop.create_proxy();

    let pipe_proxy = proxy.clone();
    let _single_instance_guard =
        match try_acquire_or_forward(&pipe_name, &payload, move |incoming| {
            let _ = pipe_proxy.send_event(DesktopUserEvent::SingleInstanceWake(incoming));
        }) {
            Ok(SingleInstanceOutcome::Primary(server)) => server,
            Ok(SingleInstanceOutcome::ForwardedToPrimary) => {
                // Existing RSpreadsheet window accepted the files and will open them as tabs!
                return Ok(());
            }
            Err(err) => {
                // Never silently open a second window sharing the same WebView2 UserDataFolder & `recovery/`.
                return Err(format!(
                    "Một phiên RSpreadsheet khác đang chạy nhưng chưa phản hồi kịp ({err}). Đóng phiên cũ hoặc mở lại sau vài giây."
                ));
            }
        };

    let app_data_dir = resolve_default_app_data_dir().map_err(|e| e.to_string())?;
    let asset_roots = UiAssetRoots::discover()?;
    let static_ui_dir = asset_roots.packaged_static_dir();
    let use_shared_buffer = cfg!(windows);

    let mut router =
        IpcRouter::new(&app_data_dir, static_ui_dir, use_shared_buffer).map_err(|e| e.to_string())?;
    router.async_file_open = true;

    // Cold launch without CLI files starts in 0-tab Start Screen mode (`0` blank tabs and `0` WASM
    // engines allocated up front). When CLI files are passed, pre-parse them at `t = 0 ms` on the
    // blocking pool (overlapping 100% with WebView2 startup) and commit them right on `ui_ready`.
    let mut initial_async_tracker = AsyncOpenTracker::default();
    let cli_first_name: Option<String> = if initial_files.is_empty() {
        None
    } else {
        let cli_open_gen = initial_async_tracker.begin_async_open();
        initial_async_tracker.track_paths(cli_open_gen, &initial_files);
        let first_name = initial_files
            .first()
            .and_then(|p| p.file_name())
            .map(|n| n.to_string_lossy().into_owned())
            .unwrap_or_default();
        let rt = router.tokio_handle();
        let use_hydrated = router.use_shared_buffer_transport;
        let cb_proxy = proxy.clone();
        rt.spawn_blocking(move || {
            let mut results = Vec::with_capacity(initial_files.len());
            for path in initial_files {
                let res = if use_hydrated {
                    prepare_file_for_open_hydrated(&path)
                } else {
                    prepare_file_for_open(&path)
                };
                results.push((path, res));
            }
            let _ = cb_proxy.send_event(DesktopUserEvent::ExternalFilesPrepared {
                open_gen: cli_open_gen,
                request_id: None,
                is_open_path_rpc: false,
                replace_clean_initial_blank: true,
                results,
            });
        });
        Some(first_name)
    };
    let pending_cli_load_banner_rc: Rc<RefCell<Option<String>>> =
        Rc::new(RefCell::new(cli_first_name));
    #[allow(clippy::type_complexity)]
    let deferred_cli_prepared_rc: Rc<
        RefCell<Option<(u64, Vec<(PathBuf, Result<PreparedFileOpen, DocumentError>)>)>>,
    > = Rc::new(RefCell::new(None));

    let window_builder = WindowBuilder::new()
        .with_title("RSpreadsheet")
        .with_inner_size(Size::Logical(LogicalSize::new(1360.0, 860.0)))
        .with_min_inner_size(Size::Logical(LogicalSize::new(680.0, 460.0)))
        .with_theme(Some(TaoTheme::Light))
        .with_window_icon(build_runtime_window_icon());

    #[cfg(windows)]
    let window_builder = {
        use tao::platform::windows::WindowBuilderExtWindows;
        window_builder.with_taskbar_icon(build_runtime_taskbar_icon())
    };

    let window = window_builder
        .build(&event_loop)
        .map_err(|e| format!("Không tạo được cửa sổ ứng dụng: {e}"))?;

    let owner_hwnd = extract_win32_hwnd(&window);

    // 1 single shared CoreWebView2Environment rooted in `%LOCALAPPDATA%\RSpreadsheet\WebView2`.
    let mut web_context = WebContext::new(Some(router.docs.webview2_user_data_dir().to_path_buf()));

    let ipc_proxy = proxy.clone();
    let drop_proxy = proxy.clone();
    let protocol_proxy = proxy.clone();
    let protocol_roots = asset_roots.clone();
    let protocol_cache = ProtocolAssetCache::for_roots(&asset_roots);
    let protocol_ipc_token = router.ipc_token().to_string();
    let protocol_rt = router.tokio_handle();

    // Crisp Neutral Studio Light page background `(248, 249, 250, 255)` = `#F8F9FA` prevents white flash.
    let builder = WebViewBuilder::new_with_web_context(&mut web_context)
        .with_background_color((248, 249, 250, 255))
        .with_clipboard(true)
        .with_asynchronous_custom_protocol(
            CUSTOM_PROTOCOL_NAME.to_string(),
            move |_webview_id, request, responder| {
                let uri_str = request.uri().to_string();

                if is_binary_recovery_save_uri(&uri_str) || is_binary_stage_payload_uri(&uri_str) {
                    let is_stage = is_binary_stage_payload_uri(&uri_str);
                    match validate_binary_ipc_payload_request(
                        request.method(),
                        &uri_str,
                        request.headers(),
                        &protocol_ipc_token,
                        request.body(),
                    ) {
                        Ok((tab_id, seq)) => {
                            let ev = if is_stage {
                                DesktopUserEvent::StageBinaryPayload {
                                    tab_id,
                                    seq,
                                    payload_bytes: request.into_body(),
                                    responder,
                                }
                            } else {
                                DesktopUserEvent::BinaryRecoverySave {
                                    tab_id,
                                    seq,
                                    xlsx_bytes: request.into_body(),
                                    responder,
                                }
                            };
                            let send_res = protocol_proxy.send_event(ev);
                            if let Err(EventLoopClosed(
                                DesktopUserEvent::BinaryRecoverySave { responder, .. }
                                | DesktopUserEvent::StageBinaryPayload { responder, .. },
                            )) = send_res
                            {
                                responder.respond(build_http_response(
                                    StatusCode::SERVICE_UNAVAILABLE,
                                    "application/json; charset=utf-8",
                                    json!({
                                        "ok": false,
                                        "error": {
                                            "code": "APP_SHUTTING_DOWN",
                                            "message": "Ứng dụng đang đóng."
                                        }
                                    })
                                    .to_string()
                                    .into_bytes(),
                                ));
                            }
                        }
                        Err((status, msg)) => {
                            let code = match status {
                                StatusCode::METHOD_NOT_ALLOWED => "METHOD_NOT_ALLOWED",
                                StatusCode::UNAUTHORIZED => "UNAUTHORIZED",
                                StatusCode::PAYLOAD_TOO_LARGE => "PAYLOAD_TOO_LARGE",
                                _ => "INVALID_REQUEST",
                            };
                            responder.respond(build_http_response(
                                status,
                                "application/json; charset=utf-8",
                                json!({
                                    "ok": false,
                                    "error": {
                                        "code": code,
                                        "message": msg
                                    }
                                })
                                .to_string()
                                .into_bytes(),
                            ));
                        }
                    }
                    return;
                }

                if let Some(cached) = protocol_cache.get(&uri_str) {
                    responder.respond(cached.into_http_response());
                    return;
                }
                let roots = protocol_roots.clone();
                let cache = protocol_cache.clone();
                protocol_rt.spawn_blocking(move || {
                    let resp = resolve_custom_protocol_asset(&roots, &uri_str);
                    cache.insert_if_cacheable(&uri_str, &resp);
                    responder.respond(resp);
                });
            },
        )
        .with_ipc_handler(move |req| {
            let _ = ipc_proxy.send_event(DesktopUserEvent::IpcMessage(req.into_body()));
        })
        // Links open in the user's browser, not in a second window of this application.
        .with_new_window_req_handler(|url, _| {
            open_address(&url);
            NewWindowResponse::Deny
        })
        .with_drag_drop_handler(move |ev| {
            if let DragDropEvent::Drop { paths, .. } = ev {
                if !paths.is_empty() {
                    let _ = drop_proxy.send_event(DesktopUserEvent::FilesDropped(paths));
                }
            }
            true
        })
        .with_url(CUSTOM_PROTOCOL_ENTRY_URL);

    #[cfg(windows)]
    let builder = {
        use wry::{Theme, WebViewBuilderExtWindows};
        let disable_gpu = env::var("RSPREADSHEET_DISABLE_GPU")
            .ok()
            .is_some_and(|v| env_flag_truthy(&v));
        let debug_cdp = env::var("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS").ok();
        let browser_args = resolve_webview2_browser_args(disable_gpu, debug_cdp.as_deref());

        builder
            .with_theme(Theme::Light)
            .with_browser_extensions_enabled(false)
            .with_additional_browser_args(browser_args)
    };

    let webview = builder
        .build(&window)
        .map_err(|e| format!("Không khởi tạo được nhân hiển thị WebView2: {e}"))?;

    let router_rc = Rc::new(RefCell::new(router));
    let shared_buffers_rc = Rc::new(RefCell::new(SharedBufferRegistry::new()));
    let shared_buffer_next_reap_rc: Rc<RefCell<Option<Instant>>> = Rc::new(RefCell::new(None));
    let lifecycle_rc = Rc::new(RefCell::new(DialogLifecycleGuard::default()));
    let async_open_tracker_rc = Rc::new(RefCell::new(initial_async_tracker));
    #[cfg(windows)]
    let webview_low_memory_rc = Rc::new(RefCell::new(false));
    #[cfg(windows)]
    let reclaim_restore_deadline_rc: Rc<RefCell<Option<Instant>>> = Rc::new(RefCell::new(None));
    let ui_ready_rc = Rc::new(RefCell::new(false));
    let host_window_focused_rc = Rc::new(RefCell::new(true));
    // Tracks pending `CloseRequested` state: `Some(Some(deadline))` while waiting for JS handshake,
    // `Some(None)` while JS is displaying a dirty-tab confirmation dialog, `None` during normal work.
    let close_state_rc: Rc<RefCell<Option<Option<Instant>>>> = Rc::new(RefCell::new(None));
    let should_exit_rc = Rc::new(RefCell::new(false));

    event_loop.run(move |event, _, control_flow| {
        match event {
            Event::NewEvents(StartCause::Init) => {}

            Event::NewEvents(
                StartCause::ResumeTimeReached { .. } | StartCause::WaitCancelled { .. },
            ) => {
                // Periodic `SharedBuffer` TTL sweep so unacknowledged handles never leak while idle
                let now = Instant::now();
                let mut sb = shared_buffers_rc.borrow_mut();
                if sb.active_count() > 0 {
                    sb.reap_expired(DEFAULT_SHARED_BUFFER_TTL);
                }
                if sb.active_count() > 0 {
                    *shared_buffer_next_reap_rc.borrow_mut() =
                        Some(now + SHARED_BUFFER_REAP_INTERVAL);
                } else {
                    *shared_buffer_next_reap_rc.borrow_mut() = None;
                }
                drop(sb);

                #[cfg(windows)]
                {
                    let due = reclaim_restore_deadline_rc
                        .borrow()
                        .is_some_and(|dl| now >= dl);
                    if due {
                        *reclaim_restore_deadline_rc.borrow_mut() = None;
                        if !*webview_low_memory_rc.borrow() {
                            use wry::{MemoryUsageLevel, WebViewExtWindows};
                            let _ = webview.set_memory_usage_level(MemoryUsageLevel::Normal);
                        }
                        trim_host_process_memory();
                    }
                }

                // Watchdog fallback if WebView failed to respond to `CloseRequested`:
                // clears `close_state` immediately when a dialog is in flight so the event loop never
                // spins on a past deadline or surprise-kills the app on dialog close.
                if evaluate_close_watchdog(
                    &lifecycle_rc.borrow(),
                    &mut close_state_rc.borrow_mut(),
                    now,
                ) == CloseWatchdogDecision::ForceExit
                {
                    router_rc.borrow_mut().drain_pending_recovery_writes();
                    let _ = router_rc.borrow().docs.flush_dirty_tabs_recovery();
                    shared_buffers_rc.borrow_mut().close_all();
                    *shared_buffer_next_reap_rc.borrow_mut() = None;
                    router_rc.borrow_mut().shutdown();
                    *should_exit_rc.borrow_mut() = true;
                }
            }

            #[cfg(windows)]
            Event::WindowEvent {
                event: WindowEvent::Resized(size),
                ..
            } => {
                use wry::{MemoryUsageLevel, WebViewExtWindows};
                let minimized = (size.width == 0 && size.height == 0) || window.is_minimized();
                let mut is_low = webview_low_memory_rc.borrow_mut();
                if minimized && !*is_low {
                    if webview
                        .set_memory_usage_level(MemoryUsageLevel::Low)
                        .is_ok()
                    {
                        *is_low = true;
                    }
                } else if !minimized
                    && *is_low
                    && webview
                        .set_memory_usage_level(MemoryUsageLevel::Normal)
                        .is_ok()
                {
                    *is_low = false;
                }
            }

            Event::WindowEvent {
                event: WindowEvent::Focused(focused),
                ..
            } => {
                *host_window_focused_rc.borrow_mut() = focused;
                #[cfg(windows)]
                if focused {
                    use wry::{MemoryUsageLevel, WebViewExtWindows};
                    let mut is_low = webview_low_memory_rc.borrow_mut();
                    if *is_low
                        && webview
                            .set_memory_usage_level(MemoryUsageLevel::Normal)
                            .is_ok()
                    {
                        *is_low = false;
                    }
                }
                if *ui_ready_rc.borrow() {
                    let script = if focused {
                        "window.__rsHostSetFocused?.(true);"
                    } else {
                        "window.__rsHostSetFocused?.(false);"
                    };
                    let _ = webview.evaluate_script(script);
                }
            }

            Event::WindowEvent {
                event: WindowEvent::HoveredFile(_),
                ..
            } => {}

            Event::WindowEvent {
                event: WindowEvent::DroppedFile(path),
                ..
            } => {
                let ui_ready = *ui_ready_rc.borrow();
                if let Some(paths) = lifecycle_rc
                    .borrow_mut()
                    .queue_or_pass_files(ui_ready, vec![path])
                {
                    spawn_async_open_files(
                        &webview,
                        &proxy,
                        &router_rc,
                        &async_open_tracker_rc,
                        paths,
                        None,
                        false,
                        false,
                    );
                }
            }

            Event::WindowEvent {
                event: WindowEvent::CloseRequested,
                ..
            } => {
                // Never destroy `owner_hwnd` or exit the event loop while `rs-file-dialog` holds
                // `owner_hwnd` inside COM `dialog.Show(owner_hwnd)`.
                if !lifecycle_rc.borrow().can_accept_close_request() {
                    *close_state_rc.borrow_mut() = None;
                    if let Some(h) = owner_hwnd {
                        focus_window_or_active_popup(h);
                    }
                } else if !*ui_ready_rc.borrow() {
                    *close_state_rc.borrow_mut() = None;
                    router_rc.borrow_mut().drain_pending_recovery_writes();
                    let _ = router_rc.borrow().docs.flush_dirty_tabs_recovery();
                    shared_buffers_rc.borrow_mut().close_all();
                    *shared_buffer_next_reap_rc.borrow_mut() = None;
                    router_rc.borrow_mut().shutdown();
                    *should_exit_rc.borrow_mut() = true;
                } else {
                    let already_waiting = close_state_rc.borrow().is_some();
                    if !already_waiting {
                        *close_state_rc.borrow_mut() =
                            Some(Some(Instant::now() + CLOSE_HANDSHAKE_WATCHDOG));
                        let close_ev = json!({
                            "type": "event",
                            "event": "desktop-window-close-requested",
                            "payload": {}
                        });
                        if post_json_to_webview(&webview, &close_ev.to_string()).is_err() {
                            *close_state_rc.borrow_mut() = None;
                            router_rc.borrow_mut().drain_pending_recovery_writes();
                            let _ = router_rc.borrow().docs.flush_dirty_tabs_recovery();
                            shared_buffers_rc.borrow_mut().close_all();
                            *shared_buffer_next_reap_rc.borrow_mut() = None;
                            router_rc.borrow_mut().shutdown();
                            *should_exit_rc.borrow_mut() = true;
                        }
                    }
                }
            }

            Event::UserEvent(user_ev) => match user_ev {
                DesktopUserEvent::IpcMessage(raw_json) => {
                    {
                        let mut sb = shared_buffers_rc.borrow_mut();
                        if sb.active_count() > 0 {
                            sb.reap_expired(DEFAULT_SHARED_BUFFER_TTL);
                        }
                        if sb.active_count() == 0 {
                            *shared_buffer_next_reap_rc.borrow_mut() = None;
                        }
                    }

                    let ipc_method = extract_ipc_method_name(&raw_json);
                    let is_get_env = ipc_method.as_deref() == Some("app.getEnv");
                    let is_tab_close = ipc_method.as_deref() == Some("tab.close");
                    let is_reclaim_mem = ipc_method.as_deref() == Some("app.reclaimMemory");
                    let outcome = router_rc.borrow_mut().handle_raw_json(&raw_json);
                    if ipc_method
                        .as_deref()
                        .is_some_and(is_manual_tab_focus_ipc_method)
                        && outcome
                            .immediate_response
                            .as_ref()
                            .is_some_and(|resp| resp.ok)
                    {
                        async_open_tracker_rc
                            .borrow_mut()
                            .notify_manual_tab_focus_change();
                    }
                    apply_dispatch_outcome(
                        &window,
                        &webview,
                        owner_hwnd,
                        &proxy,
                        &router_rc,
                        &shared_buffers_rc,
                        &shared_buffer_next_reap_rc,
                        &lifecycle_rc,
                        &async_open_tracker_rc,
                        &close_state_rc,
                        &should_exit_rc,
                        outcome,
                    );
                    if is_tab_close || is_reclaim_mem {
                        #[cfg(windows)]
                        if is_reclaim_mem && !*webview_low_memory_rc.borrow() {
                            use wry::{MemoryUsageLevel, WebViewExtWindows};
                            if webview
                                .set_memory_usage_level(MemoryUsageLevel::Low)
                                .is_ok()
                            {
                                *reclaim_restore_deadline_rc.borrow_mut() =
                                    Some(Instant::now() + Duration::from_millis(200));
                            }
                        }
                        trim_host_process_memory();
                    }

                    if is_get_env && !*ui_ready_rc.borrow() {
                        *ui_ready_rc.borrow_mut() = true;
                        if !*host_window_focused_rc.borrow() {
                            let _ = webview.evaluate_script("window.__rsHostSetFocused?.(false);");
                        }
                        // Commit pre-spawned CLI files immediately if they already finished parsing
                        // during WebView2 startup, or emit `desktop-load-start` while awaiting them
                        // so large files show the >300 ms progress box and skip the redundant blank
                        // placeholder tab buffer.
                        if let Some(first_name) = pending_cli_load_banner_rc.borrow_mut().take() {
                            let start_ev = json!({
                                "type": "event",
                                "event": "desktop-load-start",
                                "payload": {
                                    "fileName": first_name,
                                }
                            });
                            let _ = post_json_to_webview(&webview, &start_ev.to_string());
                            if let Some((open_gen, results)) =
                                deferred_cli_prepared_rc.borrow_mut().take()
                            {
                                handle_prepared_external_files(
                                    &window,
                                    &webview,
                                    owner_hwnd,
                                    &proxy,
                                    &router_rc,
                                    &shared_buffers_rc,
                                    &shared_buffer_next_reap_rc,
                                    &lifecycle_rc,
                                    &async_open_tracker_rc,
                                    &close_state_rc,
                                    &should_exit_rc,
                                    open_gen,
                                    None,
                                    false,
                                    true,
                                    results,
                                );
                            }
                        } else {
                            // Push active initial tab bytes right after UI bootstraps
                            let active_opt = {
                                let mut r = router_rc.borrow_mut();
                                let hydrated = r.use_shared_buffer_transport;
                                r.docs.active_tab_id().and_then(|id| {
                                    if hydrated {
                                        r.docs.switch_tab_hydrated(id).ok()
                                    } else {
                                        r.docs.switch_tab(id).ok()
                                    }
                                })
                            };
                            if let Some(opened) = active_opt {
                                deliver_opened_tab_to_ui(
                                    &window,
                                    &webview,
                                    &router_rc,
                                    &shared_buffers_rc,
                                    &shared_buffer_next_reap_rc,
                                    opened,
                                    false,
                                );
                            }
                        }

                        // Drain any files dropped or piped before UI finished loading
                        drain_deferred_external_events(
                            &window,
                            &webview,
                            owner_hwnd,
                            &proxy,
                            &router_rc,
                            &shared_buffers_rc,
                            &shared_buffer_next_reap_rc,
                            &lifecycle_rc,
                            &async_open_tracker_rc,
                            true,
                            #[cfg(windows)]
                            &webview_low_memory_rc,
                        );
                    }
                }

                DesktopUserEvent::BinaryRecoverySave {
                    tab_id,
                    seq,
                    xlsx_bytes,
                    responder,
                } => {
                    let resp = build_binary_recovery_http_response_owned_fast(
                        &mut router_rc.borrow_mut(),
                        tab_id,
                        seq,
                        xlsx_bytes,
                    );
                    responder.respond(resp);
                }

                DesktopUserEvent::StageBinaryPayload {
                    tab_id,
                    seq,
                    payload_bytes,
                    responder,
                } => {
                    let resp = build_binary_stage_payload_http_response(
                        &mut router_rc.borrow_mut(),
                        tab_id,
                        seq,
                        payload_bytes,
                    );
                    responder.respond(resp);
                }

                DesktopUserEvent::FilesDropped(paths) => {
                    let ui_ready = *ui_ready_rc.borrow();
                    if let Some(ready_paths) =
                        lifecycle_rc.borrow_mut().queue_or_pass_files(ui_ready, paths)
                    {
                        spawn_async_open_files(
                            &webview,
                            &proxy,
                            &router_rc,
                            &async_open_tracker_rc,
                            ready_paths,
                            None,
                            false,
                            false,
                        );
                    }
                }

                DesktopUserEvent::SingleInstanceWake(wake) => {
                    if lifecycle_rc.borrow().is_dialog_in_flight() && wake.activate {
                        if let Some(h) = owner_hwnd {
                            focus_window_or_active_popup(h);
                        }
                    }
                    let ui_ready = *ui_ready_rc.borrow();
                    if let Some(ready_wake) =
                        lifecycle_rc.borrow_mut().queue_or_pass_wake(ui_ready, wake)
                    {
                        process_single_instance_wake(
                            &window,
                            &webview,
                            owner_hwnd,
                            &proxy,
                            &router_rc,
                            &shared_buffers_rc,
                            &shared_buffer_next_reap_rc,
                            &async_open_tracker_rc,
                            ready_wake,
                            #[cfg(windows)]
                            &webview_low_memory_rc,
                        );
                    }
                }

                DesktopUserEvent::FileDialogCompleted(dialog_outcome) => {
                    lifecycle_rc.borrow_mut().end_file_dialog();
                    window.set_focus();
                    handle_completed_file_dialog(
                        &window,
                        &webview,
                        &proxy,
                        &router_rc,
                        &shared_buffers_rc,
                        &shared_buffer_next_reap_rc,
                        &lifecycle_rc,
                        &async_open_tracker_rc,
                        dialog_outcome,
                    );
                    drain_deferred_external_events(
                        &window,
                        &webview,
                        owner_hwnd,
                        &proxy,
                        &router_rc,
                        &shared_buffers_rc,
                        &shared_buffer_next_reap_rc,
                        &lifecycle_rc,
                        &async_open_tracker_rc,
                        *ui_ready_rc.borrow(),
                        #[cfg(windows)]
                        &webview_low_memory_rc,
                    );
                }

                DesktopUserEvent::ExternalFilesPrepared {
                    open_gen,
                    request_id,
                    is_open_path_rpc,
                    replace_clean_initial_blank,
                    results,
                } => {
                    if !*ui_ready_rc.borrow()
                        && request_id.is_none()
                        && !is_open_path_rpc
                        && replace_clean_initial_blank
                    {
                        *deferred_cli_prepared_rc.borrow_mut() = Some((open_gen, results));
                    } else {
                        handle_prepared_external_files(
                            &window,
                            &webview,
                            owner_hwnd,
                            &proxy,
                            &router_rc,
                            &shared_buffers_rc,
                            &shared_buffer_next_reap_rc,
                            &lifecycle_rc,
                            &async_open_tracker_rc,
                            &close_state_rc,
                            &should_exit_rc,
                            open_gen,
                            request_id,
                            is_open_path_rpc,
                            replace_clean_initial_blank,
                            results,
                        );
                    }
                }

                DesktopUserEvent::AsyncHostOpCompleted(op_outcome) => {
                    handle_async_host_op_completed(
                        &window,
                        &webview,
                        owner_hwnd,
                        &proxy,
                        &router_rc,
                        &shared_buffers_rc,
                        &shared_buffer_next_reap_rc,
                        &lifecycle_rc,
                        &async_open_tracker_rc,
                        &close_state_rc,
                        &should_exit_rc,
                        *op_outcome,
                    );
                }

                DesktopUserEvent::PdfExportCompleted {
                    request_id,
                    output_path,
                    result,
                } => {
                    lifecycle_rc.borrow_mut().end_pdf_export();
                    let resp = match result {
                        Ok(()) => IpcResponse::ok(
                            request_id,
                            json!({
                                "exported": true,
                                "path": output_path.to_string_lossy(),
                            }),
                        ),
                        Err(err_msg) => {
                            IpcResponse::err(request_id, "PDF_EXPORT_FAILED", err_msg, true)
                        }
                    };
                    if let Ok(s) = serde_json::to_string(&resp) {
                        let _ = post_json_to_webview(&webview, &s);
                    }
                    drain_deferred_external_events(
                        &window,
                        &webview,
                        owner_hwnd,
                        &proxy,
                        &router_rc,
                        &shared_buffers_rc,
                        &shared_buffer_next_reap_rc,
                        &lifecycle_rc,
                        &async_open_tracker_rc,
                        *ui_ready_rc.borrow(),
                        #[cfg(windows)]
                        &webview_low_memory_rc,
                    );
                }
            },

            Event::LoopDestroyed => {
                shared_buffers_rc.borrow_mut().close_all();
                *shared_buffer_next_reap_rc.borrow_mut() = None;
                router_rc.borrow_mut().shutdown();
            }

            _ => {}
        }

        if !*should_exit_rc.borrow() {
            let now = Instant::now();
            if evaluate_close_watchdog(
                &lifecycle_rc.borrow(),
                &mut close_state_rc.borrow_mut(),
                now,
            ) == CloseWatchdogDecision::ForceExit
            {
                router_rc.borrow_mut().drain_pending_recovery_writes();
                let _ = router_rc.borrow().docs.flush_dirty_tabs_recovery();
                shared_buffers_rc.borrow_mut().close_all();
                *shared_buffer_next_reap_rc.borrow_mut() = None;
                router_rc.borrow_mut().shutdown();
                *should_exit_rc.borrow_mut() = true;
            }
        }

        if *should_exit_rc.borrow() {
            *control_flow = ControlFlow::Exit;
        } else {
            let now = Instant::now();
            let mut next_wake: Option<Instant> = None;
            if shared_buffers_rc.borrow().active_count() > 0 {
                let mut next_reap = shared_buffer_next_reap_rc.borrow_mut();
                let dl = match *next_reap {
                    Some(existing) if existing > now => existing,
                    _ => {
                        let fresh = now + SHARED_BUFFER_REAP_INTERVAL;
                        *next_reap = Some(fresh);
                        fresh
                    }
                };
                next_wake = Some(dl);
            } else {
                *shared_buffer_next_reap_rc.borrow_mut() = None;
            }
            #[cfg(windows)]
            {
                let due = reclaim_restore_deadline_rc
                    .borrow()
                    .is_some_and(|dl| now >= dl);
                if due {
                    *reclaim_restore_deadline_rc.borrow_mut() = None;
                    if !*webview_low_memory_rc.borrow() {
                        use wry::{MemoryUsageLevel, WebViewExtWindows};
                        let _ = webview.set_memory_usage_level(MemoryUsageLevel::Normal);
                    }
                    if shared_buffers_rc.borrow().active_count() == 0 {
                        trim_host_process_memory();
                    }
                } else if let Some(dl) = *reclaim_restore_deadline_rc.borrow() {
                    next_wake = Some(match next_wake {
                        Some(cur) => cur.min(dl),
                        None => dl,
                    });
                }
            }
            if let Some(dl) = next_close_watchdog_deadline(
                &lifecycle_rc.borrow(),
                &mut close_state_rc.borrow_mut(),
                now,
            ) {
                next_wake = Some(match next_wake {
                    Some(cur) => cur.min(dl),
                    None => dl,
                });
            }
            *control_flow = match next_wake {
                Some(deadline) => ControlFlow::WaitUntil(deadline),
                None => ControlFlow::Wait,
            };
        }
    });
}

#[allow(clippy::too_many_arguments)]
fn drain_deferred_external_events(
    window: &Window,
    webview: &WebView,
    owner_hwnd: Option<isize>,
    proxy: &EventLoopProxy<DesktopUserEvent>,
    router_rc: &Rc<RefCell<IpcRouter>>,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    shared_buffer_next_reap_rc: &Rc<RefCell<Option<Instant>>>,
    lifecycle_rc: &Rc<RefCell<DialogLifecycleGuard>>,
    async_open_tracker_rc: &Rc<RefCell<AsyncOpenTracker>>,
    ui_ready: bool,
    #[cfg(windows)] webview_low_memory_rc: &Rc<RefCell<bool>>,
) {
    let (queued_files, queued_wakes) = lifecycle_rc.borrow_mut().drain_ready(ui_ready);
    if !queued_files.is_empty() {
        spawn_async_open_files(
            webview,
            proxy,
            router_rc,
            async_open_tracker_rc,
            queued_files,
            None,
            false,
            false,
        );
    }
    for wake in queued_wakes {
        process_single_instance_wake(
            window,
            webview,
            owner_hwnd,
            proxy,
            router_rc,
            shared_buffers_rc,
            shared_buffer_next_reap_rc,
            async_open_tracker_rc,
            wake,
            #[cfg(windows)]
            webview_low_memory_rc,
        );
    }
}

#[allow(clippy::too_many_arguments)]
fn process_single_instance_wake(
    window: &Window,
    webview: &WebView,
    owner_hwnd: Option<isize>,
    proxy: &EventLoopProxy<DesktopUserEvent>,
    router_rc: &Rc<RefCell<IpcRouter>>,
    _shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    _shared_buffer_next_reap_rc: &Rc<RefCell<Option<Instant>>>,
    async_open_tracker_rc: &Rc<RefCell<AsyncOpenTracker>>,
    wake: SingleInstancePayload,
    #[cfg(windows)] webview_low_memory_rc: &Rc<RefCell<bool>>,
) {
    if wake.activate {
        #[cfg(windows)]
        {
            use wry::{MemoryUsageLevel, WebViewExtWindows};
            let mut is_low = webview_low_memory_rc.borrow_mut();
            if *is_low
                && webview
                    .set_memory_usage_level(MemoryUsageLevel::Normal)
                    .is_ok()
            {
                *is_low = false;
            }
        }
        if let Some(h) = owner_hwnd {
            restore_and_focus_window(h);
        }
        window.set_focus();
    }
    let base_dir = wake.cwd.as_deref().map(PathBuf::from);
    let resolved_paths: Vec<PathBuf> = wake
        .files
        .into_iter()
        .map(|f| {
            let p = PathBuf::from(&f);
            if p.is_relative() {
                if let Some(ref b) = base_dir {
                    return b.join(p);
                }
            }
            p
        })
        .collect();

    if !resolved_paths.is_empty() {
        spawn_async_open_files(
            webview,
            proxy,
            router_rc,
            async_open_tracker_rc,
            resolved_paths,
            None,
            false,
            false,
        );
    }
}

#[allow(clippy::too_many_arguments)]
fn apply_dispatch_outcome(
    window: &Window,
    webview: &WebView,
    owner_hwnd: Option<isize>,
    proxy: &EventLoopProxy<DesktopUserEvent>,
    router_rc: &Rc<RefCell<IpcRouter>>,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    shared_buffer_next_reap_rc: &Rc<RefCell<Option<Instant>>>,
    lifecycle_rc: &Rc<RefCell<DialogLifecycleGuard>>,
    async_open_tracker_rc: &Rc<RefCell<AsyncOpenTracker>>,
    close_state_rc: &Rc<RefCell<Option<Option<Instant>>>>,
    should_exit_rc: &Rc<RefCell<bool>>,
    outcome: IpcDispatchOutcome,
) {
    if let Some(ref resp) = outcome.immediate_response {
        if let Ok(json_str) = serde_json::to_string(resp) {
            let _ = post_json_to_webview(webview, &json_str);
        }
    }

    let Some(effect) = outcome.side_effect else {
        return;
    };

    match effect {
        HostSideEffect::SendSharedBuffer {
            tab_id,
            title,
            format_badge,
            bytes,
            journal_ops,
            from_async_open,
        } => {
            window.set_title(&format!("{title} — RSpreadsheet"));
            deliver_bytes_via_shared_buffer_or_fallback(
                webview,
                shared_buffers_rc,
                shared_buffer_next_reap_rc,
                tab_id,
                &title,
                &format_badge,
                &bytes,
                &journal_ops,
                from_async_open,
            );
            drop(bytes);
            drop(journal_ops);
        }

        HostSideEffect::UpdateWindowTitle { title } => {
            if title.trim().is_empty() {
                window.set_title("RSpreadsheet");
            } else {
                window.set_title(&format!("{title} — RSpreadsheet"));
            }
        }

        HostSideEffect::CloseSharedBuffer { transfer_id } => {
            let mut sb = shared_buffers_rc.borrow_mut();
            sb.close_transfer(&transfer_id);
            if sb.active_count() == 0 {
                *shared_buffer_next_reap_rc.borrow_mut() = None;
            }
        }

        HostSideEffect::OpenFilePathAsync { request_id, path } => {
            spawn_async_open_files(
                webview,
                proxy,
                router_rc,
                async_open_tracker_rc,
                vec![path],
                Some(request_id),
                true,
                false,
            );
        }

        HostSideEffect::OpenFileDialog { request_id, locale } => {
            if let Err((code, msg)) = try_begin_file_dialog_guarded(
                &mut lifecycle_rc.borrow_mut(),
                *close_state_rc.borrow(),
            ) {
                let resp = IpcResponse::err(request_id, code, msg, true);
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            }
            let cb_proxy = proxy.clone();
            let req_id_thread = request_id.clone();
            let spawn_res = std::thread::Builder::new()
                .name("rs-file-dialog".to_string())
                .spawn(move || {
                    let guard = FileDialogCompletionGuard::new(
                        FileDialogOutcome::OpenFiles {
                            request_id: req_id_thread.clone(),
                            paths: Vec::new(),
                        },
                        move |outcome| {
                            let _ = cb_proxy.send_event(DesktopUserEvent::FileDialogCompleted(
                                outcome,
                            ));
                        },
                    );
                    let paths = pick_open_spreadsheet_files(owner_hwnd, &locale);
                    guard.complete(FileDialogOutcome::OpenFiles {
                        request_id: req_id_thread,
                        paths,
                    });
                });
            if let Err(err) = spawn_res {
                lifecycle_rc.borrow_mut().end_file_dialog();
                let resp = IpcResponse::err(
                    request_id,
                    "DIALOG_SPAWN_FAILED",
                    format!("Không khởi chạy được hộp thoại mở tệp: {err}"),
                    true,
                );
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
            }
        }

        HostSideEffect::SaveFileDialog {
            request_id,
            tab_id,
            suggested_name,
            xlsx_bytes,
            snapshot_seq,
            locale,
        } => {
            if let Err((code, msg)) = try_begin_file_dialog_guarded(
                &mut lifecycle_rc.borrow_mut(),
                *close_state_rc.borrow(),
            ) {
                let resp = IpcResponse::err(request_id, code, msg, true);
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            }
            let cb_proxy = proxy.clone();
            let req_id_thread = request_id.clone();
            let spawn_res = std::thread::Builder::new()
                .name("rs-file-dialog".to_string())
                .spawn(move || {
                    let guard = FileDialogCompletionGuard::new(
                        FileDialogOutcome::SaveFile {
                            request_id: req_id_thread.clone(),
                            tab_id,
                            xlsx_bytes: None,
                            snapshot_seq,
                            chosen_path: None,
                        },
                        move |outcome| {
                            let _ = cb_proxy.send_event(DesktopUserEvent::FileDialogCompleted(
                                outcome,
                            ));
                        },
                    );
                    let chosen_path = pick_save_file(owner_hwnd, &suggested_name, false, &locale);
                    guard.complete(FileDialogOutcome::SaveFile {
                        request_id: req_id_thread,
                        tab_id,
                        xlsx_bytes,
                        snapshot_seq,
                        chosen_path,
                    });
                });
            if let Err(err) = spawn_res {
                lifecycle_rc.borrow_mut().end_file_dialog();
                let resp = IpcResponse::err(
                    request_id,
                    "DIALOG_SPAWN_FAILED",
                    format!("Không khởi chạy được hộp thoại lưu tệp: {err}"),
                    true,
                );
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
            }
        }

        HostSideEffect::FileSaveAsync {
            request_id,
            plan,
            snapshot_seq,
        } => {
            let tab_id = plan.tab_id.0;
            let rt = router_rc.borrow().tokio_handle();
            let cb_proxy = proxy.clone();
            rt.spawn_blocking(move || {
                let result = execute_disk_save(plan);
                let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(Box::new(
                    AsyncHostOpOutcome::FileSave {
                        request_id,
                        tab_id,
                        snapshot_seq,
                        from_save_dialog: false,
                        result,
                    },
                )));
            });
        }

        HostSideEffect::LanStatusAsync { request_id } => {
            let lan = router_rc.borrow().lan.clone();
            let rt = router_rc.borrow().tokio_handle();
            let cb_proxy = proxy.clone();
            rt.spawn(async move {
                let status = Box::new(lan.status().await);
                let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(Box::new(
                    AsyncHostOpOutcome::LanStatus { request_id, status },
                )));
            });
        }

        HostSideEffect::LanStartAsync {
            request_id,
            tab_id,
            opts,
            session_wal_dir,
        } => {
            let mut lan = router_rc.borrow().lan.clone();
            let rt = router_rc.borrow().tokio_handle();
            let cb_proxy = proxy.clone();
            rt.spawn(async move {
                match lan.start_for_tab_replacing(Some(tab_id), opts).await {
                    Ok((status, prev_stopped)) => {
                        let (prev_reload, prev_wal_dir) = if let Some(prev) = prev_stopped {
                            let reload = match prev.prev_target {
                                Some((Some(prev_tid), saved_path)) => {
                                    tokio::task::spawn_blocking(move || {
                                        prepare_lan_reload_from_disk(&saved_path)
                                            .ok()
                                            .map(|r| (prev_tid, Box::new(r)))
                                    })
                                    .await
                                    .ok()
                                    .flatten()
                                }
                                _ => None,
                            };
                            (reload, prev.prev_wal_dir)
                        } else {
                            (None, None)
                        };
                        let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(
                            Box::new(AsyncHostOpOutcome::LanStart {
                                request_id,
                                session_wal_dir,
                                prev_reload,
                                prev_wal_dir,
                                result: Ok(Box::new(status)),
                            }),
                        ));
                    }
                    Err(err) => {
                        let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(
                            Box::new(AsyncHostOpOutcome::LanStart {
                                request_id,
                                session_wal_dir,
                                prev_reload: None,
                                prev_wal_dir: None,
                                result: Err(err),
                            }),
                        ));
                    }
                }
            });
        }

        HostSideEffect::LanStopAsync { request_id } => {
            let mut lan = router_rc.borrow().lan.clone();
            let rt = router_rc.borrow().tokio_handle();
            let cb_proxy = proxy.clone();
            rt.spawn(async move {
                match lan.stop_with_target().await {
                    Ok(stopped) => {
                        let saved_rooms = stopped.reports.len();
                        let prev_reload = match stopped.prev_target {
                            Some((Some(prev_tid), saved_path)) => {
                                tokio::task::spawn_blocking(move || {
                                    prepare_lan_reload_from_disk(&saved_path)
                                        .ok()
                                        .map(|r| (prev_tid, Box::new(r)))
                                })
                                .await
                                .ok()
                                .flatten()
                            }
                            _ => None,
                        };
                        let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(
                            Box::new(AsyncHostOpOutcome::LanStop {
                                request_id,
                                prev_reload,
                                prev_wal_dir: stopped.prev_wal_dir,
                                result: Ok(saved_rooms),
                            }),
                        ));
                    }
                    Err(err) => {
                        let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(
                            Box::new(AsyncHostOpOutcome::LanStop {
                                request_id,
                                prev_reload: None,
                                prev_wal_dir: None,
                                result: Err(err),
                            }),
                        ));
                    }
                }
            });
        }

        HostSideEffect::TabCloseWithLanStopAsync {
            request_id,
            tab_id,
            discard_recovery,
            client_loaded_tabs,
            client_creates_blank,
        } => {
            let mut lan = router_rc.borrow().lan.clone();
            let rt = router_rc.borrow().tokio_handle();
            let cb_proxy = proxy.clone();
            rt.spawn(async move {
                let (prev_reload, prev_wal_dir) = match lan.stop_with_target().await {
                    Ok(stopped) => {
                        let reload = match stopped.prev_target {
                            Some((Some(prev_tid), saved_path)) => {
                                tokio::task::spawn_blocking(move || {
                                    prepare_lan_reload_from_disk(&saved_path)
                                        .ok()
                                        .map(|r| (prev_tid, Box::new(r)))
                                })
                                .await
                                .ok()
                                .flatten()
                            }
                            _ => None,
                        };
                        (reload, stopped.prev_wal_dir)
                    }
                    Err(_) => (None, None),
                };
                let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(Box::new(
                    AsyncHostOpOutcome::TabCloseWithLanStop {
                        request_id,
                        tab_id,
                        discard_recovery,
                        client_loaded_tabs,
                        client_creates_blank,
                        prev_reload,
                        prev_wal_dir,
                    },
                )));
            });
        }

        HostSideEffect::LanRecoveryRestoreAsync { request_id, plan } => {
            let rt = router_rc.borrow().tokio_handle();
            let cb_proxy = proxy.clone();
            rt.spawn(async move {
                let result = execute_lan_session_restore(plan).await.map(Box::new);
                let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(Box::new(
                    AsyncHostOpOutcome::LanRecoveryRestore { request_id, result },
                )));
            });
        }

        HostSideEffect::RecoveryRestoreAsync { request_id, plan } => {
            let start_ev = json!({
                "type": "event",
                "event": "desktop-load-start",
                "payload": {
                    "fileName": "",
                }
            });
            let _ = post_json_to_webview(webview, &start_ev.to_string());
            let (rt, drain_handle) = {
                let r = router_rc.borrow();
                (r.tokio_handle(), r.recovery_drain_handle())
            };
            let cb_proxy = proxy.clone();
            rt.spawn_blocking(move || {
                drain_handle.drain();
                let result = execute_recovery_restore(plan).map(Box::new);
                let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(Box::new(
                    AsyncHostOpOutcome::RecoveryRestore { request_id, result },
                )));
            });
        }

        HostSideEffect::PrintGenerateHtmlAsync {
            request_id,
            title,
            workbook,
            setup,
            theme,
        } => {
            let rt = router_rc.borrow().tokio_handle();
            let cb_proxy = proxy.clone();
            rt.spawn_blocking(move || {
                let result = generate_vector_print_document(&workbook, &title, &setup, theme);
                let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(Box::new(
                    AsyncHostOpOutcome::PrintGenerateHtml { request_id, result },
                )));
            });
        }

        HostSideEffect::ExportPdf {
            request_id,
            suggested_name,
            setup,
            target_path,
            locale,
            ..
        } => {
            if let Some(pdf_path) = target_path {
                if let Err((code, msg)) = check_explicit_pdf_export_allowed(
                    &lifecycle_rc.borrow(),
                    *close_state_rc.borrow(),
                ) {
                    let resp = IpcResponse::err(request_id, code, msg, true);
                    if let Ok(s) = serde_json::to_string(&resp) {
                        let _ = post_json_to_webview(webview, &s);
                    }
                    return;
                }
                if start_pdf_export_to_path(webview, proxy, request_id, pdf_path, &setup) {
                    lifecycle_rc.borrow_mut().begin_pdf_export();
                }
                return;
            }
            if lifecycle_rc.borrow().is_pdf_export_in_flight() {
                let resp = IpcResponse::err(
                    request_id,
                    "EXPORT_BUSY",
                    "Một tiến trình xuất PDF khác đang chạy. Đợi hoàn tất trước khi xuất lại.",
                    true,
                );
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            }
            if let Err((code, msg)) = try_begin_file_dialog_guarded(
                &mut lifecycle_rc.borrow_mut(),
                *close_state_rc.borrow(),
            ) {
                let resp = IpcResponse::err(request_id, code, msg, true);
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            }
            let cb_proxy = proxy.clone();
            let req_id_thread = request_id.clone();
            let fallback_setup = setup.clone();
            let spawn_res = std::thread::Builder::new()
                .name("rs-file-dialog".to_string())
                .spawn(move || {
                    let guard = FileDialogCompletionGuard::new(
                        FileDialogOutcome::ExportPdf {
                            request_id: req_id_thread.clone(),
                            setup: Box::new(fallback_setup),
                            chosen_path: None,
                        },
                        move |outcome| {
                            let _ = cb_proxy.send_event(DesktopUserEvent::FileDialogCompleted(
                                outcome,
                            ));
                        },
                    );
                    let chosen_path = pick_save_file(owner_hwnd, &suggested_name, true, &locale);
                    guard.complete(FileDialogOutcome::ExportPdf {
                        request_id: req_id_thread,
                        setup: Box::new(setup),
                        chosen_path,
                    });
                });
            if let Err(err) = spawn_res {
                lifecycle_rc.borrow_mut().end_file_dialog();
                let resp = IpcResponse::err(
                    request_id,
                    "DIALOG_SPAWN_FAILED",
                    format!("Không khởi chạy được hộp thoại xuất PDF: {err}"),
                    true,
                );
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
            }
        }

        HostSideEffect::ShowSystemPrintDialog { request_id } => {
            let resp = match show_system_print_dialog(webview) {
                Ok(()) => IpcResponse::ok(request_id, json!({ "opened": true })),
                Err(e) => IpcResponse::err(request_id, "PRINT_UI_FAILED", e.to_string(), true),
            };
            if let Ok(s) = serde_json::to_string(&resp) {
                let _ = post_json_to_webview(webview, &s);
            }
        }

        HostSideEffect::SetWindowTheme { theme } => {
            let (bg, tao_theme) = match theme {
                ActiveUiTheme::Light => ((248, 249, 250, 255), TaoTheme::Light), // #F8F9FA
                ActiveUiTheme::Dark => ((24, 26, 29, 255), TaoTheme::Dark),      // #181A1D
            };
            window.set_theme(Some(tao_theme));
            let _ = webview.set_background_color(bg);
            #[cfg(windows)]
            {
                use wry::{Theme, WebViewExtWindows};
                let wv_theme = match theme {
                    ActiveUiTheme::Light => Theme::Light,
                    ActiveUiTheme::Dark => Theme::Dark,
                };
                let _ = webview.set_theme(wv_theme);
            }
        }

        HostSideEffect::CloseHandshakeInProgress => {
            apply_close_handshake_in_progress(
                &lifecycle_rc.borrow(),
                &mut close_state_rc.borrow_mut(),
            );
        }

        HostSideEffect::CancelCloseRequest => {
            *close_state_rc.borrow_mut() = None;
        }

        HostSideEffect::ExitApplication => {
            if !evaluate_exit_application(
                &lifecycle_rc.borrow(),
                &mut close_state_rc.borrow_mut(),
            ) {
                if let Some(h) = owner_hwnd {
                    focus_window_or_active_popup(h);
                }
                return;
            }
            shared_buffers_rc.borrow_mut().close_all();
            *shared_buffer_next_reap_rc.borrow_mut() = None;
            router_rc.borrow_mut().shutdown();
            *should_exit_rc.borrow_mut() = true;
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn handle_completed_file_dialog(
    _window: &Window,
    webview: &WebView,
    proxy: &EventLoopProxy<DesktopUserEvent>,
    router_rc: &Rc<RefCell<IpcRouter>>,
    _shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    _shared_buffer_next_reap_rc: &Rc<RefCell<Option<Instant>>>,
    lifecycle_rc: &Rc<RefCell<DialogLifecycleGuard>>,
    async_open_tracker_rc: &Rc<RefCell<AsyncOpenTracker>>,
    dialog_outcome: FileDialogOutcome,
) {
    match dialog_outcome {
        FileDialogOutcome::OpenFiles { request_id, paths } => {
            if paths.is_empty() {
                let resp = IpcResponse::ok(
                    request_id,
                    json!({ "cancelled": true, "openedCount": 0 }),
                );
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            }
            spawn_async_open_files(
                webview,
                proxy,
                router_rc,
                async_open_tracker_rc,
                paths,
                Some(request_id),
                false,
                false,
            );
        }

        FileDialogOutcome::SaveFile {
            request_id,
            tab_id,
            xlsx_bytes,
            snapshot_seq,
            chosen_path,
        } => {
            let Some(dest_path) = chosen_path else {
                let resp = IpcResponse::ok(request_id, json!({ "cancelled": true, "saved": false }));
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            };
            router_rc.borrow_mut().drain_pending_recovery_writes();
            let plan_res = router_rc.borrow().docs.prepare_save_tab_as_with_seq(
                TabId(tab_id),
                &dest_path,
                xlsx_bytes.as_deref(),
                snapshot_seq,
            );
            match plan_res {
                Ok(plan) => {
                    let rt = router_rc.borrow().tokio_handle();
                    let cb_proxy = proxy.clone();
                    rt.spawn_blocking(move || {
                        let result = execute_disk_save(plan);
                        let _ = cb_proxy.send_event(DesktopUserEvent::AsyncHostOpCompleted(
                            Box::new(AsyncHostOpOutcome::FileSave {
                                request_id,
                                tab_id,
                                snapshot_seq,
                                from_save_dialog: true,
                                result,
                            }),
                        ));
                    });
                }
                Err(err) => {
                    let (code, details) = document_error_code_and_details(&err);
                    let resp =
                        IpcResponse::err_with_details(request_id, code, err.to_string(), true, details);
                    if let Ok(s) = serde_json::to_string(&resp) {
                        let _ = post_json_to_webview(webview, &s);
                    }
                }
            }
        }

        FileDialogOutcome::ExportPdf {
            request_id,
            setup,
            chosen_path,
        } => {
            let Some(pdf_path) = chosen_path else {
                let resp =
                    IpcResponse::ok(request_id, json!({ "cancelled": true, "exported": false }));
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            };
            if start_pdf_export_to_path(webview, proxy, request_id, pdf_path, &setup) {
                lifecycle_rc.borrow_mut().begin_pdf_export();
            }
        }
    }
}

#[allow(clippy::too_many_arguments)]
fn handle_async_host_op_completed(
    window: &Window,
    webview: &WebView,
    owner_hwnd: Option<isize>,
    proxy: &EventLoopProxy<DesktopUserEvent>,
    router_rc: &Rc<RefCell<IpcRouter>>,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    shared_buffer_next_reap_rc: &Rc<RefCell<Option<Instant>>>,
    lifecycle_rc: &Rc<RefCell<DialogLifecycleGuard>>,
    async_open_tracker_rc: &Rc<RefCell<AsyncOpenTracker>>,
    close_state_rc: &Rc<RefCell<Option<Option<Instant>>>>,
    should_exit_rc: &Rc<RefCell<bool>>,
    op_outcome: AsyncHostOpOutcome,
) {
    match op_outcome {
        AsyncHostOpOutcome::LanStatus { request_id, status } => {
            let resp = IpcResponse::ok(request_id, json!(status));
            if let Ok(s) = serde_json::to_string(&resp) {
                let _ = post_json_to_webview(webview, &s);
            }
        }
        AsyncHostOpOutcome::LanStart {
            request_id,
            session_wal_dir,
            prev_reload,
            prev_wal_dir,
            result,
        } => {
            if let Some((prev_tid, prepared)) = prev_reload {
                let _ = router_rc
                    .borrow_mut()
                    .docs
                    .commit_lan_reload_into_tab(TabId(prev_tid), *prepared);
            }
            if prev_wal_dir.is_some() {
                router_rc
                    .borrow()
                    .remove_lan_session_wal_dir_if_scoped(prev_wal_dir);
            }
            let resp = match result {
                Ok(status) => IpcResponse::ok(request_id, json!(*status)),
                Err(err) => {
                    router_rc
                        .borrow()
                        .remove_lan_session_wal_dir_if_scoped(Some(session_wal_dir));
                    IpcResponse::err(request_id, "LAN_START_FAILED", err.to_string(), true)
                }
            };
            if let Ok(s) = serde_json::to_string(&resp) {
                let _ = post_json_to_webview(webview, &s);
            }
        }
        AsyncHostOpOutcome::LanStop {
            request_id,
            prev_reload,
            prev_wal_dir,
            result,
        } => {
            let outcome = match result {
                Ok(saved_rooms) => {
                    let reloaded = prev_reload.and_then(|(prev_tid, prepared)| {
                        router_rc
                            .borrow_mut()
                            .docs
                            .commit_lan_reload_into_tab(TabId(prev_tid), *prepared)
                            .ok()
                    });
                    router_rc
                        .borrow()
                        .remove_lan_session_wal_dir_if_scoped(prev_wal_dir);
                    router_rc
                        .borrow()
                        .build_lan_stop_outcome_for_host(request_id, saved_rooms, reloaded)
                }
                Err(err) => IpcDispatchOutcome::respond(IpcResponse::err(
                    request_id,
                    "LAN_STOP_FAILED",
                    err.to_string(),
                    true,
                )),
            };
            apply_dispatch_outcome(
                window,
                webview,
                owner_hwnd,
                proxy,
                router_rc,
                shared_buffers_rc,
                shared_buffer_next_reap_rc,
                lifecycle_rc,
                async_open_tracker_rc,
                close_state_rc,
                should_exit_rc,
                outcome,
            );
        }
        AsyncHostOpOutcome::TabCloseWithLanStop {
            request_id,
            tab_id,
            discard_recovery,
            client_loaded_tabs,
            client_creates_blank,
            prev_reload,
            prev_wal_dir,
        } => {
            if let Some((prev_tid, prepared)) = prev_reload {
                let _ = router_rc
                    .borrow_mut()
                    .docs
                    .commit_lan_reload_into_tab(TabId(prev_tid), *prepared);
            }
            if prev_wal_dir.is_some() {
                router_rc
                    .borrow()
                    .remove_lan_session_wal_dir_if_scoped(prev_wal_dir);
            }
            let outcome = router_rc
                .borrow_mut()
                .finish_tab_close_for_host_with_client(
                    request_id,
                    TabId(tab_id),
                    discard_recovery,
                    &client_loaded_tabs,
                    client_creates_blank,
                );
            if outcome.immediate_response.as_ref().is_some_and(|r| r.ok) {
                async_open_tracker_rc
                    .borrow_mut()
                    .notify_manual_tab_focus_change();
            }
            apply_dispatch_outcome(
                window,
                webview,
                owner_hwnd,
                proxy,
                router_rc,
                shared_buffers_rc,
                shared_buffer_next_reap_rc,
                lifecycle_rc,
                async_open_tracker_rc,
                close_state_rc,
                should_exit_rc,
                outcome,
            );
        }
        AsyncHostOpOutcome::LanRecoveryRestore { request_id, result } => {
            let outcome = match result {
                Ok(completed) => match router_rc
                    .borrow_mut()
                    .docs
                    .commit_lan_session_restore(*completed)
                {
                    Ok(opened) => {
                        async_open_tracker_rc
                            .borrow_mut()
                            .notify_manual_tab_focus_change();
                        router_rc
                            .borrow()
                            .build_opened_tab_outcome_for_host(request_id, opened)
                    }
                    Err(err) => router_rc.borrow().map_doc_error_for_host(request_id, err),
                },
                Err(err) => router_rc.borrow().map_doc_error_for_host(request_id, err),
            };
            apply_dispatch_outcome(
                window,
                webview,
                owner_hwnd,
                proxy,
                router_rc,
                shared_buffers_rc,
                shared_buffer_next_reap_rc,
                lifecycle_rc,
                async_open_tracker_rc,
                close_state_rc,
                should_exit_rc,
                outcome,
            );
        }
        AsyncHostOpOutcome::RecoveryRestore { request_id, result } => {
            let outcome = match result {
                Ok(completed) => {
                    async_open_tracker_rc
                        .borrow_mut()
                        .notify_manual_tab_focus_change();
                    let built = router_rc
                        .borrow_mut()
                        .commit_completed_recovery_restore_for_host(request_id, *completed);
                    if built.side_effect.is_none() {
                        emit_desktop_load_end(webview);
                    }
                    built
                }
                Err(err) => {
                    emit_desktop_load_end(webview);
                    router_rc.borrow().map_doc_error_for_host(request_id, err)
                }
            };
            apply_dispatch_outcome(
                window,
                webview,
                owner_hwnd,
                proxy,
                router_rc,
                shared_buffers_rc,
                shared_buffer_next_reap_rc,
                lifecycle_rc,
                async_open_tracker_rc,
                close_state_rc,
                should_exit_rc,
                outcome,
            );
        }
        AsyncHostOpOutcome::FileSave {
            request_id,
            tab_id,
            snapshot_seq,
            from_save_dialog,
            result,
        } => {
            router_rc.borrow_mut().drain_pending_recovery_writes();
            let resp = match result.and_then(|c| router_rc.borrow_mut().docs.commit_completed_disk_save(c)) {
                Ok(info) => {
                    {
                        let mut r = router_rc.borrow_mut();
                        r.clear_recovery_write_error(TabId(tab_id));
                        if info.dirty {
                            r.bump_client_snapshot_seq(TabId(tab_id), snapshot_seq);
                        } else {
                            r.record_tab_snapshot_commit(TabId(tab_id), snapshot_seq);
                        }
                    }
                    window.set_title(&format!("{} — RSpreadsheet", info.title));
                    let (tabs, recent_files) = {
                        let r = router_rc.borrow();
                        (r.docs.list_tabs(), r.docs.list_recent_files().to_vec())
                    };
                    let body = if from_save_dialog {
                        json!({
                            "cancelled": false,
                            "saved": true,
                            "tab": info,
                            "tabs": tabs,
                            "recentFiles": recent_files,
                        })
                    } else {
                        json!({
                            "saved": true,
                            "tab": info,
                            "tabs": tabs,
                            "recentFiles": recent_files,
                        })
                    };
                    IpcResponse::ok(request_id, body)
                }
                Err(err) => {
                    let (code, details) = document_error_code_and_details(&err);
                    IpcResponse::err_with_details(
                        request_id,
                        code,
                        err.to_string(),
                        from_save_dialog,
                        details,
                    )
                }
            };
            if let Ok(s) = serde_json::to_string(&resp) {
                let _ = post_json_to_webview(webview, &s);
            }
        }
        AsyncHostOpOutcome::PrintGenerateHtml { request_id, result } => {
            let resp = match result {
                Ok(doc) => IpcResponse::ok(request_id, json!(doc)),
                Err(err) => IpcResponse::err(
                    request_id,
                    "PRINT_GENERATE_FAILED",
                    err.to_string(),
                    false,
                ),
            };
            if let Ok(s) = serde_json::to_string(&resp) {
                let _ = post_json_to_webview(webview, &s);
            }
        }
    }
}

fn start_pdf_export_to_path(
    webview: &WebView,
    proxy: &EventLoopProxy<DesktopUserEvent>,
    request_id: String,
    pdf_path: PathBuf,
    setup: &DesktopPrintSetup,
) -> bool {
    #[cfg(windows)]
    {
        let cb_proxy = proxy.clone();
        let req_copy = request_id.clone();
        let path_copy = pdf_path.clone();
        let call_res = crate::win_webview2::export_webview_to_pdf(
            webview,
            &pdf_path,
            setup,
            move |res| {
                let _ = cb_proxy.send_event(DesktopUserEvent::PdfExportCompleted {
                    request_id: req_copy,
                    output_path: path_copy,
                    result: res,
                });
            },
        );
        if let Err(err) = call_res {
            let resp = IpcResponse::err(request_id, "PDF_EXPORT_FAILED", err.to_string(), true);
            if let Ok(s) = serde_json::to_string(&resp) {
                let _ = post_json_to_webview(webview, &s);
            }
            false
        } else {
            true
        }
    }
    #[cfg(not(windows))]
    {
        let _ = (proxy, setup);
        let resp = IpcResponse::err(
            request_id,
            "UNSUPPORTED_PLATFORM",
            format!(
                "Xuất trực tiếp tệp PDF {:?} chỉ khả dụng qua WebView2 trên Windows; sử dụng hộp thoại In hệ thống để lưu PDF.",
                pdf_path
            ),
            false,
        );
        if let Ok(s) = serde_json::to_string(&resp) {
            let _ = post_json_to_webview(webview, &s);
        }
        false
    }
}

#[allow(clippy::too_many_arguments)]
fn spawn_async_open_files(
    webview: &WebView,
    proxy: &EventLoopProxy<DesktopUserEvent>,
    router_rc: &Rc<RefCell<IpcRouter>>,
    async_open_tracker_rc: &Rc<RefCell<AsyncOpenTracker>>,
    paths: Vec<PathBuf>,
    request_id: Option<String>,
    is_open_path_rpc: bool,
    replace_clean_initial_blank: bool,
) {
    let mut open_tab = None;
    let mut unread = Vec::with_capacity(paths.len());
    for path in paths {
        if let Some(tab_id) = router_rc.borrow_mut().docs.reopen_file_tab(&path) {
            open_tab = Some(tab_id);
        } else if !async_open_tracker_rc.borrow_mut().join_in_flight(&path) {
            unread.push(path);
        }
    }
    let paths = unread;
    if paths.is_empty() {
        focus_already_open_file(webview, router_rc, open_tab, request_id);
        return;
    }

    let open_gen = async_open_tracker_rc.borrow_mut().begin_async_open();
    async_open_tracker_rc
        .borrow_mut()
        .track_paths(open_gen, &paths);
    let first_name = paths
        .first()
        .and_then(|p| p.file_name())
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_default();
    let start_ev = json!({
        "type": "event",
        "event": "desktop-load-start",
        "payload": {
            "fileName": first_name,
        }
    });
    let _ = post_json_to_webview(webview, &start_ev.to_string());

    let rt = router_rc.borrow().tokio_handle();
    let use_hydrated = router_rc.borrow().use_shared_buffer_transport;
    let cb_proxy = proxy.clone();
    rt.spawn_blocking(move || {
        let mut results = Vec::with_capacity(paths.len());
        for path in paths {
            let res = if use_hydrated {
                prepare_file_for_open_hydrated(&path)
            } else {
                prepare_file_for_open(&path)
            };
            results.push((path, res));
        }
        let _ = cb_proxy.send_event(DesktopUserEvent::ExternalFilesPrepared {
            open_gen,
            request_id,
            is_open_path_rpc,
            replace_clean_initial_blank,
            results,
        });
    });
}

/// Answers an open request that has nothing left to read: every file already has a tab, or is being
/// read for an earlier request. The page switches to the tab itself, so a live tab keeps its unsaved
/// edits and Undo history.
fn focus_already_open_file(
    webview: &WebView,
    router_rc: &Rc<RefCell<IpcRouter>>,
    open_tab: Option<TabId>,
    request_id: Option<String>,
) {
    // The response goes first: the page ignores tab switches while its open dialog is pending.
    if let Some(rid) = request_id {
        let (tabs, active_id) = {
            let r = router_rc.borrow();
            (r.docs.list_tabs(), r.docs.active_tab_id().map(|t| t.0))
        };
        let resp = IpcResponse::ok(
            rid,
            json!({
                "cancelled": false,
                "openedCount": 0,
                "tabs": tabs,
                "activeTabId": active_id,
                "delivery": "already-open",
            }),
        );
        if let Ok(s) = serde_json::to_string(&resp) {
            let _ = post_json_to_webview(webview, &s);
        }
    }
    if let Some(tab_id) = open_tab {
        let focus_ev = json!({
            "type": "event",
            "event": "desktop-focus-tab",
            "payload": {
                "tabId": tab_id.0,
                "recentFiles": router_rc.borrow().docs.list_recent_files(),
            }
        });
        let _ = post_json_to_webview(webview, &focus_ev.to_string());
    }
}

fn emit_desktop_load_end(webview: &WebView) {
    let end_ev = json!({
        "type": "event",
        "event": "desktop-load-end",
        "payload": {}
    });
    let _ = post_json_to_webview(webview, &end_ev.to_string());
}

fn emit_desktop_tabs_changed(webview: &WebView, router_rc: &Rc<RefCell<IpcRouter>>) {
    let (tabs, active_id, recent_files) = {
        let r = router_rc.borrow();
        (
            r.docs.list_tabs(),
            r.docs.active_tab_id().map(|t| t.0),
            r.docs.list_recent_files().to_vec(),
        )
    };
    let sync_ev = json!({
        "type": "event",
        "event": "desktop-tabs-changed",
        "payload": {
            "tabs": tabs,
            "activeTabId": active_id,
            "recentFiles": recent_files,
        }
    });
    let _ = post_json_to_webview(webview, &sync_ev.to_string());
}

#[allow(clippy::too_many_arguments)]
fn handle_prepared_external_files(
    window: &Window,
    webview: &WebView,
    owner_hwnd: Option<isize>,
    proxy: &EventLoopProxy<DesktopUserEvent>,
    router_rc: &Rc<RefCell<IpcRouter>>,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    shared_buffer_next_reap_rc: &Rc<RefCell<Option<Instant>>>,
    lifecycle_rc: &Rc<RefCell<DialogLifecycleGuard>>,
    async_open_tracker_rc: &Rc<RefCell<AsyncOpenTracker>>,
    close_state_rc: &Rc<RefCell<Option<Option<Instant>>>>,
    should_exit_rc: &Rc<RefCell<bool>>,
    open_gen: u64,
    request_id: Option<String>,
    is_open_path_rpc: bool,
    replace_clean_initial_blank: bool,
    results: Vec<(PathBuf, Result<PreparedFileOpen, DocumentError>)>,
) {
    let activate = async_open_tracker_rc.borrow().should_activate(open_gen);
    async_open_tracker_rc
        .borrow_mut()
        .finish_async_open(open_gen);

    if is_open_path_rpc {
        let Some(rid) = request_id else {
            emit_desktop_load_end(webview);
            return;
        };
        let outcome = match results.into_iter().next() {
            Some((_, Ok(prepared))) if activate => {
                let opened = router_rc
                    .borrow_mut()
                    .docs
                    .commit_prepared_file_with_activation(
                        prepared,
                        replace_clean_initial_blank,
                        true,
                    );
                let built = router_rc
                    .borrow()
                    .build_opened_tab_outcome_for_host(rid, opened);
                // When SharedBuffer transport is off (`delivery: "inline-base64"`), no
                // SharedBuffer / `desktop-tab-bytes` event is posted, so release the
                // `desktop-load-start` depth explicitly.
                if built.side_effect.is_none() {
                    emit_desktop_load_end(webview);
                }
                built
            }
            Some((_, Ok(prepared))) => {
                // Superseded by a newer file open or manual tab switch:
                // commit the tab in the background without stealing `active_tab_id` or overwriting
                // the active workbook bytes in the UI, and release `desktop-load-start` 1:1.
                let opened = router_rc
                    .borrow_mut()
                    .docs
                    .commit_prepared_file_with_activation(prepared, false, false);
                emit_desktop_tabs_changed(webview, router_rc);
                emit_desktop_load_end(webview);
                let (tabs, active_id) = {
                    let r = router_rc.borrow();
                    (r.docs.list_tabs(), r.docs.active_tab_id().map(|t| t.0))
                };
                IpcDispatchOutcome::respond(IpcResponse::ok(
                    rid,
                    json!({
                        "tab": opened.info,
                        "tabs": tabs,
                        "activeTabId": active_id,
                        "delivery": "background-tab",
                        "superseded": true,
                    }),
                ))
            }
            Some((_, Err(err))) => {
                emit_desktop_load_end(webview);
                router_rc.borrow().map_doc_error_for_host(rid, err)
            }
            None => {
                emit_desktop_load_end(webview);
                IpcDispatchOutcome::respond(IpcResponse::err(
                    rid,
                    "OPEN_FILE_FAILED",
                    "Không mở được tệp.",
                    false,
                ))
            }
        };
        apply_dispatch_outcome(
            window,
            webview,
            owner_hwnd,
            proxy,
            router_rc,
            shared_buffers_rc,
            shared_buffer_next_reap_rc,
            lifecycle_rc,
            async_open_tracker_rc,
            close_state_rc,
            should_exit_rc,
            outcome,
        );
        return;
    }

    let mut last_opened = None;
    let mut opened_count = 0usize;
    let mut replace_blank = replace_clean_initial_blank && activate;

    for (_path, res) in results {
        match res {
            Ok(prepared) => {
                let opened = router_rc
                    .borrow_mut()
                    .docs
                    .commit_prepared_file_with_activation(prepared, replace_blank, activate);
                replace_blank = false;
                opened_count += 1;
                last_opened = Some(opened);
            }
            Err(err) => {
                let (code, details) = document_error_code_and_details(&err);
                let ev = json!({
                    "type": "event",
                    "event": "desktop-error",
                    "payload": {
                        "code": code,
                        "message": err.to_string(),
                        "details": details,
                    }
                });
                let _ = post_json_to_webview(webview, &ev.to_string());
            }
        }
    }

    if activate {
        if let Some(opened) = last_opened.take() {
            deliver_opened_tab_to_ui(
                window,
                webview,
                router_rc,
                shared_buffers_rc,
                shared_buffer_next_reap_rc,
                opened,
                true,
            );
        } else {
            emit_desktop_load_end(webview);
        }
    } else {
        drop(last_opened);
        if opened_count > 0 {
            emit_desktop_tabs_changed(webview, router_rc);
        }
        emit_desktop_load_end(webview);
        trim_host_process_memory();
    }

    if let Some(rid) = request_id {
        let (tabs, active_id) = {
            let r = router_rc.borrow();
            (r.docs.list_tabs(), r.docs.active_tab_id().map(|t| t.0))
        };
        let resp = IpcResponse::ok(
            rid,
            json!({
                "cancelled": false,
                "openedCount": opened_count,
                "tabs": tabs,
                "activeTabId": active_id,
                "superseded": !activate,
            }),
        );
        if let Ok(s) = serde_json::to_string(&resp) {
            let _ = post_json_to_webview(webview, &s);
        }
    }
}

fn deliver_opened_tab_to_ui(
    window: &Window,
    webview: &WebView,
    router_rc: &Rc<RefCell<IpcRouter>>,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    shared_buffer_next_reap_rc: &Rc<RefCell<Option<Instant>>>,
    opened: crate::document_manager::OpenedTabPayload,
    from_async_open: bool,
) {
    let crate::document_manager::OpenedTabPayload {
        info,
        transfer_xlsx_bytes,
        journal_ops,
    } = opened;
    window.set_title(&format!("{} — RSpreadsheet", info.title));
    emit_desktop_tabs_changed(webview, router_rc);

    deliver_bytes_via_shared_buffer_or_fallback(
        webview,
        shared_buffers_rc,
        shared_buffer_next_reap_rc,
        info.tab_id,
        &info.title,
        &info.format_badge,
        &transfer_xlsx_bytes,
        &journal_ops,
        from_async_open,
    );
    drop(transfer_xlsx_bytes);
    drop(journal_ops);
}

#[allow(clippy::too_many_arguments)]
fn deliver_bytes_via_shared_buffer_or_fallback(
    webview: &WebView,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    shared_buffer_next_reap_rc: &Rc<RefCell<Option<Instant>>>,
    tab_id: u64,
    title: &str,
    format_badge: &str,
    bytes: &[u8],
    journal_ops: &[serde_json::Value],
    from_async_open: bool,
) {
    #[cfg(windows)]
    {
        if shared_buffers_rc
            .borrow_mut()
            .post_bytes_to_webview(
                webview,
                tab_id,
                title,
                format_badge,
                bytes,
                journal_ops,
                from_async_open,
            )
            .is_ok()
        {
            let mut next_reap = shared_buffer_next_reap_rc.borrow_mut();
            if next_reap.is_none() {
                *next_reap = Some(Instant::now() + SHARED_BUFFER_REAP_INTERVAL);
            }
            return;
        }
    }
    #[cfg(not(windows))]
    let _ = (shared_buffers_rc, shared_buffer_next_reap_rc);

    // Safe inline Base64 fallback if SharedBuffer is unavailable
    let mut payload = json!({
        "tabId": tab_id,
        "title": title,
        "formatBadge": format_badge,
        "xlsxBase64": crate::ipc_router::encode_base64(bytes),
        "fromAsyncOpen": from_async_open,
    });
    if !journal_ops.is_empty() {
        payload["journalOps"] = json!(journal_ops);
    }
    let fallback_ev = json!({
        "type": "event",
        "event": "desktop-tab-bytes",
        "payload": payload,
    });
    let _ = post_json_to_webview(webview, &fallback_ev.to_string());
}

fn extract_win32_hwnd(window: &Window) -> Option<isize> {
    let handle = window.window_handle().ok()?;
    match handle.as_raw() {
        RawWindowHandle::Win32(win32) => Some(win32.hwnd.get()),
        _ => None,
    }
}

/// Decodes a 32bpp uncompressed RGBA DIB entry from a multi-resolution `.ico` file, choosing
/// `preferred_size` when present (or the closest DIB entry otherwise). Zero external crate deps.
pub fn decode_ico_dib_rgba(ico_bytes: &[u8], preferred_size: u32) -> Option<(Vec<u8>, u32, u32)> {
    if ico_bytes.len() < 6 {
        return None;
    }
    let reserved = u16::from_le_bytes([ico_bytes[0], ico_bytes[1]]);
    let icon_type = u16::from_le_bytes([ico_bytes[2], ico_bytes[3]]);
    let count = u16::from_le_bytes([ico_bytes[4], ico_bytes[5]]) as usize;
    if reserved != 0 || icon_type != 1 || count == 0 || ico_bytes.len() < 6 + count * 16 {
        return None;
    }

    let mut best: Option<(u32, usize, usize, u32, u32)> = None;
    for i in 0..count {
        let dir = 6 + i * 16;
        let w = match ico_bytes[dir] {
            0 => 256u32,
            n => u32::from(n),
        };
        let h = match ico_bytes[dir + 1] {
            0 => 256u32,
            n => u32::from(n),
        };
        let payload_len = u32::from_le_bytes([
            ico_bytes[dir + 8],
            ico_bytes[dir + 9],
            ico_bytes[dir + 10],
            ico_bytes[dir + 11],
        ]) as usize;
        let payload_off = u32::from_le_bytes([
            ico_bytes[dir + 12],
            ico_bytes[dir + 13],
            ico_bytes[dir + 14],
            ico_bytes[dir + 15],
        ]) as usize;
        let Some(end) = payload_off.checked_add(payload_len) else {
            continue;
        };
        if end > ico_bytes.len() || payload_len < 40 {
            continue;
        }
        let chunk = &ico_bytes[payload_off..end];
        // Skip PNG-compressed entries (e.g. 256x256); select uncompressed 32bpp BITMAPINFOHEADER DIBs.
        if chunk.starts_with(b"\x89PNG") {
            continue;
        }
        let dib_hdr_size = u32::from_le_bytes([chunk[0], chunk[1], chunk[2], chunk[3]]) as usize;
        let dib_bpp = u16::from_le_bytes([chunk[14], chunk[15]]);
        let pixel_bytes = (w as usize).checked_mul(h as usize)?.checked_mul(4)?;
        if dib_hdr_size < 40 || dib_bpp != 32 || dib_hdr_size + pixel_bytes > chunk.len() {
            continue;
        }
        let dist = w.abs_diff(preferred_size);
        let replace = match best {
            None => true,
            Some((best_dist, _, _, best_w, _)) => dist < best_dist || (dist == best_dist && w > best_w),
        };
        if replace {
            best = Some((dist, payload_off + dib_hdr_size, pixel_bytes, w, h));
        }
    }

    let (_, px_start, px_len, w, h) = best?;
    let bgra = &ico_bytes[px_start..px_start + px_len];
    let mut rgba = vec![0u8; px_len];
    let row_bytes = (w as usize) * 4;
    // Windows DIB rows are stored bottom-up in BGRA order -> flip vertically into top-down RGBA.
    for y in 0..(h as usize) {
        let src_row = &bgra[(h as usize - 1 - y) * row_bytes..][..row_bytes];
        let dst_row = &mut rgba[y * row_bytes..][..row_bytes];
        for (src_px, dst_px) in src_row
            .as_chunks::<4>()
            .0
            .iter()
            .zip(dst_row.as_chunks_mut::<4>().0.iter_mut())
        {
            dst_px[0] = src_px[2]; // R
            dst_px[1] = src_px[1]; // G
            dst_px[2] = src_px[0]; // B
            dst_px[3] = src_px[3]; // A
        }
    }
    Some((rgba, w, h))
}

/// Loads the crisp small titlebar window icon directly from PE resource `1 ICON` (`assets/rspreadsheet.ico`)
/// at the system's DPI-scaled `SM_CXSMICON` size, falling back to decoding embedded `rspreadsheet.ico`.
fn build_runtime_window_icon() -> Option<Icon> {
    #[cfg(windows)]
    {
        use tao::dpi::PhysicalSize;
        use tao::platform::windows::IconExtWindows;
        use windows::Win32::UI::WindowsAndMessaging::{GetSystemMetrics, SM_CXSMICON, SM_CYSMICON};

        // SAFETY: `GetSystemMetrics` is a read-only Win32 query for the DPI-scaled small icon size.
        let (sm_w, sm_h) = unsafe {
            let w = GetSystemMetrics(SM_CXSMICON);
            let h = GetSystemMetrics(SM_CYSMICON);
            (u32::try_from(w).unwrap_or(16), u32::try_from(h).unwrap_or(16))
        };
        if let Ok(icon) = Icon::from_resource(1, Some(PhysicalSize::new(sm_w, sm_h))) {
            return Some(icon);
        }
    }
    let (rgba, w, h) = decode_ico_dib_rgba(EMBEDDED_APP_ICON_ICO, 32)?;
    Icon::from_rgba(rgba, w, h).ok()
}

/// Loads the crisp large taskbar & Alt+Tab icon directly from PE resource `1 ICON` (`assets/rspreadsheet.ico`)
/// at the system's DPI-scaled `SM_CXICON` size, falling back to decoding embedded `rspreadsheet.ico`.
#[cfg(windows)]
fn build_runtime_taskbar_icon() -> Option<Icon> {
    use tao::dpi::PhysicalSize;
    use tao::platform::windows::IconExtWindows;
    use windows::Win32::UI::WindowsAndMessaging::{GetSystemMetrics, SM_CXICON, SM_CYICON};

    // SAFETY: `GetSystemMetrics` queries the DPI-scaled large taskbar/Alt+Tab icon size.
    let (big_w, big_h) = unsafe {
        let w = GetSystemMetrics(SM_CXICON);
        let h = GetSystemMetrics(SM_CYICON);
        (u32::try_from(w).unwrap_or(32), u32::try_from(h).unwrap_or(32))
    };
    if let Ok(icon) = Icon::from_resource(1, Some(PhysicalSize::new(big_w, big_h))) {
        return Some(icon);
    }
    let (rgba, w, h) = decode_ico_dib_rgba(EMBEDDED_APP_ICON_ICO, 48)?;
    Icon::from_rgba(rgba, w, h).ok()
}

#[cfg(all(test, debug_assertions))]
mod tests {
    use super::{WRY_DEFAULT_WEBVIEW2_ARGS, parse_debug_cdp_browser_args};

    #[test]
    fn parse_debug_cdp_browser_args_accepts_valid_ports_and_preserves_wry_defaults() {
        assert_eq!(
            parse_debug_cdp_browser_args("--remote-debugging-port=9222").as_deref(),
            Some(
                format!("{WRY_DEFAULT_WEBVIEW2_ARGS} --remote-debugging-port=9222").as_str()
            )
        );
        assert_eq!(
            parse_debug_cdp_browser_args("  \t--remote-debugging-port=1\r\n").as_deref(),
            Some(format!("{WRY_DEFAULT_WEBVIEW2_ARGS} --remote-debugging-port=1").as_str())
        );
        assert_eq!(
            parse_debug_cdp_browser_args(" --remote-debugging-port=65535 ").as_deref(),
            Some(
                format!("{WRY_DEFAULT_WEBVIEW2_ARGS} --remote-debugging-port=65535").as_str()
            )
        );
    }

    #[test]
    fn parse_debug_cdp_browser_args_rejects_invalid_ports() {
        for invalid in [
            "--remote-debugging-port=0",
            "--remote-debugging-port=0000",
            "--remote-debugging-port=09222",
            "--remote-debugging-port=65536",
            "--remote-debugging-port=99999",
            "--remote-debugging-port=abc",
            "--remote-debugging-port=-1",
            "--remote-debugging-port=+9222",
            "--remote-debugging-port=",
        ] {
            assert_eq!(
                parse_debug_cdp_browser_args(invalid),
                None,
                "expected invalid port input {invalid:?} to be rejected"
            );
        }
    }

    #[test]
    fn parse_debug_cdp_browser_args_rejects_injected_flags_and_empty_input() {
        for rejected in [
            "",
            "   \t\n",
            "--remote-debugging-port=9222 --no-sandbox",
            "--no-sandbox --remote-debugging-port=9222",
            "--remote-debugging-port=9222\n--disable-web-security",
            "--remote-debugging-port=9222;calc",
            "--REMOTE-DEBUGGING-PORT=9222",
            "--remote-debugging-pipe",
        ] {
            assert_eq!(
                parse_debug_cdp_browser_args(rejected),
                None,
                "expected input {rejected:?} to be rejected"
            );
        }
    }
}
