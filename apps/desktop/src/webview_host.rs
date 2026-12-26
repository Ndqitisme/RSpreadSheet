//! Single-Window / Single-`CoreWebView2Environment` Desktop Shell (`tao 0.38` + `wry 0.58`),
//! Custom Protocol Asset Server (`rspreadsheet://localhost/` — `0 file://`), Multi-File Explorer
//! Drag-and-Drop, and Single-Instance Named Pipe wakeup integration.

use std::cell::RefCell;
use std::env;
use std::fs;
use std::path::{Component, Path, PathBuf};
use std::rc::Rc;
use std::time::{Duration, Instant};

use http::{Response, StatusCode, header};
use serde_json::json;
use tao::dpi::{LogicalSize, Size};
use tao::event::{Event, StartCause, WindowEvent};
use tao::event_loop::{ControlFlow, EventLoopBuilder, EventLoopProxy};
use tao::window::{Icon, Window, WindowBuilder};
use wry::raw_window_handle::{HasWindowHandle, RawWindowHandle};
use wry::{DragDropEvent, NewWindowResponse, WebContext, WebView, WebViewBuilder};

use crate::document_manager::resolve_default_app_data_dir;
use crate::ipc_router::{HostSideEffect, IpcDispatchOutcome, IpcResponse, IpcRouter};
use crate::print_bridge::ActiveUiTheme;
use crate::single_instance::{
    SingleInstanceOutcome, SingleInstancePayload, default_pipe_name, try_acquire_or_forward,
};
use crate::win_webview2::{
    DEFAULT_SHARED_BUFFER_TTL, SHARED_BUFFER_REAP_INTERVAL, SharedBufferRegistry,
    open_address, pick_open_spreadsheet_files, pick_save_file, post_json_to_webview, restore_and_focus_window,
    show_system_print_dialog,
};

/// Maximum wait time for the WebView UI to acknowledge `WindowEvent::CloseRequested` before
/// fallback native recovery flush & exit kicks in (preventing stuck windows if WebView crashes).
const CLOSE_HANDSHAKE_WATCHDOG: Duration = Duration::from_secs(4);

/// Custom URI scheme serving all Desktop UI & `@rspreadsheet/*` ES/WASM modules (`0 file://`).
pub const CUSTOM_PROTOCOL_NAME: &str = "rspreadsheet";

/// Entry URL loaded into the single `WebView` (`wry` maps this to `http://rspreadsheet.localhost/index.html` on Windows).
pub const CUSTOM_PROTOCOL_ENTRY_URL: &str = "rspreadsheet://localhost/index.html";

/// Optional WebView2 VirtualHost domain mapped when running from a self-contained packaged `ui/` folder.
pub const VIRTUAL_HOST_DOMAIN: &str = "app.rspreadsheet.local";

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
    /// runtime relative workspace paths, or (in debug builds only, `TD4`) `CARGO_MANIFEST_DIR`.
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
        // zero developer machine paths ever leak into `rspreadsheet.exe` — rule `TD4`!).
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

/// Pure, headless-testable HTTP responder for `rspreadsheet://localhost/<path>` requests.
/// Enforces strict path-traversal protection (`..`, `%2e%2e`, `\`, NUL, drive prefixes) and exact MIME types.
pub fn resolve_custom_protocol_asset(
    roots: &UiAssetRoots,
    raw_uri: &str,
) -> Response<Vec<u8>> {
    // Strip scheme + authority + query string
    let path_with_query = if let Some((_, after_scheme)) = raw_uri.split_once("://") {
        match after_scheme.find('/') {
            Some(slash_idx) => &after_scheme[slash_idx..],
            None => "/",
        }
    } else {
        raw_uri
    };
    let raw_path = path_with_query
        .split('?')
        .next()
        .unwrap_or("/")
        .split('#')
        .next()
        .unwrap_or("/");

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
            build_http_response(StatusCode::OK, mime, bytes)
        }
        Err(_) => build_http_response(
            StatusCode::NOT_FOUND,
            "text/plain; charset=utf-8",
            b"Asset unreadable.".to_vec(),
        ),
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
    Response::builder()
        .status(status)
        .header(header::CONTENT_TYPE, content_type)
        .header(header::ACCESS_CONTROL_ALLOW_ORIGIN, "*")
        .header(header::CACHE_CONTROL, "no-cache")
        .header("X-Content-Type-Options", "nosniff")
        .body(body)
        .unwrap_or_else(|_| Response::new(Vec::new()))
}

/// Custom user events pumped into the `tao` UI event loop.
#[derive(Debug)]
pub enum DesktopUserEvent {
    /// Raw JSON-RPC request string posted from JavaScript `window.ipc.postMessage(...)`.
    IpcMessage(String),
    /// Files dropped onto the window from Windows Explorer.
    FilesDropped(Vec<PathBuf>),
    /// Secondary process forwarded file paths over the Single-Instance Named Pipe.
    SingleInstanceWake(SingleInstancePayload),
    /// Async completion callback from WebView2 `PrintToPdf`.
    PdfExportCompleted {
        request_id: String,
        output_path: PathBuf,
        result: Result<(), String>,
    },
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
                // Never silently open a second window sharing the same WebView2 UserDataFolder & `recovery/` (`D3`).
                return Err(format!(
                    "Một phiên RSpreadsheet khác đang chạy nhưng chưa phản hồi kịp ({err}). Vui lòng thử lại sau giây lát."
                ));
            }
        };

    let app_data_dir = resolve_default_app_data_dir().map_err(|e| e.to_string())?;
    let asset_roots = UiAssetRoots::discover()?;
    let static_ui_dir = asset_roots.packaged_static_dir();
    let use_shared_buffer = cfg!(windows);

    let mut router =
        IpcRouter::new(&app_data_dir, static_ui_dir, use_shared_buffer).map_err(|e| e.to_string())?;

    // Pre-open initial CLI files (or create 1 blank tab when launched empty)
    let mut opened_any = false;
    for path in &initial_files {
        if router.docs.open_file(path).is_ok() {
            opened_any = true;
        }
    }
    if !opened_any {
        router
            .docs
            .create_blank_tab(None)
            .map_err(|e| e.to_string())?;
    }

    let window = WindowBuilder::new()
        .with_title("RSpreadsheet")
        .with_inner_size(Size::Logical(LogicalSize::new(1360.0, 860.0)))
        .with_min_inner_size(Size::Logical(LogicalSize::new(680.0, 460.0)))
        .with_window_icon(build_runtime_window_icon())
        .build(&event_loop)
        .map_err(|e| format!("Không tạo được cửa sổ ứng dụng: {e}"))?;

    let owner_hwnd = extract_win32_hwnd(&window);

    // 1 single shared CoreWebView2Environment rooted in `%LOCALAPPDATA%\RSpreadsheet\WebView2` (`TD7`).
    let mut web_context = WebContext::new(Some(router.docs.webview2_user_data_dir().to_path_buf()));

    let ipc_proxy = proxy.clone();
    let drop_proxy = proxy.clone();
    let protocol_roots = asset_roots.clone();

    // Warm Stone Light page background `(250, 248, 245, 255)` = `#FAF8F5` prevents white flash (`GD9`).
    let builder = WebViewBuilder::new_with_web_context(&mut web_context)
        .with_background_color((250, 248, 245, 255))
        .with_clipboard(true)
        .with_asynchronous_custom_protocol(
            CUSTOM_PROTOCOL_NAME.to_string(),
            move |_webview_id, request, responder| {
                let uri_str = request.uri().to_string();
                let resp = resolve_custom_protocol_asset(&protocol_roots, &uri_str);
                responder.respond(resp);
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
        builder
            .with_theme(Theme::Light)
            .with_browser_extensions_enabled(false)
    };

    let webview = builder
        .build(&window)
        .map_err(|e| format!("Không khởi tạo được nhân hiển thị WebView2: {e}"))?;

    #[cfg(windows)]
    if let Some(ref packaged_dir) = asset_roots.packaged_static_dir() {
        let _ = crate::win_webview2::map_virtual_host_to_folder(
            &webview,
            VIRTUAL_HOST_DOMAIN,
            packaged_dir,
        );
    }

    let router_rc = Rc::new(RefCell::new(router));
    let shared_buffers_rc = Rc::new(RefCell::new(SharedBufferRegistry::new()));
    let ui_ready_rc = Rc::new(RefCell::new(false));
    let pending_external_files_rc: Rc<RefCell<Vec<PathBuf>>> = Rc::new(RefCell::new(Vec::new()));
    // Tracks pending `CloseRequested` state: `Some(Some(deadline))` while waiting for JS handshake,
    // `Some(None)` while JS is displaying a dirty-tab confirmation dialog, `None` during normal work.
    let close_state_rc: Rc<RefCell<Option<Option<Instant>>>> = Rc::new(RefCell::new(None));
    let should_exit_rc = Rc::new(RefCell::new(false));

    event_loop.run(move |event, _, control_flow| {
        match event {
            Event::NewEvents(StartCause::Init) => {}

            Event::NewEvents(StartCause::ResumeTimeReached { .. }) => {
                // Periodic `SharedBuffer` TTL sweep so unacknowledged handles never leak while idle
                shared_buffers_rc
                    .borrow_mut()
                    .reap_expired(DEFAULT_SHARED_BUFFER_TTL);

                // Watchdog fallback if WebView failed to respond to `CloseRequested`
                let timed_out = matches!(
                    *close_state_rc.borrow(),
                    Some(Some(dl)) if Instant::now() >= dl
                );
                if timed_out {
                    let _ = router_rc.borrow().docs.flush_dirty_tabs_recovery();
                    shared_buffers_rc.borrow_mut().close_all();
                    router_rc.borrow_mut().shutdown();
                    *should_exit_rc.borrow_mut() = true;
                }
            }

            Event::WindowEvent {
                event: WindowEvent::CloseRequested,
                ..
            } => {
                if !*ui_ready_rc.borrow() {
                    let _ = router_rc.borrow().docs.flush_dirty_tabs_recovery();
                    shared_buffers_rc.borrow_mut().close_all();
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
                            let _ = router_rc.borrow().docs.flush_dirty_tabs_recovery();
                            shared_buffers_rc.borrow_mut().close_all();
                            router_rc.borrow_mut().shutdown();
                            *should_exit_rc.borrow_mut() = true;
                        }
                    }
                }
            }

            Event::UserEvent(user_ev) => match user_ev {
                DesktopUserEvent::IpcMessage(raw_json) => {
                    shared_buffers_rc
                        .borrow_mut()
                        .reap_expired(DEFAULT_SHARED_BUFFER_TTL);

                    let is_get_env = raw_json.contains("\"app.getEnv\"");
                    let outcome = router_rc.borrow_mut().handle_raw_json(&raw_json);
                    apply_dispatch_outcome(
                        &window,
                        &webview,
                        owner_hwnd,
                        &proxy,
                        &router_rc,
                        &shared_buffers_rc,
                        &close_state_rc,
                        &should_exit_rc,
                        outcome,
                    );

                    if is_get_env && !*ui_ready_rc.borrow() {
                        *ui_ready_rc.borrow_mut() = true;
                        // Push active initial tab bytes right after UI bootstraps
                        let active_opt = {
                            let mut r = router_rc.borrow_mut();
                            r.docs
                                .active_tab_id()
                                .and_then(|id| r.docs.switch_tab(id).ok())
                        };
                        if let Some(opened) = active_opt {
                            deliver_opened_tab_to_ui(
                                &window,
                                &webview,
                                &router_rc,
                                &shared_buffers_rc,
                                &opened,
                            );
                        }

                        // Drain any files dropped or piped before UI finished loading
                        let queued: Vec<PathBuf> =
                            pending_external_files_rc.borrow_mut().drain(..).collect();
                        if !queued.is_empty() {
                            open_external_files_into_tabs(
                                &window,
                                &webview,
                                &router_rc,
                                &shared_buffers_rc,
                                &queued,
                            );
                        }
                    }
                }

                DesktopUserEvent::FilesDropped(paths) => {
                    if *ui_ready_rc.borrow() {
                        open_external_files_into_tabs(
                            &window,
                            &webview,
                            &router_rc,
                            &shared_buffers_rc,
                            &paths,
                        );
                    } else {
                        pending_external_files_rc.borrow_mut().extend(paths);
                    }
                }

                DesktopUserEvent::SingleInstanceWake(wake) => {
                    if wake.activate {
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
                        if *ui_ready_rc.borrow() {
                            open_external_files_into_tabs(
                                &window,
                                &webview,
                                &router_rc,
                                &shared_buffers_rc,
                                &resolved_paths,
                            );
                        } else {
                            pending_external_files_rc
                                .borrow_mut()
                                .extend(resolved_paths);
                        }
                    }
                }

                DesktopUserEvent::PdfExportCompleted {
                    request_id,
                    output_path,
                    result,
                } => {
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
                }
            },

            Event::LoopDestroyed => {
                shared_buffers_rc.borrow_mut().close_all();
                router_rc.borrow_mut().shutdown();
            }

            _ => {}
        }

        if *should_exit_rc.borrow() {
            *control_flow = ControlFlow::Exit;
        } else {
            let mut next_wake: Option<Instant> = None;
            if shared_buffers_rc.borrow().active_count() > 0 {
                next_wake = Some(Instant::now() + SHARED_BUFFER_REAP_INTERVAL);
            }
            if let Some(Some(dl)) = *close_state_rc.borrow() {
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
fn apply_dispatch_outcome(
    window: &Window,
    webview: &WebView,
    owner_hwnd: Option<isize>,
    proxy: &EventLoopProxy<DesktopUserEvent>,
    router_rc: &Rc<RefCell<IpcRouter>>,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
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
        } => {
            window.set_title(&format!("{title} — RSpreadsheet"));
            deliver_bytes_via_shared_buffer_or_fallback(
                webview,
                shared_buffers_rc,
                tab_id,
                &title,
                &format_badge,
                &bytes,
            );
        }

        HostSideEffect::CloseSharedBuffer { transfer_id } => {
            shared_buffers_rc.borrow_mut().close_transfer(&transfer_id);
        }

        HostSideEffect::OpenFileDialog { request_id } => {
            let picked = pick_open_spreadsheet_files(owner_hwnd);
            if picked.is_empty() {
                let resp = IpcResponse::ok(
                    request_id,
                    json!({ "cancelled": true, "openedCount": 0 }),
                );
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            }
            let opened_count = open_external_files_into_tabs(
                window,
                webview,
                router_rc,
                shared_buffers_rc,
                &picked,
            );
            let tabs = router_rc.borrow().docs.list_tabs();
            let active_id = router_rc.borrow().docs.active_tab_id().map(|t| t.0);
            let resp = IpcResponse::ok(
                request_id,
                json!({
                    "cancelled": false,
                    "openedCount": opened_count,
                    "tabs": tabs,
                    "activeTabId": active_id,
                }),
            );
            if let Ok(s) = serde_json::to_string(&resp) {
                let _ = post_json_to_webview(webview, &s);
            }
        }

        HostSideEffect::SaveFileDialog {
            request_id,
            tab_id,
            suggested_name,
            xlsx_bytes,
        } => {
            let Some(chosen_path) = pick_save_file(owner_hwnd, &suggested_name, false) else {
                let resp = IpcResponse::ok(request_id, json!({ "cancelled": true, "saved": false }));
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            };
            let save_res = router_rc.borrow_mut().docs.save_tab_as(
                crate::document_manager::TabId(tab_id),
                &chosen_path,
                xlsx_bytes.as_deref(),
            );
            let resp = match save_res {
                Ok(info) => {
                    window.set_title(&format!("{} — RSpreadsheet", info.title));
                    IpcResponse::ok(
                        request_id,
                        json!({
                            "cancelled": false,
                            "saved": true,
                            "tab": info,
                            "tabs": router_rc.borrow().docs.list_tabs(),
                        }),
                    )
                }
                Err(err) => IpcResponse::err(request_id, "SAVE_FAILED", err.to_string(), true),
            };
            if let Ok(s) = serde_json::to_string(&resp) {
                let _ = post_json_to_webview(webview, &s);
            }
        }

        HostSideEffect::ExportPdf {
            request_id,
            suggested_name,
            setup,
            target_path,
            ..
        } => {
            let dest = target_path.or_else(|| pick_save_file(owner_hwnd, &suggested_name, true));
            let Some(pdf_path) = dest else {
                let resp =
                    IpcResponse::ok(request_id, json!({ "cancelled": true, "exported": false }));
                if let Ok(s) = serde_json::to_string(&resp) {
                    let _ = post_json_to_webview(webview, &s);
                }
                return;
            };

            #[cfg(windows)]
            {
                let cb_proxy = proxy.clone();
                let req_copy = request_id.clone();
                let path_copy = pdf_path.clone();
                let call_res = crate::win_webview2::export_webview_to_pdf(
                    webview,
                    &pdf_path,
                    &setup,
                    move |res| {
                        let _ = cb_proxy.send_event(DesktopUserEvent::PdfExportCompleted {
                            request_id: req_copy,
                            output_path: path_copy,
                            result: res,
                        });
                    },
                );
                if let Err(err) = call_res {
                    let resp =
                        IpcResponse::err(request_id, "PDF_EXPORT_FAILED", err.to_string(), true);
                    if let Ok(s) = serde_json::to_string(&resp) {
                        let _ = post_json_to_webview(webview, &s);
                    }
                }
            }
            #[cfg(not(windows))]
            {
                let _ = proxy;
                let _ = setup;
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
            let bg = match theme {
                ActiveUiTheme::Light => (250, 248, 245, 255), // #FAF8F5
                ActiveUiTheme::Dark => (34, 31, 28, 255),     // #221F1C
            };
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
            if close_state_rc.borrow().is_some() {
                // Disarm watchdog while user inspects the dirty-tabs confirmation dialog
                *close_state_rc.borrow_mut() = Some(None);
            }
        }

        HostSideEffect::CancelCloseRequest => {
            *close_state_rc.borrow_mut() = None;
        }

        HostSideEffect::ExitApplication => {
            *close_state_rc.borrow_mut() = None;
            shared_buffers_rc.borrow_mut().close_all();
            router_rc.borrow_mut().shutdown();
            *should_exit_rc.borrow_mut() = true;
        }
    }
}

fn open_external_files_into_tabs(
    window: &Window,
    webview: &WebView,
    router_rc: &Rc<RefCell<IpcRouter>>,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    paths: &[PathBuf],
) -> usize {
    let mut last_opened = None;
    let mut count = 0usize;

    for path in paths {
        let res = router_rc.borrow_mut().docs.open_file(path);
        match res {
            Ok(opened) => {
                count += 1;
                last_opened = Some(opened);
            }
            Err(err) => {
                let ev = json!({
                    "type": "event",
                    "event": "desktop-error",
                    "payload": {
                        "code": "OPEN_FILE_FAILED",
                        "message": err.to_string(),
                    }
                });
                let _ = post_json_to_webview(webview, &ev.to_string());
            }
        }
    }

    if let Some(ref opened) = last_opened {
        deliver_opened_tab_to_ui(
            window,
            webview,
            router_rc,
            shared_buffers_rc,
            opened,
        );
    }

    count
}

fn deliver_opened_tab_to_ui(
    window: &Window,
    webview: &WebView,
    router_rc: &Rc<RefCell<IpcRouter>>,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    opened: & crate::document_manager::OpenedTabPayload,
) {
    let tab_id = opened.info.tab_id;
    let title = &opened.info.title;
    let format_badge = &opened.info.format_badge;
    let xlsx_bytes = &opened.transfer_xlsx_bytes;
    window.set_title(&format!("{title} — RSpreadsheet"));
    let (tabs, active_id) = {
        let r = router_rc.borrow();
        (r.docs.list_tabs(), r.docs.active_tab_id().map(|t| t.0))
    };

    let sync_ev = json!({
        "type": "event",
        "event": "desktop-tabs-changed",
        "payload": {
            "tabs": tabs,
            "activeTabId": active_id,
        }
    });
    let _ = post_json_to_webview(webview, &sync_ev.to_string());

    deliver_bytes_via_shared_buffer_or_fallback(
        webview,
        shared_buffers_rc,
        tab_id,
        title,
        format_badge,
        xlsx_bytes,
    );
}

fn deliver_bytes_via_shared_buffer_or_fallback(
    webview: &WebView,
    shared_buffers_rc: &Rc<RefCell<SharedBufferRegistry>>,
    tab_id: u64,
    title: &str,
    format_badge: &str,
    bytes: &[u8],
) {
    #[cfg(windows)]
    {
        if shared_buffers_rc
            .borrow_mut()
            .post_bytes_to_webview(webview, tab_id, title, format_badge, bytes)
            .is_ok()
        {
            return;
        }
    }
    #[cfg(not(windows))]
    let _ = shared_buffers_rc;

    // Safe inline Base64 fallback if SharedBuffer is unavailable
    let fallback_ev = json!({
        "type": "event",
        "event": "desktop-tab-bytes",
        "payload": {
            "tabId": tab_id,
            "title": title,
            "formatBadge": format_badge,
            "xlsxBase64": crate::ipc_router::encode_base64(bytes),
        }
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

/// Renders a crisp 32x32 RGBA Warm Stone + `#1D6AD0` spreadsheet icon in memory for `tao::WindowBuilder`.
fn build_runtime_window_icon() -> Option<Icon> {
    let size = 32usize;
    let mut rgba = vec![0u8; size * size * 4];
    for y in 0..size {
        for x in 0..size {
            let idx = (y * size + x) * 4;
            if x < 2 || x >= size - 2 || y < 2 || y >= size - 2 {
                continue;
            }
            // Corner rounding
            let corner_dx = if x < 5 { 5 - x } else if x >= size - 5 { x - (size - 6) } else { 0 };
            let corner_dy = if y < 5 { 5 - y } else if y >= size - 5 { y - (size - 6) } else { 0 };
            if corner_dx * corner_dx + corner_dy * corner_dy > 10 {
                continue;
            }

            let (r, g, b) = if y < 10 {
                (29, 106, 208) // #1D6AD0 header
            } else if x == 2 || x == size - 3 || y == size - 3 {
                (216, 210, 201) // #D8D2C9 border
            } else if x == 12 || x == 21 || y == 17 || y == 23 {
                (224, 219, 211) // gridline
            } else if (13..21).contains(&x) && (18..23).contains(&y) {
                (234, 243, 254) // #EAF3FE active cell
            } else {
                (255, 255, 255) // #FFFFFF cell surface
            };

            rgba[idx] = r;
            rgba[idx + 1] = g;
            rgba[idx + 2] = b;
            rgba[idx + 3] = 255;
        }
    }
    Icon::from_rgba(rgba, size as u32, size as u32).ok()
}
