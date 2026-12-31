//! Safe Rust wrapper around Windows WebView2 COM (`ICoreWebView2`, `ICoreWebView2Environment12`,
//! `ICoreWebView2_17`, `ICoreWebView2_16`, `ICoreWebView2_7`) and modern COM Common Item File
//! Dialogs (`IFileOpenDialog` / `IFileSaveDialog`) & console attachment.
//!
//! Handle lifecycle guarantees:
//! - Every `ICoreWebView2SharedBuffer` created via `CreateSharedBuffer` is tracked in
//!   [`SharedBufferRegistry`] and explicitly `.Close()`d as soon as JavaScript posts
//!   `file.ackSharedBuffer`, or when [`SharedBufferRegistry::reap_expired`] / [`Drop`] runs.

use std::collections::HashMap;
use std::fmt;
#[cfg(windows)]
use std::path::Path;
use std::path::PathBuf;
use std::time::{Duration, Instant};

#[cfg(windows)]
use crate::print_bridge::{DesktopPrintOrientation, DesktopPrintSetup};

/// Default maximum time an unacknowledged `SharedBuffer` handle is kept alive before automatic `.Close()`.
pub const DEFAULT_SHARED_BUFFER_TTL: Duration = Duration::from_secs(30);

/// Periodic event-loop sweep interval while unacknowledged `SharedBuffer` handles are pending (`0%` CPU when idle).
pub const SHARED_BUFFER_REAP_INTERVAL: Duration = Duration::from_secs(5);

/// Maximum payload transferred via `SharedBuffer` or `/__ipc/stage-payload` (`768 MiB`, matching
/// `@rspreadsheet/wasm`'s `MAX_RSWB_INPUT_BYTES` for hydrated `RSWB\x01` bundles of 80–150+ MB workbooks).
pub const MAX_SHARED_BUFFER_BYTES: usize = 768 * 1024 * 1024;

/// Actionable error from WebView2 COM or Win32 dialog calls.
#[derive(Debug)]
pub enum WinWebViewError {
    UnsupportedPlatform,
    BufferTooLarge { requested: usize, max: usize },
    EmptyBuffer,
    Com { operation: &'static str, detail: String },
}

impl fmt::Display for WinWebViewError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::UnsupportedPlatform => {
                f.write_str("Tính năng COM WebView2 chỉ hỗ trợ trên hệ điều hành Windows.")
            }
            Self::BufferTooLarge { requested, max } => write!(
                f,
                "Tệp quá lớn ({requested} byte) vượt giới hạn bộ đệm chia sẻ an toàn ({max} byte)."
            ),
            Self::EmptyBuffer => f.write_str("Bộ đệm chia sẻ rỗng (0 byte)."),
            Self::Com { operation, detail } => {
                write!(f, "Lỗi giao tiếp WebView2 ({operation}): {detail}")
            }
        }
    }
}

impl std::error::Error for WinWebViewError {}

enum TrackedSharedBuffer {
    #[cfg(windows)]
    WebView2Com(webview2_com::Microsoft::Web::WebView2::Win32::ICoreWebView2SharedBuffer),
    CustomCloser(Box<dyn FnOnce()>),
}

impl TrackedSharedBuffer {
    fn close_now(self) {
        match self {
            #[cfg(windows)]
            Self::WebView2Com(buf) => {
                // SAFETY: `ICoreWebView2SharedBuffer::Close` is idempotent and releases the underlying OS `HANDLE`.
                unsafe {
                    let _ = buf.Close();
                }
            }
            Self::CustomCloser(closer) => closer(),
        }
    }
}

/// Tracks live `ICoreWebView2SharedBuffer` instances on the UI thread and guarantees `.Close()` on
/// ACK, periodic TTL reap, or application exit (`Drop`).
#[derive(Default)]
pub struct SharedBufferRegistry {
    active: HashMap<String, (Instant, TrackedSharedBuffer)>,
    next_seq: u64,
}

impl SharedBufferRegistry {
    pub fn new() -> Self {
        Self::default()
    }

    /// Number of currently unclosed `SharedBuffer` handles.
    #[inline]
    pub fn active_count(&self) -> usize {
        self.active.len()
    }

    /// Allocates a unique `transfer_id` (`"sb-1"`, `"sb-2"`, ...).
    pub fn next_transfer_id(&mut self) -> String {
        self.next_seq = self.next_seq.saturating_add(1);
        format!("sb-{}", self.next_seq)
    }

    /// Registers a tracked resource created at `created_at` with an explicit teardown callback
    /// (allowing headless tests to verify real handle closure on `reap_expired` / `close_transfer` / `Drop` without GUI windows).
    pub fn register_with_closer<F>(&mut self, created_at: Instant, on_close: F) -> String
    where
        F: FnOnce() + 'static,
    {
        let transfer_id = self.next_transfer_id();
        self.active.insert(
            transfer_id.clone(),
            (
                created_at,
                TrackedSharedBuffer::CustomCloser(Box::new(on_close)),
            ),
        );
        transfer_id
    }

    /// Explicitly closes and removes `transfer_id` upon receiving JS `file.ackSharedBuffer`.
    /// Returns `true` if the buffer was active and closed.
    pub fn close_transfer(&mut self, transfer_id: &str) -> bool {
        if let Some((_, tracked)) = self.active.remove(transfer_id) {
            tracked.close_now();
            if self.active.is_empty() {
                trim_host_process_memory();
            }
            true
        } else {
            false
        }
    }

    /// Closes any `SharedBuffer` older than `ttl`, returning the number of reaped handles.
    pub fn reap_expired(&mut self, ttl: Duration) -> usize {
        let now = Instant::now();
        let expired_keys: Vec<String> = self
            .active
            .iter()
            .filter_map(|(k, (created, _))| {
                if now.saturating_duration_since(*created) >= ttl {
                    Some(k.clone())
                } else {
                    None
                }
            })
            .collect();

        let mut count = 0usize;
        for key in expired_keys {
            if self.close_transfer(&key) {
                count += 1;
            }
        }
        count
    }

    /// Closes all tracked `SharedBuffer` handles immediately.
    pub fn close_all(&mut self) {
        let had_active = !self.active.is_empty();
        for (_, (_, tracked)) in self.active.drain() {
            tracked.close_now();
        }
        if had_active {
            trim_host_process_memory();
        }
    }

    /// Creates a zero-copy `ICoreWebView2SharedBuffer` of `byte_len` bytes, invokes `write_into`
    /// directly on the OS shared-memory slice (avoiding an extra `Vec<u8>` allocation on the Host heap),
    /// posts it to JavaScript via `PostSharedBufferToScript` (`READ_ONLY`), and registers it for `.Close()`.
    #[cfg(windows)]
    #[allow(clippy::too_many_arguments)]
    pub fn post_writer_to_webview<F>(
        &mut self,
        webview: &wry::WebView,
        tab_id: u64,
        title: &str,
        format_badge: &str,
        byte_len: usize,
        write_into: F,
        journal_ops: &[serde_json::Value],
        from_async_open: bool,
    ) -> Result<String, WinWebViewError>
    where
        F: FnOnce(&mut [u8]) -> Result<(), String>,
    {
        use webview2_com::Microsoft::Web::WebView2::Win32::{
            COREWEBVIEW2_SHARED_BUFFER_ACCESS_READ_ONLY, ICoreWebView2_17,
            ICoreWebView2Environment12,
        };
        use windows_core::{HSTRING, Interface, PCWSTR};
        use wry::WebViewExtWindows;

        self.reap_expired(DEFAULT_SHARED_BUFFER_TTL);

        if byte_len == 0 {
            return Err(WinWebViewError::EmptyBuffer);
        }
        if byte_len > MAX_SHARED_BUFFER_BYTES {
            return Err(WinWebViewError::BufferTooLarge {
                requested: byte_len,
                max: MAX_SHARED_BUFFER_BYTES,
            });
        }

        let env12: ICoreWebView2Environment12 = webview
            .environment()
            .cast()
            .map_err(|e| WinWebViewError::Com {
                operation: "cast ICoreWebView2Environment12",
                detail: e.to_string(),
            })?;

        let webview17: ICoreWebView2_17 =
            webview.webview().cast().map_err(|e| WinWebViewError::Com {
                operation: "cast ICoreWebView2_17",
                detail: e.to_string(),
            })?;

        // SAFETY: `CreateSharedBuffer` allocates a pagefile-backed shared memory section of `byte_len` bytes.
        let shared_buf = unsafe { env12.CreateSharedBuffer(byte_len as u64) }.map_err(|e| {
            WinWebViewError::Com {
                operation: "CreateSharedBuffer",
                detail: e.to_string(),
            }
        })?;

        let mut raw_ptr: *mut u8 = std::ptr::null_mut();
        // SAFETY: queries base pointer of the newly created `shared_buf`.
        let ptr_res = unsafe { shared_buf.Buffer(&mut raw_ptr) };
        if let Err(e) = ptr_res {
            unsafe {
                let _ = shared_buf.Close();
            }
            return Err(WinWebViewError::Com {
                operation: "ICoreWebView2SharedBuffer::Buffer",
                detail: e.to_string(),
            });
        }
        if raw_ptr.is_null() {
            unsafe {
                let _ = shared_buf.Close();
            }
            return Err(WinWebViewError::Com {
                operation: "ICoreWebView2SharedBuffer::Buffer",
                detail: "null shared buffer pointer".to_string(),
            });
        }

        // SAFETY: `CreateSharedBuffer(byte_len)` guarantees `byte_len` writable initialized bytes at `raw_ptr`,
        // uniquely borrowed before `PostSharedBufferToScript` shares it read-only with WebView2.
        let write_res = unsafe {
            let dst = std::slice::from_raw_parts_mut(raw_ptr, byte_len);
            write_into(dst)
        };
        if let Err(detail) = write_res {
            unsafe {
                let _ = shared_buf.Close();
            }
            return Err(WinWebViewError::Com {
                operation: "write ICoreWebView2SharedBuffer",
                detail,
            });
        }

        let transfer_id = self.next_transfer_id();
        let mut meta_obj = serde_json::json!({
            "transferId": transfer_id,
            "tabId": tab_id,
            "title": title,
            "formatBadge": format_badge,
            "byteLength": byte_len,
            "recalculate": false,
            "fromAsyncOpen": from_async_open,
        });
        if !journal_ops.is_empty() {
            meta_obj["journalOps"] = serde_json::json!(journal_ops);
        }
        let meta_json = meta_obj.to_string();
        let meta_hstr = HSTRING::from(meta_json);

        // SAFETY: posts read-only view of `shared_buf` with valid UTF-16 JSON metadata to the WebView2 script context.
        let post_res = unsafe {
            webview17.PostSharedBufferToScript(
                &shared_buf,
                COREWEBVIEW2_SHARED_BUFFER_ACCESS_READ_ONLY,
                PCWSTR::from_raw(meta_hstr.as_ptr()),
            )
        };
        if let Err(e) = post_res {
            unsafe {
                let _ = shared_buf.Close();
            }
            return Err(WinWebViewError::Com {
                operation: "PostSharedBufferToScript",
                detail: e.to_string(),
            });
        }

        self.active.insert(
            transfer_id.clone(),
            (Instant::now(), TrackedSharedBuffer::WebView2Com(shared_buf)),
        );
        Ok(transfer_id)
    }

    /// Creates a zero-copy `ICoreWebView2SharedBuffer`, copies `payload` into shared memory,
    /// posts it to JavaScript via `PostSharedBufferToScript` (`READ_ONLY`), and registers it for `.Close()`.
    #[cfg(windows)]
    #[allow(clippy::too_many_arguments)]
    pub fn post_bytes_to_webview(
        &mut self,
        webview: &wry::WebView,
        tab_id: u64,
        title: &str,
        format_badge: &str,
        payload: &[u8],
        journal_ops: &[serde_json::Value],
        from_async_open: bool,
    ) -> Result<String, WinWebViewError> {
        self.post_writer_to_webview(
            webview,
            tab_id,
            title,
            format_badge,
            payload.len(),
            |dst| {
                dst.copy_from_slice(payload);
                Ok(())
            },
            journal_ops,
            from_async_open,
        )
    }
}

impl Drop for SharedBufferRegistry {
    fn drop(&mut self) {
        self.close_all();
    }
}

/// Compacts the Windows NT process heap (`HeapCompact(GetProcessHeap(), 0)`) and trims unreferenced
/// private/mapped pages from `rspreadsheet.exe`'s Working Set (`K32EmptyWorkingSet(GetCurrentProcess())`)
/// after transient multi-hundred-MB open/save/close allocations have been dropped, returning the
/// native Host process in Task Manager to `~8–18 MiB` without touching live allocations.
pub fn trim_host_process_memory() {
    #[cfg(windows)]
    {
        #[link(name = "kernel32")]
        unsafe extern "system" {
            fn GetProcessHeap() -> *mut core::ffi::c_void;
            fn HeapCompact(h_heap: *mut core::ffi::c_void, dw_flags: u32) -> usize;
            fn GetCurrentProcess() -> *mut core::ffi::c_void;
            fn K32EmptyWorkingSet(h_process: *mut core::ffi::c_void) -> i32;
        }

        // SAFETY: `GetProcessHeap` and `GetCurrentProcess` return process-lifetime Win32 handles;
        // `HeapCompact(..., 0)` coalesces free heap blocks using internal heap serialization, and
        // `K32EmptyWorkingSet` safely trims idle pages from the current process working set.
        unsafe {
            let heap = GetProcessHeap();
            if !heap.is_null() {
                let _ = HeapCompact(heap, 0);
            }
            let current_proc = GetCurrentProcess();
            if !current_proc.is_null() {
                let _ = K32EmptyWorkingSet(current_proc);
            }
        }
    }
}

/// Queries the installed Microsoft Edge WebView2 Runtime version string without opening any GUI window.
pub fn detect_webview2_runtime_version() -> Option<String> {
    wry::webview_version().ok()
}

/// Tells the user why the window did not open. Started from Explorer, the application has no console
/// to print to. A missing WebView2 Runtime is the usual reason, so it gets its own text and page.
#[cfg(windows)]
pub fn show_startup_error(detail: &str) {
    use windows::Win32::Globalization::GetUserDefaultUILanguage;
    use windows::Win32::UI::WindowsAndMessaging::{
        IDOK, MB_ICONERROR, MB_OK, MB_OKCANCEL, MessageBoxW,
    };
    use windows_core::{HSTRING, w};

    const RUNTIME_PAGE: &str = "https://developer.microsoft.com/microsoft-edge/webview2/";
    const LANG_CHINESE: u16 = 0x04;
    const LANG_VIETNAMESE: u16 = 0x2A;

    let missing_runtime = detect_webview2_runtime_version().is_none();
    let text = if missing_runtime {
        // SAFETY: takes no arguments.
        match unsafe { GetUserDefaultUILanguage() } & 0x3FF {
            LANG_VIETNAMESE => {
                "Máy tính chưa cài Microsoft Edge WebView2 Runtime.\n\nBấm OK để mở trang tải của Microsoft, cài đặt, sau đó mở lại RSpreadsheet."
            }
            LANG_CHINESE => {
                "此电脑未安装 Microsoft Edge WebView2 Runtime。\n\n单击“确定”打开 Microsoft 下载页面，安装后重新打开 RSpreadsheet。"
            }
            _ => {
                "Microsoft Edge WebView2 Runtime is not installed on this computer.\n\nSelect OK to open the Microsoft download page, install it, then open RSpreadsheet again."
            }
        }
    } else {
        detail
    };
    let buttons = if missing_runtime { MB_OKCANCEL } else { MB_OK };
    // SAFETY: the strings are NUL-terminated and outlive the call.
    let answer =
        unsafe { MessageBoxW(None, &HSTRING::from(text), w!("RSpreadsheet"), buttons | MB_ICONERROR) };
    if missing_runtime && answer == IDOK {
        open_address(RUNTIME_PAGE);
    }
}

/// Posts a JSON string message from Rust host to JavaScript (`window.chrome.webview` `message` event on Windows,
/// or `window.__RS_DESKTOP_ON_HOST_MESSAGE__` fallback on macOS/Linux).
pub fn post_json_to_webview(webview: &wry::WebView, json_str: &str) -> Result<(), WinWebViewError> {
    #[cfg(windows)]
    {
        use windows_core::{HSTRING, PCWSTR};
        use wry::WebViewExtWindows;

        let hstr = HSTRING::from(json_str);
        // SAFETY: `json_str` is valid JSON serialized by `serde_json`, passed as NUL-terminated UTF-16.
        unsafe {
            webview
                .webview()
                .PostWebMessageAsJson(PCWSTR::from_raw(hstr.as_ptr()))
                .map_err(|e| WinWebViewError::Com {
                    operation: "PostWebMessageAsJson",
                    detail: e.to_string(),
                })
        }
    }
    #[cfg(not(windows))]
    {
        let script = format!("window.__RS_DESKTOP_ON_HOST_MESSAGE__?.({json_str});");
        webview
            .evaluate_script(&script)
            .map_err(|e| WinWebViewError::Com {
                operation: "evaluate_script",
                detail: e.to_string(),
            })
    }
}

/// Exports the current vector print document rendered in `webview` to `output_pdf_path` using
/// `ICoreWebView2_7::PrintToPdf` with zero extra margins (CSS `@page` controls exact mm geometry)
/// and `ShouldPrintBackgrounds = true`.
#[cfg(windows)]
pub fn export_webview_to_pdf<F>(
    webview: &wry::WebView,
    output_pdf_path: &Path,
    setup: &DesktopPrintSetup,
    on_complete: F,
) -> Result<(), WinWebViewError>
where
    F: FnOnce(Result<(), String>) + 'static,
{
    use webview2_com::Microsoft::Web::WebView2::Win32::{
        COREWEBVIEW2_PRINT_ORIENTATION_LANDSCAPE, COREWEBVIEW2_PRINT_ORIENTATION_PORTRAIT,
        ICoreWebView2_7, ICoreWebView2Environment6,
    };
    use webview2_com::PrintToPdfCompletedHandler;
    use windows_core::{HSTRING, Interface, PCWSTR};
    use wry::WebViewExtWindows;

    let env6: ICoreWebView2Environment6 =
        webview
            .environment()
            .cast()
            .map_err(|e| WinWebViewError::Com {
                operation: "cast ICoreWebView2Environment6",
                detail: e.to_string(),
            })?;
    let wv7: ICoreWebView2_7 = webview.webview().cast().map_err(|e| WinWebViewError::Com {
        operation: "cast ICoreWebView2_7",
        detail: e.to_string(),
    })?;

    // SAFETY: `CreatePrintSettings` & property setters are standard COM calls on the UI STA thread.
    let settings = unsafe {
        let s = env6.CreatePrintSettings().map_err(|e| WinWebViewError::Com {
            operation: "CreatePrintSettings",
            detail: e.to_string(),
        })?;
        let orient = match setup.orientation {
            DesktopPrintOrientation::Portrait => COREWEBVIEW2_PRINT_ORIENTATION_PORTRAIT,
            DesktopPrintOrientation::Landscape => COREWEBVIEW2_PRINT_ORIENTATION_LANDSCAPE,
        };
        let _ = s.SetOrientation(orient);
        let _ = s.SetScaleFactor(1.0);
        // Set PageWidth/PageHeight in Portrait inches (WebView2 rotates automatically when Orientation == Landscape).
        let (base_w_mm, base_h_mm) = setup.base_paper_mm();
        let _ = s.SetPageWidth(base_w_mm / 25.4);
        let _ = s.SetPageHeight(base_h_mm / 25.4);
        let _ = s.SetMarginTop(0.0);
        let _ = s.SetMarginBottom(0.0);
        let _ = s.SetMarginLeft(0.0);
        let _ = s.SetMarginRight(0.0);
        let _ = s.SetShouldPrintBackgrounds(true);
        let _ = s.SetShouldPrintHeaderAndFooter(false);
        s
    };

    let pdf_hstr = HSTRING::from(output_pdf_path.as_os_str());
    let mut cb_opt = Some(on_complete);
    let handler = PrintToPdfCompletedHandler::create(Box::new(move |hr_res, is_success| {
        if let Some(cb) = cb_opt.take() {
            match hr_res {
                Ok(()) if is_success => cb(Ok(())),
                Ok(()) => cb(Err("WebView2 PrintToPdf trả về trạng thái thất bại.".to_string())),
                Err(e) => cb(Err(format!("WebView2 PrintToPdf lỗi COM: {e}"))),
            }
        }
        Ok(())
    }));

    // SAFETY: `pdf_hstr`, `settings`, and `handler` are valid COM inputs on the UI thread.
    unsafe {
        wv7.PrintToPdf(
            PCWSTR::from_raw(pdf_hstr.as_ptr()),
            &settings,
            &handler,
        )
        .map_err(|e| WinWebViewError::Com {
            operation: "ICoreWebView2_7::PrintToPdf",
            detail: e.to_string(),
        })
    }
}

/// Opens the native Windows system print dialog (`ICoreWebView2_16::ShowPrintUI(SYSTEM)`),
/// falling back to `webview.print()` on older runtimes or non-Windows platforms.
pub fn show_system_print_dialog(webview: &wry::WebView) -> Result<(), WinWebViewError> {
    #[cfg(windows)]
    {
        use webview2_com::Microsoft::Web::WebView2::Win32::{
            COREWEBVIEW2_PRINT_DIALOG_KIND_SYSTEM, ICoreWebView2_16,
        };
        use windows_core::Interface;
        use wry::WebViewExtWindows;

        if let Ok(wv16) = webview.webview().cast::<ICoreWebView2_16>() {
            // SAFETY: UI thread COM call on `ICoreWebView2_16`.
            let res = unsafe { wv16.ShowPrintUI(COREWEBVIEW2_PRINT_DIALOG_KIND_SYSTEM) };
            if res.is_ok() {
                return Ok(());
            }
        }
    }
    webview.print().map_err(|e| WinWebViewError::Com {
        operation: "webview.print",
        detail: e.to_string(),
    })
}

/// Returns `true` only when `address` begins with an explicit allowed scheme followed by `:`
/// (`http:`, `https:`, `mailto:`, `tel:`, ASCII case-insensitive), contains no control characters
/// or leading/trailing whitespace, has a non-empty target (without leading whitespace), and — for
/// `http`/`https` — begins with `//` followed by a non-empty host containing no whitespace.
///
/// Bare words without a colon (such as `"http"` or `"mailto"`), header-injection payloads with
/// `\r`/`\n`/`\0`, and ambiguous forms such as `"http:calc.exe"` are rejected so OS shell launchers
/// cannot resolve them to a local file/executable or inject arguments.
pub fn is_allowed_external_address(address: &str) -> bool {
    if address.is_empty()
        || address != address.trim()
        || address.chars().any(char::is_control)
    {
        return false;
    }
    let Some((scheme, rest)) = address.split_once(':') else {
        return false;
    };
    if rest.trim().is_empty() || rest.starts_with(char::is_whitespace) {
        return false;
    }
    match scheme.to_ascii_lowercase().as_str() {
        "http" | "https" => {
            let Some(after_slashes) = rest.strip_prefix("//") else {
                return false;
            };
            let authority = after_slashes
                .split(['/', '?', '#'])
                .next()
                .unwrap_or("");
            if authority.is_empty() || authority.chars().any(char::is_whitespace) {
                return false;
            }
            let host_port = authority.rsplit_once('@').map_or(authority, |(_, hp)| hp);
            let host = if let Some(ipv6_rest) = host_port.strip_prefix('[') {
                let Some((ipv6, _)) = ipv6_rest.split_once(']') else {
                    return false;
                };
                ipv6
            } else {
                host_port.split_once(':').map_or(host_port, |(h, _)| h)
            };
            !host.is_empty()
        }
        "mailto" | "tel" => true,
        _ => false,
    }
}

/// Opens a web or mail address in the default program. Anything else is ignored: a workbook must not
/// be able to start a program.
pub fn open_address(address: &str) {
    if !is_allowed_external_address(address) {
        return;
    }
    #[cfg(windows)]
    {
        use windows::Win32::UI::Shell::ShellExecuteW;
        use windows::Win32::UI::WindowsAndMessaging::SW_SHOWNORMAL;
        use windows_core::{HSTRING, w};

        // SAFETY: the strings are NUL-terminated and outlive the call.
        unsafe {
            ShellExecuteW(None, w!("open"), &HSTRING::from(address), None, None, SW_SHOWNORMAL);
        }
    }
    #[cfg(not(windows))]
    {
        let opener = if cfg!(target_os = "macos") { "open" } else { "xdg-open" };
        let _ = std::process::Command::new(opener).arg(address).spawn();
    }
}

/// Detects the operating system's current user locale and maps it to one of the 32 supported
/// RSpreadsheet locales, falling back to `"en-US"` when the OS locale cannot be recognized.
pub fn detect_system_locale() -> &'static str {
    #[cfg(windows)]
    {
        use windows::Win32::Globalization::{GetUserDefaultLocaleName, GetUserDefaultUILanguage};

        let mut buf = [0u16; 85];
        // SAFETY: `buf` is a writable stack buffer of length 85 (`LOCALE_NAME_MAX_LENGTH`).
        let written = unsafe { GetUserDefaultLocaleName(&mut buf) };
        if written > 1 {
            let slice = &buf[..(written as usize - 1)];
            if let Ok(tag) = String::from_utf16(slice) {
                if let Some(locale) = rspreadsheet_locale::LocaleId::from_locale_tag(&tag) {
                    return locale.tag();
                }
            }
        }
        // SAFETY: takes no arguments.
        let lang_id = unsafe { GetUserDefaultUILanguage() };
        if let Some(locale) = rspreadsheet_locale::LocaleId::from_lcid(lang_id) {
            return locale.tag();
        }
        "en-US"
    }
    #[cfg(target_os = "macos")]
    {
        crate::macos::preferred_languages()
            .iter()
            .find_map(|tag| rspreadsheet_locale::LocaleId::from_locale_tag(tag))
            .map_or("en-US", |locale| locale.tag())
    }
    #[cfg(all(not(windows), not(target_os = "macos")))]
    {
        for key in ["LC_ALL", "LC_MESSAGES", "LANG"] {
            if let Ok(raw) = std::env::var(key) {
                let tag = raw.split('.').next().unwrap_or("").split('@').next().unwrap_or("");
                if let Some(locale) = rspreadsheet_locale::LocaleId::from_locale_tag(tag) {
                    return locale.tag();
                }
            }
        }
        "en-US"
    }
}

/// Localized titles and file filters for native Windows COM file dialogs across all 32 supported locales.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct DialogLocaleStrings {
    pub open_title: &'static str,
    pub save_title: &'static str,
    pub export_pdf_title: &'static str,
    pub filter_spreadsheets: &'static str,
    pub filter_xlsx: &'static str,
    pub filter_xls: &'static str,
    pub filter_csv: &'static str,
    pub filter_tsv: &'static str,
    pub filter_txt: &'static str,
    pub filter_all: &'static str,
    pub filter_pdf: &'static str,
}

/// Resolves native COM file dialog titles and filter labels for the active Desktop UI locale.
pub fn dialog_strings_for_locale(locale: &str) -> DialogLocaleStrings {
    use rspreadsheet_locale::LocaleId;

    match LocaleId::from_locale_tag(locale).unwrap_or(LocaleId::EnUs) {
        LocaleId::ViVn => DialogLocaleStrings {
            open_title: "Mở bảng tính — RSpreadsheet",
            save_title: "Lưu bảng tính — RSpreadsheet",
            export_pdf_title: "Xuất PDF Vector — RSpreadsheet",
            filter_spreadsheets: "Bảng tính (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV phân tách Tab (*.tsv)",
            filter_txt: "Văn bản phân tách cột (*.txt)",
            filter_all: "Tất cả tệp (*.*)",
            filter_pdf: "Tài liệu PDF Vector (*.pdf)",
        },
        LocaleId::ZhCn => DialogLocaleStrings {
            open_title: "打开工作簿 — RSpreadsheet",
            save_title: "保存工作簿 — RSpreadsheet",
            export_pdf_title: "导出矢量 PDF — RSpreadsheet",
            filter_spreadsheets: "电子表格 (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV 制表符分隔 (*.tsv)",
            filter_txt: "分隔文本 (*.txt)",
            filter_all: "所有文件 (*.*)",
            filter_pdf: "矢量 PDF 文档 (*.pdf)",
        },
        LocaleId::ZhTw => DialogLocaleStrings {
            open_title: "開啟活頁簿 — RSpreadsheet",
            save_title: "儲存活頁簿 — RSpreadsheet",
            export_pdf_title: "匯出向量 PDF — RSpreadsheet",
            filter_spreadsheets: "試算表 (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV 定位點分隔 (*.tsv)",
            filter_txt: "分隔文字 (*.txt)",
            filter_all: "所有檔案 (*.*)",
            filter_pdf: "向量 PDF 文件 (*.pdf)",
        },
        LocaleId::JaJp => DialogLocaleStrings {
            open_title: "スプレッドシートを開く — RSpreadsheet",
            save_title: "スプレッドシートを保存 — RSpreadsheet",
            export_pdf_title: "ベクター PDF に書き出す — RSpreadsheet",
            filter_spreadsheets: "スプレッドシート (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV タブ区切り (*.tsv)",
            filter_txt: "区切りテキスト (*.txt)",
            filter_all: "すべてのファイル (*.*)",
            filter_pdf: "ベクター PDF 文書 (*.pdf)",
        },
        LocaleId::KoKr => DialogLocaleStrings {
            open_title: "스프레드시트 열기 — RSpreadsheet",
            save_title: "스프레드시트 저장 — RSpreadsheet",
            export_pdf_title: "벡터 PDF 내보내기 — RSpreadsheet",
            filter_spreadsheets: "스프레드시트 (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV 탭으로 구분 (*.tsv)",
            filter_txt: "구분된 텍스트 (*.txt)",
            filter_all: "모든 파일 (*.*)",
            filter_pdf: "벡터 PDF 문서 (*.pdf)",
        },
        LocaleId::EsEs => DialogLocaleStrings {
            open_title: "Abrir hoja de cálculo — RSpreadsheet",
            save_title: "Guardar hoja de cálculo — RSpreadsheet",
            export_pdf_title: "Exportar PDF vectorial — RSpreadsheet",
            filter_spreadsheets: "Hojas de cálculo (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV delimitado por tabulaciones (*.tsv)",
            filter_txt: "Texto delimitado (*.txt)",
            filter_all: "Todos los archivos (*.*)",
            filter_pdf: "Documento PDF vectorial (*.pdf)",
        },
        LocaleId::FrFr => DialogLocaleStrings {
            open_title: "Ouvrir une feuille de calcul — RSpreadsheet",
            save_title: "Enregistrer la feuille de calcul — RSpreadsheet",
            export_pdf_title: "Exporter en PDF vectoriel — RSpreadsheet",
            filter_spreadsheets: "Feuilles de calcul (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV séparé par tabulations (*.tsv)",
            filter_txt: "Texte délimité (*.txt)",
            filter_all: "Tous les fichiers (*.*)",
            filter_pdf: "Document PDF vectoriel (*.pdf)",
        },
        LocaleId::DeDe => DialogLocaleStrings {
            open_title: "Tabelle öffnen — RSpreadsheet",
            save_title: "Tabelle speichern — RSpreadsheet",
            export_pdf_title: "Vektor-PDF exportieren — RSpreadsheet",
            filter_spreadsheets: "Tabellen (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV tabulatorgetrennt (*.tsv)",
            filter_txt: "Getrennter Text (*.txt)",
            filter_all: "Alle Dateien (*.*)",
            filter_pdf: "Vektor-PDF-Dokument (*.pdf)",
        },
        LocaleId::PtBr => DialogLocaleStrings {
            open_title: "Abrir planilha — RSpreadsheet",
            save_title: "Salvar planilha — RSpreadsheet",
            export_pdf_title: "Exportar PDF vetorial — RSpreadsheet",
            filter_spreadsheets: "Planilhas (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV separado por tabulação (*.tsv)",
            filter_txt: "Texto delimitado (*.txt)",
            filter_all: "Todos os arquivos (*.*)",
            filter_pdf: "Documento PDF vetorial (*.pdf)",
        },
        LocaleId::RuRu => DialogLocaleStrings {
            open_title: "Открыть таблицу — RSpreadsheet",
            save_title: "Сохранить таблицу — RSpreadsheet",
            export_pdf_title: "Экспорт векторного PDF — RSpreadsheet",
            filter_spreadsheets: "Электронные таблицы (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV с разделителями-табуляциями (*.tsv)",
            filter_txt: "Текст с разделителями (*.txt)",
            filter_all: "Все файлы (*.*)",
            filter_pdf: "Векторный документ PDF (*.pdf)",
        },
        LocaleId::ItIt => DialogLocaleStrings {
            open_title: "Apri foglio di calcolo — RSpreadsheet",
            save_title: "Salva foglio di calcolo — RSpreadsheet",
            export_pdf_title: "Esporta PDF vettoriale — RSpreadsheet",
            filter_spreadsheets: "Fogli di calcolo (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV delimitato da tabulazioni (*.tsv)",
            filter_txt: "Testo delimitato (*.txt)",
            filter_all: "Tutti i file (*.*)",
            filter_pdf: "Documento PDF vettoriale (*.pdf)",
        },
        LocaleId::ArSa => DialogLocaleStrings {
            open_title: "فتح جدول البيانات — RSpreadsheet",
            save_title: "حفظ جدول البيانات — RSpreadsheet",
            export_pdf_title: "تصدير PDF متجهي — RSpreadsheet",
            filter_spreadsheets: "جداول البيانات (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV مفصول بعلامات جدولة (*.tsv)",
            filter_txt: "نص مفصول (*.txt)",
            filter_all: "جميع الملفات (*.*)",
            filter_pdf: "مستند PDF متجهي (*.pdf)",
        },
        LocaleId::HiIn => DialogLocaleStrings {
            open_title: "स्प्रेडशीट खोलें — RSpreadsheet",
            save_title: "स्प्रेडशीट सहेजें — RSpreadsheet",
            export_pdf_title: "वेक्टर PDF निर्यात करें — RSpreadsheet",
            filter_spreadsheets: "स्प्रेडशीट (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV टैब-सीमांकित (*.tsv)",
            filter_txt: "सीमांकित पाठ (*.txt)",
            filter_all: "सभी फ़ाइलें (*.*)",
            filter_pdf: "वेक्टर PDF दस्तावेज़ (*.pdf)",
        },
        LocaleId::IdId => DialogLocaleStrings {
            open_title: "Buka Spreadsheet — RSpreadsheet",
            save_title: "Simpan Spreadsheet — RSpreadsheet",
            export_pdf_title: "Ekspor PDF Vektor — RSpreadsheet",
            filter_spreadsheets: "Spreadsheet (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV dipisahkan Tab (*.tsv)",
            filter_txt: "Teks berbatas (*.txt)",
            filter_all: "Semua File (*.*)",
            filter_pdf: "Dokumen PDF Vektor (*.pdf)",
        },
        LocaleId::TrTr => DialogLocaleStrings {
            open_title: "Elektronik Tablo Aç — RSpreadsheet",
            save_title: "Elektronik Tabloyu Kaydet — RSpreadsheet",
            export_pdf_title: "Vektör PDF Dışa Aktar — RSpreadsheet",
            filter_spreadsheets: "Elektronik Tablolar (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV Sekmeyle Ayrılmış (*.tsv)",
            filter_txt: "Ayrılmış Metin (*.txt)",
            filter_all: "Tüm Dosyalar (*.*)",
            filter_pdf: "Vektör PDF Belgesi (*.pdf)",
        },
        LocaleId::ThTh => DialogLocaleStrings {
            open_title: "เปิดสเปรดชีต — RSpreadsheet",
            save_title: "บันทึกสเปรดชีต — RSpreadsheet",
            export_pdf_title: "ส่งออก PDF เวกเตอร์ — RSpreadsheet",
            filter_spreadsheets: "สเปรดชีต (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV คั่นด้วยแท็บ (*.tsv)",
            filter_txt: "ข้อความคั่นคอลัมน์ (*.txt)",
            filter_all: "ไฟล์ทั้งหมด (*.*)",
            filter_pdf: "เอกสาร PDF เวกเตอร์ (*.pdf)",
        },
        LocaleId::PlPl => DialogLocaleStrings {
            open_title: "Otwórz arkusz kalkulacyjny — RSpreadsheet",
            save_title: "Zapisz arkusz kalkulacyjny — RSpreadsheet",
            export_pdf_title: "Eksportuj wektorowy PDF — RSpreadsheet",
            filter_spreadsheets: "Arkusze kalkulacyjne (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV rozdzielany tabulatorami (*.tsv)",
            filter_txt: "Tekst rozdzielany (*.txt)",
            filter_all: "Wszystkie pliki (*.*)",
            filter_pdf: "Dokument PDF wektorowy (*.pdf)",
        },
        LocaleId::UkUa => DialogLocaleStrings {
            open_title: "Відкрити таблицю — RSpreadsheet",
            save_title: "Зберегти таблицю — RSpreadsheet",
            export_pdf_title: "Експорт векторного PDF — RSpreadsheet",
            filter_spreadsheets: "Електронні таблиці (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV з розділювачем табуляції (*.tsv)",
            filter_txt: "Текст з розділювачами (*.txt)",
            filter_all: "Усі файли (*.*)",
            filter_pdf: "Векторний документ PDF (*.pdf)",
        },
        LocaleId::NlNl => DialogLocaleStrings {
            open_title: "Spreadsheet openen — RSpreadsheet",
            save_title: "Spreadsheet opslaan — RSpreadsheet",
            export_pdf_title: "Vector-PDF exporteren — RSpreadsheet",
            filter_spreadsheets: "Spreadsheets (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV tabgescheiden (*.tsv)",
            filter_txt: "Gescheiden tekst (*.txt)",
            filter_all: "Alle bestanden (*.*)",
            filter_pdf: "Vector-PDF-document (*.pdf)",
        },
        LocaleId::BnBd => DialogLocaleStrings {
            open_title: "স্প্রেডশিট খুলুন — RSpreadsheet",
            save_title: "স্প্রেডশিট সংরক্ষণ করুন — RSpreadsheet",
            export_pdf_title: "ভেক্টর PDF রপ্তানি করুন — RSpreadsheet",
            filter_spreadsheets: "স্প্রেডশিট (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV ট্যাব-বিভক্ত (*.tsv)",
            filter_txt: "বিভক্ত পাঠ্য (*.txt)",
            filter_all: "সব ফাইল (*.*)",
            filter_pdf: "ভেক্টর PDF নথি (*.pdf)",
        },
        LocaleId::UrPk => DialogLocaleStrings {
            open_title: "اسپریڈشیٹ کھولیں — RSpreadsheet",
            save_title: "اسپریڈشیٹ محفوظ کریں — RSpreadsheet",
            export_pdf_title: "ویکٹر PDF برآمد کریں — RSpreadsheet",
            filter_spreadsheets: "اسپریڈشیٹس (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV ٹیب سے جدا (*.tsv)",
            filter_txt: "جدا شدہ متن (*.txt)",
            filter_all: "تمام فائلیں (*.*)",
            filter_pdf: "ویکٹر PDF دستاویز (*.pdf)",
        },
        LocaleId::FaIr => DialogLocaleStrings {
            open_title: "باز کردن صفحه‌گسترده — RSpreadsheet",
            save_title: "ذخیره صفحه‌گسترده — RSpreadsheet",
            export_pdf_title: "خروجی PDF برداری — RSpreadsheet",
            filter_spreadsheets: "صفحه‌گسترده‌ها (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV جداشده با تب (*.tsv)",
            filter_txt: "متن جداشده (*.txt)",
            filter_all: "همه فایل‌ها (*.*)",
            filter_pdf: "سند PDF برداری (*.pdf)",
        },
        LocaleId::MsMy => DialogLocaleStrings {
            open_title: "Buka Hamparan — RSpreadsheet",
            save_title: "Simpan Hamparan — RSpreadsheet",
            export_pdf_title: "Eksport PDF Vektor — RSpreadsheet",
            filter_spreadsheets: "Hamparan (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV Dipisahkan Tab (*.tsv)",
            filter_txt: "Teks Terbatas (*.txt)",
            filter_all: "Semua Fail (*.*)",
            filter_pdf: "Dokumen PDF Vektor (*.pdf)",
        },
        LocaleId::FilPh => DialogLocaleStrings {
            open_title: "Buksan ang Spreadsheet — RSpreadsheet",
            save_title: "I-save ang Spreadsheet — RSpreadsheet",
            export_pdf_title: "I-export ang Vector PDF — RSpreadsheet",
            filter_spreadsheets: "Mga Spreadsheet (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV Tab-Delimited (*.tsv)",
            filter_txt: "Delimited Text (*.txt)",
            filter_all: "Lahat ng File (*.*)",
            filter_pdf: "Vector PDF Document (*.pdf)",
        },
        LocaleId::RoRo => DialogLocaleStrings {
            open_title: "Deschide foaie de calcul — RSpreadsheet",
            save_title: "Salvează foaie de calcul — RSpreadsheet",
            export_pdf_title: "Exportă PDF vectorial — RSpreadsheet",
            filter_spreadsheets: "Foi de calcul (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV delimitat prin tab (*.tsv)",
            filter_txt: "Text delimitat (*.txt)",
            filter_all: "Toate fișierele (*.*)",
            filter_pdf: "Document PDF vectorial (*.pdf)",
        },
        LocaleId::CsCz => DialogLocaleStrings {
            open_title: "Otevřít tabulku — RSpreadsheet",
            save_title: "Uložit tabulku — RSpreadsheet",
            export_pdf_title: "Exportovat vektorové PDF — RSpreadsheet",
            filter_spreadsheets: "Tabulky (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV oddělené tabulátory (*.tsv)",
            filter_txt: "Oddělený text (*.txt)",
            filter_all: "Všechny soubory (*.*)",
            filter_pdf: "Vektorový dokument PDF (*.pdf)",
        },
        LocaleId::ElGr => DialogLocaleStrings {
            open_title: "Άνοιγμα υπολογιστικού φύλλου — RSpreadsheet",
            save_title: "Αποθήκευση υπολογιστικού φύλλου — RSpreadsheet",
            export_pdf_title: "Εξαγωγή διανυσματικού PDF — RSpreadsheet",
            filter_spreadsheets: "Υπολογιστικά φύλλα (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV διαχωρισμένο με στηλοθέτη (*.tsv)",
            filter_txt: "Οριοθετημένο κείμενο (*.txt)",
            filter_all: "Όλα τα αρχεία (*.*)",
            filter_pdf: "Διανυσματικό έγγραφο PDF (*.pdf)",
        },
        LocaleId::SvSe => DialogLocaleStrings {
            open_title: "Öppna kalkylblad — RSpreadsheet",
            save_title: "Spara kalkylblad — RSpreadsheet",
            export_pdf_title: "Exportera vektor-PDF — RSpreadsheet",
            filter_spreadsheets: "Kalkylblad (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV tabbavgränsad (*.tsv)",
            filter_txt: "Avgränsad text (*.txt)",
            filter_all: "Alla filer (*.*)",
            filter_pdf: "Vektor-PDF-dokument (*.pdf)",
        },
        LocaleId::HuHu => DialogLocaleStrings {
            open_title: "Munkafüzet megnyitása — RSpreadsheet",
            save_title: "Munkafüzet mentése — RSpreadsheet",
            export_pdf_title: "Vektoros PDF exportálása — RSpreadsheet",
            filter_spreadsheets: "Táblázatok (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV tabulátorral tagolt (*.tsv)",
            filter_txt: "Tagolt szöveg (*.txt)",
            filter_all: "Minden fájl (*.*)",
            filter_pdf: "Vektoros PDF-dokumentum (*.pdf)",
        },
        LocaleId::HeIl => DialogLocaleStrings {
            open_title: "פתח גיליון אלקטרוני — RSpreadsheet",
            save_title: "שמור גיליון אלקטרוני — RSpreadsheet",
            export_pdf_title: "ייצא PDF וקטורי — RSpreadsheet",
            filter_spreadsheets: "גיליונות אלקטרוניים (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV מופרד בטאב (*.tsv)",
            filter_txt: "טקסט מופרד (*.txt)",
            filter_all: "כל הקבצים (*.*)",
            filter_pdf: "מסמך PDF וקטורי (*.pdf)",
        },
        LocaleId::DaDk => DialogLocaleStrings {
            open_title: "Åbn regneark — RSpreadsheet",
            save_title: "Gem regneark — RSpreadsheet",
            export_pdf_title: "Eksporter vektor-PDF — RSpreadsheet",
            filter_spreadsheets: "Regneark (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV tabulatorsepareret (*.tsv)",
            filter_txt: "Afgrænset tekst (*.txt)",
            filter_all: "Alle filer (*.*)",
            filter_pdf: "Vektor-PDF-dokument (*.pdf)",
        },
        LocaleId::EnUs => DialogLocaleStrings {
            open_title: "Open Spreadsheet — RSpreadsheet",
            save_title: "Save Spreadsheet — RSpreadsheet",
            export_pdf_title: "Export Vector PDF — RSpreadsheet",
            filter_spreadsheets: "Spreadsheets (*.xlsx;*.xls;*.csv;*.tsv;*.txt)",
            filter_xlsx: "Excel OpenXML (*.xlsx)",
            filter_xls: "Excel 97-2003 (*.xls)",
            filter_csv: "CSV UTF-8 (*.csv)",
            filter_tsv: "TSV Tab-Delimited (*.tsv)",
            filter_txt: "Delimited Text (*.txt)",
            filter_all: "All Files (*.*)",
            filter_pdf: "Vector PDF Document (*.pdf)",
        },
    }
}

/// Modern Windows COM Open File Dialog (`IFileOpenDialog`) supporting unbounded multi-select for `.xlsx; .xls; .csv`.
/// Intended to be invoked on a dedicated STA worker thread so `tao`'s event loop stays at `0.0%` CPU.
pub fn pick_open_spreadsheet_files(owner_hwnd: Option<isize>, locale: &str) -> Vec<PathBuf> {
    #[cfg(windows)]
    {
        win32_dialogs::open_files_dialog(owner_hwnd, locale)
    }
    #[cfg(not(windows))]
    {
        let _ = (owner_hwnd, locale);
        #[cfg(target_os = "macos")]
        return crate::macos::open_files_dialog(locale);
        #[cfg(not(target_os = "macos"))]
        Vec::new()
    }
}

/// Modern Windows COM Save File Dialog (`IFileSaveDialog`) for `.xlsx` / `.csv` or `.pdf`.
/// Intended to be invoked on a dedicated STA worker thread so `tao`'s event loop stays at `0.0%` CPU.
pub fn pick_save_file(
    owner_hwnd: Option<isize>,
    suggested_file_name: &str,
    pdf_mode: bool,
    locale: &str,
) -> Option<PathBuf> {
    #[cfg(windows)]
    {
        win32_dialogs::save_file_dialog(owner_hwnd, suggested_file_name, pdf_mode, locale)
    }
    #[cfg(not(windows))]
    {
        let _ = (owner_hwnd, suggested_file_name, pdf_mode, locale);
        #[cfg(target_os = "macos")]
        return crate::macos::save_file_dialog(suggested_file_name, pdf_mode, locale);
        #[cfg(not(target_os = "macos"))]
        None
    }
}

/// Brings an existing Win32 window (`hwnd`) out of minimized state and into the foreground when a
/// secondary process forwards file paths over the Single-Instance Named Pipe.
pub fn restore_and_focus_window(hwnd_raw: isize) {
    #[cfg(windows)]
    {
        use windows::Win32::Foundation::HWND;
        use windows::Win32::UI::WindowsAndMessaging::{
            IsIconic, SW_RESTORE, SetForegroundWindow, ShowWindow,
        };
        if hwnd_raw != 0 {
            let hwnd = HWND(hwnd_raw as *mut core::ffi::c_void);
            // SAFETY: `hwnd` is our own active `tao` main window handle on the UI thread.
            unsafe {
                if IsIconic(hwnd).as_bool() {
                    let _ = ShowWindow(hwnd, SW_RESTORE);
                }
                let _ = SetForegroundWindow(hwnd);
            }
        }
    }
    #[cfg(not(windows))]
    {
        let _ = hwnd_raw;
    }
}

/// Brings `hwnd_raw` — or its currently active owned modal dialog (via `GetLastActivePopup`) —
/// to the foreground without stealing focus from an active COM `IFileOpenDialog`/`IFileSaveDialog`.
pub fn focus_window_or_active_popup(hwnd_raw: isize) {
    #[cfg(windows)]
    {
        use windows::Win32::Foundation::HWND;
        use windows::Win32::UI::WindowsAndMessaging::{
            GetLastActivePopup, IsIconic, SW_RESTORE, SetForegroundWindow, ShowWindow,
        };
        if hwnd_raw != 0 {
            let hwnd = HWND(hwnd_raw as *mut core::ffi::c_void);
            // SAFETY: `hwnd` is our own active `tao` main window handle on the UI thread.
            unsafe {
                if IsIconic(hwnd).as_bool() {
                    let _ = ShowWindow(hwnd, SW_RESTORE);
                }
                let popup = GetLastActivePopup(hwnd);
                let target = if !popup.0.is_null() { popup } else { hwnd };
                let _ = SetForegroundWindow(target);
            }
        }
    }
    #[cfg(not(windows))]
    {
        let _ = hwnd_raw;
    }
}

/// When compiled with `#![windows_subsystem = "windows"]`, attaches to the parent interactive
/// console ONLY when `stdout` is not already redirected to a pipe (so `Command::output()` in tests
/// AND interactive `cmd.exe` / PowerShell `--version` / `--help` / `--check-env` both receive output,
/// while Explorer double-click launches never flash a console window!).
pub fn attach_parent_console_for_cli() {
    #[cfg(windows)]
    {
        use windows::Win32::Foundation::INVALID_HANDLE_VALUE;
        use windows::Win32::System::Console::{
            ATTACH_PARENT_PROCESS, AttachConsole, GetStdHandle, STD_OUTPUT_HANDLE,
        };
        // SAFETY: inspects current stdout handle; only attaches parent console if no pipe/handle exists.
        unsafe {
            let out_handle = GetStdHandle(STD_OUTPUT_HANDLE).unwrap_or(INVALID_HANDLE_VALUE);
            if out_handle == INVALID_HANDLE_VALUE || out_handle.0.is_null() {
                let _ = AttachConsole(ATTACH_PARENT_PROCESS);
            }
        }
    }
}

#[cfg(windows)]
mod win32_dialogs {
    use std::ffi::OsString;
    use std::os::windows::ffi::OsStringExt;
    use std::path::PathBuf;

    use windows::Win32::Foundation::HWND;
    use windows::Win32::System::Com::{
        CLSCTX_INPROC_SERVER, COINIT_APARTMENTTHREADED, COINIT_DISABLE_OLE1DDE, CoCreateInstance,
        CoInitializeEx, CoTaskMemFree, CoUninitialize,
    };
    use windows::Win32::UI::Shell::Common::COMDLG_FILTERSPEC;
    use windows::Win32::UI::Shell::{
        FOS_ALLOWMULTISELECT, FOS_FILEMUSTEXIST, FOS_FORCEFILESYSTEM, FOS_NOCHANGEDIR,
        FOS_OVERWRITEPROMPT, FOS_PATHMUSTEXIST, FileOpenDialog, FileSaveDialog, IFileOpenDialog,
        IFileSaveDialog, IShellItem, SIGDN_FILESYSPATH,
    };
    use windows_core::{HSTRING, PCWSTR};

    /// RAII COM STA apartment guard: ensures every successful `CoInitializeEx` (`S_OK` / `S_FALSE`)
    /// is paired with `CoUninitialize` AFTER all COM interface pointers have been dropped.
    struct ComStaGuard {
        should_uninit: bool,
    }

    impl ComStaGuard {
        fn enter() -> Option<Self> {
            // SAFETY: initializes single-threaded COM apartment on the calling dialog worker thread.
            let hr = unsafe {
                CoInitializeEx(None, COINIT_APARTMENTTHREADED | COINIT_DISABLE_OLE1DDE)
            };
            if hr.is_ok() {
                Some(Self {
                    should_uninit: true,
                })
            } else {
                None
            }
        }
    }

    impl Drop for ComStaGuard {
        fn drop(&mut self) {
            if self.should_uninit {
                // SAFETY: matches the successful `CoInitializeEx` call on this thread.
                unsafe {
                    CoUninitialize();
                }
            }
        }
    }

    fn owner_hwnd_opt(owner_hwnd: Option<isize>) -> Option<HWND> {
        owner_hwnd
            .filter(|&h| h != 0)
            .map(|h| HWND(h as *mut core::ffi::c_void))
    }

    fn extract_shell_item_path(item: &IShellItem) -> Option<PathBuf> {
        // SAFETY: `GetDisplayName(SIGDN_FILESYSPATH)` returns a `CoTaskMemAlloc`-allocated UTF-16 string.
        let pwstr = unsafe { item.GetDisplayName(SIGDN_FILESYSPATH).ok()? };
        if pwstr.is_null() {
            return None;
        }
        // SAFETY: `pwstr` is NUL-terminated UTF-16; free unconditionally via `CoTaskMemFree`.
        let path = unsafe {
            let wide = pwstr.as_wide();
            let p = PathBuf::from(OsString::from_wide(wide));
            CoTaskMemFree(Some(pwstr.0 as *const core::ffi::c_void));
            p
        };
        if path.as_os_str().is_empty() {
            None
        } else {
            Some(path)
        }
    }

    pub(super) fn open_files_dialog(owner_hwnd: Option<isize>, locale: &str) -> Vec<PathBuf> {
        let Some(_com_guard) = ComStaGuard::enter() else {
            return Vec::new();
        };
        let strings = super::dialog_strings_for_locale(locale);

        // Inner scope guarantees all COM objects are released BEFORE `ComStaGuard` calls `CoUninitialize`.
        let result = (|| -> windows_core::Result<Vec<PathBuf>> {
            // SAFETY: COM STA initialized by `_com_guard`.
            let dialog: IFileOpenDialog =
                unsafe { CoCreateInstance(&FileOpenDialog, None, CLSCTX_INPROC_SERVER)? };

            let filters_owned: Vec<(HSTRING, HSTRING)> = vec![
                (
                    HSTRING::from(strings.filter_spreadsheets),
                    HSTRING::from("*.xlsx;*.xls;*.csv;*.tsv;*.txt"),
                ),
                (HSTRING::from(strings.filter_xlsx), HSTRING::from("*.xlsx")),
                (HSTRING::from(strings.filter_xls), HSTRING::from("*.xls")),
                (HSTRING::from(strings.filter_csv), HSTRING::from("*.csv")),
                (HSTRING::from(strings.filter_tsv), HSTRING::from("*.tsv")),
                (HSTRING::from(strings.filter_txt), HSTRING::from("*.txt")),
                (HSTRING::from(strings.filter_all), HSTRING::from("*.*")),
            ];
            let specs: Vec<COMDLG_FILTERSPEC> = filters_owned
                .iter()
                .map(|(name, spec)| COMDLG_FILTERSPEC {
                    pszName: PCWSTR::from_raw(name.as_ptr()),
                    pszSpec: PCWSTR::from_raw(spec.as_ptr()),
                })
                .collect();

            let title = HSTRING::from(strings.open_title);

            // SAFETY: `specs` and `title` remain alive for the duration of these synchronous COM calls.
            unsafe {
                dialog.SetFileTypes(&specs)?;
                dialog.SetFileTypeIndex(1)?;
                dialog.SetTitle(PCWSTR::from_raw(title.as_ptr()))?;
                let opts = dialog.GetOptions()?;
                dialog.SetOptions(
                    opts | FOS_ALLOWMULTISELECT
                        | FOS_FILEMUSTEXIST
                        | FOS_PATHMUSTEXIST
                        | FOS_FORCEFILESYSTEM
                        | FOS_NOCHANGEDIR,
                )?;
                dialog.Show(owner_hwnd_opt(owner_hwnd))?;

                let results = dialog.GetResults()?;
                let count = results.GetCount()?;
                let mut paths = Vec::with_capacity(count as usize);
                for idx in 0..count {
                    if let Ok(item) = results.GetItemAt(idx) {
                        if let Some(p) = extract_shell_item_path(&item) {
                            paths.push(p);
                        }
                    }
                }
                Ok(paths)
            }
        })();

        result.unwrap_or_default()
    }

    pub(super) fn save_file_dialog(
        owner_hwnd: Option<isize>,
        suggested_file_name: &str,
        pdf_mode: bool,
        locale: &str,
    ) -> Option<PathBuf> {
        let _com_guard = ComStaGuard::enter()?;
        let strings = super::dialog_strings_for_locale(locale);

        let result = (|| -> windows_core::Result<Option<PathBuf>> {
            // SAFETY: COM STA initialized by `_com_guard`.
            let dialog: IFileSaveDialog =
                unsafe { CoCreateInstance(&FileSaveDialog, None, CLSCTX_INPROC_SERVER)? };

            let (filters_owned, title_str, filter_index, def_ext_str): (
                Vec<(HSTRING, HSTRING)>,
                &str,
                u32,
                &str,
            ) = if pdf_mode {
                (
                    vec![(HSTRING::from(strings.filter_pdf), HSTRING::from("*.pdf"))],
                    strings.export_pdf_title,
                    1,
                    "pdf",
                )
            } else {
                let lower = suggested_file_name.to_ascii_lowercase();
                let (idx, ext) = if lower.ends_with(".csv") {
                    (2, "csv")
                } else if lower.ends_with(".tsv") {
                    (3, "tsv")
                } else if lower.ends_with(".txt") {
                    (4, "txt")
                } else {
                    (1, "xlsx")
                };
                (
                    vec![
                        (HSTRING::from(strings.filter_xlsx), HSTRING::from("*.xlsx")),
                        (HSTRING::from(strings.filter_csv), HSTRING::from("*.csv")),
                        (HSTRING::from(strings.filter_tsv), HSTRING::from("*.tsv")),
                        (HSTRING::from(strings.filter_txt), HSTRING::from("*.txt")),
                    ],
                    strings.save_title,
                    idx,
                    ext,
                )
            };

            let specs: Vec<COMDLG_FILTERSPEC> = filters_owned
                .iter()
                .map(|(name, spec)| COMDLG_FILTERSPEC {
                    pszName: PCWSTR::from_raw(name.as_ptr()),
                    pszSpec: PCWSTR::from_raw(spec.as_ptr()),
                })
                .collect();

            let title = HSTRING::from(title_str);
            let file_name = HSTRING::from(suggested_file_name);
            let def_ext = HSTRING::from(def_ext_str);

            // SAFETY: all HSTRINGs and specs remain alive for the duration of these synchronous COM calls.
            unsafe {
                dialog.SetFileTypes(&specs)?;
                dialog.SetFileTypeIndex(filter_index)?;
                dialog.SetTitle(PCWSTR::from_raw(title.as_ptr()))?;
                if !suggested_file_name.is_empty() {
                    dialog.SetFileName(PCWSTR::from_raw(file_name.as_ptr()))?;
                }
                dialog.SetDefaultExtension(PCWSTR::from_raw(def_ext.as_ptr()))?;
                let opts = dialog.GetOptions()?;
                dialog.SetOptions(
                    opts | FOS_OVERWRITEPROMPT
                        | FOS_PATHMUSTEXIST
                        | FOS_FORCEFILESYSTEM
                        | FOS_NOCHANGEDIR,
                )?;
                dialog.Show(owner_hwnd_opt(owner_hwnd))?;

                let item = dialog.GetResult()?;
                Ok(extract_shell_item_path(&item))
            }
        })();

        result.ok().flatten()
    }
}

#[cfg(test)]
mod tests {
    use super::{is_allowed_external_address, open_address};

    #[test]
    fn allowed_external_address_requires_explicit_colon_after_scheme() {
        for valid in [
            "http://example.com",
            "https://example.com/path?a=1#frag",
            "HTTPS://EXAMPLE.COM",
            "HTTP://localhost:8080",
            "http://[::1]:8080/index.html",
            "https://user@example.com:443/a",
            "mailto:user@example.com",
            "MailTo:team@example.com?subject=Hi",
            "tel:+84901234567",
            "TEL:19001234",
        ] {
            assert!(
                is_allowed_external_address(valid),
                "expected allowed address: {valid:?}"
            );
        }

        for rejected in [
            "",
            "http",
            "https",
            "mailto",
            "tel",
            "HTTP",
            "http:",
            "https:",
            "mailto:",
            "tel:",
            "http:   ",
            "https:\t",
            "http:\r\n",
            "mailto:a@b\r\nBcc:evil@x",
            "mailto: user@example.com",
            "tel: 1234",
            "http:calc.exe",
            "https:example.com",
            "http://",
            "http:///path",
            "http://:8080/path",
            "http://user@/path",
            "http://bad host/path",
            "http://[::1/path",
            "http://example.com\0evil",
            "https://example.com\nfoo",
            " https://example.com",
            "https://example.com ",
            "file:///C:/Windows/System32/cmd.exe",
            "javascript:alert(1)",
            "cmd.exe",
            r"C:\Windows\System32\calc.exe",
            r"\\server\share\payload.exe",
            "ms-msdt:/id",
        ] {
            assert!(
                !is_allowed_external_address(rejected),
                "expected rejected address: {rejected:?}"
            );
        }

        // Rejected addresses must return immediately without invoking the OS shell.
        open_address("http");
        open_address("mailto");
        open_address("tel");
        open_address("http:");
    }
}
