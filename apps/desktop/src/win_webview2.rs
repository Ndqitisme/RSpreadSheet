//! Safe Rust wrapper around Windows WebView2 COM (`ICoreWebView2`, `ICoreWebView2Environment12`,
//! `ICoreWebView2_17`, `ICoreWebView2_16`, `ICoreWebView2_7`, `ICoreWebView2_3`) and native Win32
//! Common File Dialogs (`GetOpenFileNameW` / `GetSaveFileNameW`) & console attachment.
//!
//! Handle lifecycle guarantees (`D3`):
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

/// Maximum file payload transferred via `SharedBuffer` (`128 MiB`, matching `@rspreadsheet/wasm`).
pub const MAX_SHARED_BUFFER_BYTES: usize = 128 * 1024 * 1024;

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
        for (_, (_, tracked)) in self.active.drain() {
            tracked.close_now();
        }
    }

    /// Creates a zero-copy `ICoreWebView2SharedBuffer`, copies `payload` into shared memory,
    /// posts it to JavaScript via `PostSharedBufferToScript` (`READ_ONLY`), and registers it for `.Close()`.
    #[cfg(windows)]
    pub fn post_bytes_to_webview(
        &mut self,
        webview: &wry::WebView,
        tab_id: u64,
        title: &str,
        format_badge: &str,
        payload: &[u8],
    ) -> Result<String, WinWebViewError> {
        use webview2_com::Microsoft::Web::WebView2::Win32::{
            COREWEBVIEW2_SHARED_BUFFER_ACCESS_READ_ONLY, ICoreWebView2_17,
            ICoreWebView2Environment12,
        };
        use windows_core::{HSTRING, Interface, PCWSTR};
        use wry::WebViewExtWindows;

        self.reap_expired(DEFAULT_SHARED_BUFFER_TTL);

        if payload.is_empty() {
            return Err(WinWebViewError::EmptyBuffer);
        }
        if payload.len() > MAX_SHARED_BUFFER_BYTES {
            return Err(WinWebViewError::BufferTooLarge {
                requested: payload.len(),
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

        // SAFETY: `CreateSharedBuffer` allocates a pagefile-backed shared memory section of `payload.len()` bytes.
        let shared_buf = unsafe { env12.CreateSharedBuffer(payload.len() as u64) }.map_err(|e| {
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

        // SAFETY: `CreateSharedBuffer(payload.len())` guarantees at least `payload.len()` writable bytes at `raw_ptr`,
        // non-overlapping with Rust slice `payload`.
        unsafe {
            std::ptr::copy_nonoverlapping(payload.as_ptr(), raw_ptr, payload.len());
        }

        let transfer_id = self.next_transfer_id();
        let meta_json = serde_json::json!({
            "transferId": transfer_id,
            "tabId": tab_id,
            "title": title,
            "formatBadge": format_badge,
            "byteLength": payload.len(),
            "recalculate": false,
        })
        .to_string();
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
}

impl Drop for SharedBufferRegistry {
    fn drop(&mut self) {
        self.close_all();
    }
}

/// Queries the installed Microsoft Edge WebView2 Runtime version string without opening any GUI window.
pub fn detect_webview2_runtime_version() -> Option<String> {
    wry::webview_version().ok()
}

/// Maps `https://<host_name>/` to `folder_path` via `ICoreWebView2_3::SetVirtualHostNameToFolderMapping`
/// (`0 file://` policy).
#[cfg(windows)]
pub fn map_virtual_host_to_folder(
    webview: &wry::WebView,
    host_name: &str,
    folder_path: &Path,
) -> Result<(), WinWebViewError> {
    use webview2_com::Microsoft::Web::WebView2::Win32::{
        COREWEBVIEW2_HOST_RESOURCE_ACCESS_KIND_ALLOW, ICoreWebView2_3,
    };
    use windows_core::{HSTRING, Interface, PCWSTR};
    use wry::WebViewExtWindows;

    let wv3: ICoreWebView2_3 = webview.webview().cast().map_err(|e| WinWebViewError::Com {
        operation: "cast ICoreWebView2_3",
        detail: e.to_string(),
    })?;
    let host_h = HSTRING::from(host_name);
    let folder_h = HSTRING::from(folder_path.as_os_str());

    // SAFETY: `host_h` and `folder_h` are valid NUL-terminated UTF-16 `HSTRING`s alive for the call.
    unsafe {
        wv3.SetVirtualHostNameToFolderMapping(
            PCWSTR::from_raw(host_h.as_ptr()),
            PCWSTR::from_raw(folder_h.as_ptr()),
            COREWEBVIEW2_HOST_RESOURCE_ACCESS_KIND_ALLOW,
        )
        .map_err(|e| WinWebViewError::Com {
            operation: "SetVirtualHostNameToFolderMapping",
            detail: e.to_string(),
        })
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
        let (base_w_mm, base_h_mm) = setup.paper_size.dimensions_mm();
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

/// Native Windows Open File Dialog (`GetOpenFileNameW`) supporting multi-select for `.xlsx; .xls; .csv`.
pub fn pick_open_spreadsheet_files(owner_hwnd: Option<isize>) -> Vec<PathBuf> {
    #[cfg(windows)]
    {
        win32_dialogs::open_files_dialog(owner_hwnd)
    }
    #[cfg(not(windows))]
    {
        let _ = owner_hwnd;
        Vec::new()
    }
}

/// Native Windows Save File Dialog (`GetSaveFileNameW`) for `.xlsx` / `.csv` or `.pdf`.
pub fn pick_save_file(
    owner_hwnd: Option<isize>,
    suggested_file_name: &str,
    pdf_mode: bool,
) -> Option<PathBuf> {
    #[cfg(windows)]
    {
        win32_dialogs::save_file_dialog(owner_hwnd, suggested_file_name, pdf_mode)
    }
    #[cfg(not(windows))]
    {
        let _ = (owner_hwnd, suggested_file_name, pdf_mode);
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
    use std::path::PathBuf;

    use windows::Win32::Foundation::HWND;
    use windows::Win32::UI::Controls::Dialogs::{
        GetOpenFileNameW, GetSaveFileNameW, OFN_ALLOWMULTISELECT, OFN_EXPLORER,
        OFN_FILEMUSTEXIST, OFN_NOCHANGEDIR, OFN_OVERWRITEPROMPT, OFN_PATHMUSTEXIST,
        OPENFILENAMEW,
    };
    use windows_core::{PCWSTR, PWSTR};

    pub(super) fn open_files_dialog(owner_hwnd: Option<isize>) -> Vec<PathBuf> {
        // Double-NUL terminated Win32 filter string
        let filter_raw = "Bảng tính (*.xlsx;*.xls;*.csv)\0*.xlsx;*.xls;*.csv\0Excel OpenXML (*.xlsx)\0*.xlsx\0Excel 97-2003 (*.xls)\0*.xls\0CSV UTF-8 (*.csv)\0*.csv\0Tất cả tệp (*.*)\0*.*\0\0";
        let filter_utf16: Vec<u16> = filter_raw.encode_utf16().collect();
        let title_utf16: Vec<u16> = "Mở bảng tính — RSpreadsheet\0".encode_utf16().collect();

        let mut file_buf = vec![0u16; 32_768];
        let hwnd = HWND(owner_hwnd.unwrap_or(0) as *mut core::ffi::c_void);

        let mut ofn = OPENFILENAMEW {
            lStructSize: std::mem::size_of::<OPENFILENAMEW>() as u32,
            hwndOwner: hwnd,
            lpstrFilter: PCWSTR::from_raw(filter_utf16.as_ptr()),
            nFilterIndex: 1,
            lpstrFile: PWSTR::from_raw(file_buf.as_mut_ptr()),
            nMaxFile: file_buf.len() as u32,
            lpstrTitle: PCWSTR::from_raw(title_utf16.as_ptr()),
            Flags: OFN_EXPLORER
                | OFN_ALLOWMULTISELECT
                | OFN_FILEMUSTEXIST
                | OFN_PATHMUSTEXIST
                | OFN_NOCHANGEDIR,
            ..Default::default()
        };

        // SAFETY: `ofn` buffers outlive `GetOpenFileNameW` and `nMaxFile` matches `file_buf.len()`.
        let ok = unsafe { GetOpenFileNameW(&mut ofn).as_bool() };
        if !ok {
            return Vec::new();
        }

        parse_multiselect_utf16_buffer(&file_buf)
    }

    pub(super) fn save_file_dialog(
        owner_hwnd: Option<isize>,
        suggested_file_name: &str,
        pdf_mode: bool,
    ) -> Option<PathBuf> {
        let (filter_raw, title_raw, def_ext_raw) = if pdf_mode {
            (
                "Tài liệu PDF Vector (*.pdf)\0*.pdf\0\0",
                "Xuất PDF Vector — RSpreadsheet\0",
                "pdf\0",
            )
        } else {
            (
                "Excel OpenXML (*.xlsx)\0*.xlsx\0CSV UTF-8 (*.csv)\0*.csv\0\0",
                "Lưu bảng tính — RSpreadsheet\0",
                "xlsx\0",
            )
        };

        let filter_utf16: Vec<u16> = filter_raw.encode_utf16().collect();
        let title_utf16: Vec<u16> = title_raw.encode_utf16().collect();
        let def_ext_utf16: Vec<u16> = def_ext_raw.encode_utf16().collect();

        let mut file_buf = vec![0u16; 4_096];
        for (idx, u) in suggested_file_name.encode_utf16().enumerate() {
            if idx + 1 >= file_buf.len() {
                break;
            }
            file_buf[idx] = u;
        }

        let hwnd = HWND(owner_hwnd.unwrap_or(0) as *mut core::ffi::c_void);
        let mut ofn = OPENFILENAMEW {
            lStructSize: std::mem::size_of::<OPENFILENAMEW>() as u32,
            hwndOwner: hwnd,
            lpstrFilter: PCWSTR::from_raw(filter_utf16.as_ptr()),
            nFilterIndex: 1,
            lpstrFile: PWSTR::from_raw(file_buf.as_mut_ptr()),
            nMaxFile: file_buf.len() as u32,
            lpstrTitle: PCWSTR::from_raw(title_utf16.as_ptr()),
            lpstrDefExt: PCWSTR::from_raw(def_ext_utf16.as_ptr()),
            Flags: OFN_EXPLORER | OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST | OFN_NOCHANGEDIR,
            ..Default::default()
        };

        // SAFETY: `ofn` pointers and buffer capacities remain valid for the modal call.
        let ok = unsafe { GetSaveFileNameW(&mut ofn).as_bool() };
        if !ok {
            return None;
        }

        let nul_pos = file_buf
            .iter()
            .position(|&c| c == 0)
            .unwrap_or(file_buf.len());
        if nul_pos == 0 {
            return None;
        }
        Some(PathBuf::from(String::from_utf16_lossy(&file_buf[..nul_pos])))
    }

    fn parse_multiselect_utf16_buffer(buf: &[u16]) -> Vec<PathBuf> {
        let mut parts: Vec<String> = Vec::new();
        let mut start = 0usize;
        for i in 0..buf.len() {
            if buf[i] == 0 {
                if i == start {
                    break; // Double-NUL end
                }
                parts.push(String::from_utf16_lossy(&buf[start..i]));
                start = i + 1;
            }
        }
        if parts.is_empty() {
            Vec::new()
        } else if parts.len() == 1 {
            vec![PathBuf::from(&parts[0])]
        } else {
            let dir = PathBuf::from(&parts[0]);
            parts[1..].iter().map(|name| dir.join(name)).collect()
        }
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
