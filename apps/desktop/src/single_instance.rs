//! Single-Instance coordinator using Windows Named Pipes (`\\.\pipe\RSpreadsheet.SingleInstance.<UserTag>`).
//!
//! When a user double-clicks a second `.csv` / `.xls` / `.xlsx` file in Windows Explorer:
//! 1. The new process detects the existing primary Named Pipe, forwards the UTF-8 JSON file list
//!    in `< 15 ms`, awaits a 3-byte `"OK\n"` acknowledgement, closes its handle cleanly, and exits.
//! 2. The primary process wakes its single `tao` window / single `CoreWebView2Environment` and
//!    opens the forwarded files as new Tabs without duplicating WebView2 browser processes.

use std::env;
use std::fmt;
use std::sync::Arc;
use std::sync::atomic::{AtomicBool, Ordering};
use std::thread::JoinHandle;
use std::time::Duration;

use serde::{Deserialize, Serialize};

/// Maximum UTF-8 JSON payload accepted over the single-instance pipe (`256 KiB` — ample for hundreds of long Win32 paths).
pub const MAX_SINGLE_INSTANCE_PAYLOAD_BYTES: usize = 256 * 1024;

/// Prefix for the per-user Windows Named Pipe.
pub const PIPE_NAME_PREFIX: &str = r"\\.\pipe\RSpreadsheet.SingleInstance.";

/// UTF-8 JSON message forwarded from a secondary launcher process to the primary window.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SingleInstancePayload {
    /// UTF-8 file paths (`.csv`, `.xls`, `.xlsx`) to open as tabs in the primary window.
    pub files: Vec<String>,
    /// Working directory of the secondary process for resolving relative paths.
    pub cwd: Option<String>,
    /// Whether the primary window should restore & bring itself to the foreground.
    pub activate: bool,
}

impl SingleInstancePayload {
    pub fn from_paths(files: Vec<String>) -> Self {
        let cwd = env::current_dir()
            .ok()
            .map(|p| p.to_string_lossy().into_owned());
        Self {
            files,
            cwd,
            activate: true,
        }
    }
}

/// Outcome of [`try_acquire_or_forward`].
pub enum SingleInstanceOutcome {
    /// No existing instance was running; this process now owns the primary [`SingleInstanceServer`].
    Primary(SingleInstanceServer),
    /// An existing primary instance accepted our [`SingleInstancePayload`]; caller should exit `0`.
    ForwardedToPrimary,
}

/// Actionable error from single-instance IPC operations.
#[derive(Debug)]
pub enum SingleInstanceError {
    InvalidPipeName(String),
    PayloadTooLarge(usize),
    Json(String),
    Io(String),
}

impl fmt::Display for SingleInstanceError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::InvalidPipeName(msg) => write!(f, "Invalid single-instance pipe name: {msg}"),
            Self::PayloadTooLarge(len) => write!(
                f,
                "Single-instance payload ({len} bytes) exceeds {MAX_SINGLE_INSTANCE_PAYLOAD_BYTES} byte limit"
            ),
            Self::Json(msg) => write!(f, "Single-instance JSON serialization error: {msg}"),
            Self::Io(msg) => write!(f, "Single-instance IPC transport error: {msg}"),
        }
    }
}

impl std::error::Error for SingleInstanceError {}

/// Computes the canonical per-user pipe name `\\.\pipe\RSpreadsheet.SingleInstance.<UserTag>`
/// on Windows (using the current process user SID when available, falling back to sanitized `USERNAME`).
pub fn default_pipe_name() -> String {
    let tag = current_user_tag();
    #[cfg(windows)]
    {
        format!("{PIPE_NAME_PREFIX}{tag}")
    }
    #[cfg(not(windows))]
    {
        let base = env::var("XDG_RUNTIME_DIR").unwrap_or_else(|_| "/tmp".to_string());
        format!("{base}/rspreadsheet-single-instance-{tag}.sock")
    }
}

/// Returns a sanitized alphanumeric/hyphen per-user identifier (`S-1-5-21-...` on Windows).
pub fn current_user_tag() -> String {
    #[cfg(windows)]
    {
        if let Some(sid) = win32_imp::query_current_user_sid_string() {
            let clean = sanitize_tag(&sid);
            if !clean.is_empty() {
                return clean;
            }
        }
    }
    let raw = env::var("USERNAME")
        .or_else(|_| env::var("USER"))
        .unwrap_or_else(|_| "default".to_string());
    let clean = sanitize_tag(&raw);
    if clean.is_empty() {
        "default".to_string()
    } else {
        clean
    }
}

fn sanitize_tag(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len().min(96));
    for ch in raw.chars() {
        if out.len() >= 96 {
            break;
        }
        if ch.is_ascii_alphanumeric() || ch == '-' || ch == '_' {
            out.push(ch);
        } else {
            out.push('_');
        }
    }
    out
}

/// Running primary single-instance listener; shuts down cleanly and releases all OS handles on [`Drop`].
pub struct SingleInstanceServer {
    pipe_name: String,
    shutdown_flag: Arc<AtomicBool>,
    #[cfg(windows)]
    shutdown_event: Arc<win32_imp::OwnedEventHandle>,
    listener_thread: Option<JoinHandle<()>>,
}

impl fmt::Debug for SingleInstanceServer {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("SingleInstanceServer")
            .field("pipe_name", &self.pipe_name)
            .finish()
    }
}

impl SingleInstanceServer {
    /// Starts a primary Named Pipe server on an explicit `pipe_name` (ideal for isolated parallel tests).
    pub fn start<F>(pipe_name: &str, on_payload: F) -> Result<Self, SingleInstanceError>
    where
        F: Fn(SingleInstancePayload) + Send + Sync + 'static,
    {
        #[cfg(windows)]
        {
            win32_imp::start_named_pipe_server(pipe_name, Arc::new(on_payload))
        }
        #[cfg(not(windows))]
        {
            fallback_imp::start_fallback_server(pipe_name, Arc::new(on_payload))
        }
    }

    /// Bound pipe / socket path.
    #[inline]
    pub fn pipe_name(&self) -> &str {
        &self.pipe_name
    }

    /// Signals the listener thread and any active client workers to cancel pending Overlapped I/O,
    /// disconnect cleanly, and joins all threads so zero OS handles or threads leak (`D3`).
    pub fn shutdown(&mut self) {
        if self.shutdown_flag.swap(true, Ordering::AcqRel) {
            if let Some(handle) = self.listener_thread.take() {
                let _ = handle.join();
            }
            return;
        }

        #[cfg(windows)]
        self.shutdown_event.signal();
        // The listener waits in `accept`; a connection wakes it so it can see the flag.
        #[cfg(not(windows))]
        let _ = std::os::unix::net::UnixStream::connect(&self.pipe_name);

        if let Some(handle) = self.listener_thread.take() {
            let _ = handle.join();
        }
    }
}

impl Drop for SingleInstanceServer {
    fn drop(&mut self) {
        self.shutdown();
    }
}

/// Queries the live Win32 DACL SDDL string of an active Named Pipe via `GetSecurityInfo`
/// (used by security regression tests to prove `0` `Everyone (WD)` and `0` `Anonymous (AN)` ACEs).
#[cfg(windows)]
pub fn query_pipe_dacl_sddl(pipe_name: &str) -> Result<String, SingleInstanceError> {
    win32_imp::query_pipe_dacl_sddl(pipe_name)
}

/// Sends `payload` as UTF-8 JSON to an active primary [`SingleInstanceServer`] on `pipe_name`
/// within `timeout`.
pub fn forward_to_primary(
    pipe_name: &str,
    payload: &SingleInstancePayload,
    timeout: Duration,
) -> Result<(), SingleInstanceError> {
    let json = serde_json::to_vec(payload).map_err(|e| SingleInstanceError::Json(e.to_string()))?;
    if json.len() > MAX_SINGLE_INSTANCE_PAYLOAD_BYTES {
        return Err(SingleInstanceError::PayloadTooLarge(json.len()));
    }

    #[cfg(windows)]
    {
        win32_imp::send_payload_over_pipe(pipe_name, &json, timeout)
    }
    #[cfg(not(windows))]
    {
        fallback_imp::send_payload_fallback(pipe_name, &json, timeout)
    }
}

/// Atomically claims primary ownership of `pipe_name`, or if another primary instance already owns
/// `pipe_name`, forwards `payload` to it in `< 15 ms` (retrying transient `ERROR_PIPE_BUSY` or
/// primary startup/teardown races without spawning duplicate windows).
pub fn try_acquire_or_forward<F>(
    pipe_name: &str,
    payload: &SingleInstancePayload,
    on_payload: F,
) -> Result<SingleInstanceOutcome, SingleInstanceError>
where
    F: Fn(SingleInstancePayload) + Send + Sync + 'static,
{
    let callback: Arc<dyn Fn(SingleInstancePayload) + Send + Sync + 'static> = Arc::new(on_payload);
    let mut last_err: Option<SingleInstanceError> = None;

    for attempt in 0..5 {
        let cb_clone = Arc::clone(&callback);
        let start_res = {
            #[cfg(windows)]
            {
                win32_imp::start_named_pipe_server(pipe_name, cb_clone)
            }
            #[cfg(not(windows))]
            {
                fallback_imp::start_fallback_server(pipe_name, cb_clone)
            }
        };

        match start_res {
            Ok(server) => return Ok(SingleInstanceOutcome::Primary(server)),
            Err(err @ SingleInstanceError::InvalidPipeName(_))
            | Err(err @ SingleInstanceError::PayloadTooLarge(_)) => return Err(err),
            Err(primary_err) => {
                match forward_to_primary(pipe_name, payload, Duration::from_millis(750)) {
                    Ok(()) => return Ok(SingleInstanceOutcome::ForwardedToPrimary),
                    Err(fwd_err) => {
                        last_err = Some(SingleInstanceError::Io(format!(
                            "primary acquire failed ({primary_err}); forward failed ({fwd_err})"
                        )));
                        if attempt < 4 {
                            std::thread::sleep(Duration::from_millis(35));
                        }
                    }
                }
            }
        }
    }

    Err(last_err.unwrap_or_else(|| {
        SingleInstanceError::Io("unable to acquire or forward to single-instance pipe".to_string())
    }))
}

#[cfg(windows)]
mod win32_imp {
    use std::ffi::c_void;
    use std::sync::Arc;
    use std::sync::atomic::{AtomicBool, Ordering};
    use std::thread::{self, JoinHandle};
    use std::time::{Duration, Instant};

    use windows::Win32::Foundation::{
        CloseHandle, ERROR_BROKEN_PIPE, ERROR_IO_PENDING, ERROR_MORE_DATA, ERROR_PIPE_BUSY,
        ERROR_PIPE_CONNECTED, GENERIC_READ, GENERIC_WRITE, GetLastError, HANDLE, HLOCAL,
        INVALID_HANDLE_VALUE, LocalFree, WAIT_OBJECT_0, WAIT_TIMEOUT, WIN32_ERROR,
    };
    use windows::Win32::Security::Authorization::{
        ConvertSecurityDescriptorToStringSecurityDescriptorW, ConvertSidToStringSidW,
        ConvertStringSecurityDescriptorToSecurityDescriptorW, GetSecurityInfo, SDDL_REVISION_1,
        SE_KERNEL_OBJECT,
    };
    use windows::Win32::Security::{
        DACL_SECURITY_INFORMATION, GetTokenInformation, PSECURITY_DESCRIPTOR, SECURITY_ATTRIBUTES,
        TOKEN_QUERY, TOKEN_USER, TokenUser,
    };
    use windows::Win32::Storage::FileSystem::{
        CreateFileW, FILE_FLAG_FIRST_PIPE_INSTANCE, FILE_FLAG_OVERLAPPED, FILE_SHARE_NONE,
        FILE_SHARE_READ, FILE_SHARE_WRITE, OPEN_EXISTING, PIPE_ACCESS_DUPLEX, ReadFile, WriteFile,
    };
    use windows::Win32::System::IO::{CancelIoEx, GetOverlappedResult, OVERLAPPED};
    use windows::Win32::System::Pipes::{
        ConnectNamedPipe, CreateNamedPipeW, DisconnectNamedPipe, PIPE_READMODE_MESSAGE,
        PIPE_REJECT_REMOTE_CLIENTS, PIPE_TYPE_MESSAGE, PIPE_UNLIMITED_INSTANCES, PIPE_WAIT,
        SetNamedPipeHandleState, WaitNamedPipeW,
    };
    use windows::Win32::System::Threading::{
        CreateEventW, GetCurrentProcess, INFINITE, OpenProcessToken, ResetEvent, SetEvent,
        WaitForMultipleObjects, WaitForSingleObject,
    };
    use windows::core::{PCWSTR, PWSTR};

    use super::{
        MAX_SINGLE_INSTANCE_PAYLOAD_BYTES, PIPE_NAME_PREFIX, SingleInstanceError,
        SingleInstancePayload, SingleInstanceServer,
    };

    const ACK_BYTES: &[u8; 3] = b"OK\n";
    const PIPE_BUFFER_SIZE: u32 = 64 * 1024;
    /// Maximum total time a connected Named Pipe client may take to transmit its JSON payload
    /// before Overlapped I/O cancels and disconnects it (preventing silent-client Local DoS).
    const CLIENT_READ_TIMEOUT: Duration = Duration::from_millis(500);
    const CLIENT_WRITE_ACK_TIMEOUT: Duration = Duration::from_millis(250);
    const CLIENT_EOF_DRAIN_TIMEOUT: Duration = Duration::from_millis(100);
    const MAX_CONCURRENT_CLIENT_WORKERS: usize = 16;
    /// Concurrent Overlapped listening pipe instances maintained at all times so back-to-back or
    /// burst client connections (e.g. DACL inspection, rapid Explorer double-clicks, silent-client
    /// bursts) never hit a zero-listener `ERROR_PIPE_BUSY` window.
    const LISTENER_SLOT_COUNT: usize = 6;
    const ACCESS_READ_CONTROL: u32 = 0x0002_0000;

    /// RAII wrapper guaranteeing `CloseHandle` on all paths (zero Win32 handle leaks — `D3`).
    struct OwnedPipeHandle(HANDLE);

    // SAFETY: Win32 Named Pipe / Token `HANDLE` is an opaque process handle table index transferable across threads.
    unsafe impl Send for OwnedPipeHandle {}

    impl Drop for OwnedPipeHandle {
        fn drop(&mut self) {
            if !self.0.is_invalid() && !self.0.0.is_null() {
                // SAFETY: `self.0` is an owned valid kernel handle closed once on drop.
                unsafe {
                    let _ = CloseHandle(self.0);
                }
            }
        }
    }

    /// Thread-safe RAII Win32 manual-reset Event handle used for Overlapped I/O & instant shutdown wakeup.
    pub(super) struct OwnedEventHandle(HANDLE);

    // SAFETY: Win32 Event kernel `HANDLE` is thread-safe for `SetEvent` / `WaitForMultipleObjects`.
    unsafe impl Send for OwnedEventHandle {}
    unsafe impl Sync for OwnedEventHandle {}

    impl OwnedEventHandle {
        fn new_manual_reset(initial_state: bool) -> Result<Self, SingleInstanceError> {
            // SAFETY: creates an unnamed manual-reset Win32 Event kernel object.
            let h = unsafe { CreateEventW(None, true, initial_state, PCWSTR::null()) }
                .map_err(|e| SingleInstanceError::Io(format!("CreateEventW failed: {e}")))?;
            if h.is_invalid() || h.0.is_null() {
                return Err(SingleInstanceError::Io(
                    "CreateEventW returned invalid handle".to_string(),
                ));
            }
            Ok(Self(h))
        }

        #[inline]
        fn reset(&self) {
            // SAFETY: `self.0` is a valid Event handle.
            unsafe {
                let _ = ResetEvent(self.0);
            }
        }

        #[inline]
        pub(super) fn signal(&self) {
            // SAFETY: `self.0` is a valid Event handle.
            unsafe {
                let _ = SetEvent(self.0);
            }
        }
    }

    impl Drop for OwnedEventHandle {
        fn drop(&mut self) {
            if !self.0.is_invalid() && !self.0.0.is_null() {
                // SAFETY: `self.0` is closed once when dropped.
                unsafe {
                    let _ = CloseHandle(self.0);
                }
            }
        }
    }

    /// RAII wrapper around a `LocalAlloc`-allocated Win32 `PSECURITY_DESCRIPTOR` compiled from SDDL.
    struct OwnedSecurityDescriptor(PSECURITY_DESCRIPTOR);

    // SAFETY: immutable self-relative security descriptor buffer is read-only after creation and freed once on `Drop`.
    unsafe impl Send for OwnedSecurityDescriptor {}
    unsafe impl Sync for OwnedSecurityDescriptor {}

    impl OwnedSecurityDescriptor {
        /// Builds a strict Protected DACL (`D:P`) granting access ONLY to:
        /// - `SY` (`NT AUTHORITY\SYSTEM`)
        /// - `BA` (`BUILTIN\Administrators`)
        /// - `<CurrentUserSID>`
        ///
        /// Explicitly excludes `Everyone (WD)` and `Anonymous (AN)`.
        fn for_current_user_only() -> Result<Self, SingleInstanceError> {
            let user_sid = query_current_user_sid_string().ok_or_else(|| {
                SingleInstanceError::Io(
                    "failed to query current user SID for Named Pipe DACL".to_string(),
                )
            })?;
            let sddl = format!("D:P(A;;GA;;;SY)(A;;GA;;;BA)(A;;GA;;;{user_sid})");
            let wide_sddl = encode_wide_nul(&sddl);
            let mut p_sd = PSECURITY_DESCRIPTOR::default();

            // SAFETY: `wide_sddl` is NUL-terminated UTF-16; on success Windows allocates `p_sd` via `LocalAlloc`.
            unsafe {
                ConvertStringSecurityDescriptorToSecurityDescriptorW(
                    PCWSTR::from_raw(wide_sddl.as_ptr()),
                    SDDL_REVISION_1,
                    &mut p_sd,
                    None,
                )
                .map_err(|e| {
                    SingleInstanceError::Io(format!(
                        "ConvertStringSecurityDescriptorToSecurityDescriptorW failed: {e}"
                    ))
                })?;
            }

            if p_sd.0.is_null() {
                return Err(SingleInstanceError::Io(
                    "compiled security descriptor pointer is null".to_string(),
                ));
            }
            Ok(Self(p_sd))
        }
    }

    impl Drop for OwnedSecurityDescriptor {
        fn drop(&mut self) {
            if !self.0.0.is_null() {
                // SAFETY: `self.0` was allocated by `ConvertStringSecurityDescriptorToSecurityDescriptorW`.
                unsafe {
                    let _ = LocalFree(Some(HLOCAL(self.0.0)));
                }
            }
        }
    }

    fn encode_wide_nul(s: &str) -> Vec<u16> {
        s.encode_utf16().chain(std::iter::once(0)).collect()
    }

    fn validate_pipe_name(pipe_name: &str) -> Result<Vec<u16>, SingleInstanceError> {
        if !pipe_name.starts_with(r"\\.\pipe\") || pipe_name.len() <= r"\\.\pipe\".len() {
            return Err(SingleInstanceError::InvalidPipeName(format!(
                "expected Win32 pipe path starting with '\\\\.\\pipe\\', got {pipe_name:?} (standard prefix is {PIPE_NAME_PREFIX:?})"
            )));
        }
        if pipe_name.contains('\0') {
            return Err(SingleInstanceError::InvalidPipeName(
                "pipe name must not contain NUL characters".to_string(),
            ));
        }
        Ok(encode_wide_nul(pipe_name))
    }

    fn create_pipe_instance(
        wide_name: &[u16],
        first_instance_only: bool,
        sec_desc: &OwnedSecurityDescriptor,
    ) -> Result<OwnedPipeHandle, SingleInstanceError> {
        let mut open_mode = PIPE_ACCESS_DUPLEX | FILE_FLAG_OVERLAPPED;
        if first_instance_only {
            open_mode |= FILE_FLAG_FIRST_PIPE_INSTANCE;
        }
        let pipe_mode =
            PIPE_TYPE_MESSAGE | PIPE_READMODE_MESSAGE | PIPE_WAIT | PIPE_REJECT_REMOTE_CLIENTS;

        let sec_attrs = SECURITY_ATTRIBUTES {
            nLength: std::mem::size_of::<SECURITY_ATTRIBUTES>() as u32,
            lpSecurityDescriptor: sec_desc.0.0,
            bInheritHandle: false.into(),
        };

        // SAFETY: `wide_name` and `sec_attrs` (backed by `sec_desc`) remain valid across `CreateNamedPipeW`.
        let handle = unsafe {
            CreateNamedPipeW(
                PCWSTR::from_raw(wide_name.as_ptr()),
                open_mode,
                pipe_mode,
                PIPE_UNLIMITED_INSTANCES,
                PIPE_BUFFER_SIZE,
                PIPE_BUFFER_SIZE,
                50,
                Some(&sec_attrs),
            )
        };

        if handle == INVALID_HANDLE_VALUE || handle.is_invalid() {
            // SAFETY: reads thread-local Win32 error immediately after `CreateNamedPipeW`.
            let err = unsafe { GetLastError() };
            return Err(SingleInstanceError::Io(format!(
                "CreateNamedPipeW failed (Win32 error {:?})",
                err
            )));
        }

        Ok(OwnedPipeHandle(handle))
    }

    #[derive(Clone, Copy, PartialEq, Eq)]
    enum OverlappedWaitOutcome {
        Signaled,
        Shutdown,
        TimedOut,
        Failed,
    }

    fn wait_overlapped(
        io_event: HANDLE,
        shutdown_event: Option<HANDLE>,
        deadline: Option<Instant>,
    ) -> OverlappedWaitOutcome {
        let wait_ms = match deadline {
            Some(dl) => {
                let now = Instant::now();
                if now >= dl {
                    return OverlappedWaitOutcome::TimedOut;
                }
                dl.saturating_duration_since(now)
                    .as_millis()
                    .clamp(1, u32::MAX as u128) as u32
            }
            None => INFINITE,
        };

        if let Some(stop_ev) = shutdown_event {
            let handles = [io_event, stop_ev];
            // SAFETY: both `io_event` and `stop_ev` are valid open Event handles.
            let res = unsafe { WaitForMultipleObjects(&handles, false, wait_ms) };
            if res == WAIT_OBJECT_0 {
                OverlappedWaitOutcome::Signaled
            } else if res.0 == WAIT_OBJECT_0.0 + 1 {
                OverlappedWaitOutcome::Shutdown
            } else if res == WAIT_TIMEOUT {
                OverlappedWaitOutcome::TimedOut
            } else {
                OverlappedWaitOutcome::Failed
            }
        } else {
            // SAFETY: `io_event` is a valid open Event handle.
            let res = unsafe { WaitForSingleObject(io_event, wait_ms) };
            if res == WAIT_OBJECT_0 {
                OverlappedWaitOutcome::Signaled
            } else if res == WAIT_TIMEOUT {
                OverlappedWaitOutcome::TimedOut
            } else {
                OverlappedWaitOutcome::Failed
            }
        }
    }

    /// Cancels an in-flight Overlapped operation and blocks until the kernel has completely released
    /// references to `ov` and any stack I/O buffer (`bwait = true`), preventing stack use-after-free.
    unsafe fn cancel_and_drain_overlapped(handle: HANDLE, ov: &OVERLAPPED) {
        let _ = unsafe { CancelIoEx(handle, Some(ov)) };
        let mut transferred = 0u32;
        let _ = unsafe { GetOverlappedResult(handle, ov, &mut transferred, true) };
    }

    struct AcceptSlot {
        pipe: OwnedPipeHandle,
        accept_event: OwnedEventHandle,
        ov: Box<OVERLAPPED>,
        pending: bool,
    }

    pub(super) fn start_named_pipe_server(
        pipe_name: &str,
        on_payload: Arc<dyn Fn(SingleInstancePayload) + Send + Sync + 'static>,
    ) -> Result<SingleInstanceServer, SingleInstanceError> {
        let wide_name = validate_pipe_name(pipe_name)?;
        let sec_desc = Arc::new(OwnedSecurityDescriptor::for_current_user_only()?);
        // Claim atomic primary ownership with `FILE_FLAG_FIRST_PIPE_INSTANCE` + explicit user-only DACL.
        let initial_pipe = create_pipe_instance(&wide_name, true, &sec_desc)?;

        // Pre-create standby listening pipe instances BEFORE returning so immediate/burst client
        // connections never encounter a zero-listener `ERROR_PIPE_BUSY` race.
        let mut initial_pipes = Vec::with_capacity(LISTENER_SLOT_COUNT);
        initial_pipes.push(initial_pipe);
        for _ in 1..LISTENER_SLOT_COUNT {
            initial_pipes.push(create_pipe_instance(&wide_name, false, &sec_desc)?);
        }

        let shutdown_flag = Arc::new(AtomicBool::new(false));
        let shutdown_event = Arc::new(OwnedEventHandle::new_manual_reset(false)?);

        let thread_shutdown = Arc::clone(&shutdown_flag);
        let thread_stop_ev = Arc::clone(&shutdown_event);
        let thread_sec_desc = Arc::clone(&sec_desc);
        let owned_name = pipe_name.to_string();

        let listener_thread = thread::Builder::new()
            .name("rs-single-instance".to_string())
            .spawn(move || {
                let mut slots: Vec<AcceptSlot> = Vec::with_capacity(initial_pipes.len());
                for pipe in initial_pipes {
                    let Ok(accept_event) = OwnedEventHandle::new_manual_reset(false) else {
                        return;
                    };
                    let ov = Box::new(OVERLAPPED {
                        hEvent: accept_event.0,
                        ..Default::default()
                    });
                    slots.push(AcceptSlot {
                        pipe,
                        accept_event,
                        ov,
                        pending: false,
                    });
                }

                let mut client_workers: Vec<JoinHandle<()>> = Vec::new();

                let reap_finished_workers = |workers: &mut Vec<JoinHandle<()>>| {
                    let mut active = Vec::with_capacity(workers.len());
                    for jh in workers.drain(..) {
                        if jh.is_finished() {
                            let _ = jh.join();
                        } else {
                            active.push(jh);
                        }
                    }
                    *workers = active;
                };

                let dispatch_connected =
                    |connected_pipe: OwnedPipeHandle, workers: &mut Vec<JoinHandle<()>>| {
                        reap_finished_workers(workers);
                        if workers.len() < MAX_CONCURRENT_CLIENT_WORKERS {
                            let cb = Arc::clone(&on_payload);
                            let stop_ev = Arc::clone(&thread_stop_ev);
                            if let Ok(jh) = thread::Builder::new()
                                .name("rs-pipe-worker".to_string())
                                .spawn(move || {
                                    handle_connected_client_overlapped(
                                        connected_pipe,
                                        &cb,
                                        stop_ev.0,
                                    );
                                })
                            {
                                workers.push(jh);
                            }
                        } else {
                            // Excess concurrent clients: disconnect immediately so legitimate traffic stays fast.
                            // SAFETY: `connected_pipe.0` is a connected server pipe handle.
                            unsafe {
                                let _ = DisconnectNamedPipe(connected_pipe.0);
                            }
                            drop(connected_pipe);
                        }
                    };

                'accept_loop: loop {
                    reap_finished_workers(&mut client_workers);

                    if thread_shutdown.load(Ordering::Acquire) || slots.is_empty() {
                        break;
                    }

                    // Arm Overlapped `ConnectNamedPipe` on every slot not currently pending.
                    let mut slot_idx = 0usize;
                    while slot_idx < slots.len() {
                        if thread_shutdown.load(Ordering::Acquire) {
                            break 'accept_loop;
                        }
                        if slots[slot_idx].pending {
                            slot_idx += 1;
                            continue;
                        }

                        slots[slot_idx].accept_event.reset();
                        *slots[slot_idx].ov = OVERLAPPED {
                            hEvent: slots[slot_idx].accept_event.0,
                            ..Default::default()
                        };

                        // SAFETY: `pipe.0` was opened with `FILE_FLAG_OVERLAPPED`; `ov` is heap-allocated
                        // (`Box<OVERLAPPED>`) and stays valid until completion or `cancel_and_drain_overlapped`.
                        let connect_res = unsafe {
                            ConnectNamedPipe(
                                slots[slot_idx].pipe.0,
                                Some(slots[slot_idx].ov.as_mut()),
                            )
                        };
                        match connect_res {
                            Ok(()) => {
                                // Client connected synchronously: replenish listening slot BEFORE dispatching worker.
                                if let Ok(replacement) =
                                    create_pipe_instance(&wide_name, false, &thread_sec_desc)
                                {
                                    let connected =
                                        std::mem::replace(&mut slots[slot_idx].pipe, replacement);
                                    dispatch_connected(connected, &mut client_workers);
                                } else {
                                    let connected = slots.swap_remove(slot_idx).pipe;
                                    dispatch_connected(connected, &mut client_workers);
                                }
                            }
                            Err(win_err) => {
                                // SAFETY: reads thread-local Win32 error immediately after `ConnectNamedPipe`.
                                let last = unsafe { GetLastError() };
                                if last == ERROR_PIPE_CONNECTED
                                    || win_err.code() == ERROR_PIPE_CONNECTED.to_hresult()
                                {
                                    if let Ok(replacement) =
                                        create_pipe_instance(&wide_name, false, &thread_sec_desc)
                                    {
                                        let connected = std::mem::replace(
                                            &mut slots[slot_idx].pipe,
                                            replacement,
                                        );
                                        dispatch_connected(connected, &mut client_workers);
                                    } else {
                                        let connected = slots.swap_remove(slot_idx).pipe;
                                        dispatch_connected(connected, &mut client_workers);
                                    }
                                } else if last == ERROR_IO_PENDING
                                    || win_err.code() == ERROR_IO_PENDING.to_hresult()
                                {
                                    slots[slot_idx].pending = true;
                                    slot_idx += 1;
                                } else if let Ok(replacement) =
                                    create_pipe_instance(&wide_name, false, &thread_sec_desc)
                                {
                                    slots[slot_idx].pipe = replacement;
                                    thread::sleep(Duration::from_millis(2));
                                } else {
                                    slots.swap_remove(slot_idx);
                                }
                            }
                        }
                    }

                    if slots.is_empty() || thread_shutdown.load(Ordering::Acquire) {
                        break;
                    }

                    // Wait on all armed listener events plus the shutdown event simultaneously.
                    let mut wait_handles: Vec<HANDLE> = Vec::with_capacity(slots.len() + 1);
                    for s in &slots {
                        wait_handles.push(s.accept_event.0);
                    }
                    let stop_idx = wait_handles.len();
                    wait_handles.push(thread_stop_ev.0);

                    // SAFETY: every handle in `wait_handles` is a valid open manual-reset Event handle.
                    let wait_res = unsafe { WaitForMultipleObjects(&wait_handles, false, INFINITE) };
                    if thread_shutdown.load(Ordering::Acquire)
                        || wait_res.0 == WAIT_OBJECT_0.0 + stop_idx as u32
                    {
                        break;
                    }

                    if let Some(ready_idx) = wait_res
                        .0
                        .checked_sub(WAIT_OBJECT_0.0)
                        .map(|v| v as usize)
                        .filter(|&i| i < slots.len())
                    {
                        slots[ready_idx].pending = false;
                        let mut dummy = 0u32;
                        // SAFETY: `slots[ready_idx].accept_event` was signaled by kernel completion.
                        let completed_ok = unsafe {
                            GetOverlappedResult(
                                slots[ready_idx].pipe.0,
                                slots[ready_idx].ov.as_ref(),
                                &mut dummy,
                                false,
                            )
                            .is_ok()
                        };

                        if completed_ok {
                            if let Ok(replacement) =
                                create_pipe_instance(&wide_name, false, &thread_sec_desc)
                            {
                                let connected =
                                    std::mem::replace(&mut slots[ready_idx].pipe, replacement);
                                dispatch_connected(connected, &mut client_workers);
                            } else {
                                let connected = slots.swap_remove(ready_idx).pipe;
                                dispatch_connected(connected, &mut client_workers);
                            }
                        } else if let Ok(replacement) =
                            create_pipe_instance(&wide_name, false, &thread_sec_desc)
                        {
                            slots[ready_idx].pipe = replacement;
                        } else {
                            slots.swap_remove(ready_idx);
                        }
                    } else {
                        thread::sleep(Duration::from_millis(2));
                    }
                }

                // Cancel & drain every pending Overlapped accept before `slots` and their `Box<OVERLAPPED>` drop.
                for slot in &mut slots {
                    if slot.pending {
                        // SAFETY: blocks until kernel releases `slot.ov`, preventing any use-after-free.
                        unsafe {
                            cancel_and_drain_overlapped(slot.pipe.0, slot.ov.as_ref());
                        }
                        slot.pending = false;
                    }
                    // SAFETY: disconnects any client that raced in right at shutdown before closing the handle.
                    unsafe {
                        let _ = DisconnectNamedPipe(slot.pipe.0);
                    }
                }
                drop(slots);

                // Ensure every active client worker finishes and closes its `HANDLE` before `shutdown()` returns.
                for jh in client_workers {
                    let _ = jh.join();
                }
            })
            .map_err(|e| SingleInstanceError::Io(format!("failed to spawn pipe thread: {e}")))?;

        Ok(SingleInstanceServer {
            pipe_name: owned_name,
            shutdown_flag,
            shutdown_event,
            listener_thread: Some(listener_thread),
        })
    }

    fn handle_connected_client_overlapped(
        pipe_guard: OwnedPipeHandle,
        on_payload: &Arc<dyn Fn(SingleInstancePayload) + Send + Sync + 'static>,
        shutdown_event: HANDLE,
    ) {
        let pipe = pipe_guard.0;
        if let Ok(io_event) = OwnedEventHandle::new_manual_reset(false) {
            read_and_ack_client(pipe, io_event, on_payload, shutdown_event);
        }
        // SAFETY: `pipe` is an owned connected server Named Pipe handle; disconnecting before `CloseHandle` is clean.
        unsafe {
            let _ = DisconnectNamedPipe(pipe);
        }
        drop(pipe_guard);
    }

    fn read_and_ack_client(
        pipe: HANDLE,
        io_event: OwnedEventHandle,
        on_payload: &Arc<dyn Fn(SingleInstancePayload) + Send + Sync + 'static>,
        shutdown_event: HANDLE,
    ) {
        let read_deadline = Instant::now() + CLIENT_READ_TIMEOUT;
        let mut msg_bytes = Vec::with_capacity(512);
        let mut chunk = [0u8; 4096];

        loop {
            io_event.reset();
            let mut ov = OVERLAPPED {
                hEvent: io_event.0,
                ..Default::default()
            };

            // SAFETY: `pipe` is Overlapped; `chunk` and `ov` stay alive until completion or `cancel_and_drain_overlapped`.
            let read_res = unsafe { ReadFile(pipe, Some(&mut chunk), None, Some(&mut ov)) };

            let (completed_ok, more_data, bytes_read) = match read_res {
                Ok(()) => {
                    let mut n = 0u32;
                    // SAFETY: `ReadFile` completed synchronously.
                    let _ = unsafe { GetOverlappedResult(pipe, &ov, &mut n, false) };
                    (true, false, n)
                }
                Err(err) => {
                    // SAFETY: inspects thread-local Win32 error immediately after `ReadFile`.
                    let last = unsafe { GetLastError() };
                    if last == ERROR_MORE_DATA || err.code() == ERROR_MORE_DATA.to_hresult() {
                        let mut n = 0u32;
                        // SAFETY: chunk completed synchronously with `ERROR_MORE_DATA`.
                        let _ = unsafe { GetOverlappedResult(pipe, &ov, &mut n, false) };
                        (false, true, n)
                    } else if last == ERROR_IO_PENDING
                        || err.code() == ERROR_IO_PENDING.to_hresult()
                    {
                        match wait_overlapped(io_event.0, Some(shutdown_event), Some(read_deadline))
                        {
                            OverlappedWaitOutcome::Signaled => {
                                let mut n = 0u32;
                                // SAFETY: `io_event` signaled completion of `ReadFile`.
                                let ov_res =
                                    unsafe { GetOverlappedResult(pipe, &ov, &mut n, false) };
                                match ov_res {
                                    Ok(()) => (true, false, n),
                                    Err(ov_err) => {
                                        let ov_last = unsafe { GetLastError() };
                                        if ov_last == ERROR_MORE_DATA
                                            || ov_err.code() == ERROR_MORE_DATA.to_hresult()
                                        {
                                            (false, true, n)
                                        } else {
                                            return;
                                        }
                                    }
                                }
                            }
                            _ => {
                                // Client stalled silently past `CLIENT_READ_TIMEOUT` or server shutting down!
                                // SAFETY: cancels and drains pending `ReadFile` before `chunk`/`ov` leave scope.
                                unsafe {
                                    cancel_and_drain_overlapped(pipe, &ov);
                                }
                                return;
                            }
                        }
                    } else {
                        return;
                    }
                }
            };

            if bytes_read > 0 {
                let take = (bytes_read as usize).min(chunk.len());
                if msg_bytes.len().saturating_add(take) > MAX_SINGLE_INSTANCE_PAYLOAD_BYTES {
                    return;
                }
                msg_bytes.extend_from_slice(&chunk[..take]);
            }

            if completed_ok {
                break;
            }
            if !more_data {
                return;
            }
        }

        // Reply `"OK\n"` with bounded Overlapped `WriteFile` timeout so a stalled reader never hangs a worker.
        let write_deadline = Instant::now() + CLIENT_WRITE_ACK_TIMEOUT;
        io_event.reset();
        let mut write_ov = OVERLAPPED {
            hEvent: io_event.0,
            ..Default::default()
        };
        // SAFETY: `ACK_BYTES` is `'static` and `write_ov` is drained on timeout.
        let write_res = unsafe { WriteFile(pipe, Some(ACK_BYTES), None, Some(&mut write_ov)) };
        if let Err(err) = write_res {
            let last = unsafe { GetLastError() };
            if last == ERROR_IO_PENDING || err.code() == ERROR_IO_PENDING.to_hresult() {
                if wait_overlapped(io_event.0, Some(shutdown_event), Some(write_deadline))
                    != OverlappedWaitOutcome::Signaled
                {
                    // SAFETY: drains cancelled `WriteFile` before `write_ov` drops.
                    unsafe {
                        cancel_and_drain_overlapped(pipe, &write_ov);
                    }
                    return;
                }
            } else {
                return;
            }
        }

        if !msg_bytes.is_empty() {
            if let Ok(payload) = serde_json::from_slice::<SingleInstancePayload>(&msg_bytes) {
                on_payload(payload);
            }
        }

        // Wait briefly (typically < 0.2 ms) for the client to read `"OK\n"` and close its handle
        // instead of calling blocking `FlushFileBuffers` (which could hang forever on a malicious non-reading client).
        let drain_deadline = Instant::now() + CLIENT_EOF_DRAIN_TIMEOUT;
        let mut eof_probe = [0u8; 4];
        io_event.reset();
        let mut drain_ov = OVERLAPPED {
            hEvent: io_event.0,
            ..Default::default()
        };
        // SAFETY: `eof_probe` and `drain_ov` are drained before scope exit if still pending.
        let probe_res = unsafe { ReadFile(pipe, Some(&mut eof_probe), None, Some(&mut drain_ov)) };
        if let Err(err) = probe_res {
            let last = unsafe { GetLastError() };
            if (last == ERROR_IO_PENDING || err.code() == ERROR_IO_PENDING.to_hresult())
                && wait_overlapped(io_event.0, Some(shutdown_event), Some(drain_deadline))
                    != OverlappedWaitOutcome::Signaled
            {
                // SAFETY: cancels and drains EOF probe before stack buffers drop.
                unsafe {
                    cancel_and_drain_overlapped(pipe, &drain_ov);
                }
            }
            let _ = ERROR_BROKEN_PIPE;
        }
    }

    pub(super) fn send_payload_over_pipe(
        pipe_name: &str,
        json_bytes: &[u8],
        timeout: Duration,
    ) -> Result<(), SingleInstanceError> {
        let wide_name = validate_pipe_name(pipe_name)?;
        let deadline = Instant::now() + timeout;
        let io_event = OwnedEventHandle::new_manual_reset(false)?;

        let client_pipe = loop {
            // SAFETY: `wide_name` is a NUL-terminated UTF-16 pipe path; opened with `FILE_FLAG_OVERLAPPED` for bounded I/O.
            let handle_res = unsafe {
                CreateFileW(
                    PCWSTR::from_raw(wide_name.as_ptr()),
                    GENERIC_READ.0 | GENERIC_WRITE.0,
                    FILE_SHARE_NONE,
                    None,
                    OPEN_EXISTING,
                    FILE_FLAG_OVERLAPPED,
                    None,
                )
            };

            match handle_res {
                Ok(h) if !h.is_invalid() => break OwnedPipeHandle(h),
                Ok(_) | Err(_) => {
                    // SAFETY: checks last Win32 error on current thread.
                    let last = unsafe { GetLastError() };
                    if Instant::now() >= deadline {
                        return Err(SingleInstanceError::Io(format!(
                            "timed out connecting to primary pipe {pipe_name:?} (last Win32 error: {last:?})"
                        )));
                    }
                    if last == ERROR_PIPE_BUSY {
                        let rem_ms = deadline
                            .saturating_duration_since(Instant::now())
                            .as_millis()
                            .clamp(1, 50) as u32;
                        // SAFETY: `wide_name` is NUL-terminated UTF-16.
                        unsafe {
                            let _ =
                                WaitNamedPipeW(PCWSTR::from_raw(wide_name.as_ptr()), rem_ms);
                        }
                    } else {
                        thread::sleep(Duration::from_millis(2));
                    }
                }
            }
        };

        let mode = PIPE_READMODE_MESSAGE;
        // SAFETY: `client_pipe.0` is a valid pipe client handle.
        unsafe {
            let _ = SetNamedPipeHandleState(client_pipe.0, Some(&mode), None, None);
        }

        // Overlapped write bounded by `deadline`
        io_event.reset();
        let mut write_ov = OVERLAPPED {
            hEvent: io_event.0,
            ..Default::default()
        };
        let mut written = 0u32;
        // SAFETY: `json_bytes` and `write_ov` outlive completion or `cancel_and_drain_overlapped`.
        let write_res =
            unsafe { WriteFile(client_pipe.0, Some(json_bytes), None, Some(&mut write_ov)) };
        match write_res {
            Ok(()) => {
                unsafe {
                    let _ = GetOverlappedResult(client_pipe.0, &write_ov, &mut written, false);
                }
            }
            Err(err) => {
                let last = unsafe { GetLastError() };
                if last == ERROR_IO_PENDING || err.code() == ERROR_IO_PENDING.to_hresult() {
                    if wait_overlapped(io_event.0, None, Some(deadline))
                        != OverlappedWaitOutcome::Signaled
                    {
                        unsafe {
                            cancel_and_drain_overlapped(client_pipe.0, &write_ov);
                        }
                        return Err(SingleInstanceError::Io(
                            "timed out writing payload to primary pipe".to_string(),
                        ));
                    }
                    unsafe {
                        GetOverlappedResult(client_pipe.0, &write_ov, &mut written, false)
                            .map_err(|e| {
                                SingleInstanceError::Io(format!("WriteFile overlapped failed: {e}"))
                            })?;
                    }
                } else {
                    return Err(SingleInstanceError::Io(format!(
                        "WriteFile to pipe failed: {err}"
                    )));
                }
            }
        }
        if written as usize != json_bytes.len() {
            return Err(SingleInstanceError::Io(format!(
                "short write to single-instance pipe ({written} / {} bytes)",
                json_bytes.len()
            )));
        }

        // Overlapped read of `"OK\n"` ACK bounded by `deadline`
        let mut ack_buf = [0u8; 16];
        let mut ack_read = 0u32;
        io_event.reset();
        let mut read_ov = OVERLAPPED {
            hEvent: io_event.0,
            ..Default::default()
        };
        // SAFETY: `ack_buf` and `read_ov` outlive completion or `cancel_and_drain_overlapped`.
        let read_res =
            unsafe { ReadFile(client_pipe.0, Some(&mut ack_buf), None, Some(&mut read_ov)) };
        match read_res {
            Ok(()) => {
                unsafe {
                    let _ = GetOverlappedResult(client_pipe.0, &read_ov, &mut ack_read, false);
                }
            }
            Err(err) => {
                let last = unsafe { GetLastError() };
                if last == ERROR_IO_PENDING || err.code() == ERROR_IO_PENDING.to_hresult() {
                    if wait_overlapped(io_event.0, None, Some(deadline))
                        != OverlappedWaitOutcome::Signaled
                    {
                        unsafe {
                            cancel_and_drain_overlapped(client_pipe.0, &read_ov);
                        }
                        return Err(SingleInstanceError::Io(
                            "timed out waiting for 'OK' acknowledgement from primary pipe"
                                .to_string(),
                        ));
                    }
                    unsafe {
                        GetOverlappedResult(client_pipe.0, &read_ov, &mut ack_read, false)
                            .map_err(|e| {
                                SingleInstanceError::Io(format!(
                                    "ReadFile ACK overlapped failed: {e}"
                                ))
                            })?;
                    }
                } else {
                    return Err(SingleInstanceError::Io(format!(
                        "ReadFile ACK from pipe failed: {err}"
                    )));
                }
            }
        }

        if !ack_buf[..(ack_read as usize)].starts_with(b"OK") {
            return Err(SingleInstanceError::Io(
                "primary instance did not return expected 'OK' acknowledgement".to_string(),
            ));
        }

        Ok(())
    }

    pub(super) fn query_pipe_dacl_sddl(pipe_name: &str) -> Result<String, SingleInstanceError> {
        let wide_name = validate_pipe_name(pipe_name)?;
        let deadline = Instant::now() + Duration::from_millis(500);

        let pipe_handle = loop {
            // SAFETY: opens existing Named Pipe requesting `READ_CONTROL` to inspect its kernel DACL.
            let res = unsafe {
                CreateFileW(
                    PCWSTR::from_raw(wide_name.as_ptr()),
                    ACCESS_READ_CONTROL,
                    FILE_SHARE_READ | FILE_SHARE_WRITE,
                    None,
                    OPEN_EXISTING,
                    FILE_FLAG_OVERLAPPED,
                    None,
                )
            };
            match res {
                Ok(h) if !h.is_invalid() => break OwnedPipeHandle(h),
                _ => {
                    let last = unsafe { GetLastError() };
                    if Instant::now() >= deadline {
                        return Err(SingleInstanceError::Io(format!(
                            "failed to open pipe {pipe_name:?} for READ_CONTROL ({last:?})"
                        )));
                    }
                    if last == ERROR_PIPE_BUSY {
                        let rem_ms = deadline
                            .saturating_duration_since(Instant::now())
                            .as_millis()
                            .clamp(1, 50) as u32;
                        unsafe {
                            let _ = WaitNamedPipeW(PCWSTR::from_raw(wide_name.as_ptr()), rem_ms);
                        }
                    } else {
                        thread::sleep(Duration::from_millis(5));
                    }
                }
            }
        };

        let mut p_sd = PSECURITY_DESCRIPTOR::default();
        // SAFETY: queries DACL security descriptor on valid kernel Named Pipe handle; `p_sd` freed via `LocalFree`.
        let status = unsafe {
            GetSecurityInfo(
                pipe_handle.0,
                SE_KERNEL_OBJECT,
                DACL_SECURITY_INFORMATION,
                None,
                None,
                None,
                None,
                Some(&mut p_sd),
            )
        };
        if status != WIN32_ERROR(0) || p_sd.0.is_null() {
            return Err(SingleInstanceError::Io(format!(
                "GetSecurityInfo failed with Win32 status {:?}",
                status
            )));
        }

        let mut sddl_pwstr = PWSTR::null();
        // SAFETY: converts valid `p_sd` DACL into SDDL string; both `sddl_pwstr` and `p_sd` freed below.
        let conv_res = unsafe {
            ConvertSecurityDescriptorToStringSecurityDescriptorW(
                p_sd,
                SDDL_REVISION_1,
                DACL_SECURITY_INFORMATION,
                &mut sddl_pwstr,
                None,
            )
        };
        unsafe {
            let _ = LocalFree(Some(HLOCAL(p_sd.0)));
        }
        conv_res.map_err(|e| {
            SingleInstanceError::Io(format!(
                "ConvertSecurityDescriptorToStringSecurityDescriptorW failed: {e}"
            ))
        })?;

        if sddl_pwstr.is_null() {
            return Err(SingleInstanceError::Io(
                "SDDL string pointer was null".to_string(),
            ));
        }

        // SAFETY: `sddl_pwstr` is a NUL-terminated UTF-16 buffer allocated by Win32 `LocalAlloc`.
        let sddl_string = unsafe {
            let mut len = 0usize;
            while *sddl_pwstr.0.add(len) != 0 {
                len += 1;
            }
            let slice = std::slice::from_raw_parts(sddl_pwstr.0, len);
            let s = String::from_utf16_lossy(slice);
            let _ = LocalFree(Some(HLOCAL(sddl_pwstr.0 as *mut c_void)));
            s
        };

        Ok(sddl_string)
    }

    pub(super) fn query_current_user_sid_string() -> Option<String> {
        let mut token_handle = HANDLE::default();
        // SAFETY: `GetCurrentProcess()` pseudo-handle is always valid; `token_handle` wrapped in RAII below.
        unsafe {
            OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, &mut token_handle).ok()?;
        }
        let token_guard = OwnedPipeHandle(token_handle);

        let mut needed = 0u32;
        // First probe required buffer size for `TOKEN_USER`.
        // SAFETY: passing `None` buffer queries required byte count into `needed`.
        unsafe {
            let _ = GetTokenInformation(token_guard.0, TokenUser, None, 0, &mut needed);
        }
        if needed == 0 || needed > 4096 {
            return None;
        }

        let mut buf = vec![0u64; (needed as usize).div_ceil(8)];
        // SAFETY: `buf` is 8-byte aligned and at least `needed` bytes long.
        unsafe {
            GetTokenInformation(
                token_guard.0,
                TokenUser,
                Some(buf.as_mut_ptr() as *mut c_void),
                needed,
                &mut needed,
            )
            .ok()?;

            let token_user = &*(buf.as_ptr() as *const TOKEN_USER);
            let mut sid_pwstr = PWSTR::null();
            ConvertSidToStringSidW(token_user.User.Sid, &mut sid_pwstr).ok()?;
            if sid_pwstr.is_null() {
                return None;
            }

            let mut len = 0usize;
            while *sid_pwstr.0.add(len) != 0 {
                len += 1;
            }
            let slice = std::slice::from_raw_parts(sid_pwstr.0, len);
            let sid_string = String::from_utf16_lossy(slice);
            let _ = LocalFree(Some(HLOCAL(sid_pwstr.0 as *mut c_void)));
            Some(sid_string)
        }
    }
}

#[cfg(not(windows))]
mod fallback_imp {
    use std::io::{Read, Write};
    use std::os::unix::net::{UnixListener, UnixStream};
    use std::path::Path;
    use std::sync::Arc;
    use std::sync::atomic::{AtomicBool, Ordering};
    use std::thread;
    use std::time::Duration;

    use super::{
        MAX_SINGLE_INSTANCE_PAYLOAD_BYTES, SingleInstanceError, SingleInstancePayload,
        SingleInstanceServer,
    };

    pub(super) fn start_fallback_server(
        pipe_name: &str,
        on_payload: Arc<dyn Fn(SingleInstancePayload) + Send + Sync + 'static>,
    ) -> Result<SingleInstanceServer, SingleInstanceError> {
        if pipe_name.is_empty() {
            return Err(SingleInstanceError::InvalidPipeName(
                "socket path must not be empty".to_string(),
            ));
        }
        // Check if an active primary socket already responds before unlinking stale socket.
        if UnixStream::connect(pipe_name).is_ok() {
            return Err(SingleInstanceError::Io(
                "primary Unix socket instance is already running".to_string(),
            ));
        }
        if Path::new(pipe_name).exists() {
            let _ = std::fs::remove_file(pipe_name);
        }

        let listener = UnixListener::bind(pipe_name)
            .map_err(|e| SingleInstanceError::Io(format!("UnixListener::bind failed: {e}")))?;

        let shutdown_flag = Arc::new(AtomicBool::new(false));
        let thread_shutdown = Arc::clone(&shutdown_flag);
        let owned_path = pipe_name.to_string();
        let cleanup_path = owned_path.clone();

        let handle = thread::spawn(move || {
            loop {
                match listener.accept() {
                    Ok(_) if thread_shutdown.load(Ordering::Acquire) => break,
                    Ok((mut stream, _)) => {
                        let _ = stream.set_read_timeout(Some(Duration::from_millis(500)));
                        let mut buf = Vec::new();
                        let _ = (&mut stream)
                            .take(MAX_SINGLE_INSTANCE_PAYLOAD_BYTES as u64)
                            .read_to_end(&mut buf);
                        let _ = stream.write_all(b"OK\n");
                        if let Ok(payload) =
                            serde_json::from_slice::<SingleInstancePayload>(&buf)
                        {
                            on_payload(payload);
                        }
                    }
                    Err(ref e) if e.kind() == std::io::ErrorKind::Interrupted => {}
                    Err(_) => break,
                }
            }
            let _ = std::fs::remove_file(&cleanup_path);
        });

        Ok(SingleInstanceServer {
            pipe_name: owned_path,
            shutdown_flag,
            listener_thread: Some(handle),
        })
    }

    pub(super) fn send_payload_fallback(
        pipe_name: &str,
        json_bytes: &[u8],
        timeout: Duration,
    ) -> Result<(), SingleInstanceError> {
        let mut stream = UnixStream::connect(pipe_name)
            .map_err(|e| SingleInstanceError::Io(format!("UnixStream::connect failed: {e}")))?;
        let _ = stream.set_read_timeout(Some(timeout));
        let _ = stream.set_write_timeout(Some(timeout));
        stream
            .write_all(json_bytes)
            .map_err(|e| SingleInstanceError::Io(e.to_string()))?;
        let _ = stream.shutdown(std::net::Shutdown::Write);
        let mut ack = [0u8; 8];
        let n = stream
            .read(&mut ack)
            .map_err(|e| SingleInstanceError::Io(e.to_string()))?;
        if !ack[..n].starts_with(b"OK") {
            return Err(SingleInstanceError::Io(
                "missing OK ack from primary socket".to_string(),
            ));
        }
        Ok(())
    }
}
