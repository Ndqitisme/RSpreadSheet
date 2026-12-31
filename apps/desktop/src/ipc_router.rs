//! Headless-testable JSON-RPC router bridging JavaScript (`desktop-bridge.js`) and native Rust
//! subsystems (`DocumentManager`, `DesktopLanShare`, `print_bridge`, `file_assoc`, `SharedBuffer`).

use std::collections::{BTreeMap, HashMap};
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex, mpsc};
use std::thread::JoinHandle;

use rspreadsheet_model::Workbook;
use serde::{Deserialize, Serialize};
use serde_json::{Value, json};

use rspreadsheet_server::StaticAssetLookup;

use crate::document_manager::{
    CompletedRecoveryRestore, DocumentError, DocumentFormat, DocumentManager, LanSessionMetadata,
    OpenedTabPayload, PendingDiskSavePlan, PendingRecoveryWrite, PreparedLanRecoveryPlan,
    PreparedRecoveryRestorePlan, RecoveryManifest, TabCloseOutcome, TabDocumentInfo, TabId,
    clean_display_path_str, convert_xls_to_xlsx_bytes, remove_recovery_files_at,
};
use crate::file_assoc::{
    RegistryBackend, register_current_user_file_associations,
    register_file_associations_with_backend, unregister_current_user_file_associations,
    unregister_file_associations_with_backend,
};
use crate::lan_server::{
    DesktopLanShare, LanShareStartOptions, sanitize_room_id_from_title,
};
use crate::print_bridge::{
    ActiveUiTheme, DesktopPrintPaperSize, DesktopPrintSetup, generate_vector_print_document,
};

/// Incoming JSON-RPC request envelope sent from `window.ipc.postMessage(JSON.stringify(...))`.
#[derive(Clone, Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct IpcRequest {
    pub request_id: String,
    pub method: String,
    #[serde(default)]
    pub params: Value,
}

/// Structured, actionable error payload returned to JavaScript.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct IpcErrorPayload {
    pub code: String,
    pub message: String,
    pub retryable: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub details: Option<Value>,
}

/// Outgoing JSON-RPC response envelope sent back to JavaScript.
#[derive(Clone, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct IpcResponse {
    #[serde(rename = "type")]
    pub msg_type: String,
    pub request_id: String,
    pub ok: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub result: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub error: Option<IpcErrorPayload>,
}

impl IpcResponse {
    pub fn ok(request_id: impl Into<String>, result: Value) -> Self {
        Self {
            msg_type: "response".to_string(),
            request_id: request_id.into(),
            ok: true,
            result: Some(result),
            error: None,
        }
    }

    pub fn err(
        request_id: impl Into<String>,
        code: impl Into<String>,
        message: impl Into<String>,
        retryable: bool,
    ) -> Self {
        Self::err_with_details(request_id, code, message, retryable, None)
    }

    pub fn err_with_details(
        request_id: impl Into<String>,
        code: impl Into<String>,
        message: impl Into<String>,
        retryable: bool,
        details: Option<Value>,
    ) -> Self {
        Self {
            msg_type: "response".to_string(),
            request_id: request_id.into(),
            ok: false,
            result: None,
            error: Some(IpcErrorPayload {
                code: code.into(),
                message: message.into(),
                retryable,
                details,
            }),
        }
    }
}

fn classify_format_error_reason(detail: &str) -> &'static str {
    let lower = detail.to_ascii_lowercase();
    if lower.contains("0 byte") || lower.contains("is empty") || lower.contains("tệp rỗng") {
        "empty"
    } else if lower.contains("password-protected")
        || lower.contains("encrypted")
        || lower.contains("mã hóa")
    {
        "encrypted"
    } else if lower.contains("not a valid legacy excel")
        || lower.contains("format mismatch")
        || lower.contains("unsupported")
    {
        "unsupported_format"
    } else if lower.contains("zip")
        || lower.contains("opc")
        || lower.contains("xml")
        || lower.contains("corrupt")
        || lower.contains("biff")
        || lower.contains("ole2")
        || lower.contains("crc")
        || lower.contains("truncated")
        || lower.contains("missing")
        || lower.contains("invalid")
    {
        "corrupt"
    } else {
        "invalid"
    }
}

fn classify_save_as_format(reason: &str) -> &'static str {
    let lower = reason.to_ascii_lowercase();
    if lower.contains(".xls ") || lower.contains(".xls(") || lower.contains(".xls.") {
        "xls"
    } else if lower.contains(".csv") {
        "csv"
    } else {
        "untitled"
    }
}

/// Maps a [`DocumentError`] to its stable machine-readable error code and optional structured
/// metadata (`actualBytes`, `maxBytes`, `reason`, `fileName`, `format`, `tabId`) so the UI formats
/// clean localized diagnostics across `vi-VN`, `en-US`, and `zh-CN` without exposing raw English.
pub fn document_error_code_and_details(err: &DocumentError) -> (&'static str, Option<Value>) {
    match err {
        DocumentError::ForbiddenTempDirectory { .. } => ("FORBIDDEN_TEMP_DIR", None),
        DocumentError::MissingAppDataEnv => ("MISSING_APPDATA_ENV", None),
        DocumentError::TabNotFound(id) => ("TAB_NOT_FOUND", Some(json!({ "tabId": id }))),
        DocumentError::SaveAsRequired { tab_id, reason } => (
            "SAVE_AS_REQUIRED",
            Some(json!({
                "tabId": tab_id,
                "format": classify_save_as_format(reason),
            })),
        ),
        DocumentError::Io { path, .. } => {
            let details = path
                .file_name()
                .map(|n| n.to_string_lossy().into_owned())
                .filter(|s| !s.is_empty())
                .map(|file_name| json!({ "fileName": file_name }));
            ("FILE_IO_ERROR", details)
        }
        DocumentError::FileTooLarge {
            actual_bytes,
            max_bytes,
            ..
        } => (
            "FILE_TOO_LARGE",
            Some(json!({
                "actualBytes": actual_bytes,
                "maxBytes": max_bytes,
            })),
        ),
        DocumentError::DecompressionLimitExceeded { limit_bytes, .. } => (
            "DECOMPRESSION_LIMIT_EXCEEDED",
            Some(json!({
                "maxBytes": limit_bytes,
            })),
        ),
        DocumentError::Format { detail } => (
            "SPREADSHEET_FORMAT_ERROR",
            Some(json!({
                "reason": classify_format_error_reason(detail),
            })),
        ),
        DocumentError::CorruptRecovery { tab_id, .. } => (
            "CORRUPT_RECOVERY",
            Some(json!({
                "tabId": tab_id,
            })),
        ),
        DocumentError::InvalidLanSession { session_id, .. } => (
            "INVALID_LAN_SESSION",
            Some(json!({
                "sessionId": session_id,
            })),
        ),
        DocumentError::CorruptLanRecovery { session_id, .. } => (
            "CORRUPT_LAN_RECOVERY",
            Some(json!({
                "sessionId": session_id,
            })),
        ),
    }
}

/// Host window / COM side-effects requested by an IPC call after pure business logic completes.
#[derive(Debug)]
pub enum HostSideEffect {
    /// Post `bytes` via zero-copy WebView2 `CreateSharedBuffer` + `PostSharedBufferToScript`.
    SendSharedBuffer {
        tab_id: u64,
        title: String,
        format_badge: String,
        bytes: Vec<u8>,
        journal_ops: Vec<Value>,
        from_async_open: bool,
    },
    /// Close an active `ICoreWebView2SharedBuffer` handle immediately upon JS ACK.
    CloseSharedBuffer { transfer_id: String },
    /// Show native Win32 multi-file Open dialog on the UI thread.
    OpenFileDialog { request_id: String, locale: String },
    /// Prepare and open a single filesystem path off the UI thread (`spawn_blocking`).
    OpenFilePathAsync { request_id: String, path: PathBuf },
    /// Show native Win32 Save As dialog on the UI thread.
    SaveFileDialog {
        request_id: String,
        tab_id: u64,
        suggested_name: String,
        xlsx_bytes: Option<Vec<u8>>,
        snapshot_seq: Option<u64>,
        locale: String,
    },
    /// Execute a prepared atomic disk save (`.xlsx` or `.csv`) off the UI thread (`spawn_blocking`).
    FileSaveAsync {
        request_id: String,
        plan: PendingDiskSavePlan,
        snapshot_seq: Option<u64>,
    },
    /// Query live LAN server status asynchronously on Tokio without blocking the GUI thread.
    LanStatusAsync { request_id: String },
    /// Start (or replace) the embedded LAN server asynchronously on Tokio without blocking the GUI thread.
    LanStartAsync {
        request_id: String,
        tab_id: u64,
        opts: LanShareStartOptions,
        session_wal_dir: PathBuf,
    },
    /// Stop the embedded LAN server and reload its saved `.xlsx` off the GUI thread.
    LanStopAsync { request_id: String },
    /// Stop the embedded LAN server for a closing tab asynchronously before closing the tab.
    TabCloseWithLanStopAsync {
        request_id: String,
        tab_id: u64,
        discard_recovery: bool,
        client_loaded_tabs: Vec<TabId>,
        client_creates_blank: bool,
    },
    /// Updates the native Win32 window title bar when switching/closing to an already-loaded client tab.
    UpdateWindowTitle { title: String },
    /// Replay a leftover LAN `.rswal` directory asynchronously off the GUI thread.
    LanRecoveryRestoreAsync {
        request_id: String,
        plan: PreparedLanRecoveryPlan,
    },
    /// Verify & hydrate a crash-recovery checkpoint (`.recovery.rswb` / `.recovery.xlsx` / original `.xlsx` + `.recovery.journal`)
    /// off the Win32 GUI thread (`spawn_blocking`) and deliver via `SharedBuffer`.
    RecoveryRestoreAsync {
        request_id: String,
        plan: PreparedRecoveryRestorePlan,
    },
    /// Generate paginated Vector Print HTML off the GUI thread (`spawn_blocking`).
    PrintGenerateHtmlAsync {
        request_id: String,
        title: String,
        workbook: Workbook,
        setup: DesktopPrintSetup,
        theme: ActiveUiTheme,
    },
    /// Trigger WebView2 `PrintToPdf` (optionally prompting for destination `.pdf` path if `target_path` is `None`).
    ExportPdf {
        request_id: String,
        tab_id: u64,
        suggested_name: String,
        setup: DesktopPrintSetup,
        target_path: Option<PathBuf>,
        locale: String,
    },
    /// Trigger WebView2 `ShowPrintUI(SYSTEM)`.
    ShowSystemPrintDialog { request_id: String },
    /// Synchronize native window chrome theme (`Light` / `Dark`).
    SetWindowTheme { theme: ActiveUiTheme },
    /// Notifies the window host that JS received `CloseRequested`, flushed pending debounce edits,
    /// and is awaiting user confirmation on dirty tabs (disarming the unresponsive-UI watchdog).
    CloseHandshakeInProgress,
    /// User cancelled window close on a dirty-tab confirmation prompt.
    CancelCloseRequest,
    /// All dirty snapshots are flushed/confirmed; host should shut down cleanly and exit the event loop.
    ExitApplication,
}

/// Result of routing one JSON-RPC message through [`IpcRouter`].
#[derive(Debug)]
pub struct IpcDispatchOutcome {
    /// Immediate response (`None` when deferred to an async UI dialog side-effect).
    pub immediate_response: Option<IpcResponse>,
    pub side_effect: Option<HostSideEffect>,
}

impl IpcDispatchOutcome {
    pub(crate) fn respond(resp: IpcResponse) -> Self {
        Self {
            immediate_response: Some(resp),
            side_effect: None,
        }
    }

    fn respond_with_effect(resp: IpcResponse, effect: HostSideEffect) -> Self {
        Self {
            immediate_response: Some(resp),
            side_effect: Some(effect),
        }
    }

    fn defer_to_host(effect: HostSideEffect) -> Self {
        Self {
            immediate_response: None,
            side_effect: Some(effect),
        }
    }
}

/// Cloneable off-thread barrier handle for `RecoveryWriteQueue`.
#[derive(Clone, Debug)]
pub struct RecoveryDrainHandle {
    tx: Option<mpsc::Sender<RecoveryWorkerCmd>>,
}

impl RecoveryDrainHandle {
    /// Blocks the calling background worker until all prior FIFO recovery commands have completed.
    pub fn drain(&self) {
        if let Some(ref tx) = self.tx {
            let (ack_tx, ack_rx) = mpsc::sync_channel(1);
            if tx.send(RecoveryWorkerCmd::Flush { ack: ack_tx }).is_ok() {
                let _ = ack_rx.recv();
            }
        }
    }
}

enum RecoveryWorkerCmd {
    Write {
        seq: u64,
        pending: Box<PendingRecoveryWrite>,
    },
    DiscardFiles {
        xlsx_path: PathBuf,
        rswb_path: PathBuf,
        json_path: PathBuf,
        journal_path: PathBuf,
        /// Manifest of the session that takes over. Without it these files are the only copy.
        replaced_by: PathBuf,
    },
    Flush {
        ack: mpsc::SyncSender<()>,
    },
    Shutdown,
}

/// Dedicated single-thread strictly FIFO recovery writer.
/// Guarantees newer snapshots are never overwritten by older queued writes, coalesces obsolete
/// intermediate snapshots for the same tab when a newer one is already queued, and records per-tab
/// disk write failures instead of silently swallowing errors.
struct RecoveryWriteQueue {
    tx: Option<mpsc::Sender<RecoveryWorkerCmd>>,
    worker: Option<JoinHandle<()>>,
    next_seq: u64,
    latest_seq_by_tab: Arc<Mutex<HashMap<TabId, u64>>>,
    last_errors: Arc<Mutex<BTreeMap<TabId, String>>>,
}

impl RecoveryWriteQueue {
    fn new() -> Self {
        let (tx, rx) = mpsc::channel::<RecoveryWorkerCmd>();
        let latest_seq_by_tab = Arc::new(Mutex::new(HashMap::<TabId, u64>::new()));
        let last_errors = Arc::new(Mutex::new(BTreeMap::<TabId, String>::new()));

        let latest_bg = Arc::clone(&latest_seq_by_tab);
        let errors_bg = Arc::clone(&last_errors);

        let spawn_res = std::thread::Builder::new()
            .name("rs-recovery-fifo".to_string())
            .spawn(move || {
                while let Ok(cmd) = rx.recv() {
                    match cmd {
                        RecoveryWorkerCmd::Write { seq, pending } => {
                            let obsolete = {
                                let latest = latest_bg.lock().unwrap_or_else(|e| e.into_inner());
                                latest.get(&pending.tab_id).is_some_and(|&hi| seq < hi)
                            };
                            if obsolete {
                                continue;
                            }
                            match pending.commit_to_disk() {
                                Ok(()) => {
                                    errors_bg
                                        .lock()
                                        .unwrap_or_else(|e| e.into_inner())
                                        .remove(&pending.tab_id);
                                }
                                Err(err) => {
                                    let msg = err.to_string();
                                    eprintln!(
                                        "[rspreadsheet-desktop] recovery write failed for {}: {msg}",
                                        pending.tab_id
                                    );
                                    errors_bg
                                        .lock()
                                        .unwrap_or_else(|e| e.into_inner())
                                        .insert(pending.tab_id, msg);
                                }
                            }
                        }
                        RecoveryWorkerCmd::DiscardFiles {
                            xlsx_path,
                            rswb_path,
                            json_path,
                            journal_path,
                            replaced_by,
                        } => {
                            if replaced_by.exists() {
                                remove_recovery_files_at(
                                    &xlsx_path,
                                    &rswb_path,
                                    &json_path,
                                    &journal_path,
                                );
                            }
                        }
                        RecoveryWorkerCmd::Flush { ack } => {
                            let _ = ack.send(());
                        }
                        RecoveryWorkerCmd::Shutdown => break,
                    }
                }
            });

        match spawn_res {
            Ok(worker) => Self {
                tx: Some(tx),
                worker: Some(worker),
                next_seq: 0,
                latest_seq_by_tab,
                last_errors,
            },
            Err(err) => {
                eprintln!(
                    "[rspreadsheet-desktop] failed to spawn FIFO recovery worker, using sync fallback: {err}"
                );
                Self {
                    tx: None,
                    worker: None,
                    next_seq: 0,
                    latest_seq_by_tab,
                    last_errors,
                }
            }
        }
    }

    fn enqueue(&mut self, pending: PendingRecoveryWrite) -> Result<(), DocumentError> {
        self.next_seq = self.next_seq.saturating_add(1);
        let seq = self.next_seq;
        let tab_id = pending.tab_id;
        {
            let mut latest = self
                .latest_seq_by_tab
                .lock()
                .unwrap_or_else(|e| e.into_inner());
            latest.insert(tab_id, seq);
        }

        if let Some(ref tx) = self.tx {
            match tx.send(RecoveryWorkerCmd::Write {
                seq,
                pending: Box::new(pending),
            }) {
                Ok(()) => return Ok(()),
                Err(mpsc::SendError(RecoveryWorkerCmd::Write { pending, .. })) => {
                    // Worker died unexpectedly — fall back synchronously so writes are never lost.
                    self.tx = None;
                    return self.commit_sync(*pending);
                }
                Err(_) => return Ok(()),
            }
        }

        self.commit_sync(pending)
    }

    fn commit_sync(&self, pending: PendingRecoveryWrite) -> Result<(), DocumentError> {
        let tab_id = pending.tab_id;
        match pending.commit_to_disk() {
            Ok(()) => {
                self.last_errors
                    .lock()
                    .unwrap_or_else(|e| e.into_inner())
                    .remove(&tab_id);
                Ok(())
            }
            Err(err) => {
                let msg = err.to_string();
                eprintln!("[rspreadsheet-desktop] recovery write failed for {tab_id}: {msg}");
                self.last_errors
                    .lock()
                    .unwrap_or_else(|e| e.into_inner())
                    .insert(tab_id, msg);
                Err(err)
            }
        }
    }

    fn enqueue_discard_files(
        &self,
        xlsx_path: PathBuf,
        rswb_path: PathBuf,
        json_path: PathBuf,
        journal_path: PathBuf,
        replaced_by: PathBuf,
    ) {
        if let Some(ref tx) = self.tx {
            if tx
                .send(RecoveryWorkerCmd::DiscardFiles {
                    xlsx_path: xlsx_path.clone(),
                    rswb_path: rswb_path.clone(),
                    json_path: json_path.clone(),
                    journal_path: journal_path.clone(),
                    replaced_by: replaced_by.clone(),
                })
                .is_ok()
            {
                return;
            }
        }
        if replaced_by.exists() {
            remove_recovery_files_at(&xlsx_path, &rswb_path, &json_path, &journal_path);
        }
    }

    fn drain(&self) {
        if let Some(ref tx) = self.tx {
            let (ack_tx, ack_rx) = mpsc::sync_channel(1);
            if tx.send(RecoveryWorkerCmd::Flush { ack: ack_tx }).is_ok() {
                let _ = ack_rx.recv();
            }
        }
    }

    fn last_error_for_tab(&self, tab_id: TabId) -> Option<String> {
        self.last_errors
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .get(&tab_id)
            .cloned()
    }

    fn all_errors(&self) -> BTreeMap<u64, String> {
        self.last_errors
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .iter()
            .map(|(k, v)| (k.0, v.clone()))
            .collect()
    }

    fn clear_error_for_tab(&self, tab_id: TabId) {
        self.last_errors
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .remove(&tab_id);
    }

    /// Advances the internal FIFO queue high-water mark for `tab_id` after a synchronous UI-thread
    /// commit/save/print snapshot so any hypothetical earlier queued work for `tab_id` is skipped.
    fn advance_seq_for_tab(&mut self, tab_id: TabId) {
        self.next_seq = self.next_seq.saturating_add(1);
        let seq = self.next_seq;
        self.latest_seq_by_tab
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .insert(tab_id, seq);
    }

    fn clear_tab(&mut self, tab_id: TabId) {
        self.latest_seq_by_tab
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .remove(&tab_id);
        self.last_errors
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .remove(&tab_id);
    }

    fn shutdown(&mut self) {
        self.drain();
        if let Some(tx) = self.tx.take() {
            let _ = tx.send(RecoveryWorkerCmd::Shutdown);
        }
        if let Some(handle) = self.worker.take() {
            let _ = handle.join();
        }
    }
}

impl Drop for RecoveryWriteQueue {
    fn drop(&mut self) {
        self.shutdown();
    }
}

fn generate_random_ipc_token() -> String {
    let mut raw = [0u8; 32];
    if getrandom::fill(&mut raw).is_err() {
        // Extremely unlikely OS CSPRNG fallback mixed with PID & timestamp
        let pid = std::process::id().to_le_bytes();
        let now = std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map(|d| d.as_nanos().to_le_bytes())
            .unwrap_or([0u8; 16]);
        raw[0..4].copy_from_slice(&pid);
        raw[4..20].copy_from_slice(&now);
    }
    const HEX: &[u8; 16] = b"0123456789abcdef";
    let mut out = String::with_capacity(64);
    for b in raw {
        out.push(HEX[(b >> 4) as usize] as char);
        out.push(HEX[(b & 0x0F) as usize] as char);
    }
    out
}

/// Result of handling a sequenced binary recovery upload.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum BinaryRecoveryOutcome {
    /// Snapshot was accepted, staged into `DocumentManager`, and enqueued onto the FIFO writer.
    Accepted(RecoveryManifest),
    /// Upload carried a monotonic `seq` older than (or equal to) the latest committed snapshot for
    /// this tab and was safely discarded without mutating tab state or writing stale disk recovery.
    StaleIgnored { received_seq: u64, latest_seq: u64 },
}

/// Maximum lifetime of an unconsumed binary payload staged via `POST /__ipc/stage-payload`
/// before automatic reclamation (prevents retaining orphaned buffers if JS aborts pre-RPC).
pub const STAGED_PAYLOAD_TTL: std::time::Duration = std::time::Duration::from_secs(60);

struct StagedClientPayload {
    _client_seq: Option<u64>,
    bytes: Vec<u8>,
    staged_at: std::time::Instant,
}

/// Central Desktop application state & IPC command dispatcher.
pub struct IpcRouter {
    pub docs: DocumentManager,
    pub lan: DesktopLanShare,
    pub ui_theme: ActiveUiTheme,
    pub ui_locale: String,
    /// User interface that LAN sharing serves to browsers; `None` when it is not embedded.
    pub lan_ui: Option<StaticAssetLookup>,
    /// When `true` (Windows WebView2 runtime), large workbook bytes are delivered via `SharedBuffer`;
    /// when `false` (headless tests / non-Windows fallback), inline Base64 is also included.
    pub use_shared_buffer_transport: bool,
    /// When `true` (live Desktop GUI host), blocking disk/network/Tokio operations (`file.openPath`,
    /// `file.save`, `file.saveAs`, `lan.*`, `lanRecovery.restore`, `print.generateHtml`, and
    /// `tab.close` of an active LAN tab) are offloaded to Tokio via async [`HostSideEffect`]s so
    /// the Win32 UI thread never stalls; headless tests keep it `false` for synchronous dispatch.
    pub async_file_open: bool,
    tokio_rt: tokio::runtime::Runtime,
    /// Per-launch cryptographically random bearer token guarding binary custom-protocol IPC (`X-RS-IPC-Token`).
    ipc_token: String,
    /// Dedicated single-thread strictly FIFO recovery writer.
    recovery_queue: RecoveryWriteQueue,
    /// Highest committed client snapshot sequence number per tab to reject stale
    /// cross-channel recovery uploads arriving after newer `file.save`/`app.prepareClose`/`tab.switch`.
    latest_snapshot_seq_by_tab: HashMap<TabId, u64>,
    /// Binary `RSWB\x01` / `.xlsx` payloads uploaded over `POST /__ipc/stage-payload` right before
    /// `file.save` / `file.saveAs` / `lan.start` / `app.prepareClose` (0 Base64 / 0 JSON-RPC bloat).
    staged_payloads: HashMap<TabId, StagedClientPayload>,
}

impl IpcRouter {
    /// Creates a new [`IpcRouter`] rooted at `app_data_dir` (validated against `%TEMP%`).
    pub fn new(
        app_data_dir: &Path,
        lan_ui: Option<StaticAssetLookup>,
        use_shared_buffer_transport: bool,
    ) -> Result<Self, DocumentError> {
        let docs = DocumentManager::new(app_data_dir)?;
        let tokio_rt = tokio::runtime::Builder::new_multi_thread()
            .worker_threads(2)
            .thread_name("rs-desktop-rt")
            .enable_all()
            .build()
            .map_err(|e| DocumentError::Io {
                path: app_data_dir.to_path_buf(),
                detail: format!("failed to initialize Tokio runtime: {e}"),
            })?;

        Ok(Self {
            docs,
            lan: DesktopLanShare::new(),
            ui_theme: ActiveUiTheme::Light,
            ui_locale: crate::win_webview2::detect_system_locale().to_string(),
            lan_ui,
            use_shared_buffer_transport,
            async_file_open: false,
            tokio_rt,
            ipc_token: generate_random_ipc_token(),
            recovery_queue: RecoveryWriteQueue::new(),
            latest_snapshot_seq_by_tab: HashMap::new(),
            staged_payloads: HashMap::new(),
        })
    }

    /// Returns the per-launch random `X-RS-IPC-Token` guarding binary protocol IPC endpoints.
    #[inline]
    pub fn ipc_token(&self) -> &str {
        &self.ipc_token
    }

    /// Returns a cloneable Tokio runtime handle for offloading blocking I/O (such as protocol asset reads)
    /// off the `tao` / WebView2 UI thread.
    #[inline]
    pub fn tokio_handle(&self) -> tokio::runtime::Handle {
        self.tokio_rt.handle().clone()
    }

    /// Enqueues a staged atomic recovery checkpoint onto the strictly FIFO recovery worker thread
    /// so the UI thread never stalls on `File::sync_all()` and older writes can never overwrite newer ones.
    fn enqueue_async_recovery_write(
        &mut self,
        pending: PendingRecoveryWrite,
    ) -> Result<(), DocumentError> {
        self.recovery_queue.enqueue(pending)
    }

    /// Waits for all in-flight FIFO recovery disk writes to finish cleanly before reading,
    /// restoring, discarding, saving, or shutting down.
    pub fn drain_pending_recovery_writes(&mut self) {
        self.recovery_queue.drain();
    }

    /// Cloneable handle allowing `spawn_blocking` workers (such as `RecoveryRestoreAsync`) to wait
    /// for in-flight FIFO recovery writes off the Win32 UI thread (`0 ms` UI stall).
    pub fn recovery_drain_handle(&self) -> RecoveryDrainHandle {
        RecoveryDrainHandle {
            tx: self.recovery_queue.tx.clone(),
        }
    }

    /// Drains all in-flight FIFO recovery writes and returns any recorded per-tab disk write errors
    /// (`Ok(())` only when every drained write succeeded on disk).
    pub fn drain_and_check_recovery_writes(&mut self) -> Result<(), BTreeMap<u64, String>> {
        self.recovery_queue.drain();
        let errs = self.recovery_queue.all_errors();
        if errs.is_empty() { Ok(()) } else { Err(errs) }
    }

    /// Returns the most recent background recovery disk write error for `tab_id`, if any.
    pub fn last_recovery_write_error(&self, tab_id: TabId) -> Option<String> {
        self.recovery_queue.last_error_for_tab(tab_id)
    }

    /// Returns all currently recorded per-tab background recovery disk write errors.
    pub fn recovery_write_errors(&self) -> BTreeMap<u64, String> {
        self.recovery_queue.all_errors()
    }

    /// Clears any previously recorded background recovery write error for `tab_id` (e.g. after save).
    pub fn clear_recovery_write_error(&self, tab_id: TabId) {
        self.recovery_queue.clear_error_for_tab(tab_id);
    }

    /// Returns the highest committed client snapshot sequence number for `tab_id`, if any.
    #[inline]
    pub fn latest_snapshot_seq(&self, tab_id: TabId) -> Option<u64> {
        self.latest_snapshot_seq_by_tab.get(&tab_id).copied()
    }

    fn stale_snapshot_seq(&self, tab_id: TabId, seq: u64) -> Option<u64> {
        self.latest_snapshot_seq_by_tab
            .get(&tab_id)
            .copied()
            .filter(|&latest| seq <= latest)
    }

    pub(crate) fn bump_client_snapshot_seq(&mut self, tab_id: TabId, snapshot_seq: Option<u64>) {
        if let Some(seq) = snapshot_seq.filter(|&s| s > 0) {
            let entry = self.latest_snapshot_seq_by_tab.entry(tab_id).or_insert(0);
            if seq > *entry {
                *entry = seq;
            }
        }
    }

    /// Records a committed snapshot for `tab_id` (e.g. after `file.save`, `SaveFileDialog`,
    /// `app.prepareClose`, `lan.start`, or `print.generateHtml`), syncing both the internal FIFO
    /// queue sequence and the per-tab client monotonic sequence high-water mark.
    pub fn record_tab_snapshot_commit(&mut self, tab_id: TabId, snapshot_seq: Option<u64>) {
        self.recovery_queue.advance_seq_for_tab(tab_id);
        self.bump_client_snapshot_seq(tab_id, snapshot_seq);
    }

    /// Handles a raw binary `.xlsx` recovery upload (`POST rspreadsheet://localhost/__ipc/recovery-save?tabId=<id>`),
    /// bypassing Base64 & JSON overhead while sharing the exact same strictly FIFO recovery writer.
    pub fn handle_binary_recovery_save(
        &mut self,
        tab_id: TabId,
        xlsx_bytes: &[u8],
    ) -> Result<RecoveryManifest, DocumentError> {
        match self.handle_binary_recovery_save_with_seq(tab_id, xlsx_bytes, None)? {
            BinaryRecoveryOutcome::Accepted(manifest) => Ok(manifest),
            BinaryRecoveryOutcome::StaleIgnored { .. } => {
                unreachable!("unsequenced binary recovery save is never rejected as stale")
            }
        }
    }

    /// Handles a sequenced raw binary `.xlsx` recovery upload (`POST /__ipc/recovery-save?tabId=<id>&seq=<seq>`).
    /// Checks tab existence first (returning `DocumentError::TabNotFound` for closed tabs),
    /// then rejects stale arrivals whose `seq` is behind the latest committed sequence for `tab_id`.
    pub fn handle_binary_recovery_save_with_seq(
        &mut self,
        tab_id: TabId,
        xlsx_bytes: &[u8],
        client_seq: Option<u64>,
    ) -> Result<BinaryRecoveryOutcome, DocumentError> {
        let _ = self.docs.tab_info(tab_id)?;
        if let Some((seq, latest)) =
            client_seq.and_then(|s| self.stale_snapshot_seq(tab_id, s).map(|l| (s, l)))
        {
            return Ok(BinaryRecoveryOutcome::StaleIgnored {
                received_seq: seq,
                latest_seq: latest,
            });
        }

        let pending = self
            .docs
            .stage_tab_snapshot_and_recovery_with_seq(tab_id, xlsx_bytes, client_seq)?;
        let manifest = pending.manifest.clone();
        self.enqueue_async_recovery_write(pending)?;
        self.bump_client_snapshot_seq(tab_id, client_seq);
        Ok(BinaryRecoveryOutcome::Accepted(manifest))
    }

    /// Fast owned-buffer variant for the live Win32 `tao` event loop (`POST /__ipc/recovery-save`):
    /// validates `tab_id`, sequence freshness, and `RSWB\x01`/`.xlsx` header in `< 0.05 ms` on the
    /// UI thread (`0` bytes copied, `0` `.xlsx` DEFLATE re-encoding, `0` CRC-32 blocking!) and hands
    /// `Arc<Vec<u8>>` directly to `rs-recovery-fifo`.
    pub fn handle_binary_recovery_save_owned_fast(
        &mut self,
        tab_id: TabId,
        xlsx_bytes: Vec<u8>,
        client_seq: Option<u64>,
    ) -> Result<BinaryRecoveryOutcome, DocumentError> {
        let _ = self.docs.tab_info(tab_id)?;
        if let Some((seq, latest)) =
            client_seq.and_then(|s| self.stale_snapshot_seq(tab_id, s).map(|l| (s, l)))
        {
            return Ok(BinaryRecoveryOutcome::StaleIgnored {
                received_seq: seq,
                latest_seq: latest,
            });
        }

        let pending = self.docs.stage_tab_snapshot_and_recovery_owned_with_seq(
            tab_id,
            xlsx_bytes,
            client_seq,
            true,
        )?;
        let manifest = pending.manifest.clone();
        self.enqueue_async_recovery_write(pending)?;
        self.bump_client_snapshot_seq(tab_id, client_seq);
        Ok(BinaryRecoveryOutcome::Accepted(manifest))
    }

    /// Commits a [`CompletedRecoveryRestore`] produced off-thread and schedules any migrated recovery
    /// checkpoint write + old session cleanup onto `rs-recovery-fifo` (`0` Win32 disk I/O).
    pub fn commit_completed_recovery_restore_for_host(
        &mut self,
        request_id: String,
        completed: CompletedRecoveryRestore,
    ) -> IpcDispatchOutcome {
        let (opened, migrated_old_id) = self.docs.commit_recovery_restore(completed);
        let new_tab_id = TabId(opened.info.tab_id);
        if let Some(old_id) = migrated_old_id {
            if let Ok(pending) = self.docs.stage_recovery_write_fast(new_tab_id) {
                let _ = self.enqueue_async_recovery_write(pending);
            }
            let (xp, rp, jp, jlp) = self.docs.supersede_recovery_session(old_id, new_tab_id);
            let replaced_by = self.docs.recovery_manifest_path(new_tab_id);
            self.recovery_queue
                .enqueue_discard_files(xp, rp, jp, jlp, replaced_by);
            self.recovery_queue.clear_error_for_tab(old_id);
        }
        self.build_opened_tab_outcome_for_host(request_id, opened)
    }

    /// Evicts any orphaned binary payloads staged earlier than `now - STAGED_PAYLOAD_TTL` or belonging
    /// to tabs that are no longer open.
    pub fn reap_expired_staged_payloads(&mut self, now: std::time::Instant) -> usize {
        if self.staged_payloads.is_empty() {
            return 0;
        }
        let before = self.staged_payloads.len();
        let docs = &self.docs;
        self.staged_payloads.retain(|&tid, entry| {
            docs.tab_info(tid).is_ok()
                && now.saturating_duration_since(entry.staged_at) <= STAGED_PAYLOAD_TTL
        });
        before.saturating_sub(self.staged_payloads.len())
    }

    /// Stages a raw binary workbook payload (`RSWB\x01` or `.xlsx`) uploaded via
    /// `POST rspreadsheet://localhost/__ipc/stage-payload?tabId=<id>[&seq=<seq>]` for immediate
    /// consumption by the next `file.save` / `file.saveAs` / `lan.start` / `app.prepareClose` RPC.
    pub fn stage_client_payload(
        &mut self,
        tab_id: TabId,
        client_seq: Option<u64>,
        payload_bytes: Vec<u8>,
    ) -> Result<(), DocumentError> {
        let now = std::time::Instant::now();
        self.reap_expired_staged_payloads(now);
        let _ = self.docs.tab_info(tab_id)?;
        self.staged_payloads.insert(
            tab_id,
            StagedClientPayload {
                _client_seq: client_seq,
                bytes: payload_bytes,
                staged_at: now,
            },
        );
        Ok(())
    }

    fn take_request_payload_bytes(
        &mut self,
        tab_id: TabId,
        params: &Value,
        b64_key: &str,
    ) -> Result<Option<Vec<u8>>, String> {
        let now = std::time::Instant::now();
        self.reap_expired_staged_payloads(now);
        if params
            .get("useStagedPayload")
            .and_then(Value::as_bool)
            .unwrap_or(false)
        {
            if let Some(entry) = self.staged_payloads.remove(&tab_id) {
                return Ok(Some(entry.bytes));
            }
        }
        extract_optional_base64(params, b64_key)
    }

    /// Gracefully stops any active LAN collaboration server (flushing WAL, saving `.xlsx` atomically,
    /// reloading merged colleague edits back into `DocumentManager`, and cleaning the session WAL dir)
    /// and shuts down the FIFO worker.
    pub fn shutdown(&mut self) {
        self.staged_payloads.clear();
        self.recovery_queue.shutdown();
        if self.lan.is_running() {
            let prev_target = self.lan.active_session_target();
            let prev_wal_dir = self.lan.active_session_wal_dir();
            if self.tokio_rt.block_on(self.lan.stop()).is_ok() {
                if let Some((Some(tid), saved_path)) = prev_target {
                    let _ = self.docs.reload_tab_after_lan_stop(TabId(tid), &saved_path);
                }
                self.remove_lan_session_wal_dir_if_scoped(prev_wal_dir);
            }
        }
    }

    pub fn remove_lan_session_wal_dir_if_scoped(&self, wal_dir: Option<PathBuf>) {
        if let Some(dir) = wal_dir {
            if dir.parent() == Some(self.docs.lan_collab_dir()) {
                let _ = std::fs::remove_dir_all(&dir);
            }
        }
    }

    pub fn finish_tab_close_for_host(
        &mut self,
        rid: String,
        tab_id: TabId,
        discard: bool,
    ) -> IpcDispatchOutcome {
        self.finish_tab_close_for_host_with_client(rid, tab_id, discard, &[], false)
    }

    pub fn finish_tab_close_for_host_with_client(
        &mut self,
        rid: String,
        tab_id: TabId,
        discard: bool,
        client_loaded_tabs: &[TabId],
        _client_creates_blank: bool,
    ) -> IpcDispatchOutcome {
        match self.docs.close_tab_for_client(
            tab_id,
            discard,
            client_loaded_tabs,
            self.use_shared_buffer_transport,
        ) {
            Ok(TabCloseOutcome::AlreadyLoaded(info)) => {
                self.recovery_queue.clear_tab(tab_id);
                self.latest_snapshot_seq_by_tab.remove(&tab_id);
                self.staged_payloads.remove(&tab_id);
                let title = info.title.clone();
                let tabs = self.docs.list_tabs();
                let active_id = self.docs.active_tab_id().map(|t| t.0);
                IpcDispatchOutcome::respond_with_effect(
                    IpcResponse::ok(
                        rid,
                        json!({
                            "closedTabId": tab_id.0,
                            "tab": info,
                            "tabs": tabs,
                            "activeTabId": active_id,
                            "delivery": "already-loaded",
                        }),
                    ),
                    HostSideEffect::UpdateWindowTitle { title },
                )
            }
            Ok(TabCloseOutcome::NeedsLoad(next_active)) => {
                self.recovery_queue.clear_tab(tab_id);
                self.latest_snapshot_seq_by_tab.remove(&tab_id);
                self.staged_payloads.remove(&tab_id);
                self.build_opened_tab_outcome(rid, next_active)
            }
            Ok(TabCloseOutcome::NoTabsRemaining) => {
                self.recovery_queue.clear_tab(tab_id);
                self.latest_snapshot_seq_by_tab.remove(&tab_id);
                self.staged_payloads.remove(&tab_id);
                IpcDispatchOutcome::respond_with_effect(
                    IpcResponse::ok(
                        rid,
                        json!({
                            "closedTabId": tab_id.0,
                            "tab": Value::Null,
                            "tabs": [],
                            "activeTabId": Value::Null,
                            "delivery": "no-tabs",
                            "recentFiles": self.docs.list_recent_files(),
                        }),
                    ),
                    HostSideEffect::UpdateWindowTitle {
                        title: String::new(),
                    },
                )
            }
            Err(err) => self.map_doc_error(rid, err),
        }
    }

    pub fn build_lan_stop_outcome_for_host(
        &self,
        rid: String,
        saved_rooms: usize,
        reloaded: Option<OpenedTabPayload>,
    ) -> IpcDispatchOutcome {
        if let Some(reloaded) = reloaded {
            let tid = reloaded.info.tab_id;
            let tabs = self.docs.list_tabs();
            let active_id = self.docs.active_tab_id().map(|t| t.0);
            let is_active_tab = active_id == Some(tid);

            if is_active_tab && self.use_shared_buffer_transport {
                let effect = HostSideEffect::SendSharedBuffer {
                    tab_id: reloaded.info.tab_id,
                    title: reloaded.info.title.clone(),
                    format_badge: reloaded.info.format_badge.clone(),
                    bytes: reloaded.transfer_xlsx_bytes,
                    journal_ops: reloaded.journal_ops,
                    from_async_open: false,
                };
                return IpcDispatchOutcome::respond_with_effect(
                    IpcResponse::ok(
                        rid,
                        json!({
                            "active": false,
                            "savedRooms": saved_rooms,
                            "tab": reloaded.info,
                            "tabs": tabs,
                            "activeTabId": active_id,
                            "delivery": "shared-buffer",
                        }),
                    ),
                    effect,
                );
            }

            let mut body = json!({
                "active": false,
                "savedRooms": saved_rooms,
                "tab": reloaded.info,
                "tabs": tabs,
                "activeTabId": active_id,
            });
            if is_active_tab {
                body["delivery"] = json!("inline-base64");
                body["xlsxBase64"] = json!(encode_base64(&reloaded.transfer_xlsx_bytes));
            }
            return IpcDispatchOutcome::respond(IpcResponse::ok(rid, body));
        }

        IpcDispatchOutcome::respond(IpcResponse::ok(
            rid,
            json!({
                "active": false,
                "savedRooms": saved_rooms,
                "tabs": self.docs.list_tabs(),
                "activeTabId": self.docs.active_tab_id().map(|t| t.0),
            }),
        ))
    }

    /// Parses and executes a raw JSON-RPC message string from the WebView.
    pub fn handle_raw_json(&mut self, raw_json: &str) -> IpcDispatchOutcome {
        let req: IpcRequest = match serde_json::from_str(raw_json) {
            Ok(r) => r,
            Err(err) => {
                return IpcDispatchOutcome::respond(IpcResponse::err(
                    "",
                    "INVALID_JSON",
                    format!("Gói lệnh IPC không đúng định dạng JSON: {err}"),
                    false,
                ));
            }
        };
        self.dispatch(req)
    }

    /// Executes a parsed [`IpcRequest`].
    pub fn dispatch(&mut self, req: IpcRequest) -> IpcDispatchOutcome {
        self.reap_expired_staged_payloads(std::time::Instant::now());
        let rid = req.request_id.clone();
        match req.method.as_str() {
            "app.getEnv" => {
                self.drain_pending_recovery_writes();
                let recoverable = self
                    .docs
                    .list_recoverable_sessions()
                    .unwrap_or_default();
                let active_lan_wal = self.lan.active_session_wal_dir();
                let recoverable_lan = self
                    .docs
                    .list_recoverable_lan_sessions(active_lan_wal.as_deref())
                    .unwrap_or_default();
                let lan_status = if self.async_file_open {
                    self.lan.cached_status()
                } else {
                    self.tokio_rt.block_on(self.lan.status())
                };
                let donate_vietqr_svg = crate::lan_server::generate_author_vietqr_svg()
                    .unwrap_or_default();
                IpcDispatchOutcome::respond(IpcResponse::ok(
                    rid,
                    json!({
                        "version": env!("CARGO_PKG_VERSION"),
                        "platform": std::env::consts::OS,
                        "arch": std::env::consts::ARCH,
                        "appDataDir": self.docs.app_data_dir().to_string_lossy(),
                        "webview2UserDataDir": self.docs.webview2_user_data_dir().to_string_lossy(),
                        "recoveryDir": self.docs.recovery_dir().to_string_lossy(),
                        "theme": self.ui_theme,
                        "locale": self.ui_locale,
                        "systemLocale": crate::win_webview2::detect_system_locale(),
                        "sharedBufferEnabled": self.use_shared_buffer_transport,
                        "ipcToken": self.ipc_token,
                        "tabs": self.docs.list_tabs(),
                        "activeTabId": self.docs.active_tab_id().map(|t| t.0),
                        "recentFiles": self.docs.list_recent_files(),
                        "recoverableSessions": recoverable,
                        "recoverableLanSessions": recoverable_lan,
                        "recoveryWriteErrors": self.recovery_queue.all_errors(),
                        "lanStatus": lan_status,
                        "donateVietQrSvg": donate_vietqr_svg,
                    }),
                ))
            }

            "app.setLocale" => {
                let raw = req
                    .params
                    .get("locale")
                    .and_then(Value::as_str)
                    .unwrap_or("")
                    .trim();
                let normalized = if raw.is_empty() {
                    crate::win_webview2::detect_system_locale()
                } else {
                    rspreadsheet_locale::LocaleId::from_locale_tag(raw)
                        .unwrap_or(rspreadsheet_locale::LocaleId::EnUs)
                        .tag()
                };
                self.ui_locale = normalized.to_string();
                IpcDispatchOutcome::respond(IpcResponse::ok(
                    rid,
                    json!({ "locale": self.ui_locale }),
                ))
            }

            "app.reclaimMemory" => {
                crate::win_webview2::trim_host_process_memory();
                IpcDispatchOutcome::respond(IpcResponse::ok(rid, json!({ "ok": true })))
            }

            "app.setTheme" => {
                let mode_str = req
                    .params
                    .get("theme")
                    .and_then(Value::as_str)
                    .unwrap_or("light");
                let theme = if mode_str.eq_ignore_ascii_case("dark") {
                    ActiveUiTheme::Dark
                } else {
                    ActiveUiTheme::Light
                };
                self.ui_theme = theme;
                IpcDispatchOutcome::respond_with_effect(
                    IpcResponse::ok(rid, json!({ "theme": theme })),
                    HostSideEffect::SetWindowTheme { theme },
                )
            }

            "app.registerFiles" => {
                let exe = match std::env::current_exe() {
                    Ok(p) => p,
                    Err(e) => {
                        return IpcDispatchOutcome::respond(IpcResponse::err(
                            rid,
                            "EXE_PATH_ERROR",
                            format!("Không xác định được đường dẫn ứng dụng: {e}"),
                            false,
                        ));
                    }
                };
                match register_current_user_file_associations(&exe) {
                    Ok(()) => IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({ "registered": true, "exePath": exe.to_string_lossy() }),
                    )),
                    Err(e) => IpcDispatchOutcome::respond(IpcResponse::err(
                        rid,
                        "FILE_ASSOC_FAILED",
                        e.to_string(),
                        false,
                    )),
                }
            }

            "app.unregisterFiles" => match unregister_current_user_file_associations() {
                Ok(()) => IpcDispatchOutcome::respond(IpcResponse::ok(
                    rid,
                    json!({ "unregistered": true }),
                )),
                Err(e) => IpcDispatchOutcome::respond(IpcResponse::err(
                    rid,
                    "FILE_ASSOC_FAILED",
                    e.to_string(),
                    false,
                )),
            },

            "app.prepareClose" => {
                self.drain_pending_recovery_writes();
                let target_tab =
                    extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id());
                let mark_dirty = req
                    .params
                    .get("dirty")
                    .and_then(Value::as_bool)
                    .unwrap_or(false);
                let snapshot_seq = extract_snapshot_seq(&req.params);

                if let Some(tid) = target_tab {
                    let active_sheet = req
                        .params
                        .get("activeSheetIndex")
                        .and_then(Value::as_u64)
                        .map(|n| n as usize);
                    let journal_ops_opt = req
                        .params
                        .get("journalOps")
                        .and_then(Value::as_array)
                        .filter(|ops| !ops.is_empty())
                        .cloned();

                    if let Some(ops) = journal_ops_opt {
                        let tab_already_dirty =
                            self.docs.tab_info(tid).map(|t| t.dirty).unwrap_or(false);
                        if mark_dirty || tab_already_dirty {
                            match self.docs.stage_tab_journal_append_with_seq(
                                tid,
                                ops,
                                active_sheet,
                                snapshot_seq,
                            ) {
                                Ok(pending) => {
                                    if let Err(err) = pending.commit_to_disk() {
                                        return self.map_doc_error(rid, err);
                                    }
                                    self.recovery_queue.clear_error_for_tab(tid);
                                }
                                Err(err) => return self.map_doc_error(rid, err),
                            }
                        }
                        self.record_tab_snapshot_commit(tid, snapshot_seq);
                    } else {
                        match self.take_request_payload_bytes(tid, &req.params, "xlsxBase64") {
                            Ok(Some(bytes)) if !bytes.is_empty() => {
                                let tab_already_dirty = self
                                    .docs
                                    .tab_info(tid)
                                    .map(|t| t.dirty)
                                    .unwrap_or(false);
                                if mark_dirty || tab_already_dirty {
                                    match self.docs.stage_tab_snapshot_and_recovery_with_seq(
                                        tid,
                                        &bytes,
                                        snapshot_seq,
                                    ) {
                                        Ok(pending) => {
                                            if let Err(err) = pending.commit_to_disk() {
                                                return self.map_doc_error(rid, err);
                                            }
                                            self.recovery_queue.clear_error_for_tab(tid);
                                        }
                                        Err(err) => return self.map_doc_error(rid, err),
                                    }
                                } else {
                                    let _ = self.docs.refresh_clean_tab_snapshot(tid, &bytes);
                                }
                                self.record_tab_snapshot_commit(tid, snapshot_seq);
                            }
                            Ok(_) => {
                                self.record_tab_snapshot_commit(tid, snapshot_seq);
                            }
                            Err(msg) => {
                                return IpcDispatchOutcome::respond(IpcResponse::err(
                                    rid,
                                    "INVALID_BASE64",
                                    msg,
                                    false,
                                ));
                            }
                        }
                    }
                }

                let flushed_count = self.docs.flush_dirty_tabs_recovery();
                let dirty_tabs = self.docs.dirty_tabs();
                IpcDispatchOutcome::respond_with_effect(
                    IpcResponse::ok(
                        rid,
                        json!({
                            "canCloseImmediately": dirty_tabs.is_empty(),
                            "dirtyTabCount": dirty_tabs.len(),
                            "dirtyTabs": dirty_tabs,
                            "flushedRecoveryCount": flushed_count,
                        }),
                    ),
                    HostSideEffect::CloseHandshakeInProgress,
                )
            }

            "app.confirmClose" => {
                self.drain_pending_recovery_writes();
                let confirm = req
                    .params
                    .get("confirm")
                    .and_then(Value::as_bool)
                    .unwrap_or(false);
                let discard_recovery = req
                    .params
                    .get("discardRecovery")
                    .and_then(Value::as_bool)
                    .unwrap_or(false);

                if confirm {
                    if discard_recovery {
                        for tab in self.docs.list_tabs() {
                            self.docs.discard_owned_tab_recovery(TabId(tab.tab_id));
                        }
                    }
                    IpcDispatchOutcome::respond_with_effect(
                        IpcResponse::ok(rid, json!({ "closing": true })),
                        HostSideEffect::ExitApplication,
                    )
                } else {
                    IpcDispatchOutcome::respond_with_effect(
                        IpcResponse::ok(rid, json!({ "closing": false })),
                        HostSideEffect::CancelCloseRequest,
                    )
                }
            }

            "tab.list" => IpcDispatchOutcome::respond(IpcResponse::ok(
                rid,
                json!({
                    "tabs": self.docs.list_tabs(),
                    "activeTabId": self.docs.active_tab_id().map(|t| t.0),
                }),
            )),

            "tab.new" => {
                let title = req.params.get("title").and_then(Value::as_str);
                let client_creates_blank = req
                    .params
                    .get("clientCreatesBlankSession")
                    .and_then(Value::as_bool)
                    .unwrap_or(false);
                match self.docs.create_blank_tab(title) {
                    Ok(opened) if client_creates_blank => {
                        let win_title = opened.info.title.clone();
                        let tabs = self.docs.list_tabs();
                        let active_id = self.docs.active_tab_id().map(|t| t.0);
                        IpcDispatchOutcome::respond_with_effect(
                            IpcResponse::ok(
                                rid,
                                json!({
                                    "tab": opened.info,
                                    "tabs": tabs,
                                    "activeTabId": active_id,
                                    "delivery": "client-blank",
                                }),
                            ),
                            HostSideEffect::UpdateWindowTitle { title: win_title },
                        )
                    }
                    Ok(opened) => self.build_opened_tab_outcome(rid, opened),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "tab.switch" => {
                let Some(tab_id) = extract_tab_id(&req.params) else {
                    return missing_param_outcome(rid, "tabId");
                };
                let client_has_live = req
                    .params
                    .get("clientHasLiveSession")
                    .and_then(Value::as_bool)
                    .unwrap_or(false);
                let prev_tab_id = req
                    .params
                    .get("previousTabId")
                    .and_then(Value::as_u64)
                    .map(TabId);
                let prev_seq = req
                    .params
                    .get("previousSnapshotSeq")
                    .and_then(Value::as_u64)
                    .filter(|&s| s > 0);
                if let (Some(prev_id), Some(prev_b64)) = (
                    prev_tab_id,
                    req.params.get("previousXlsxBase64").and_then(Value::as_str),
                ) {
                    let is_stale = prev_seq
                        .and_then(|s| self.stale_snapshot_seq(prev_id, s))
                        .is_some();
                    if !is_stale {
                        let staged = decode_base64(prev_b64)
                            .ok()
                            .filter(|b| !b.is_empty())
                            .and_then(|prev_bytes| {
                                self.docs
                                    .stage_tab_snapshot_and_recovery_with_seq(
                                        prev_id,
                                        &prev_bytes,
                                        prev_seq,
                                    )
                                    .ok()
                            });
                        if let Some(pending) = staged {
                            if self.enqueue_async_recovery_write(pending).is_ok() {
                                self.bump_client_snapshot_seq(prev_id, prev_seq);
                            }
                        }
                    }
                } else if let (Some(prev_id), Some(s)) = (prev_tab_id, prev_seq) {
                    self.bump_client_snapshot_seq(prev_id, Some(s));
                }

                if client_has_live {
                    return match self.docs.activate_tab_metadata_only(tab_id) {
                        Ok(info) => {
                            let win_title = info.title.clone();
                            let tabs = self.docs.list_tabs();
                            let active_id = self.docs.active_tab_id().map(|t| t.0);
                            IpcDispatchOutcome::respond_with_effect(
                                IpcResponse::ok(
                                    rid,
                                    json!({
                                        "tab": info,
                                        "tabs": tabs,
                                        "activeTabId": active_id,
                                        "delivery": "already-loaded",
                                    }),
                                ),
                                HostSideEffect::UpdateWindowTitle { title: win_title },
                            )
                        }
                        Err(err) => self.map_doc_error(rid, err),
                    };
                }

                let switched = if self.use_shared_buffer_transport {
                    self.docs.switch_tab_hydrated(tab_id)
                } else {
                    self.docs.switch_tab(tab_id)
                };
                match switched {
                    Ok(opened) => self.build_opened_tab_outcome(rid, opened),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "tab.close" => {
                self.drain_pending_recovery_writes();
                let Some(tab_id) = extract_tab_id(&req.params) else {
                    return missing_param_outcome(rid, "tabId");
                };
                let discard = req
                    .params
                    .get("discardRecovery")
                    .and_then(Value::as_bool)
                    .unwrap_or(true);
                let client_creates_blank = req
                    .params
                    .get("clientCreatesBlankSession")
                    .and_then(Value::as_bool)
                    .unwrap_or(false);
                let loaded_tabs: Vec<TabId> = req
                    .params
                    .get("loadedTabIds")
                    .and_then(Value::as_array)
                    .map(|arr| arr.iter().filter_map(Value::as_u64).map(TabId).collect())
                    .unwrap_or_default();
                if let Some((Some(lan_tid), saved_path)) = self.lan.active_session_target() {
                    if lan_tid == tab_id.0 {
                        if self.async_file_open {
                            return IpcDispatchOutcome::defer_to_host(
                                HostSideEffect::TabCloseWithLanStopAsync {
                                    request_id: rid,
                                    tab_id: tab_id.0,
                                    discard_recovery: discard,
                                    client_loaded_tabs: loaded_tabs,
                                    client_creates_blank,
                                },
                            );
                        }
                        let prev_wal_dir = self.lan.active_session_wal_dir();
                        if self.tokio_rt.block_on(self.lan.stop()).is_ok() {
                            let _ = self.docs.reload_tab_after_lan_stop(tab_id, &saved_path);
                            self.remove_lan_session_wal_dir_if_scoped(prev_wal_dir);
                        }
                    }
                }
                self.finish_tab_close_for_host_with_client(
                    rid,
                    tab_id,
                    discard,
                    &loaded_tabs,
                    client_creates_blank,
                )
            }

            "tab.markDirty" => {
                let Some(tab_id) = extract_tab_id(&req.params) else {
                    return missing_param_outcome(rid, "tabId");
                };
                let dirty = req
                    .params
                    .get("dirty")
                    .and_then(Value::as_bool)
                    .unwrap_or(true);
                let active_sheet = req
                    .params
                    .get("activeSheetIndex")
                    .and_then(Value::as_u64)
                    .map(|n| n as usize);
                let snapshot_seq = extract_snapshot_seq(&req.params);
                if dirty {
                    if let Some(seq) = snapshot_seq {
                        if self.stale_snapshot_seq(tab_id, seq).is_some() {
                            return match self.docs.tab_info(tab_id) {
                                Ok(info) => IpcDispatchOutcome::respond(IpcResponse::ok(
                                    rid,
                                    json!({
                                        "tab": info,
                                        "tabs": self.docs.list_tabs(),
                                        "staleIgnored": true,
                                    }),
                                )),
                                Err(err) => self.map_doc_error(rid, err),
                            };
                        }
                    }
                }
                match self
                    .docs
                    .set_tab_dirty_with_seq(tab_id, dirty, active_sheet, snapshot_seq)
                {
                    Ok(info) => {
                        self.bump_client_snapshot_seq(tab_id, snapshot_seq);
                        IpcDispatchOutcome::respond(IpcResponse::ok(
                            rid,
                            json!({
                                "tab": info,
                                "tabs": self.docs.list_tabs(),
                            }),
                        ))
                    }
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "file.openDialog" => {
                IpcDispatchOutcome::defer_to_host(HostSideEffect::OpenFileDialog {
                    request_id: rid,
                    locale: self.ui_locale.clone(),
                })
            }

            "file.listRecent" => IpcDispatchOutcome::respond(IpcResponse::ok(
                rid,
                json!({
                    "recentFiles": self.docs.list_recent_files(),
                }),
            )),

            "file.removeRecent" => {
                let Some(path_str) = req.params.get("path").and_then(Value::as_str) else {
                    return missing_param_outcome(rid, "path");
                };
                let updated = self.docs.remove_recent_file(path_str);
                IpcDispatchOutcome::respond(IpcResponse::ok(
                    rid,
                    json!({
                        "recentFiles": updated,
                    }),
                ))
            }

            "file.openRecent" => {
                let Some(path_str) = req.params.get("path").and_then(Value::as_str) else {
                    return missing_param_outcome(rid, "path");
                };
                let cleaned_path_str = clean_display_path_str(path_str);
                let effective_str = if cleaned_path_str.is_empty() {
                    path_str
                } else {
                    cleaned_path_str.as_str()
                };
                let target_path = Path::new(effective_str);
                match std::fs::metadata(target_path) {
                    Ok(meta) if meta.is_file() => {}
                    Ok(_) => {
                        let updated = self.docs.remove_recent_file(effective_str);
                        return IpcDispatchOutcome::respond(IpcResponse::err_with_details(
                            rid,
                            "RECENT_FILE_MISSING",
                            format!(
                                "Không tìm thấy tệp {:?} trên ổ đĩa. Mục này đã được xóa khỏi danh sách Gần đây.",
                                effective_str
                            ),
                            false,
                            Some(json!({
                                "path": effective_str,
                                "recentFiles": updated,
                            })),
                        ));
                    }
                    Err(err) => {
                        let is_temp_net_unavailable =
                            matches!(err.raw_os_error(), Some(53 | 64 | 67 | 1222 | 1231));
                        if is_temp_net_unavailable {
                            return self.map_doc_error(
                                rid,
                                DocumentError::Io {
                                    path: target_path.to_path_buf(),
                                    detail: err.to_string(),
                                },
                            );
                        }
                        let updated = self.docs.remove_recent_file(effective_str);
                        return IpcDispatchOutcome::respond(IpcResponse::err_with_details(
                            rid,
                            "RECENT_FILE_MISSING",
                            format!(
                                "Không tìm thấy tệp {:?} trên ổ đĩa. Mục này đã được xóa khỏi danh sách Gần đây.",
                                effective_str
                            ),
                            false,
                            Some(json!({
                                "path": effective_str,
                                "recentFiles": updated,
                            })),
                        ));
                    }
                }
                if self.async_file_open {
                    return IpcDispatchOutcome::defer_to_host(HostSideEffect::OpenFilePathAsync {
                        request_id: rid,
                        path: target_path.to_path_buf(),
                    });
                }
                match self.docs.open_file(target_path) {
                    Ok(opened) => self.build_opened_tab_outcome(rid, opened),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "file.openPath" => {
                let Some(path_str) = req.params.get("path").and_then(Value::as_str) else {
                    return missing_param_outcome(rid, "path");
                };
                if self.async_file_open {
                    return IpcDispatchOutcome::defer_to_host(HostSideEffect::OpenFilePathAsync {
                        request_id: rid,
                        path: PathBuf::from(path_str),
                    });
                }
                match self.docs.open_file(Path::new(path_str)) {
                    Ok(opened) => self.build_opened_tab_outcome(rid, opened),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "file.ackSharedBuffer" => {
                let Some(transfer_id) = req
                    .params
                    .get("transferId")
                    .and_then(Value::as_str)
                    .map(str::to_string)
                else {
                    return missing_param_outcome(rid, "transferId");
                };
                IpcDispatchOutcome::respond_with_effect(
                    IpcResponse::ok(rid, json!({ "closed": true, "transferId": transfer_id })),
                    HostSideEffect::CloseSharedBuffer { transfer_id },
                )
            }

            "file.convertXlsBase64" => {
                let Some(b64) = req.params.get("base64").and_then(Value::as_str) else {
                    return missing_param_outcome(rid, "base64");
                };
                let raw_xls = match decode_base64(b64) {
                    Ok(b) => b,
                    Err(msg) => {
                        return IpcDispatchOutcome::respond(IpcResponse::err(
                            rid,
                            "INVALID_BASE64",
                            msg,
                            false,
                        ));
                    }
                };
                match convert_xls_to_xlsx_bytes(&raw_xls) {
                    Ok((wb, _, xlsx_bytes)) => {
                        let sheet_names: Vec<String> =
                            wb.sheets.iter().map(|s| s.name.clone()).collect();
                        IpcDispatchOutcome::respond(IpcResponse::ok(
                            rid,
                            json!({
                                "xlsxBase64": encode_base64(&xlsx_bytes),
                                "byteLength": xlsx_bytes.len(),
                                "sheetNames": sheet_names,
                            }),
                        ))
                    }
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "file.save" => {
                self.drain_pending_recovery_writes();
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                let snapshot_seq = extract_snapshot_seq(&req.params);
                let latest_bytes =
                    match self.take_request_payload_bytes(tab_id, &req.params, "xlsxBase64") {
                        Ok(opt) => opt,
                        Err(msg) => {
                            return IpcDispatchOutcome::respond(IpcResponse::err(
                                rid,
                                "INVALID_BASE64",
                                msg,
                                false,
                            ));
                        }
                    };

                if self.async_file_open {
                    match self
                        .docs
                        .prepare_save_tab_with_seq(tab_id, latest_bytes.as_deref(), snapshot_seq)
                    {
                        Ok(plan) => {
                            return IpcDispatchOutcome::defer_to_host(HostSideEffect::FileSaveAsync {
                                request_id: rid,
                                plan,
                                snapshot_seq,
                            });
                        }
                        Err(DocumentError::SaveAsRequired {
                            tab_id: req_tid,
                            reason,
                        }) => {
                            let prompt_dialog = req
                                .params
                                .get("promptIfSaveAsRequired")
                                .and_then(Value::as_bool)
                                .unwrap_or(false);
                            if prompt_dialog {
                                let suggested = self
                                    .docs
                                    .tab_info(tab_id)
                                    .map(|t| suggested_save_as_filename(&t))
                                    .unwrap_or_else(|_| "Workbook.xlsx".to_string());
                                return IpcDispatchOutcome::defer_to_host(
                                    HostSideEffect::SaveFileDialog {
                                        request_id: rid,
                                        tab_id: tab_id.0,
                                        suggested_name: suggested,
                                        xlsx_bytes: latest_bytes,
                                        snapshot_seq,
                                        locale: self.ui_locale.clone(),
                                    },
                                );
                            }
                            return self.map_doc_error(
                                rid,
                                DocumentError::SaveAsRequired {
                                    tab_id: req_tid,
                                    reason,
                                },
                            );
                        }
                        Err(err) => return self.map_doc_error(rid, err),
                    }
                }

                match self
                    .docs
                    .save_tab_with_seq(tab_id, latest_bytes.as_deref(), snapshot_seq)
                {
                    Ok(info) => {
                        self.recovery_queue.clear_error_for_tab(tab_id);
                        if info.dirty {
                            self.bump_client_snapshot_seq(tab_id, snapshot_seq);
                        } else {
                            self.record_tab_snapshot_commit(tab_id, snapshot_seq);
                        }
                        IpcDispatchOutcome::respond(IpcResponse::ok(
                            rid,
                            json!({
                                "saved": true,
                                "tab": info,
                                "tabs": self.docs.list_tabs(),
                                "recentFiles": self.docs.list_recent_files(),
                            }),
                        ))
                    }
                    Err(DocumentError::SaveAsRequired { tab_id: req_tid, reason }) => {
                        let prompt_dialog = req
                            .params
                            .get("promptIfSaveAsRequired")
                            .and_then(Value::as_bool)
                            .unwrap_or(false);
                        if prompt_dialog {
                            let suggested = self
                                .docs
                                .tab_info(tab_id)
                                .map(|t| suggested_save_as_filename(&t))
                                .unwrap_or_else(|_| "Workbook.xlsx".to_string());
                            IpcDispatchOutcome::defer_to_host(HostSideEffect::SaveFileDialog {
                                request_id: rid,
                                tab_id: tab_id.0,
                                suggested_name: suggested,
                                xlsx_bytes: latest_bytes,
                                snapshot_seq,
                                locale: self.ui_locale.clone(),
                            })
                        } else {
                            self.map_doc_error(
                                rid,
                                DocumentError::SaveAsRequired {
                                    tab_id: req_tid,
                                    reason,
                                },
                            )
                        }
                    }
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "file.saveAs" => {
                self.drain_pending_recovery_writes();
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                let snapshot_seq = extract_snapshot_seq(&req.params);
                let latest_bytes =
                    match self.take_request_payload_bytes(tab_id, &req.params, "xlsxBase64") {
                        Ok(opt) => opt,
                        Err(msg) => {
                            return IpcDispatchOutcome::respond(IpcResponse::err(
                                rid,
                                "INVALID_BASE64",
                                msg,
                                false,
                            ));
                        }
                    };

                if let Some(dest_str) = req.params.get("path").and_then(Value::as_str) {
                    if self.async_file_open {
                        return match self.docs.prepare_save_tab_as_with_seq(
                            tab_id,
                            Path::new(dest_str),
                            latest_bytes.as_deref(),
                            snapshot_seq,
                        ) {
                            Ok(plan) => {
                                IpcDispatchOutcome::defer_to_host(HostSideEffect::FileSaveAsync {
                                    request_id: rid,
                                    plan,
                                    snapshot_seq,
                                })
                            }
                            Err(err) => self.map_doc_error(rid, err),
                        };
                    }
                    match self.docs.save_tab_as_with_seq(
                        tab_id,
                        Path::new(dest_str),
                        latest_bytes.as_deref(),
                        snapshot_seq,
                    ) {
                        Ok(info) => {
                            self.recovery_queue.clear_error_for_tab(tab_id);
                            if info.dirty {
                                self.bump_client_snapshot_seq(tab_id, snapshot_seq);
                            } else {
                                self.record_tab_snapshot_commit(tab_id, snapshot_seq);
                            }
                            IpcDispatchOutcome::respond(IpcResponse::ok(
                                rid,
                                json!({
                                    "saved": true,
                                    "tab": info,
                                    "tabs": self.docs.list_tabs(),
                                    "recentFiles": self.docs.list_recent_files(),
                                }),
                            ))
                        }
                        Err(err) => self.map_doc_error(rid, err),
                    }
                } else {
                    let suggested = self
                        .docs
                        .tab_info(tab_id)
                        .map(|t| suggested_save_as_filename(&t))
                        .unwrap_or_else(|_| "Workbook.xlsx".to_string());
                    IpcDispatchOutcome::defer_to_host(HostSideEffect::SaveFileDialog {
                        request_id: rid,
                        tab_id: tab_id.0,
                        suggested_name: suggested,
                        xlsx_bytes: latest_bytes,
                        snapshot_seq,
                        locale: self.ui_locale.clone(),
                    })
                }
            }

            "recovery.save" => {
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                let snapshot_seq = extract_snapshot_seq(&req.params);
                let prev_write_error = self.recovery_queue.last_error_for_tab(tab_id);
                if let Err(err) = self.docs.tab_info(tab_id) {
                    return self.map_doc_error(rid, err);
                }
                if let Some((seq, latest)) =
                    snapshot_seq.and_then(|s| self.stale_snapshot_seq(tab_id, s).map(|l| (s, l)))
                {
                    return IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({
                            "staleIgnored": true,
                            "receivedSeq": seq,
                            "latestSeq": latest,
                            "previousWriteError": prev_write_error,
                        }),
                    ));
                }
                let staged =
                    match self.take_request_payload_bytes(tab_id, &req.params, "xlsxBase64") {
                        Ok(Some(bytes)) => self
                            .docs
                            .stage_tab_snapshot_and_recovery_with_seq(tab_id, &bytes, snapshot_seq),
                        Ok(None) => self.docs.stage_recovery_write(tab_id),
                        Err(msg) => {
                            return IpcDispatchOutcome::respond(IpcResponse::err(
                                rid,
                                "INVALID_BASE64",
                                msg,
                                false,
                            ));
                        }
                    };
                match staged {
                    Ok(pending) => {
                        let manifest = pending.manifest.clone();
                        match self.enqueue_async_recovery_write(pending) {
                            Ok(()) => {
                                self.bump_client_snapshot_seq(tab_id, snapshot_seq);
                                IpcDispatchOutcome::respond(IpcResponse::ok(
                                    rid,
                                    json!({
                                        "staleIgnored": false,
                                        "recovery": manifest,
                                        "previousWriteError": prev_write_error,
                                    }),
                                ))
                            }
                            Err(err) => self.map_doc_error(rid, err),
                        }
                    }
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "recovery.appendJournal" => {
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                let Some(ops) = req.params.get("ops").and_then(Value::as_array) else {
                    return missing_param_outcome(rid, "ops");
                };
                let snapshot_seq = extract_snapshot_seq(&req.params);
                let active_sheet = req
                    .params
                    .get("activeSheetIndex")
                    .and_then(Value::as_u64)
                    .map(|n| n as usize);
                let prev_write_error = self.recovery_queue.last_error_for_tab(tab_id);
                if let Err(err) = self.docs.tab_info(tab_id) {
                    return self.map_doc_error(rid, err);
                }
                if let Some((seq, latest)) =
                    snapshot_seq.and_then(|s| self.stale_snapshot_seq(tab_id, s).map(|l| (s, l)))
                {
                    return IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({
                            "staleIgnored": true,
                            "receivedSeq": seq,
                            "latestSeq": latest,
                            "previousWriteError": prev_write_error,
                        }),
                    ));
                }
                if ops.is_empty() {
                    self.bump_client_snapshot_seq(tab_id, snapshot_seq);
                    return IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({
                            "staleIgnored": false,
                            "emptyIgnored": true,
                            "previousWriteError": prev_write_error,
                        }),
                    ));
                }
                match self.docs.stage_tab_journal_append_with_seq(
                    tab_id,
                    ops.clone(),
                    active_sheet,
                    snapshot_seq,
                ) {
                    Ok(pending) => {
                        let manifest = pending.manifest.clone();
                        match self.enqueue_async_recovery_write(pending) {
                            Ok(()) => {
                                self.bump_client_snapshot_seq(tab_id, snapshot_seq);
                                IpcDispatchOutcome::respond(IpcResponse::ok(
                                    rid,
                                    json!({
                                        "staleIgnored": false,
                                        "recovery": manifest,
                                        "previousWriteError": prev_write_error,
                                    }),
                                ))
                            }
                            Err(err) => self.map_doc_error(rid, err),
                        }
                    }
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "recovery.list" => {
                self.drain_pending_recovery_writes();
                let write_errors = self.recovery_queue.all_errors();
                match self.docs.list_recoverable_sessions() {
                    Ok(list) => IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({
                            "sessions": list,
                            "writeErrors": write_errors,
                        }),
                    )),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "recovery.restore" => {
                let Some(tab_id) = extract_tab_id(&req.params) else {
                    return missing_param_outcome(rid, "tabId");
                };
                let restore_as_new = req
                    .params
                    .get("restoreAsNew")
                    .and_then(Value::as_bool)
                    .unwrap_or(false);
                if self.async_file_open {
                    let plan = self.docs.prepare_recovery_restore_plan(
                        tab_id,
                        restore_as_new,
                        self.use_shared_buffer_transport,
                    );
                    return IpcDispatchOutcome::defer_to_host(
                        HostSideEffect::RecoveryRestoreAsync {
                            request_id: rid,
                            plan,
                        },
                    );
                }
                self.drain_pending_recovery_writes();
                match self.docs.restore_recovery_session_with_transport(
                    tab_id,
                    restore_as_new,
                    self.use_shared_buffer_transport,
                ) {
                    Ok(opened) => self.build_opened_tab_outcome(rid, opened),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "recovery.discard" => {
                self.drain_pending_recovery_writes();
                let Some(tab_id) = extract_tab_id(&req.params) else {
                    return missing_param_outcome(rid, "tabId");
                };
                match self.docs.discard_recovery_session(tab_id) {
                    Ok(()) => {
                        self.recovery_queue.clear_error_for_tab(tab_id);
                        IpcDispatchOutcome::respond(IpcResponse::ok(
                            rid,
                            json!({ "discarded": true, "tabId": tab_id.0 }),
                        ))
                    }
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "lanRecovery.list" => {
                let active_lan_wal = self.lan.active_session_wal_dir();
                match self
                    .docs
                    .list_recoverable_lan_sessions(active_lan_wal.as_deref())
                {
                    Ok(sessions) => IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({ "sessions": sessions }),
                    )),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "lanRecovery.restore" => {
                self.drain_pending_recovery_writes();
                let Some(session_id) = req.params.get("sessionId").and_then(Value::as_str) else {
                    return missing_param_outcome(rid, "sessionId");
                };
                let active_lan_wal = self.lan.active_session_wal_dir();
                if self.async_file_open {
                    return match self
                        .docs
                        .prepare_lan_session_restore(session_id, active_lan_wal.as_deref())
                    {
                        Ok(plan) => IpcDispatchOutcome::defer_to_host(
                            HostSideEffect::LanRecoveryRestoreAsync {
                                request_id: rid,
                                plan,
                            },
                        ),
                        Err(err) => self.map_doc_error(rid, err),
                    };
                }
                match self.docs.restore_lan_session_as_new_tab(
                    &self.tokio_rt,
                    session_id,
                    active_lan_wal.as_deref(),
                ) {
                    Ok(opened) => self.build_opened_tab_outcome(rid, opened),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "lanRecovery.discard" => {
                let Some(session_id) = req.params.get("sessionId").and_then(Value::as_str) else {
                    return missing_param_outcome(rid, "sessionId");
                };
                let active_lan_wal = self.lan.active_session_wal_dir();
                match self
                    .docs
                    .discard_lan_session(session_id, active_lan_wal.as_deref())
                {
                    Ok(()) => IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({ "discarded": true, "sessionId": session_id }),
                    )),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "lan.status" => {
                if self.async_file_open {
                    return IpcDispatchOutcome::defer_to_host(HostSideEffect::LanStatusAsync {
                        request_id: rid,
                    });
                }
                let st = self.tokio_rt.block_on(self.lan.status());
                IpcDispatchOutcome::respond(IpcResponse::ok(rid, json!(st)))
            }

            "lan.start" => {
                self.drain_pending_recovery_writes();
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };

                // Validate Base64 / staged payload and snapshot BEFORE stopping any previously active LAN session.
                let latest_bytes =
                    match self.take_request_payload_bytes(tab_id, &req.params, "xlsxBase64") {
                        Ok(opt) => opt.filter(|b| !b.is_empty()),
                        Err(msg) => {
                            return IpcDispatchOutcome::respond(IpcResponse::err(
                                rid,
                                "INVALID_BASE64",
                                msg,
                                false,
                            ));
                        }
                    };

                let room_timezone_offset_minutes = match req.params.get("timezoneOffsetMinutes") {
                    None | Some(Value::Null) => 0,
                    Some(v) => {
                        let Some(raw) = v.as_i64().and_then(|n| i32::try_from(n).ok()) else {
                            return IpcDispatchOutcome::respond(IpcResponse::err(
                                rid,
                                "INVALID_PARAM",
                                "timezoneOffsetMinutes must be an integer in -720..=840",
                                false,
                            ));
                        };
                        match rspreadsheet_server::validate_timezone_offset_minutes(raw) {
                            Ok(valid) => valid,
                            Err(err) => {
                                return IpcDispatchOutcome::respond(IpcResponse::err(
                                    rid,
                                    "INVALID_PARAM",
                                    err.to_string(),
                                    false,
                                ));
                            }
                        }
                    }
                };

                let snapshot_seq = extract_snapshot_seq(&req.params);
                let was_dirty = match self.docs.tab_info(tab_id) {
                    Ok(t) => t.dirty,
                    Err(err) => return self.map_doc_error(rid, err),
                };
                if let Some(latest_bytes) = latest_bytes {
                    if was_dirty {
                        if let Err(err) = self
                            .docs
                            .sync_tab_snapshot_and_autosave(tab_id, &latest_bytes)
                        {
                            return self.map_doc_error(rid, err);
                        }
                        self.recovery_queue.clear_error_for_tab(tab_id);
                    } else if let Err(err) =
                        self.docs.refresh_clean_tab_snapshot(tab_id, &latest_bytes)
                    {
                        return self.map_doc_error(rid, err);
                    }
                    self.record_tab_snapshot_commit(tab_id, snapshot_seq);
                } else {
                    self.record_tab_snapshot_commit(tab_id, snapshot_seq);
                }

                // In synchronous test mode (`async_file_open == false`), flush & reload any prior
                // LAN session before constructing the new snapshot; in async GUI mode, the Tokio
                // task stops the prior session atomically inside `start_for_tab_replacing`.
                if !self.async_file_open {
                    if let Some((Some(prev_tid), prev_path)) = self.lan.active_session_target() {
                        let prev_wal_dir = self.lan.active_session_wal_dir();
                        if self.tokio_rt.block_on(self.lan.stop()).is_ok() {
                            let _ = self
                                .docs
                                .reload_tab_after_lan_stop(TabId(prev_tid), &prev_path);
                            self.remove_lan_session_wal_dir_if_scoped(prev_wal_dir);
                        }
                    }
                }

                let (wb, formulas, orig_file_path, title) =
                    match self.docs.tab_workbook_snapshot(tab_id) {
                        Ok(t) => t,
                        Err(err) => return self.map_doc_error(rid, err),
                    };
                let backing_xlsx = match self.docs.ensure_lan_backing_xlsx_path(tab_id) {
                    Ok(p) => p,
                    Err(err) => return self.map_doc_error(rid, err),
                };

                let loopback_only = req
                    .params
                    .get("loopbackOnly")
                    .and_then(Value::as_bool)
                    .unwrap_or(false);
                let port = req
                    .params
                    .get("port")
                    .and_then(Value::as_u64)
                    .and_then(|p| u16::try_from(p).ok())
                    .unwrap_or(0);
                let bind_ip = if loopback_only {
                    IpAddr::V4(Ipv4Addr::LOCALHOST)
                } else {
                    IpAddr::V4(Ipv4Addr::UNSPECIFIED)
                };

                let room_id = req
                    .params
                    .get("roomId")
                    .and_then(Value::as_str)
                    .map(str::to_string)
                    .unwrap_or_else(|| sanitize_room_id_from_title(&title));

                let session_wal_dir = self.docs.alloc_unique_lan_session_dir(&room_id, tab_id);
                let session_id = session_wal_dir
                    .file_name()
                    .map(|n| n.to_string_lossy().into_owned())
                    .unwrap_or_default();
                let lan_meta = LanSessionMetadata {
                    session_id,
                    room_id: room_id.clone(),
                    tab_id: tab_id.0,
                    title: title.clone(),
                    original_xlsx_path: orig_file_path
                        .as_ref()
                        .map(|p| p.to_string_lossy().into_owned()),
                    seed_xlsx_path: Some(backing_xlsx.to_string_lossy().into_owned()),
                    started_unix_ms: rspreadsheet_server::unix_now_ms(),
                    owner_pid: Some(std::process::id()),
                };
                let _ = self
                    .docs
                    .write_lan_session_metadata(&session_wal_dir, &lan_meta);

                let opts = LanShareStartOptions {
                    bind_addr: SocketAddr::new(bind_ip, port),
                    data_dir: session_wal_dir.clone(),
                    room_id,
                    xlsx_path: backing_xlsx,
                    initial_workbook: Some(wb),
                    initial_formulas: formulas,
                    static_assets: self.lan_ui,
                    save_interval_secs: 30,
                    room_timezone_offset_minutes,
                };

                if self.async_file_open {
                    return IpcDispatchOutcome::defer_to_host(HostSideEffect::LanStartAsync {
                        request_id: rid,
                        tab_id: tab_id.0,
                        opts,
                        session_wal_dir,
                    });
                }

                match self
                    .tokio_rt
                    .block_on(self.lan.start_for_tab(Some(tab_id.0), opts))
                {
                    Ok(status) => IpcDispatchOutcome::respond(IpcResponse::ok(rid, json!(status))),
                    Err(err) => {
                        self.remove_lan_session_wal_dir_if_scoped(Some(session_wal_dir));
                        IpcDispatchOutcome::respond(IpcResponse::err(
                            rid,
                            "LAN_START_FAILED",
                            err.to_string(),
                            true,
                        ))
                    }
                }
            }

            "lan.stop" => {
                self.drain_pending_recovery_writes();
                if self.async_file_open {
                    return IpcDispatchOutcome::defer_to_host(HostSideEffect::LanStopAsync {
                        request_id: rid,
                    });
                }
                let prev_target = self.lan.active_session_target();
                let prev_wal_dir = self.lan.active_session_wal_dir();
                match self.tokio_rt.block_on(self.lan.stop()) {
                    Ok(reports) => {
                        let reloaded = prev_target.and_then(|(tid_opt, saved_path)| {
                            let tid = tid_opt?;
                            self.docs
                                .reload_tab_after_lan_stop(TabId(tid), &saved_path)
                                .ok()
                        });
                        self.remove_lan_session_wal_dir_if_scoped(prev_wal_dir);
                        self.build_lan_stop_outcome_for_host(rid, reports.len(), reloaded)
                    }
                    Err(err) => IpcDispatchOutcome::respond(IpcResponse::err(
                        rid,
                        "LAN_STOP_FAILED",
                        err.to_string(),
                        true,
                    )),
                }
            }

            "print.generateHtml" => {
                // Drain in-flight FIFO recovery disk writes before any synchronous snapshot write
                // so concurrent writes can never interleave `.recovery.xlsx` / `.recovery.json` CRC-32.
                self.drain_pending_recovery_writes();
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                let snapshot_seq = extract_snapshot_seq(&req.params);
                match self.take_request_payload_bytes(tab_id, &req.params, "xlsxBase64") {
                    Ok(Some(latest_bytes)) if !latest_bytes.is_empty() => {
                        if let Err(err) = self
                            .docs
                            .sync_tab_snapshot_and_autosave(tab_id, &latest_bytes)
                        {
                            return self.map_doc_error(rid, err);
                        }
                        self.recovery_queue.clear_error_for_tab(tab_id);
                        self.record_tab_snapshot_commit(tab_id, snapshot_seq);
                    }
                    Ok(_) => {
                        if snapshot_seq.is_some() {
                            self.record_tab_snapshot_commit(tab_id, snapshot_seq);
                        }
                    }
                    Err(msg) => {
                        return IpcDispatchOutcome::respond(IpcResponse::err(
                            rid,
                            "INVALID_BASE64",
                            msg,
                            false,
                        ));
                    }
                }
                let setup: DesktopPrintSetup = req
                    .params
                    .get("setup")
                    .cloned()
                    .and_then(|v| serde_json::from_value(v).ok())
                    .unwrap_or_default();

                let (wb, _, _, title) = match self.docs.tab_workbook_snapshot(tab_id) {
                    Ok(t) => t,
                    Err(err) => return self.map_doc_error(rid, err),
                };

                if self.async_file_open {
                    return IpcDispatchOutcome::defer_to_host(
                        HostSideEffect::PrintGenerateHtmlAsync {
                            request_id: rid,
                            title,
                            workbook: wb,
                            setup,
                            theme: self.ui_theme,
                        },
                    );
                }

                match generate_vector_print_document(&wb, &title, &setup, self.ui_theme) {
                    Ok(doc) => IpcDispatchOutcome::respond(IpcResponse::ok(rid, json!(doc))),
                    Err(err) => IpcDispatchOutcome::respond(IpcResponse::err(
                        rid,
                        "PRINT_GENERATE_FAILED",
                        err.to_string(),
                        false,
                    )),
                }
            }

            "print.exportPdf" => {
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                let mut setup: DesktopPrintSetup = req
                    .params
                    .get("setup")
                    .cloned()
                    .and_then(|v| serde_json::from_value(v).ok())
                    .unwrap_or_default();
                if (setup.paper_size == DesktopPrintPaperSize::Custom
                    && setup.custom_paper_mm.is_none())
                    || setup.preserve_sheet_paper_size
                {
                    if let Ok((wb, _, _, _)) = self.docs.tab_workbook_snapshot(tab_id) {
                        let sheet_opt = match setup.sheet_index {
                            Some(idx) => wb.sheets.get(idx),
                            None => wb
                                .sheets
                                .iter()
                                .find(|s| s.id == wb.active_sheet)
                                .or_else(|| wb.sheets.first()),
                        };
                        let (w, h) = setup.base_paper_mm_for_sheet(sheet_opt);
                        setup.paper_size = DesktopPrintPaperSize::Custom;
                        setup.custom_paper_mm = Some([w, h]);
                    }
                }
                let target_path = req
                    .params
                    .get("outputPath")
                    .and_then(Value::as_str)
                    .map(PathBuf::from);
                let suggested = self
                    .docs
                    .tab_info(tab_id)
                    .map(|t| {
                        Path::new(&t.title)
                            .with_extension("pdf")
                            .to_string_lossy()
                            .into_owned()
                    })
                    .unwrap_or_else(|_| "Workbook.pdf".to_string());

                IpcDispatchOutcome::defer_to_host(HostSideEffect::ExportPdf {
                    request_id: rid,
                    tab_id: tab_id.0,
                    suggested_name: suggested,
                    setup,
                    target_path,
                    locale: self.ui_locale.clone(),
                })
            }

            "print.showSystemDialog" => {
                IpcDispatchOutcome::defer_to_host(HostSideEffect::ShowSystemPrintDialog {
                    request_id: rid,
                })
            }

            unknown => IpcDispatchOutcome::respond(IpcResponse::err(
                rid,
                "UNKNOWN_METHOD",
                format!("Lệnh IPC không được hỗ trợ: {unknown}"),
                false,
            )),
        }
    }

    /// Test helper routing `app.registerFiles` / `app.unregisterFiles` against an in-memory [`RegistryBackend`].
    pub fn handle_file_assoc_with_backend<B: RegistryBackend>(
        &self,
        backend: &mut B,
        register: bool,
        exe_path: &Path,
    ) -> IpcResponse {
        let res = if register {
            register_file_associations_with_backend(backend, exe_path)
        } else {
            unregister_file_associations_with_backend(backend)
        };
        match res {
            Ok(()) => IpcResponse::ok("assoc", json!({ "ok": true, "registered": register })),
            Err(e) => IpcResponse::err("assoc", "FILE_ASSOC_FAILED", e.to_string(), false),
        }
    }

    fn build_opened_tab_outcome(
        &self,
        request_id: String,
        opened: OpenedTabPayload,
    ) -> IpcDispatchOutcome {
        self.build_opened_tab_outcome_with_origin(request_id, opened, false)
    }

    fn build_opened_tab_outcome_with_origin(
        &self,
        request_id: String,
        opened: OpenedTabPayload,
        from_async_open: bool,
    ) -> IpcDispatchOutcome {
        let tabs = self.docs.list_tabs();
        let active_id = self.docs.active_tab_id().map(|t| t.0);
        let recent_files = self.docs.list_recent_files();
        if self.use_shared_buffer_transport {
            let journal_ops = opened.journal_ops;
            let mut body = json!({
                "tab": opened.info,
                "tabs": tabs,
                "activeTabId": active_id,
                "delivery": "shared-buffer",
                "recentFiles": recent_files,
            });
            if !journal_ops.is_empty() {
                body["journalOps"] = json!(journal_ops);
            }
            let effect = HostSideEffect::SendSharedBuffer {
                tab_id: opened.info.tab_id,
                title: opened.info.title.clone(),
                format_badge: opened.info.format_badge.clone(),
                bytes: opened.transfer_xlsx_bytes,
                journal_ops,
                from_async_open,
            };
            IpcDispatchOutcome::respond_with_effect(IpcResponse::ok(request_id, body), effect)
        } else {
            let b64 = encode_base64(&opened.transfer_xlsx_bytes);
            let mut body = json!({
                "tab": opened.info,
                "tabs": tabs,
                "activeTabId": active_id,
                "delivery": "inline-base64",
                "xlsxBase64": b64,
                "recentFiles": recent_files,
            });
            if !opened.journal_ops.is_empty() {
                body["journalOps"] = json!(opened.journal_ops);
            }
            IpcDispatchOutcome::respond(IpcResponse::ok(request_id, body))
        }
    }

    pub fn build_opened_tab_outcome_for_host(
        &self,
        request_id: String,
        opened: OpenedTabPayload,
    ) -> IpcDispatchOutcome {
        self.build_opened_tab_outcome_with_origin(request_id, opened, true)
    }

    pub fn map_doc_error_for_host(
        &self,
        request_id: String,
        err: DocumentError,
    ) -> IpcDispatchOutcome {
        self.map_doc_error(request_id, err)
    }

    fn map_doc_error(&self, request_id: String, err: DocumentError) -> IpcDispatchOutcome {
        let (code, details) = document_error_code_and_details(&err);
        IpcDispatchOutcome::respond(IpcResponse::err_with_details(
            request_id,
            code,
            err.to_string(),
            false,
            details,
        ))
    }
}

impl Drop for IpcRouter {
    fn drop(&mut self) {
        self.shutdown();
    }
}

fn suggested_save_as_filename(tab: &TabDocumentInfo) -> String {
    let ext = if tab.format == DocumentFormat::Csv {
        Path::new(&tab.title)
            .extension()
            .and_then(|e| e.to_str())
            .filter(|e| !e.is_empty())
            .unwrap_or("csv")
    } else {
        "xlsx"
    };
    Path::new(&tab.title)
        .with_extension(ext)
        .to_string_lossy()
        .into_owned()
}

fn extract_tab_id(params: &Value) -> Option<TabId> {
    params.get("tabId").and_then(Value::as_u64).map(TabId)
}

fn extract_snapshot_seq(params: &Value) -> Option<u64> {
    params
        .get("snapshotSeq")
        .and_then(Value::as_u64)
        .filter(|&s| s > 0)
}

fn missing_param_outcome(request_id: String, param: &str) -> IpcDispatchOutcome {
    IpcDispatchOutcome::respond(IpcResponse::err(
        request_id,
        "MISSING_PARAM",
        format!("Thiếu tham số bắt buộc '{param}' trong lệnh IPC."),
        false,
    ))
}

fn extract_optional_base64(params: &Value, key: &str) -> Result<Option<Vec<u8>>, String> {
    let Some(val) = params.get(key) else {
        return Ok(None);
    };
    if val.is_null() {
        return Ok(None);
    }
    let Some(s) = val.as_str() else {
        return Err(format!("Trường '{key}' phải là chuỗi Base64."));
    };
    if s.is_empty() {
        return Ok(None);
    }
    decode_base64(s).map(Some)
}

/* --- Compact RFC 4648 Standard Base64 encoder/decoder (0 external dependency overhead) --- */

const B64_ALPHABET: &[u8; 64] =
    b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

/// Encodes binary `bytes` into a standard RFC 4648 Base64 string.
pub fn encode_base64(bytes: &[u8]) -> String {
    if bytes.is_empty() {
        return String::new();
    }
    let out_len = bytes.len().div_ceil(3) * 4;
    let mut out = Vec::with_capacity(out_len);

    for chunk in bytes.chunks(3) {
        let b0 = chunk[0];
        let b1 = chunk.get(1).copied().unwrap_or(0);
        let b2 = chunk.get(2).copied().unwrap_or(0);

        out.push(B64_ALPHABET[(b0 >> 2) as usize]);
        out.push(B64_ALPHABET[(((b0 & 0x03) << 4) | (b1 >> 4)) as usize]);
        if chunk.len() > 1 {
            out.push(B64_ALPHABET[(((b1 & 0x0F) << 2) | (b2 >> 6)) as usize]);
        } else {
            out.push(b'=');
        }
        if chunk.len() > 2 {
            out.push(B64_ALPHABET[(b2 & 0x3F) as usize]);
        } else {
            out.push(b'=');
        }
    }

    String::from_utf8(out).unwrap_or_default()
}

/// Decodes an RFC 4648 Base64 string (ignoring ASCII whitespace) into raw bytes.
pub fn decode_base64(input: &str) -> Result<Vec<u8>, String> {
    let filtered: Vec<u8> = input
        .bytes()
        .filter(|b| !b.is_ascii_whitespace())
        .collect();
    if filtered.is_empty() {
        return Ok(Vec::new());
    }
    if !filtered.len().is_multiple_of(4) {
        return Err(format!(
            "Độ dài chuỗi Base64 ({}) không chia hết cho 4.",
            filtered.len()
        ));
    }

    let mut out = Vec::with_capacity((filtered.len() / 4) * 3);
    for chunk in filtered.as_chunks::<4>().0 {
        let v0 = b64_val(chunk[0])?;
        let v1 = b64_val(chunk[1])?;
        let pad2 = chunk[2] == b'=';
        let pad3 = chunk[3] == b'=';
        if pad2 && !pad3 {
            return Err("Dấu đệm '=' trong Base64 không hợp lệ.".to_string());
        }
        let v2 = if pad2 { 0 } else { b64_val(chunk[2])? };
        let v3 = if pad3 { 0 } else { b64_val(chunk[3])? };

        out.push((v0 << 2) | (v1 >> 4));
        if !pad2 {
            out.push(((v1 & 0x0F) << 4) | (v2 >> 2));
        }
        if !pad3 {
            out.push(((v2 & 0x03) << 6) | v3);
        }
    }
    Ok(out)
}

fn b64_val(byte: u8) -> Result<u8, String> {
    match byte {
        b'A'..=b'Z' => Ok(byte - b'A'),
        b'a'..=b'z' => Ok(byte - b'a' + 26),
        b'0'..=b'9' => Ok(byte - b'0' + 52),
        b'+' | b'-' => Ok(62),
        b'/' | b'_' => Ok(63),
        _ => Err(format!("Ký tự Base64 không hợp lệ: {byte:#04x}")),
    }
}
