//! Headless-testable JSON-RPC router bridging JavaScript (`desktop-bridge.js`) and native Rust
//! subsystems (`DocumentManager`, `DesktopLanShare`, `print_bridge`, `file_assoc`, `SharedBuffer`).

use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};

use serde::{Deserialize, Serialize};
use serde_json::{Value, json};

use crate::document_manager::{
    DocumentError, DocumentManager, OpenedTabPayload, TabId, convert_xls_to_xlsx_bytes,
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
    ActiveUiTheme, DesktopPrintSetup, generate_vector_print_document,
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

/// Structured, actionable error payload returned to JavaScript (`B8`).
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct IpcErrorPayload {
    pub code: String,
    pub message: String,
    pub retryable: bool,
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
        Self {
            msg_type: "response".to_string(),
            request_id: request_id.into(),
            ok: false,
            result: None,
            error: Some(IpcErrorPayload {
                code: code.into(),
                message: message.into(),
                retryable,
            }),
        }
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
    },
    /// Close an active `ICoreWebView2SharedBuffer` handle immediately upon JS ACK.
    CloseSharedBuffer { transfer_id: String },
    /// Show native Win32 multi-file Open dialog on the UI thread.
    OpenFileDialog { request_id: String },
    /// Show native Win32 Save As dialog on the UI thread.
    SaveFileDialog {
        request_id: String,
        tab_id: u64,
        suggested_name: String,
        xlsx_bytes: Option<Vec<u8>>,
    },
    /// Trigger WebView2 `PrintToPdf` (optionally prompting for destination `.pdf` path if `target_path` is `None`).
    ExportPdf {
        request_id: String,
        tab_id: u64,
        suggested_name: String,
        setup: DesktopPrintSetup,
        target_path: Option<PathBuf>,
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
    fn respond(resp: IpcResponse) -> Self {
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

/// Central Desktop application state & IPC command dispatcher.
pub struct IpcRouter {
    pub docs: DocumentManager,
    pub lan: DesktopLanShare,
    pub ui_theme: ActiveUiTheme,
    pub static_ui_dir: Option<PathBuf>,
    /// When `true` (Windows WebView2 runtime), large workbook bytes are delivered via `SharedBuffer`;
    /// when `false` (headless tests / non-Windows fallback), inline Base64 is also included.
    pub use_shared_buffer_transport: bool,
    tokio_rt: tokio::runtime::Runtime,
}

impl IpcRouter {
    /// Creates a new [`IpcRouter`] rooted at `app_data_dir` (validated against `%TEMP%` per `TD7`).
    pub fn new(
        app_data_dir: &Path,
        static_ui_dir: Option<PathBuf>,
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
            static_ui_dir,
            use_shared_buffer_transport,
            tokio_rt,
        })
    }

    /// Gracefully stops any active LAN collaboration server (flushing WAL, saving `.xlsx` atomically,
    /// and reloading merged colleague edits back into `DocumentManager`).
    pub fn shutdown(&mut self) {
        if self.lan.is_running() {
            let prev_target = self.lan.active_session_target();
            if self.tokio_rt.block_on(self.lan.stop()).is_ok() {
                if let Some((Some(tid), saved_path)) = prev_target {
                    let _ = self.docs.reload_tab_after_lan_stop(TabId(tid), &saved_path);
                }
            }
        }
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
        let rid = req.request_id.clone();
        match req.method.as_str() {
            "app.getEnv" => {
                let recoverable = self
                    .docs
                    .list_recoverable_sessions()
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
                        "sharedBufferEnabled": self.use_shared_buffer_transport,
                        "tabs": self.docs.list_tabs(),
                        "activeTabId": self.docs.active_tab_id().map(|t| t.0),
                        "recoverableSessions": recoverable,
                        "lanStatus": self.tokio_rt.block_on(self.lan.status()),
                    }),
                ))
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
                let target_tab =
                    extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id());
                let mark_dirty = req
                    .params
                    .get("dirty")
                    .and_then(Value::as_bool)
                    .unwrap_or(false);

                if let Some(tid) = target_tab {
                    match extract_optional_base64(&req.params, "xlsxBase64") {
                        Ok(Some(bytes)) if !bytes.is_empty() => {
                            let tab_already_dirty = self
                                .docs
                                .tab_info(tid)
                                .map(|t| t.dirty)
                                .unwrap_or(false);
                            if mark_dirty || tab_already_dirty {
                                if let Err(err) =
                                    self.docs.sync_tab_snapshot_and_autosave(tid, &bytes)
                                {
                                    return self.map_doc_error(rid, err);
                                }
                            } else {
                                let _ = self.docs.refresh_clean_tab_snapshot(tid, &bytes);
                            }
                        }
                        Ok(_) => {}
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
                match self.docs.create_blank_tab(title) {
                    Ok(opened) => self.build_opened_tab_outcome(rid, opened),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "tab.switch" => {
                let Some(tab_id) = extract_tab_id(&req.params) else {
                    return missing_param_outcome(rid, "tabId");
                };
                if let (Some(prev_id), Some(prev_b64)) = (
                    req.params.get("previousTabId").and_then(Value::as_u64),
                    req.params.get("previousXlsxBase64").and_then(Value::as_str),
                ) {
                    if let Ok(prev_bytes) = decode_base64(prev_b64) {
                        if !prev_bytes.is_empty() {
                            let _ = self
                                .docs
                                .sync_tab_snapshot_and_autosave(TabId(prev_id), &prev_bytes);
                        }
                    }
                }
                match self.docs.switch_tab(tab_id) {
                    Ok(opened) => self.build_opened_tab_outcome(rid, opened),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "tab.close" => {
                let Some(tab_id) = extract_tab_id(&req.params) else {
                    return missing_param_outcome(rid, "tabId");
                };
                if let Some((Some(lan_tid), saved_path)) = self.lan.active_session_target() {
                    if lan_tid == tab_id.0
                        && self.tokio_rt.block_on(self.lan.stop()).is_ok()
                    {
                        let _ = self.docs.reload_tab_after_lan_stop(tab_id, &saved_path);
                    }
                }
                let discard = req
                    .params
                    .get("discardRecovery")
                    .and_then(Value::as_bool)
                    .unwrap_or(true);
                match self.docs.close_tab(tab_id, discard) {
                    Ok(Some(next_active)) => self.build_opened_tab_outcome(rid, next_active),
                    Ok(None) => match self.docs.create_blank_tab(None) {
                        Ok(blank) => self.build_opened_tab_outcome(rid, blank),
                        Err(err) => self.map_doc_error(rid, err),
                    },
                    Err(err) => self.map_doc_error(rid, err),
                }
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
                match self.docs.set_tab_dirty(tab_id, dirty, active_sheet) {
                    Ok(info) => IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({
                            "tab": info,
                            "tabs": self.docs.list_tabs(),
                        }),
                    )),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "file.openDialog" => {
                IpcDispatchOutcome::defer_to_host(HostSideEffect::OpenFileDialog {
                    request_id: rid,
                })
            }

            "file.openPath" => {
                let Some(path_str) = req.params.get("path").and_then(Value::as_str) else {
                    return missing_param_outcome(rid, "path");
                };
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
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                let latest_bytes = match extract_optional_base64(&req.params, "xlsxBase64") {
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

                match self.docs.save_tab(tab_id, latest_bytes.as_deref()) {
                    Ok(info) => IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({
                            "saved": true,
                            "tab": info,
                            "tabs": self.docs.list_tabs(),
                        }),
                    )),
                    Err(DocumentError::SaveAsRequired { reason, .. }) => {
                        let prompt_dialog = req
                            .params
                            .get("promptIfSaveAsRequired")
                            .and_then(Value::as_bool)
                            .unwrap_or(false);
                        if prompt_dialog {
                            let suggested = self
                                .docs
                                .tab_info(tab_id)
                                .map(|t| {
                                    Path::new(&t.title)
                                        .with_extension("xlsx")
                                        .to_string_lossy()
                                        .into_owned()
                                })
                                .unwrap_or_else(|_| "Workbook.xlsx".to_string());
                            IpcDispatchOutcome::defer_to_host(HostSideEffect::SaveFileDialog {
                                request_id: rid,
                                tab_id: tab_id.0,
                                suggested_name: suggested,
                                xlsx_bytes: latest_bytes,
                            })
                        } else {
                            IpcDispatchOutcome::respond(IpcResponse::err(
                                rid,
                                "SAVE_AS_REQUIRED",
                                reason,
                                false,
                            ))
                        }
                    }
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "file.saveAs" => {
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                let latest_bytes = match extract_optional_base64(&req.params, "xlsxBase64") {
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
                    match self.docs.save_tab_as(
                        tab_id,
                        Path::new(dest_str),
                        latest_bytes.as_deref(),
                    ) {
                        Ok(info) => IpcDispatchOutcome::respond(IpcResponse::ok(
                            rid,
                            json!({
                                "saved": true,
                                "tab": info,
                                "tabs": self.docs.list_tabs(),
                            }),
                        )),
                        Err(err) => self.map_doc_error(rid, err),
                    }
                } else {
                    let suggested = self
                        .docs
                        .tab_info(tab_id)
                        .map(|t| {
                            Path::new(&t.title)
                                .with_extension("xlsx")
                                .to_string_lossy()
                                .into_owned()
                        })
                        .unwrap_or_else(|_| "Workbook.xlsx".to_string());
                    IpcDispatchOutcome::defer_to_host(HostSideEffect::SaveFileDialog {
                        request_id: rid,
                        tab_id: tab_id.0,
                        suggested_name: suggested,
                        xlsx_bytes: latest_bytes,
                    })
                }
            }

            "recovery.save" => {
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                let res = match extract_optional_base64(&req.params, "xlsxBase64") {
                    Ok(Some(bytes)) => self.docs.sync_tab_snapshot_and_autosave(tab_id, &bytes),
                    Ok(None) => self.docs.write_recovery_for_tab(tab_id),
                    Err(msg) => {
                        return IpcDispatchOutcome::respond(IpcResponse::err(
                            rid,
                            "INVALID_BASE64",
                            msg,
                            false,
                        ));
                    }
                };
                match res {
                    Ok(manifest) => IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({ "recovery": manifest }),
                    )),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "recovery.list" => match self.docs.list_recoverable_sessions() {
                Ok(list) => IpcDispatchOutcome::respond(IpcResponse::ok(
                    rid,
                    json!({ "sessions": list }),
                )),
                Err(err) => self.map_doc_error(rid, err),
            },

            "recovery.restore" => {
                let Some(tab_id) = extract_tab_id(&req.params) else {
                    return missing_param_outcome(rid, "tabId");
                };
                match self.docs.restore_recovery_session(tab_id) {
                    Ok(opened) => self.build_opened_tab_outcome(rid, opened),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "recovery.discard" => {
                let Some(tab_id) = extract_tab_id(&req.params) else {
                    return missing_param_outcome(rid, "tabId");
                };
                match self.docs.discard_recovery_session(tab_id) {
                    Ok(()) => IpcDispatchOutcome::respond(IpcResponse::ok(
                        rid,
                        json!({ "discarded": true, "tabId": tab_id.0 }),
                    )),
                    Err(err) => self.map_doc_error(rid, err),
                }
            }

            "lan.status" => {
                let st = self.tokio_rt.block_on(self.lan.status());
                IpcDispatchOutcome::respond(IpcResponse::ok(rid, json!(st)))
            }

            "lan.start" => {
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };

                // If another tab was previously sharing over LAN, flush & reload its latest `.xlsx` first!
                if let Some((Some(prev_tid), prev_path)) = self.lan.active_session_target() {
                    if self.tokio_rt.block_on(self.lan.stop()).is_ok() {
                        let _ = self
                            .docs
                            .reload_tab_after_lan_stop(TabId(prev_tid), &prev_path);
                    }
                }

                let was_dirty = self
                    .docs
                    .tab_info(tab_id)
                    .map(|t| t.dirty)
                    .unwrap_or(false);
                if let Ok(Some(latest_bytes)) = extract_optional_base64(&req.params, "xlsxBase64") {
                    if !latest_bytes.is_empty() {
                        if was_dirty {
                            let _ = self
                                .docs
                                .sync_tab_snapshot_and_autosave(tab_id, &latest_bytes);
                        } else {
                            let _ = self.docs.refresh_clean_tab_snapshot(tab_id, &latest_bytes);
                        }
                    }
                }

                let (wb, formulas, _, title) = match self.docs.tab_workbook_snapshot(tab_id) {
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

                let session_wal_dir = self
                    .docs
                    .lan_collab_dir()
                    .join(format!("room-{room_id}-tab-{}", tab_id.0));

                let opts = LanShareStartOptions {
                    bind_addr: SocketAddr::new(bind_ip, port),
                    data_dir: session_wal_dir,
                    room_id,
                    xlsx_path: backing_xlsx,
                    initial_workbook: Some(wb),
                    initial_formulas: formulas,
                    static_dir: self.static_ui_dir.clone(),
                    save_interval_secs: 30,
                };

                match self
                    .tokio_rt
                    .block_on(self.lan.start_for_tab(Some(tab_id.0), opts))
                {
                    Ok(status) => IpcDispatchOutcome::respond(IpcResponse::ok(rid, json!(status))),
                    Err(err) => IpcDispatchOutcome::respond(IpcResponse::err(
                        rid,
                        "LAN_START_FAILED",
                        err.to_string(),
                        true,
                    )),
                }
            }

            "lan.stop" => {
                let prev_target = self.lan.active_session_target();
                match self.tokio_rt.block_on(self.lan.stop()) {
                    Ok(reports) => {
                        if let Some((Some(tid), saved_path)) = prev_target {
                            if let Ok(reloaded) = self
                                .docs
                                .reload_tab_after_lan_stop(TabId(tid), &saved_path)
                            {
                                let tabs = self.docs.list_tabs();
                                let active_id = self.docs.active_tab_id().map(|t| t.0);
                                let is_active_tab = active_id == Some(tid);

                                if is_active_tab && self.use_shared_buffer_transport {
                                    let effect = HostSideEffect::SendSharedBuffer {
                                        tab_id: reloaded.info.tab_id,
                                        title: reloaded.info.title.clone(),
                                        format_badge: reloaded.info.format_badge.clone(),
                                        bytes: reloaded.transfer_xlsx_bytes,
                                    };
                                    return IpcDispatchOutcome::respond_with_effect(
                                        IpcResponse::ok(
                                            rid,
                                            json!({
                                                "active": false,
                                                "savedRooms": reports.len(),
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
                                    "savedRooms": reports.len(),
                                    "tab": reloaded.info,
                                    "tabs": tabs,
                                    "activeTabId": active_id,
                                });
                                if is_active_tab {
                                    body["delivery"] = json!("inline-base64");
                                    body["xlsxBase64"] =
                                        json!(encode_base64(&reloaded.transfer_xlsx_bytes));
                                }
                                return IpcDispatchOutcome::respond(IpcResponse::ok(rid, body));
                            }
                        }

                        IpcDispatchOutcome::respond(IpcResponse::ok(
                            rid,
                            json!({
                                "active": false,
                                "savedRooms": reports.len(),
                                "tabs": self.docs.list_tabs(),
                                "activeTabId": self.docs.active_tab_id().map(|t| t.0),
                            }),
                        ))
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
                let Some(tab_id) = extract_tab_id(&req.params).or_else(|| self.docs.active_tab_id())
                else {
                    return missing_param_outcome(rid, "tabId");
                };
                if let Ok(Some(latest_bytes)) = extract_optional_base64(&req.params, "xlsxBase64") {
                    if !latest_bytes.is_empty() {
                        let _ = self
                            .docs
                            .sync_tab_snapshot_and_autosave(tab_id, &latest_bytes);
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
                let setup: DesktopPrintSetup = req
                    .params
                    .get("setup")
                    .cloned()
                    .and_then(|v| serde_json::from_value(v).ok())
                    .unwrap_or_default();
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
        let tabs = self.docs.list_tabs();
        let active_id = self.docs.active_tab_id().map(|t| t.0);
        if self.use_shared_buffer_transport {
            let effect = HostSideEffect::SendSharedBuffer {
                tab_id: opened.info.tab_id,
                title: opened.info.title.clone(),
                format_badge: opened.info.format_badge.clone(),
                bytes: opened.transfer_xlsx_bytes,
            };
            IpcDispatchOutcome::respond_with_effect(
                IpcResponse::ok(
                    request_id,
                    json!({
                        "tab": opened.info,
                        "tabs": tabs,
                        "activeTabId": active_id,
                        "delivery": "shared-buffer",
                    }),
                ),
                effect,
            )
        } else {
            let b64 = encode_base64(&opened.transfer_xlsx_bytes);
            IpcDispatchOutcome::respond(IpcResponse::ok(
                request_id,
                json!({
                    "tab": opened.info,
                    "tabs": tabs,
                    "activeTabId": active_id,
                    "delivery": "inline-base64",
                    "xlsxBase64": b64,
                }),
            ))
        }
    }

    fn map_doc_error(&self, request_id: String, err: DocumentError) -> IpcDispatchOutcome {
        let code = match err {
            DocumentError::ForbiddenTempDirectory { .. } => "FORBIDDEN_TEMP_DIR",
            DocumentError::MissingAppDataEnv => "MISSING_APPDATA_ENV",
            DocumentError::TabNotFound(_) => "TAB_NOT_FOUND",
            DocumentError::SaveAsRequired { .. } => "SAVE_AS_REQUIRED",
            DocumentError::Io { .. } => "FILE_IO_ERROR",
            DocumentError::Format { .. } => "SPREADSHEET_FORMAT_ERROR",
            DocumentError::CorruptRecovery { .. } => "CORRUPT_RECOVERY",
        };
        IpcDispatchOutcome::respond(IpcResponse::err(request_id, code, err.to_string(), false))
    }
}

impl Drop for IpcRouter {
    fn drop(&mut self) {
        self.shutdown();
    }
}

fn extract_tab_id(params: &Value) -> Option<TabId> {
    params.get("tabId").and_then(Value::as_u64).map(TabId)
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
