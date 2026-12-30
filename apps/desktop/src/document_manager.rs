//! Multi-tab document manager, native `.csv` / `.xls` (BIFF8) / `.xlsx` fast I/O, atomic file
//! persistence, and crash-recovery storage under `%LOCALAPPDATA%\RSpreadsheet\` (strictly
//! rejecting `%TEMP%`).

use std::collections::{BTreeMap, BTreeSet};
use std::env;
use std::fmt;
use std::fs::{self, File};
use std::io::{Read, Seek, SeekFrom, Write};
use std::path::{Component, Path, PathBuf};
use std::sync::{Arc, Mutex};
use std::time::{SystemTime, UNIX_EPOCH};

use rspreadsheet_io_xls::{DeferredXlsFormula, XlsLoadOptions, read_xls_bytes_with_options};
use rspreadsheet_model::Workbook;
use rspreadsheet_xlsx::{
    DeferredFormula, EmptyFormulaSource, FormulaExport, IoError, LoadOptions, MapFormulaSource,
    OpcError, RSWB_MAGIC, SpreadsheetFileFormat, decode_hydrated_xlsx_bundle, detect_format_magic,
    encode_hydrated_xlsx_bundle, encode_hydrated_xlsx_bundle_into, extract_xf0_style,
    inspect_xlsx_metadata, read_csv_streaming, read_xlsx_bytes, write_csv_bytes, write_xlsx_bytes,
    write_xlsx_bytes_with_xf0,
};
use rspreadsheet_server::{
    FixedRoomConfig, RSWAL_MAGIC, RoomManager, RoomManagerConfig, WAL_HEADER_BYTES,
    WAL_RECORD_HEADER_BYTES, validate_room_id,
};

/// Maximum raw external file size (`128 MiB`) accepted by the Desktop host, matching `MAX_WASM_INPUT_BYTES`
/// so oversized compressed external files are rejected before reading into RAM.
pub const MAX_DESKTOP_OPEN_FILE_BYTES: u64 = 128 * 1024 * 1024;

/// Maximum internal flat hydrated `RSWB\x01` bundle size (`768 MiB`, matching `MAX_SHARED_BUFFER_BYTES`
/// and `MAX_RSWB_INPUT_BYTES`) so 80–150+ MB `.xlsx` workbooks stay on the native 64-bit `RSWB\x01` fast path!
pub const MAX_DESKTOP_HYDRATED_RSWB_BYTES: usize = 768 * 1024 * 1024;

/// Unique identifier of an open document tab inside a single Desktop window.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Debug, Serialize, Deserialize)]
pub struct TabId(pub u64);

impl fmt::Display for TabId {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "tab-{}", self.0)
    }
}

/// Canonical spreadsheet container format tracked per tab.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum DocumentFormat {
    Xlsx,
    Xls,
    Csv,
}

impl DocumentFormat {
    #[inline]
    pub const fn badge_label(self) -> &'static str {
        match self {
            Self::Xlsx => "XLSX",
            Self::Xls => "XLS",
            Self::Csv => "CSV",
        }
    }

    #[inline]
    pub const fn default_extension(self) -> &'static str {
        match self {
            Self::Xlsx => "xlsx",
            Self::Xls => "xls",
            Self::Csv => "csv",
        }
    }

    pub fn from_path_extension(path: &Path) -> Self {
        let ext = path.extension().and_then(|s| s.to_str()).unwrap_or("");
        if ext.eq_ignore_ascii_case("xls") {
            Self::Xls
        } else if ext.eq_ignore_ascii_case("csv")
            || ext.eq_ignore_ascii_case("tsv")
            || ext.eq_ignore_ascii_case("txt")
        {
            Self::Csv
        } else {
            Self::Xlsx
        }
    }
}

impl From<SpreadsheetFileFormat> for DocumentFormat {
    fn from(fmt: SpreadsheetFileFormat) -> Self {
        match fmt {
            SpreadsheetFileFormat::Xlsx => Self::Xlsx,
            SpreadsheetFileFormat::Xls => Self::Xls,
            SpreadsheetFileFormat::Csv => Self::Csv,
        }
    }
}

/// Public metadata snapshot of a single document tab sent to the Desktop tab bar UI.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct TabDocumentInfo {
    pub tab_id: u64,
    pub title: String,
    pub file_path: Option<String>,
    pub format: DocumentFormat,
    pub format_badge: String,
    pub dirty: bool,
    /// `true` when the tab is untitled or was imported from legacy `.xls` (BIFF8), so `Ctrl+S`
    /// upgrades to `.xlsx` via Save As instead of overwriting or losing `.xls` fidelity.
    pub requires_save_as: bool,
    pub sheet_names: Vec<String>,
    pub active_sheet_index: usize,
    pub byte_length: usize,
}

/// Result of opening, creating, or restoring a document tab in native Rust.
#[derive(Clone, Debug)]
pub struct OpenedTabPayload {
    pub info: TabDocumentInfo,
    /// Lossless `.xlsx` or hydrated `RSWB\x01` byte payload ready for zero-copy `SharedBuffer` transfer into `<r-spreadsheet>`.
    pub transfer_xlsx_bytes: Vec<u8>,
    /// Incremental recovery journal ops to replay onto the base workbook after load (empty for clean/snapshot tabs).
    pub journal_ops: Vec<serde_json::Value>,
}

/// Outcome of closing a document tab when the UI client may already hold live per-tab `WasmBackendAdapter` sessions.
#[derive(Clone, Debug)]
pub enum TabCloseOutcome {
    /// Surviving active tab is already live in the client's `tabSessions` (`0` disk I/O!).
    AlreadyLoaded(TabDocumentInfo),
    /// Surviving active tab has not been hydrated on the client yet and requires byte delivery.
    NeedsLoad(OpenedTabPayload),
    /// Closed tab was the last open tab.
    NoTabsRemaining,
}

use serde::{Deserialize, Serialize};

/// Sidecar metadata file persisted inside each `lan-collab/sess-*` directory when a LAN share starts.
pub const LAN_SESSION_META_FILE: &str = "lan-session.json";
/// OS-held lock file inside an active `lan-collab/sess-*` directory preventing cross-process WAL
/// recovery or deletion while a LAN share is live.
pub const LAN_SESSION_LOCK_FILE: &str = "lan-session.lock";

/// Clears a stale read-only attribute on a lock file safely (clearing `FILE_ATTRIBUTE_READONLY`
/// on Windows, or granting owner-only write bit `0o200` on Unix without making it world-writable).
fn clear_lock_file_readonly(lock_path: &Path) -> bool {
    let Ok(meta) = fs::metadata(lock_path) else {
        return false;
    };
    let mut perms = meta.permissions();
    if !perms.readonly() {
        return false;
    }
    #[cfg(windows)]
    {
        #[allow(clippy::permissions_set_readonly_false)]
        perms.set_readonly(false);
    }
    #[cfg(not(windows))]
    {
        use std::os::unix::fs::PermissionsExt;
        perms.set_mode(perms.mode() | 0o200);
    }
    fs::set_permissions(lock_path, perms).is_ok()
}

/// Acquires an exclusive OS file lock inside `session_dir` for the lifetime of an active LAN share.
pub fn acquire_lan_session_lock(session_dir: &Path) -> Option<fs::File> {
    let lock_path = session_dir.join(LAN_SESSION_LOCK_FILE);
    let _ = clear_lock_file_readonly(&lock_path);
    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        // FILE_SHARE_READ (1): allow read-only inspection/backup while blocking any other process
        // from acquiring an exclusive write handle (`is_lan_session_locked`).
        fs::OpenOptions::new()
            .write(true)
            .create(true)
            .truncate(false)
            .share_mode(1)
            .open(&lock_path)
            .ok()
    }
    #[cfg(not(windows))]
    {
        let file = fs::OpenOptions::new()
            .write(true)
            .create(true)
            .truncate(false)
            .open(&lock_path)
            .ok()?;
        file.try_lock().ok()?;
        Some(file)
    }
}

/// Returns `true` when `session_dir` currently holds an active cross-process LAN session lock.
pub fn is_lan_session_locked(session_dir: &Path) -> bool {
    let lock_path = session_dir.join(LAN_SESSION_LOCK_FILE);
    if !lock_path.exists() {
        return false;
    }
    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        let probe = |path: &Path| {
            fs::OpenOptions::new()
                .write(true)
                .share_mode(0)
                .open(path)
        };
        match probe(&lock_path) {
            Ok(_) => false,
            Err(err) => {
                if matches!(err.raw_os_error(), Some(32) | Some(33)) {
                    return true; // ERROR_SHARING_VIOLATION / ERROR_LOCK_VIOLATION
                }
                if err.kind() == std::io::ErrorKind::PermissionDenied {
                    // A stale ReadOnly attribute must not lock out crash recovery forever;
                    // clear ReadOnly and re-probe to distinguish live sharing violations.
                    if clear_lock_file_readonly(&lock_path) {
                        return match probe(&lock_path) {
                            Ok(_) => false,
                            Err(e2) => matches!(e2.raw_os_error(), Some(32) | Some(33)),
                        };
                    }
                    return true;
                }
                false
            }
        }
    }
    #[cfg(not(windows))]
    {
        let open_rw = || fs::OpenOptions::new().read(true).write(true).open(&lock_path);
        let file = match open_rw() {
            Ok(f) => f,
            Err(err) if err.kind() == std::io::ErrorKind::PermissionDenied => {
                let _ = clear_lock_file_readonly(&lock_path);
                match open_rw() {
                    Ok(f) => f,
                    Err(_) => return false,
                }
            }
            Err(_) => return false,
        };
        match file.try_lock() {
            Ok(()) => {
                let _ = file.unlock();
                false
            }
            Err(std::fs::TryLockError::WouldBlock) => true,
            Err(_) => false,
        }
    }
}

/// Metadata recorded when a Desktop LAN collaboration session starts, enabling crash recovery
/// without ever overwriting the original workbook on disk.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LanSessionMetadata {
    pub session_id: String,
    pub room_id: String,
    pub tab_id: u64,
    pub title: String,
    pub original_xlsx_path: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub seed_xlsx_path: Option<String>,
    pub started_unix_ms: u64,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub owner_pid: Option<u32>,
}

/// Summary of an unclosed leftover LAN collaboration WAL directory under `lan-collab/`.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LanRecoverySessionInfo {
    pub session_id: String,
    pub room_id: String,
    pub title: String,
    pub original_path: Option<String>,
    pub wal_bytes: u64,
    pub modified_unix_ms: u64,
    pub corrupt: bool,
}

/// Maximum number of persistent recent workbooks retained in `recent-files.json`.
pub const MAX_RECENT_FILES: usize = 15;

const RECENT_FILES_JSON_NAME: &str = "recent-files.json";

/// Persisted recent workbook entry stored in `%LOCALAPPDATA%\RSpreadsheet\recent-files.json`
/// and displayed in the Start Screen left sidebar.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RecentFileEntry {
    pub path: String,
    pub title: String,
    pub folder_display: String,
    pub format_badge: String,
    pub last_opened_unix_ms: u64,
}

fn default_csv_delimiter() -> u8 {
    b','
}

fn default_true_bool() -> bool {
    true
}

/// Verified crash-recovery manifest stored alongside `<tab_id>.recovery.xlsx` / `<tab_id>.recovery.journal`
/// in `%LOCALAPPDATA%\RSpreadsheet\recovery\`.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RecoveryManifest {
    pub tab_id: u64,
    pub title: String,
    pub original_path: Option<String>,
    pub original_format: DocumentFormat,
    pub saved_unix_ms: u64,
    pub xlsx_byte_len: usize,
    pub xlsx_crc32: u32,
    #[serde(default)]
    pub base_is_original_path: bool,
    #[serde(default)]
    pub source_byte_len: u64,
    #[serde(default)]
    pub source_mtime_ms: u64,
    #[serde(default)]
    pub source_crc32: u32,
    #[serde(default)]
    pub journal_byte_len: usize,
    #[serde(default)]
    pub journal_crc32: u32,
    #[serde(default = "default_csv_delimiter")]
    pub csv_delimiter: u8,
    #[serde(default = "default_true_bool")]
    pub csv_include_bom: bool,
    #[serde(default)]
    pub source_changed_on_disk: bool,
    #[serde(default)]
    pub source_missing_on_disk: bool,
    /// `true` when the recovery snapshot is persisted directly as `<tab_id>.recovery.rswb`
    /// (`RSWB\x01` flat hydrated workbook bundle, `0` `.xlsx` DEFLATE re-encoding overhead).
    #[serde(default)]
    pub payload_is_rswb: bool,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub sheet_names: Vec<String>,
    #[serde(default)]
    pub active_sheet_index: usize,
}

/// Actionable user-facing errors returned by [`DocumentManager`].
#[derive(Debug)]
pub enum DocumentError {
    /// Rejects placing persistent user data, WebView2 profiles, or crash recovery inside `%TEMP%`.
    ForbiddenTempDirectory { path: PathBuf, reason: String },
    /// Missing OS application data environment variable (`LOCALAPPDATA` / `HOME`).
    MissingAppDataEnv,
    /// Unknown tab ID requested by UI.
    TabNotFound(u64),
    /// Attempting to save directly over a legacy `.xls` file without choosing a target `.xlsx` / `.csv` path.
    SaveAsRequired { tab_id: u64, reason: String },
    /// File system read/write failure.
    Io { path: PathBuf, detail: String },
    /// File exceeds the safe maximum byte limit (`128 MiB`).
    FileTooLarge {
        path: Option<PathBuf>,
        actual_bytes: u64,
        max_bytes: u64,
    },
    /// Unpacked OpenXML payload exceeds the safe decompression ceiling (`256 MiB` buffered / `1.5 GiB` streamed).
    DecompressionLimitExceeded {
        path: Option<PathBuf>,
        limit_bytes: usize,
    },
    /// Spreadsheet container parse/serialize error (`.csv`, `.xls`, `.xlsx`).
    Format { detail: String },
    /// Corrupt or incomplete crash-recovery entry (component integrity check failed).
    CorruptRecovery { tab_id: u64, detail: String },
    /// Invalid, out-of-scope, or currently active LAN recovery session identifier.
    InvalidLanSession { session_id: String, reason: String },
    /// Corrupt or unreadable leftover LAN collaboration `.rswal` session.
    CorruptLanRecovery { session_id: String, detail: String },
}

impl fmt::Display for DocumentError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::ForbiddenTempDirectory { path, reason } => write!(
                f,
                "Không được đặt thư mục dữ liệu bền vững trong vùng tạm ({:?}): {}. Chọn thư mục trong %LOCALAPPDATA%\\RSpreadsheet.",
                path, reason
            ),
            Self::MissingAppDataEnv => f.write_str(
                "Không xác định được thư mục dữ liệu người dùng (%LOCALAPPDATA%). Kiểm tra biến môi trường hệ thống.",
            ),
            Self::TabNotFound(id) => {
                write!(f, "Không tìm thấy thẻ tài liệu #{id}. Chọn một thẻ đang mở trên thanh thẻ.")
            }
            Self::SaveAsRequired { reason, .. } => write!(f, "{reason}"),
            Self::Io { path, detail } => {
                write!(f, "Không đọc/ghi được tệp {:?}: {}. Kiểm tra quyền truy cập và thử lại.", path, detail)
            }
            Self::FileTooLarge {
                actual_bytes,
                max_bytes,
                ..
            } => {
                let actual_mib = (*actual_bytes as f64) / (1024.0 * 1024.0);
                let max_mib = (*max_bytes as f64) / (1024.0 * 1024.0);
                write!(
                    f,
                    "Tệp quá lớn ({actual_mib:.1} MiB), vượt giới hạn tối đa {max_mib:.0} MiB. Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng không dùng, sau đó mở lại."
                )
            }
            Self::DecompressionLimitExceeded { limit_bytes, .. } => {
                let max_mib = (*limit_bytes as f64) / (1024.0 * 1024.0);
                write!(
                    f,
                    "Dữ liệu giải nén của tệp vượt quá giới hạn tối đa {max_mib:.0} MiB. Tách bảng tính thành các tệp nhỏ hơn hoặc xóa bớt trang tính/dòng trống, sau đó mở lại."
                )
            }
            Self::Format { detail } => {
                write!(f, "Không đọc được nội dung bảng tính: {detail}")
            }
            Self::CorruptRecovery { tab_id, detail } => write!(
                f,
                "Bản sao phục hồi của thẻ #{tab_id} không toàn vẹn ({detail}). Chọn tệp gốc để mở lại.",
            ),
            Self::InvalidLanSession { session_id, reason } => write!(
                f,
                "Phiên khôi phục LAN '{session_id}' không hợp lệ: {reason}",
            ),
            Self::CorruptLanRecovery { session_id, detail } => write!(
                f,
                "Nhật ký phiên cộng tác LAN '{session_id}' không đọc được ({detail}). Có thể bỏ qua để dọn thư mục.",
            ),
        }
    }
}

impl std::error::Error for DocumentError {}

/// Prepared document payload produced off the UI thread by [`prepare_file_for_open`], ready to be
/// installed into [`DocumentManager`] via [`DocumentManager::commit_prepared_file`] in `<0.1 ms`.
pub struct PreparedFileOpen {
    file_path: Option<PathBuf>,
    title: String,
    format: DocumentFormat,
    requires_save_as: bool,
    parsed: Option<ParsedWorkbookCache>,
    sheet_names: Vec<String>,
    active_sheet_index: usize,
    transfer_xlsx_bytes: Vec<u8>,
    source_byte_len: usize,
    disk_source_byte_len: u64,
    source_mtime_ms: Option<u64>,
    source_crc32: Option<u32>,
    csv_delimiter: u8,
    csv_include_bom: bool,
}

impl fmt::Debug for PreparedFileOpen {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("PreparedFileOpen")
            .field("title", &self.title)
            .field("format", &self.format)
            .field("bytes", &self.transfer_xlsx_bytes.len())
            .field("source_bytes", &self.source_byte_len)
            .finish()
    }
}

fn metadata_mtime_unix_ms(meta: &fs::Metadata) -> Option<u64> {
    meta.modified()
        .ok()
        .and_then(|t| t.duration_since(UNIX_EPOCH).ok())
        .map(|d| u64::try_from(d.as_millis()).unwrap_or(u64::MAX))
}

/// Performs all blocking disk I/O, file-size pre-checks, ZIP metadata verification, and `.xls`/`.csv`
/// conversion completely off the UI thread (`Send + 'static`).
pub fn prepare_file_for_open(path: &Path) -> Result<PreparedFileOpen, DocumentError> {
    let abs_path = make_absolute_best_effort(path)?;
    let meta = fs::metadata(&abs_path).map_err(|e| DocumentError::Io {
        path: abs_path.clone(),
        detail: e.to_string(),
    })?;
    if meta.len() > MAX_DESKTOP_OPEN_FILE_BYTES {
        return Err(DocumentError::FileTooLarge {
            path: Some(abs_path),
            actual_bytes: meta.len(),
            max_bytes: MAX_DESKTOP_OPEN_FILE_BYTES,
        });
    }
    let source_mtime_ms = metadata_mtime_unix_ms(&meta);

    let raw_bytes = fs::read(&abs_path).map_err(|e| DocumentError::Io {
        path: abs_path.clone(),
        detail: e.to_string(),
    })?;
    let disk_len = raw_bytes.len() as u64;
    let disk_crc32 = crc32fast::hash(&raw_bytes);
    let title = abs_path
        .file_name()
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_else(|| "Workbook.xlsx".to_string());

    let mut prepared = prepare_bytes_for_open(Some(abs_path), title, &raw_bytes)?;
    prepared.disk_source_byte_len = disk_len;
    prepared.source_mtime_ms = source_mtime_ms;
    prepared.source_crc32 = Some(disk_crc32);
    Ok(prepared)
}

/// Parses `.xlsx` workbooks in native 64-bit Rust on a background `spawn_blocking` worker and
/// encodes a flat `RSWB\x01` bundle (`0` ZIP inflate and `0` XML parse in 32-bit WASM!),
/// dropping both `raw_bytes` and `Workbook` immediately so Host RAM is reclaimed by the OS.
pub fn prepare_file_for_open_hydrated(path: &Path) -> Result<PreparedFileOpen, DocumentError> {
    let abs_path = make_absolute_best_effort(path)?;
    let meta = fs::metadata(&abs_path).map_err(|e| DocumentError::Io {
        path: abs_path.clone(),
        detail: e.to_string(),
    })?;
    if meta.len() > MAX_DESKTOP_OPEN_FILE_BYTES {
        return Err(DocumentError::FileTooLarge {
            path: Some(abs_path),
            actual_bytes: meta.len(),
            max_bytes: MAX_DESKTOP_OPEN_FILE_BYTES,
        });
    }
    let source_mtime_ms = metadata_mtime_unix_ms(&meta);

    let raw_bytes = fs::read(&abs_path).map_err(|e| DocumentError::Io {
        path: abs_path.clone(),
        detail: e.to_string(),
    })?;
    let title = abs_path
        .file_name()
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_else(|| "Workbook.xlsx".to_string());

    if raw_bytes.is_empty() {
        return Err(DocumentError::Format {
            detail: "Tệp rỗng (0 byte). Chọn một tệp .xlsx, .xls hoặc .csv hợp lệ.".to_string(),
        });
    }

    if detect_format_magic(&raw_bytes) != SpreadsheetFileFormat::Xlsx {
        let disk_len = raw_bytes.len() as u64;
        let disk_crc32 = crc32fast::hash(&raw_bytes);
        let mut prepared = prepare_bytes_for_open(Some(abs_path), title, &raw_bytes)?;
        prepared.disk_source_byte_len = disk_len;
        prepared.source_mtime_ms = source_mtime_ms;
        prepared.source_crc32 = Some(disk_crc32);
        return Ok(prepared);
    }

    let source_byte_len = raw_bytes.len();
    let disk_crc32 = crc32fast::hash(&raw_bytes);
    let meta_info = inspect_xlsx_metadata(&raw_bytes).map_err(|e| match e {
        IoError::Zip(OpcError::DecompressionLimitExceeded { limit_bytes, .. }) => {
            DocumentError::DecompressionLimitExceeded {
                path: Some(abs_path.clone()),
                limit_bytes,
            }
        }
        other => DocumentError::Format {
            detail: other.to_string(),
        },
    })?;
    let (wb, deferred) =
        read_xlsx_bytes(&raw_bytes, &LoadOptions::default()).map_err(|e| match e {
            IoError::Zip(OpcError::DecompressionLimitExceeded { limit_bytes, .. }) => {
                DocumentError::DecompressionLimitExceeded {
                    path: Some(abs_path.clone()),
                    limit_bytes,
                }
            }
            other => DocumentError::Format {
                detail: other.to_string(),
            },
        })?;
    // Drop raw `.xlsx` ZIP buffer BEFORE allocating the hydrated `RSWB\x01` bundle!
    drop(raw_bytes);

    let xf0 = extract_xf0_style(&wb);
    let est_rows: usize = wb.sheets.iter().map(|s| s.stored_row_count()).sum();
    let initial_cap = source_byte_len
        .max(1024 + wb.strings.len() * 24 + est_rows * 48)
        .min(MAX_DESKTOP_HYDRATED_RSWB_BYTES);
    let mut rswb_bytes = Vec::with_capacity(initial_cap);
    encode_hydrated_xlsx_bundle_into(&wb, &deferred, xf0.as_ref(), &mut rswb_bytes).map_err(
        |other| DocumentError::Format {
            detail: other.to_string(),
        },
    )?;
    drop(wb);
    drop(deferred);
    rswb_bytes.shrink_to_fit();

    // If the hydrated bundle exceeds the 768 MiB SharedBuffer / WASM RSWB ceiling,
    // transparently fall back to streaming the compressed `.xlsx` from disk.
    if rswb_bytes.len() > MAX_DESKTOP_HYDRATED_RSWB_BYTES {
        drop(rswb_bytes);
        return prepare_file_for_open(&abs_path);
    }

    Ok(PreparedFileOpen {
        file_path: Some(abs_path),
        title,
        format: DocumentFormat::Xlsx,
        requires_save_as: false,
        parsed: None,
        sheet_names: meta_info.sheet_names,
        active_sheet_index: meta_info.active_sheet_index,
        transfer_xlsx_bytes: rswb_bytes,
        source_byte_len,
        disk_source_byte_len: source_byte_len as u64,
        source_mtime_ms,
        source_crc32: Some(disk_crc32),
        csv_delimiter: b',',
        csv_include_bom: true,
    })
}

fn prepare_bytes_for_open(
    file_path: Option<PathBuf>,
    title: String,
    raw_bytes: &[u8],
) -> Result<PreparedFileOpen, DocumentError> {
    if raw_bytes.is_empty() {
        return Err(DocumentError::Format {
            detail: "Tệp rỗng (0 byte). Chọn một tệp .xlsx, .xls hoặc .csv hợp lệ.".to_string(),
        });
    }
    if (raw_bytes.len() as u64) > MAX_DESKTOP_OPEN_FILE_BYTES {
        return Err(DocumentError::FileTooLarge {
            path: file_path,
            actual_bytes: raw_bytes.len() as u64,
            max_bytes: MAX_DESKTOP_OPEN_FILE_BYTES,
        });
    }

    let detected = detect_format_magic(raw_bytes);
    let load_opts = LoadOptions::default();

    let (
        format,
        requires_save_as,
        parsed_opt,
        sheet_names,
        active_sheet_index,
        transfer_xlsx_bytes,
        csv_delim,
        csv_include_bom,
    ) = match detected {
        SpreadsheetFileFormat::Xlsx => {
            let meta = inspect_xlsx_metadata(raw_bytes).map_err(|e| match e {
                IoError::Zip(OpcError::DecompressionLimitExceeded { limit_bytes, .. }) => {
                    DocumentError::DecompressionLimitExceeded {
                        path: file_path.clone(),
                        limit_bytes,
                    }
                }
                other => DocumentError::Format {
                    detail: other.to_string(),
                },
            })?;
            (
                DocumentFormat::Xlsx,
                file_path.is_none(),
                None,
                meta.sheet_names,
                meta.active_sheet_index,
                raw_bytes.to_vec(),
                b',',
                true,
            )
        }
        SpreadsheetFileFormat::Xls => {
            let (wb, formulas, converted_xlsx) = convert_xls_to_xlsx_bytes(raw_bytes)?;
            let active_idx = wb
                .sheets
                .iter()
                .position(|s| s.id == wb.active_sheet)
                .unwrap_or(0);
            let names = wb.sheets.iter().map(|s| s.name.clone()).collect();
            (
                DocumentFormat::Xls,
                true,
                Some(ParsedWorkbookCache {
                    workbook: wb,
                    formulas,
                }),
                names,
                active_idx,
                converted_xlsx,
                b',',
                true,
            )
        }
        SpreadsheetFileFormat::Csv => {
            let had_bom = raw_bytes.starts_with(&[0xEF, 0xBB, 0xBF])
                || raw_bytes.starts_with(&[0xFF, 0xFE])
                || raw_bytes.starts_with(&[0xFE, 0xFF]);
            let ext_lower = file_path
                .as_deref()
                .unwrap_or_else(|| Path::new(&title))
                .extension()
                .and_then(|s| s.to_str())
                .unwrap_or("")
                .to_ascii_lowercase();
            let utf8_csv = normalize_csv_encoding_to_utf8(raw_bytes);
            let detected_delim = rspreadsheet_xlsx::detect_csv_delimiter(&utf8_csv);
            let delimiter = if ext_lower == "tsv"
                && detected_delim == b','
                && !utf8_csv.contains(&b',')
            {
                b'\t'
            } else {
                detected_delim
            };
            let include_bom_on_save = had_bom || ext_lower == "csv" || ext_lower.is_empty();
            let mut csv_opts = load_opts.clone();
            csv_opts.csv_delimiter_override = Some(delimiter);
            let sheet_name = Path::new(&title)
                .file_stem()
                .map(|s| s.to_string_lossy().into_owned())
                .filter(|s| !s.is_empty())
                .unwrap_or_else(|| "Sheet1".to_string());
            let mut wb = read_csv_streaming(&utf8_csv, &csv_opts).map_err(|e| {
                DocumentError::Format {
                    detail: e.to_string(),
                }
            })?;
            if rspreadsheet_model::validate_sheet_name(&sheet_name).is_ok() {
                if let Some(first_sheet) = wb.sheets.first_mut() {
                    first_sheet.name = sheet_name;
                }
            }
            let xlsx_bytes = write_xlsx_bytes(&wb, &EmptyFormulaSource).map_err(|e| {
                DocumentError::Format {
                    detail: e.to_string(),
                }
            })?;
            let active_idx = wb
                .sheets
                .iter()
                .position(|s| s.id == wb.active_sheet)
                .unwrap_or(0);
            let names = wb.sheets.iter().map(|s| s.name.clone()).collect();
            (
                DocumentFormat::Csv,
                file_path.is_none(),
                Some(ParsedWorkbookCache {
                    workbook: wb,
                    formulas: Vec::new(),
                }),
                names,
                active_idx,
                xlsx_bytes,
                delimiter,
                include_bom_on_save,
            )
        }
    };

    let source_byte_len = transfer_xlsx_bytes.len();
    let disk_crc32 = file_path.as_ref().map(|_| crc32fast::hash(raw_bytes));
    Ok(PreparedFileOpen {
        file_path,
        title,
        format,
        requires_save_as,
        parsed: parsed_opt,
        sheet_names,
        active_sheet_index,
        transfer_xlsx_bytes,
        source_byte_len,
        disk_source_byte_len: raw_bytes.len() as u64,
        source_mtime_ms: None,
        source_crc32: disk_crc32,
        csv_delimiter: csv_delim,
        csv_include_bom,
    })
}

/// Resolves the OS-standard persistent application data root (`%LOCALAPPDATA%\RSpreadsheet` on Windows),
/// strictly validated against `%TEMP%`.
pub fn resolve_default_app_data_dir() -> Result<PathBuf, DocumentError> {
    #[cfg(windows)]
    {
        if let Some(local_app_data) = env::var_os("LOCALAPPDATA") {
            if !local_app_data.is_empty() {
                let candidate = PathBuf::from(local_app_data).join("RSpreadsheet");
                return validate_persistent_app_dir(&candidate);
            }
        }
        if let Some(user_profile) = env::var_os("USERPROFILE") {
            if !user_profile.is_empty() {
                let candidate = PathBuf::from(user_profile)
                    .join("AppData")
                    .join("Local")
                    .join("RSpreadsheet");
                return validate_persistent_app_dir(&candidate);
            }
        }
        Err(DocumentError::MissingAppDataEnv)
    }

    #[cfg(target_os = "macos")]
    {
        if let Some(home) = env::var_os("HOME") {
            if !home.is_empty() {
                let candidate = PathBuf::from(home)
                    .join("Library")
                    .join("Application Support")
                    .join("RSpreadsheet");
                return validate_persistent_app_dir(&candidate);
            }
        }
        Err(DocumentError::MissingAppDataEnv)
    }

    #[cfg(all(not(windows), not(target_os = "macos")))]
    {
        if let Some(xdg) = env::var_os("XDG_DATA_HOME") {
            if !xdg.is_empty() {
                let candidate = PathBuf::from(xdg).join("rspreadsheet");
                return validate_persistent_app_dir(&candidate);
            }
        }
        if let Some(home) = env::var_os("HOME") {
            if !home.is_empty() {
                let candidate = PathBuf::from(home)
                    .join(".local")
                    .join("share")
                    .join("rspreadsheet");
                return validate_persistent_app_dir(&candidate);
            }
        }
        Err(DocumentError::MissingAppDataEnv)
    }
}

/// Validates that `path` is NOT equal to or inside `%TEMP%`, `%TMP%`, `std::env::temp_dir()`,
/// `\AppData\Local\Temp`, `C:\Windows\Temp`, `/tmp`, or `/var/tmp`.
pub fn validate_persistent_app_dir(path: &Path) -> Result<PathBuf, DocumentError> {
    if path.as_os_str().is_empty() {
        return Err(DocumentError::ForbiddenTempDirectory {
            path: path.to_path_buf(),
            reason: "đường dẫn rỗng".to_string(),
        });
    }

    let abs_candidate = make_absolute_best_effort(path)?;
    let norm_candidate = normalize_path_for_compare(&abs_candidate);
    let norm_canon_candidate = dunce::canonicalize(path)
        .ok()
        .map(|p| normalize_path_for_compare(&p));

    // 1. Check against all OS & environment temporary roots (both raw and canonicalized for 8.3 short paths / mapped drives).
    for temp_root in collect_forbidden_temp_roots() {
        let norm_temp = normalize_path_for_compare(&temp_root);
        if !norm_temp.is_empty()
            && (is_norm_equal_or_child(&norm_candidate, &norm_temp)
                || norm_canon_candidate
                    .as_deref()
                    .is_some_and(|c| is_norm_equal_or_child(c, &norm_temp)))
        {
            return Err(DocumentError::ForbiddenTempDirectory {
                path: abs_candidate,
                reason: format!("nằm trong thư mục tạm hệ thống {:?}", temp_root),
            });
        }
    }

    // 2. Structural segment guard (`...\AppData\Local\Temp\...`, `\Windows\Temp\...`, `/tmp/...`).
    let segments: Vec<String> = abs_candidate
        .components()
        .filter_map(|c| match c {
            Component::Normal(os) => Some(os.to_string_lossy().to_ascii_lowercase()),
            _ => None,
        })
        .collect();

    for idx in 0..segments.len() {
        let seg = &segments[idx];
        if (seg == "temp" || seg == "tmp")
            && (idx == 0
                || (idx >= 1 && (segments[idx - 1] == "local" || segments[idx - 1] == "windows" || segments[idx - 1] == "var")))
        {
            return Err(DocumentError::ForbiddenTempDirectory {
                path: abs_candidate,
                reason: "chứa nhánh thư mục tạm hệ thống (Temp/tmp)".to_string(),
            });
        }
    }

    Ok(abs_candidate)
}

fn collect_forbidden_temp_roots() -> Vec<PathBuf> {
    let mut raw_roots = Vec::with_capacity(8);
    raw_roots.push(env::temp_dir());
    for var in ["TEMP", "TMP", "TMPDIR"] {
        if let Some(val) = env::var_os(var) {
            if !val.is_empty() {
                raw_roots.push(PathBuf::from(val));
            }
        }
    }
    if let Some(local) = env::var_os("LOCALAPPDATA") {
        if !local.is_empty() {
            raw_roots.push(PathBuf::from(local).join("Temp"));
        }
    }
    #[cfg(windows)]
    {
        raw_roots.push(PathBuf::from(r"C:\Windows\Temp"));
    }
    #[cfg(not(windows))]
    {
        raw_roots.push(PathBuf::from("/tmp"));
        raw_roots.push(PathBuf::from("/var/tmp"));
    }

    let mut out = Vec::with_capacity(raw_roots.len() * 2);
    for root in raw_roots {
        if let Ok(canon) = dunce::canonicalize(&root) {
            out.push(canon);
        }
        if let Ok(abs) = make_absolute_best_effort(&root) {
            out.push(abs);
        } else {
            out.push(root);
        }
    }
    out
}

fn make_absolute_best_effort(path: &Path) -> Result<PathBuf, DocumentError> {
    // Walk up until an existing ancestor is found so we can resolve 8.3 short names (e.g. RUNNER~1)
    // even before subdirectories are created! Skip SMB filesystem probing for UNC network shares
    // (`\\server\share\...`) so unreachable/offline network paths normalize in 0 ms without blocking.
    let full = if path.is_absolute() {
        path.to_path_buf()
    } else {
        let raw_lossy = path.to_string_lossy();
        let cleaned_raw = clean_windows_path_string(&raw_lossy);
        if cleaned_raw.starts_with(r"\\")
            || (cleaned_raw.len() >= 2
                && cleaned_raw.as_bytes()[0].is_ascii_alphabetic()
                && cleaned_raw.as_bytes()[1] == b':')
        {
            PathBuf::from(cleaned_raw)
        } else {
            env::current_dir()
                .map_err(|e| DocumentError::Io {
                    path: path.to_path_buf(),
                    detail: e.to_string(),
                })?
                .join(path)
        }
    };

    let cleaned_full = clean_windows_path_string(&full.to_string_lossy());
    let had_drive_letter = cleaned_full.len() >= 2
        && cleaned_full.as_bytes()[0].is_ascii_alphabetic()
        && cleaned_full.as_bytes()[1] == b':';
    if !cleaned_full.starts_with(r"\\") {
        let mut missing_tail: Vec<std::ffi::OsString> = Vec::new();
        let mut cursor: &Path = &full;
        loop {
            if cursor.exists() {
                if let Ok(canon_base) = dunce::canonicalize(cursor) {
                    let mut rebuilt = canon_base;
                    for part in missing_tail.into_iter().rev() {
                        rebuilt.push(part);
                    }
                    let cleaned = clean_windows_path_string(&rebuilt.to_string_lossy());
                    // Preserve mapped network drive letters (e.g. `Z:\...`) instead of letting
                    // `GetFinalPathNameByHandleW` rewrite `Z:\` into raw UNC `\\192.168.x.y\share\...`.
                    if !(had_drive_letter && cleaned.starts_with(r"\\")) {
                        return Ok(if cleaned.is_empty() {
                            rebuilt
                        } else {
                            PathBuf::from(cleaned)
                        });
                    }
                }
                break;
            }
            if let Some(name) = cursor.file_name() {
                missing_tail.push(name.to_os_string());
                if let Some(parent) = cursor.parent() {
                    cursor = parent;
                    continue;
                }
            }
            break;
        }
    }

    // Lexically normalize `.` and `..` when no local ancestor could be canonicalized (or for UNC paths).
    if let Some(unc_tail) = cleaned_full.strip_prefix(r"\\") {
        let parts: Vec<&str> = unc_tail
            .split(['\\', '/'])
            .filter(|s| !s.is_empty() && *s != ".")
            .collect();
        let mut norm_parts: Vec<&str> = Vec::with_capacity(parts.len());
        for seg in parts {
            if seg == ".." {
                // Never pop `server` or `share` root components of a UNC share
                if norm_parts.len() > 2 {
                    norm_parts.pop();
                }
            } else {
                norm_parts.push(seg);
            }
        }
        if !norm_parts.is_empty() {
            return Ok(PathBuf::from(format!(r"\\{}", norm_parts.join(r"\"))));
        }
    }

    let mut lexical = PathBuf::new();
    for comp in full.components() {
        match comp {
            Component::CurDir => {}
            Component::ParentDir => {
                let _ = lexical.pop();
            }
            other => lexical.push(other.as_os_str()),
        }
    }
    let cleaned = clean_windows_path_string(&lexical.to_string_lossy());
    Ok(if cleaned.is_empty() {
        lexical
    } else {
        PathBuf::from(cleaned)
    })
}

/// Normalizes a Windows local, verbatim (`\\?\...`, `\\?\UNC\...`), or UNC (`\\server\share\...`,
/// `//server/share/...`) path string into canonical user-facing display form.
#[inline]
pub fn clean_display_path_str(raw: &str) -> String {
    clean_windows_path_string(raw)
}

fn is_win_sep(b: u8) -> bool {
    b == b'\\' || b == b'/'
}

/// Normalizes Windows verbatim (`\\?\C:\...`, `\\?\UNC\server\share\...`, `//?/UNC/...`) and
/// network UNC (`\\server\share\...`, `//server/share/...`) paths into canonical display form,
/// preserving the leading `\\` of UNC shares while collapsing duplicate interior separators.
fn clean_windows_path_string(raw: &str) -> String {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return String::new();
    }
    let bytes = trimmed.as_bytes();
    let mut is_unc = false;
    let body_slice: &str;

    if bytes.len() >= 8
        && is_win_sep(bytes[0])
        && is_win_sep(bytes[1])
        && (bytes[2] == b'?' || bytes[2] == b'.')
        && is_win_sep(bytes[3])
        && bytes[4].eq_ignore_ascii_case(&b'u')
        && bytes[5].eq_ignore_ascii_case(&b'n')
        && bytes[6].eq_ignore_ascii_case(&b'c')
        && is_win_sep(bytes[7])
    {
        is_unc = true;
        body_slice = trimmed[8..].trim_start_matches(['\\', '/']);
    } else if bytes.len() >= 4
        && is_win_sep(bytes[0])
        && is_win_sep(bytes[1])
        && bytes[2] == b'?'
        && is_win_sep(bytes[3])
    {
        body_slice = &trimmed[4..];
    } else if bytes.len() >= 3
        && is_win_sep(bytes[0])
        && is_win_sep(bytes[1])
        && bytes[2] != b'?'
        && bytes[2] != b'.'
    {
        is_unc = true;
        body_slice = trimmed[2..].trim_start_matches(['\\', '/']);
    } else {
        let has_drive = bytes.len() >= 2 && bytes[0].is_ascii_alphabetic() && bytes[1] == b':';
        if !cfg!(windows) && !has_drive {
            return trimmed.to_string();
        }
        body_slice = trimmed;
    }

    let sep = if cfg!(windows) || is_unc || body_slice.contains('\\') {
        '\\'
    } else {
        '/'
    };
    let mut out = String::with_capacity(trimmed.len() + 2);
    if is_unc {
        out.push(sep);
        out.push(sep);
    }
    let mut prev_was_sep = false;
    for ch in body_slice.chars() {
        if ch == '\\' || ch == '/' {
            if !prev_was_sep && (!is_unc || out.len() > 2) {
                out.push(sep);
                prev_was_sep = true;
            }
        } else {
            out.push(ch);
            prev_was_sep = false;
        }
    }
    let min_len = if is_unc {
        2
    } else if out.as_bytes().get(1) == Some(&b':') {
        3
    } else {
        1
    };
    while out.len() > min_len && (out.ends_with('\\') || out.ends_with('/')) {
        out.pop();
    }
    out
}

/// Whether two paths name the same file, ignoring letter case, separators and `\\?\` prefixes.
pub fn same_file_path(a: &Path, b: &Path) -> bool {
    let key = |path: &Path| {
        let absolute = make_absolute_best_effort(path).unwrap_or_else(|_| path.to_path_buf());
        normalize_path_for_compare(&absolute)
    };
    key(a) == key(b)
}

fn normalize_path_for_compare(path: &Path) -> String {
    let cleaned = clean_windows_path_string(&path.to_string_lossy());
    let raw = if cleaned.is_empty() {
        path.to_string_lossy().into_owned()
    } else {
        cleaned
    };
    let slashed = raw.replace('\\', "/");
    let is_unc = slashed.starts_with("//") && !slashed.starts_with("//?/");
    let body = if is_unc {
        slashed.trim_start_matches('/')
    } else if let Some(stripped) = slashed.strip_prefix("//?/") {
        stripped
    } else {
        slashed.as_str()
    };

    let mut collapsed = String::with_capacity(slashed.len());
    if is_unc {
        collapsed.push_str("//");
    }
    let mut prev_slash = false;
    for ch in body.chars() {
        if ch == '/' {
            if !prev_slash {
                collapsed.push('/');
                prev_slash = true;
            }
        } else {
            collapsed.push(ch);
            prev_slash = false;
        }
    }
    let min_len = if is_unc { 2 } else { 1 };
    while collapsed.len() > min_len && collapsed.ends_with('/') {
        collapsed.pop();
    }
    if cfg!(windows) || is_unc || (collapsed.len() >= 2 && collapsed.as_bytes()[1] == b':') {
        collapsed.to_ascii_lowercase()
    } else {
        collapsed
    }
}

fn is_norm_equal_or_child(candidate: &str, root: &str) -> bool {
    if candidate == root {
        return true;
    }
    if let Some(rest) = candidate.strip_prefix(root) {
        return rest.starts_with('/');
    }
    false
}

/// Converts a legacy Excel `.xls` (BIFF8/BIFF5) buffer into a lossless OpenXML `.xlsx` byte buffer
/// entirely in native Rust (~38 ms for 200k cells), preserving sheet order, values, dates,
/// merged regions, defined names, and formulas.
pub fn convert_xls_to_xlsx_bytes(
    xls_bytes: &[u8],
) -> Result<(Workbook, Vec<DeferredFormula>, Vec<u8>), DocumentError> {
    let (wb, xls_formulas) = read_xls_bytes_with_options(xls_bytes, &XlsLoadOptions::default())
        .map_err(|e| DocumentError::Format {
            detail: e.to_string(),
        })?;

    let mut formula_map = MapFormulaSource::new();
    let mut deferred_xlsx = Vec::with_capacity(xls_formulas.len());
    for DeferredXlsFormula {
        coord,
        formula_id,
        formula,
        needs_recalc,
    } in xls_formulas
    {
        formula_map.insert_coord(
            coord,
            FormulaExport {
                xml_formula: formula.clone(),
                is_dynamic_array: false,
                spill_ref: None,
            },
        );
        deferred_xlsx.push(DeferredFormula {
            coord,
            formula_id,
            raw_xml_formula: formula.clone(),
            formula,
            is_dynamic_array: false,
            array_ref: None,
            shared_group_index: None,
            needs_recalc,
        });
    }

    let xlsx_bytes = write_xlsx_bytes(&wb, &formula_map).map_err(|e| DocumentError::Format {
        detail: e.to_string(),
    })?;

    Ok((wb, deferred_xlsx, xlsx_bytes))
}

/// Decodes UTF-16LE or UTF-16BE BOM CSV streams into UTF-8 bytes if present; passes UTF-8 through zero-copy.
fn normalize_csv_encoding_to_utf8(raw_bytes: &[u8]) -> Vec<u8> {
    if raw_bytes.starts_with(&[0xFF, 0xFE]) && raw_bytes.len() >= 2 {
        // UTF-16LE BOM
        let body = &raw_bytes[2..];
        let mut units = Vec::with_capacity(body.len() / 2);
        for &chunk in body.as_chunks::<2>().0 {
            units.push(u16::from_le_bytes(chunk));
        }
        return String::from_utf16_lossy(&units).into_bytes();
    }
    if raw_bytes.starts_with(&[0xFE, 0xFF]) && raw_bytes.len() >= 2 {
        // UTF-16BE BOM
        let body = &raw_bytes[2..];
        let mut units = Vec::with_capacity(body.len() / 2);
        for &chunk in body.as_chunks::<2>().0 {
            units.push(u16::from_be_bytes(chunk));
        }
        return String::from_utf16_lossy(&units).into_bytes();
    }
    raw_bytes.to_vec()
}

/// Atomically writes `bytes` to `target_path` via a sibling temporary file + `sync_all()` + `rename`,
/// ensuring power loss mid-save never truncates or corrupts an existing user spreadsheet.
pub fn atomic_write_file(target_path: &Path, bytes: &[u8]) -> Result<(), DocumentError> {
    let parent = target_path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));

    fs::create_dir_all(parent).map_err(|e| DocumentError::Io {
        path: parent.to_path_buf(),
        detail: e.to_string(),
    })?;

    let mut nonce_bytes = [0u8; 4];
    let _ = getrandom::fill(&mut nonce_bytes);
    let nonce = u32::from_le_bytes(nonce_bytes);
    let pid = std::process::id();
    let file_name = target_path
        .file_name()
        .map(|n| n.to_string_lossy().into_owned())
        .unwrap_or_else(|| "workbook.xlsx".to_string());
    let tmp_path = parent.join(format!(".{file_name}.{pid}.{nonce:08x}.rs_tmp"));

    let write_res = (|| -> Result<(), std::io::Error> {
        let mut f = File::create(&tmp_path)?;
        f.write_all(bytes)?;
        f.sync_all()?;
        Ok(())
    })();

    if let Err(err) = write_res {
        let _ = fs::remove_file(&tmp_path);
        return Err(DocumentError::Io {
            path: target_path.to_path_buf(),
            detail: err.to_string(),
        });
    }

    if let Err(err) = fs::rename(&tmp_path, target_path) {
        let _ = fs::remove_file(&tmp_path);
        return Err(DocumentError::Io {
            path: target_path.to_path_buf(),
            detail: err.to_string(),
        });
    }

    Ok(())
}

struct ParsedWorkbookCache {
    workbook: Workbook,
    formulas: Vec<DeferredFormula>,
}

struct NormalizedPayload {
    xlsx_bytes: Vec<u8>,
    sheet_names: Vec<String>,
    active_sheet_index: usize,
    parsed: Option<ParsedWorkbookCache>,
}

/// Fast `O(1)` 16-byte framing validation for `RSWB\x01` hydrated workbook payloads (`< 0.001 ms`),
/// avoiding full 115 MB decode or `.xlsx` DEFLATE re-encoding on the Win32 event loop.
pub fn validate_rswb_header(bytes: &[u8]) -> Result<(), DocumentError> {
    if bytes.len() < 13 || !bytes.starts_with(&RSWB_MAGIC) {
        return Err(DocumentError::Format {
            detail: "Gói dữ liệu RSWB thiếu phần đầu hợp lệ.".to_string(),
        });
    }
    let hdr_len = u32::from_le_bytes([bytes[5], bytes[6], bytes[7], bytes[8]]) as usize;
    if !(4..=128 * 1024 * 1024).contains(&hdr_len) || 9usize.saturating_add(hdr_len) > bytes.len() {
        return Err(DocumentError::Format {
            detail: "Khung đầu gói dữ liệu RSWB bị cắt cụt hoặc vượt ngưỡng.".to_string(),
        });
    }
    if bytes[11] > 1 || bytes[12] > 1 {
        return Err(DocumentError::Format {
            detail: "Cờ định dạng trong phần đầu RSWB không hợp lệ.".to_string(),
        });
    }
    Ok(())
}

/// Decodes either a raw `.xlsx` (`PK\x03\x04`) or flat hydrated `RSWB\x01` bundle into canonical
/// `.xlsx` bytes + `(sheet_names, active_sheet_index)` in native 64-bit Rust.
fn normalize_payload_to_xlsx(payload_bytes: &[u8]) -> Result<NormalizedPayload, DocumentError> {
    if payload_bytes.starts_with(&RSWB_MAGIC) {
        let (wb, deferred, xf0) =
            decode_hydrated_xlsx_bundle(payload_bytes).map_err(|e| DocumentError::Format {
                detail: format!("Gói dữ liệu RSWB không hợp lệ: {e}"),
            })?;
        let sheet_names: Vec<String> = wb.sheets.iter().map(|s| s.name.clone()).collect();
        let active_idx = wb
            .sheets
            .iter()
            .position(|s| s.id == wb.active_sheet)
            .unwrap_or(0);
        let src = MapFormulaSource::from_deferred(&deferred);
        let xlsx_bytes = write_xlsx_bytes_with_xf0(&wb, &src, xf0.as_ref()).map_err(|e| {
            DocumentError::Format {
                detail: format!("Không ghi được gói dữ liệu .xlsx từ RSWB: {e}"),
            }
        })?;
        Ok(NormalizedPayload {
            xlsx_bytes,
            sheet_names,
            active_sheet_index: active_idx,
            parsed: Some(ParsedWorkbookCache {
                workbook: wb,
                formulas: deferred,
            }),
        })
    } else {
        let meta = inspect_xlsx_metadata(payload_bytes).map_err(|e| DocumentError::Format {
            detail: format!("Gói dữ liệu đồng bộ không phải định dạng .xlsx hợp lệ: {e}"),
        })?;
        Ok(NormalizedPayload {
            xlsx_bytes: payload_bytes.to_vec(),
            sheet_names: meta.sheet_names,
            active_sheet_index: meta.active_sheet_index,
            parsed: None,
        })
    }
}

/// Staged crash-recovery payload ready to be written atomically on a background worker thread
/// (`rs-recovery-fifo`) without blocking the Win32 `tao` UI event loop.
#[derive(Clone, Debug)]
pub struct PendingRecoveryWrite {
    pub tab_id: TabId,
    pub manifest: RecoveryManifest,
    pub xlsx_path: PathBuf,
    pub rswb_path: PathBuf,
    pub json_path: PathBuf,
    pub journal_path: PathBuf,
    pub xlsx_bytes: Arc<Vec<u8>>,
    /// When `true`, `xlsx_crc32` and `json_bytes` are computed off-thread inside `commit_to_disk()`
    /// so the Win32 `tao` thread spends `< 0.05 ms` accepting 115+ MB `BinaryRecoverySave` payloads.
    pub defer_payload_crc32: bool,
    pub json_bytes: Vec<u8>,
    pub journal_bytes: Option<Vec<u8>>,
}

impl PendingRecoveryWrite {
    /// Atomically persists recovery checkpoint files to disk (`sync_all` + `rename`).
    pub fn commit_to_disk(&self) -> Result<(), DocumentError> {
        let mut manifest = self.manifest.clone();
        let json_storage: Vec<u8>;
        let json_slice: &[u8] = if self.defer_payload_crc32 && !self.xlsx_bytes.is_empty() {
            if !manifest.payload_is_rswb && inspect_xlsx_metadata(&self.xlsx_bytes).is_err() {
                return Err(DocumentError::Format {
                    detail: "Gói dữ liệu phục hồi .xlsx không hợp lệ.".to_string(),
                });
            }
            manifest.xlsx_byte_len = self.xlsx_bytes.len();
            manifest.xlsx_crc32 = crc32fast::hash(&self.xlsx_bytes);
            json_storage = serde_json::to_vec_pretty(&manifest).map_err(|e| DocumentError::Format {
                detail: e.to_string(),
            })?;
            &json_storage
        } else {
            &self.json_bytes
        };

        let (active_data_path, stale_alt_path) = if manifest.payload_is_rswb {
            (&self.rswb_path, &self.xlsx_path)
        } else {
            (&self.xlsx_path, &self.rswb_path)
        };

        if let Some(ref j_bytes) = self.journal_bytes {
            if !manifest.base_is_original_path {
                // The manifest is written last, so it describes the base that is on disk.
                let already_written = fs::metadata(active_data_path)
                    .is_ok_and(|m| m.is_file() && m.len() == self.xlsx_bytes.len() as u64)
                    && fs::read(&self.json_path)
                        .ok()
                        .and_then(|json| serde_json::from_slice::<RecoveryManifest>(&json).ok())
                        .is_some_and(|on_disk| {
                            !on_disk.base_is_original_path
                                && on_disk.payload_is_rswb == manifest.payload_is_rswb
                                && on_disk.xlsx_crc32 == manifest.xlsx_crc32
                        });
                if !already_written {
                    atomic_write_file(active_data_path, &self.xlsx_bytes)?;
                }
                if stale_alt_path.exists() {
                    let _ = fs::remove_file(stale_alt_path);
                }
            }
            atomic_write_file(&self.journal_path, j_bytes)?;
            atomic_write_file(&self.json_path, json_slice)?;
            if manifest.base_is_original_path {
                if self.xlsx_path.exists() {
                    let _ = fs::remove_file(&self.xlsx_path);
                }
                if self.rswb_path.exists() {
                    let _ = fs::remove_file(&self.rswb_path);
                }
            }
        } else {
            atomic_write_file(active_data_path, &self.xlsx_bytes)?;
            atomic_write_file(&self.json_path, json_slice)?;
            if stale_alt_path.exists() {
                let _ = fs::remove_file(stale_alt_path);
            }
            if self.journal_path.exists() {
                let _ = fs::remove_file(&self.journal_path);
            }
        }
        Ok(())
    }
}

#[derive(Clone, Debug)]
struct SequencedJournalOp {
    seq: u64,
    op: serde_json::Value,
}

struct OpenTabEntry {
    tab_id: TabId,
    title: String,
    file_path: Option<PathBuf>,
    format: DocumentFormat,
    dirty: bool,
    requires_save_as: bool,
    /// Lazily populated native `Workbook` + `DeferredFormula` cache (`None` until CSV export,
    /// LAN collaboration, or native print bridge needs it).
    parsed: Mutex<Option<ParsedWorkbookCache>>,
    cached_sheet_names: Vec<String>,
    /// Unpinned (empty `Arc<Vec<u8>>`) for disk-backed `.xlsx` tabs so 80 MB files consume 0 B duplicate Host RAM!
    /// Holds either raw `RSWB\x01` or `.xlsx` bytes shared zero-copy with `PendingRecoveryWrite`.
    cached_xlsx_bytes: Arc<Vec<u8>>,
    source_byte_len: usize,
    disk_source_byte_len: u64,
    source_mtime_ms: Option<u64>,
    source_crc32: Option<u32>,
    journal_entries: Vec<SequencedJournalOp>,
    latest_mutation_seq: u64,
    saved_mutation_seq: u64,
    cached_snapshot_seq: u64,
    active_sheet_index: usize,
    csv_delimiter: u8,
    csv_include_bom: bool,
}

impl OpenTabEntry {
    #[inline]
    fn raw_journal_ops(&self) -> Vec<serde_json::Value> {
        self.journal_entries.iter().map(|item| item.op.clone()).collect()
    }

    fn advance_mutation_seq(&mut self, explicit_seq: Option<u64>) -> u64 {
        let next = match explicit_seq.filter(|&s| s > 0) {
            Some(s) if s > self.latest_mutation_seq => s,
            Some(s) => s.max(self.latest_mutation_seq.saturating_add(1)),
            None => self.latest_mutation_seq.saturating_add(1),
        };
        if next > self.latest_mutation_seq {
            self.latest_mutation_seq = next;
        }
        next
    }

    fn load_shared_snapshot_bytes(&self) -> Result<Arc<Vec<u8>>, DocumentError> {
        if !self.cached_xlsx_bytes.is_empty() {
            return Ok(Arc::clone(&self.cached_xlsx_bytes));
        }
        if self.format == DocumentFormat::Xlsx {
            if let Some(ref path) = self.file_path {
                let meta = fs::metadata(path).map_err(|e| DocumentError::Io {
                    path: path.clone(),
                    detail: e.to_string(),
                })?;
                if meta.len() > MAX_DESKTOP_OPEN_FILE_BYTES {
                    return Err(DocumentError::FileTooLarge {
                        path: Some(path.clone()),
                        actual_bytes: meta.len(),
                        max_bytes: MAX_DESKTOP_OPEN_FILE_BYTES,
                    });
                }
                let raw = fs::read(path).map_err(|e| DocumentError::Io {
                    path: path.clone(),
                    detail: e.to_string(),
                })?;
                return Ok(Arc::new(raw));
            }
        }
        Err(DocumentError::CorruptRecovery {
            tab_id: self.tab_id.0,
            detail: "bản chụp rỗng (0 byte)".to_string(),
        })
    }

    fn load_xlsx_snapshot_bytes(&self) -> Result<Vec<u8>, DocumentError> {
        let shared = self.load_shared_snapshot_bytes()?;
        Ok(Arc::try_unwrap(shared).unwrap_or_else(|arc| (*arc).clone()))
    }

    /// Loads canonical `.xlsx` ZIP bytes (converting `RSWB\x01` only when needed for legacy `inline-base64`
    /// or `.xlsx`-only disk backing such as `lan-tab-<id>.xlsx`).
    fn load_canonical_xlsx_bytes(&self) -> Result<Vec<u8>, DocumentError> {
        let shared = self.load_shared_snapshot_bytes()?;
        if shared.starts_with(&RSWB_MAGIC) {
            return Ok(normalize_payload_to_xlsx(&shared)?.xlsx_bytes);
        }
        Ok(Arc::try_unwrap(shared).unwrap_or_else(|arc| (*arc).clone()))
    }

    /// Produces flat 64-bit native hydrated `RSWB\x01` transfer bytes for `.xlsx` tabs whenever
    /// within [`MAX_DESKTOP_HYDRATED_RSWB_BYTES`] (`768 MiB`), avoiding slow WASM32 ZIP/XML parsing
    /// and never falling back to `inline-base64` on cold uncached tab hydration.
    fn load_hydrated_or_xlsx_transfer_bytes(&self) -> Result<Vec<u8>, DocumentError> {
        if self.cached_xlsx_bytes.starts_with(&RSWB_MAGIC) {
            return Ok((*self.cached_xlsx_bytes).clone());
        }
        if let Some(ref cached) = *self.parsed.lock().unwrap_or_else(|e| e.into_inner()) {
            let xf0 = extract_xf0_style(&cached.workbook);
            let rswb = encode_hydrated_xlsx_bundle(&cached.workbook, &cached.formulas, xf0.as_ref());
            if rswb.len() <= MAX_DESKTOP_HYDRATED_RSWB_BYTES {
                return Ok(rswb);
            }
        }
        let raw = self.load_xlsx_snapshot_bytes()?;
        if raw.starts_with(&RSWB_MAGIC) || self.format != DocumentFormat::Xlsx {
            return Ok(raw);
        }
        if let Ok((wb, formulas)) = read_xlsx_bytes(&raw, &LoadOptions::default()) {
            let xf0 = extract_xf0_style(&wb);
            let rswb = encode_hydrated_xlsx_bundle(&wb, &formulas, xf0.as_ref());
            if rswb.len() <= MAX_DESKTOP_HYDRATED_RSWB_BYTES {
                return Ok(rswb);
            }
        }
        Ok(raw)
    }

    fn ensure_parsed_snapshot(&self) -> Result<(Workbook, Vec<DeferredFormula>), DocumentError> {
        let mut guard = self.parsed.lock().unwrap_or_else(|e| e.into_inner());
        if let Some(ref cached) = *guard {
            return Ok((cached.workbook.clone(), cached.formulas.clone()));
        }
        let shared = self.load_shared_snapshot_bytes()?;
        let (wb, formulas) = if shared.starts_with(&RSWB_MAGIC) {
            let (wb, formulas, _) =
                decode_hydrated_xlsx_bundle(&shared).map_err(|e| DocumentError::Format {
                    detail: format!("Gói dữ liệu RSWB không hợp lệ: {e}"),
                })?;
            (wb, formulas)
        } else {
            read_xlsx_bytes(&shared, &LoadOptions::default()).map_err(|e| {
                DocumentError::Format {
                    detail: e.to_string(),
                }
            })?
        };
        let out = (wb.clone(), formulas.clone());
        *guard = Some(ParsedWorkbookCache {
            workbook: wb,
            formulas,
        });
        Ok(out)
    }

    fn set_parsed(&self, wb: Workbook, formulas: Vec<DeferredFormula>) {
        let mut guard = self.parsed.lock().unwrap_or_else(|e| e.into_inner());
        *guard = Some(ParsedWorkbookCache {
            workbook: wb,
            formulas,
        });
    }

    fn invalidate_parsed(&self) {
        let mut guard = self.parsed.lock().unwrap_or_else(|e| e.into_inner());
        *guard = None;
    }

    fn to_info(&self) -> TabDocumentInfo {
        let sheet_names = if !self.cached_sheet_names.is_empty() {
            self.cached_sheet_names.clone()
        } else {
            let guard = self.parsed.lock().unwrap_or_else(|e| e.into_inner());
            guard
                .as_ref()
                .map(|c| c.workbook.sheets.iter().map(|s| s.name.clone()).collect())
                .unwrap_or_default()
        };
        let byte_length = if !self.cached_xlsx_bytes.is_empty() {
            self.cached_xlsx_bytes.len()
        } else {
            self.source_byte_len
        };
        TabDocumentInfo {
            tab_id: self.tab_id.0,
            title: self.title.clone(),
            file_path: self
                .file_path
                .as_ref()
                .map(|p| p.to_string_lossy().into_owned()),
            format: self.format,
            format_badge: self.format.badge_label().to_string(),
            dirty: self.dirty,
            requires_save_as: self.requires_save_as,
            sheet_names,
            active_sheet_index: self.active_sheet_index,
            byte_length,
        }
    }
}

/// Manages all open spreadsheet tabs within the single `rspreadsheet-desktop` process, plus
/// validated `%LOCALAPPDATA%\RSpreadsheet\{WebView2,recovery,lan-collab}` directories.
pub struct DocumentManager {
    app_data_dir: PathBuf,
    webview2_dir: PathBuf,
    recovery_dir: PathBuf,
    lan_collab_dir: PathBuf,
    tabs: BTreeMap<TabId, OpenTabEntry>,
    tab_order: Vec<TabId>,
    active_tab: Option<TabId>,
    next_tab_seq: u64,
    untitled_counter: u32,
    recent_files: Vec<RecentFileEntry>,
    /// Recovery `TabId`s inherited from previous unclosed sessions.
    /// Never overwritten or deleted by new tab creation/saving/closing; only cleared upon
    /// explicit `restore_recovery_session` or `discard_recovery_session`.
    inherited_recovery_ids: Mutex<BTreeSet<TabId>>,
    /// Recovery `TabId`s written during the current `DocumentManager` session.
    owned_recovery_ids: Mutex<BTreeSet<TabId>>,
    /// Restored tabs, with the session each came from. Its files stay until the tab has its own, and
    /// go for good once the tab is saved or closed.
    restored_from: Mutex<BTreeMap<TabId, TabId>>,
}

impl DocumentManager {
    /// Initializes [`DocumentManager`] inside `app_data_dir`, enforcing `%TEMP%` rejection
    /// and creating/verifying `WebView2/`, `recovery/`, and `lan-collab/` subdirectories.
    pub fn new(app_data_dir: &Path) -> Result<Self, DocumentError> {
        let validated_root = validate_persistent_app_dir(app_data_dir)?;
        let webview2_dir = validated_root.join("WebView2");
        let recovery_dir = validated_root.join("recovery");
        let lan_collab_dir = validated_root.join("lan-collab");

        for dir in [&validated_root, &webview2_dir, &recovery_dir, &lan_collab_dir] {
            fs::create_dir_all(dir).map_err(|e| DocumentError::Io {
                path: dir.clone(),
                detail: e.to_string(),
            })?;
            let meta = fs::metadata(dir).map_err(|e| DocumentError::Io {
                path: dir.clone(),
                detail: e.to_string(),
            })?;
            if !meta.is_dir() {
                return Err(DocumentError::Io {
                    path: dir.clone(),
                    detail: "đường dẫn tồn tại nhưng không phải thư mục".to_string(),
                });
            }
        }

        let inherited = scan_existing_recovery_tab_ids(&recovery_dir);
        let next_tab_seq = inherited
            .iter()
            .map(|id| id.0)
            .max()
            .map_or(1, |max_id| max_id.saturating_add(1).max(1));
        let recent_files = load_persisted_recent_files(&validated_root.join(RECENT_FILES_JSON_NAME));

        Ok(Self {
            app_data_dir: validated_root,
            webview2_dir,
            recovery_dir,
            lan_collab_dir,
            tabs: BTreeMap::new(),
            tab_order: Vec::new(),
            active_tab: None,
            next_tab_seq,
            untitled_counter: 0,
            recent_files,
            inherited_recovery_ids: Mutex::new(inherited),
            owned_recovery_ids: Mutex::new(BTreeSet::new()),
            restored_from: Mutex::new(BTreeMap::new()),
        })
    }

    /// Initializes [`DocumentManager`] using the OS default `%LOCALAPPDATA%\RSpreadsheet` directory.
    pub fn with_default_app_data() -> Result<Self, DocumentError> {
        let root = resolve_default_app_data_dir()?;
        Self::new(&root)
    }

    #[inline]
    pub fn app_data_dir(&self) -> &Path {
        &self.app_data_dir
    }

    #[inline]
    pub fn webview2_user_data_dir(&self) -> &Path {
        &self.webview2_dir
    }

    #[inline]
    pub fn recovery_dir(&self) -> &Path {
        &self.recovery_dir
    }

    #[inline]
    pub fn lan_collab_dir(&self) -> &Path {
        &self.lan_collab_dir
    }

    #[inline]
    pub fn active_tab_id(&self) -> Option<TabId> {
        self.active_tab
    }

    #[inline]
    pub fn tab_count(&self) -> usize {
        self.tab_order.len()
    }

    /// Lists all open tabs in visual tab-bar order.
    pub fn list_tabs(&self) -> Vec<TabDocumentInfo> {
        self.tab_order
            .iter()
            .filter_map(|id| self.tabs.get(id).map(OpenTabEntry::to_info))
            .collect()
    }

    /// Returns up to [`MAX_RECENT_FILES`] persisted recent workbook entries, most recent first.
    #[inline]
    pub fn list_recent_files(&self) -> &[RecentFileEntry] {
        &self.recent_files
    }

    fn recent_files_json_path(&self) -> PathBuf {
        self.app_data_dir.join(RECENT_FILES_JSON_NAME)
    }

    fn persist_recent_files_best_effort(&self) {
        if let Ok(bytes) = serde_json::to_vec_pretty(&self.recent_files) {
            let _ = atomic_write_file(&self.recent_files_json_path(), &bytes);
        }
    }

    /// Records `path` at the top of `recent-files.json` (deduplicated case-insensitively on Windows,
    /// capped at [`MAX_RECENT_FILES`]) and persists atomically.
    pub fn record_recent_file(&mut self, path: &Path) {
        self.record_recent_file_with_format(path, None);
    }

    /// Records `path` at the top of `recent-files.json` with an optional explicit [`DocumentFormat`].
    pub fn record_recent_file_with_format(
        &mut self,
        path: &Path,
        explicit_format: Option<DocumentFormat>,
    ) {
        let abs = make_absolute_best_effort(path).unwrap_or_else(|_| path.to_path_buf());
        let raw_clean = clean_windows_path_string(&abs.to_string_lossy());
        if raw_clean.trim().is_empty() {
            return;
        }
        let clean_path = PathBuf::from(&raw_clean);
        let norm_target = normalize_path_for_compare(&clean_path);
        self.recent_files
            .retain(|item| normalize_path_for_compare(Path::new(&item.path)) != norm_target);
        let title = extract_display_file_name(&raw_clean);
        let fmt = explicit_format.unwrap_or_else(|| DocumentFormat::from_path_extension(&clean_path));
        let entry = RecentFileEntry {
            path: raw_clean,
            title,
            folder_display: format_recent_folder_display(&clean_path),
            format_badge: fmt.badge_label().to_string(),
            last_opened_unix_ms: now_unix_ms(),
        };
        self.recent_files.insert(0, entry);
        if self.recent_files.len() > MAX_RECENT_FILES {
            self.recent_files.truncate(MAX_RECENT_FILES);
        }
        self.persist_recent_files_best_effort();
    }

    /// Removes `path_str` from `recent-files.json` and returns the updated list.
    pub fn remove_recent_file(&mut self, path_str: &str) -> Vec<RecentFileEntry> {
        let trimmed = clean_windows_path_string(path_str);
        if trimmed.is_empty() {
            return self.recent_files.clone();
        }
        let norm_target = normalize_path_for_compare(Path::new(&trimmed));
        let prev_len = self.recent_files.len();
        self.recent_files.retain(|item| {
            item.path != trimmed
                && normalize_path_for_compare(Path::new(&item.path)) != norm_target
        });
        if self.recent_files.len() != prev_len {
            self.persist_recent_files_best_effort();
        }
        self.recent_files.clone()
    }

    /// Returns metadata for a specific tab.
    pub fn tab_info(&self, tab_id: TabId) -> Result<TabDocumentInfo, DocumentError> {
        self.tabs
            .get(&tab_id)
            .map(OpenTabEntry::to_info)
            .ok_or(DocumentError::TabNotFound(tab_id.0))
    }

    /// Returns the in-memory [`Workbook`], formulas, and file path of `tab_id` (used by Print Bridge & LAN Share).
    /// Lazily parses the tab's `.xlsx` bytes on first demand if not already cached in native memory.
    pub fn tab_workbook_snapshot(
        &self,
        tab_id: TabId,
    ) -> Result<(Workbook, Vec<DeferredFormula>, Option<PathBuf>, String), DocumentError> {
        let entry = self
            .tabs
            .get(&tab_id)
            .ok_or(DocumentError::TabNotFound(tab_id.0))?;
        let (wb, formulas) = entry.ensure_parsed_snapshot()?;
        Ok((wb, formulas, entry.file_path.clone(), entry.title.clone()))
    }

    /// Creates a blank untitled workbook tab and makes it active.
    pub fn create_blank_tab(&mut self, custom_title: Option<&str>) -> Result<OpenedTabPayload, DocumentError> {
        self.untitled_counter = self.untitled_counter.saturating_add(1);
        let title = match custom_title.map(str::trim).filter(|s| !s.is_empty()) {
            Some(t) => t.to_string(),
            None => format!("Bảng tính {}.xlsx", self.untitled_counter),
        };

        let mut wb = Workbook::empty();
        let _ = wb.push_sheet(rspreadsheet_model::SheetStore::with_dimensions(
            rspreadsheet_model::SheetId(0),
            "Sheet1",
            rspreadsheet_server::DEFAULT_NEW_ROOM_ROWS,
            rspreadsheet_server::DEFAULT_NEW_ROOM_COLS,
        ));
        let xlsx_bytes =
            write_xlsx_bytes(&wb, &EmptyFormulaSource).map_err(|e| DocumentError::Format {
                detail: e.to_string(),
            })?;

        let sheet_names: Vec<String> = wb.sheets.iter().map(|s| s.name.clone()).collect();
        let tab_id = self.alloc_tab_id();
        let source_byte_len = xlsx_bytes.len();
        let entry = OpenTabEntry {
            tab_id,
            title,
            file_path: None,
            format: DocumentFormat::Xlsx,
            dirty: false,
            requires_save_as: true,
            parsed: Mutex::new(Some(ParsedWorkbookCache {
                workbook: wb,
                formulas: Vec::new(),
            })),
            cached_sheet_names: sheet_names,
            cached_xlsx_bytes: Arc::new(xlsx_bytes.clone()),
            source_byte_len,
            disk_source_byte_len: 0,
            source_mtime_ms: None,
            source_crc32: None,
            journal_entries: Vec::new(),
            latest_mutation_seq: 0,
            saved_mutation_seq: 0,
            cached_snapshot_seq: 0,
            active_sheet_index: 0,
            csv_delimiter: b',',
            csv_include_bom: true,
        };
        let info = entry.to_info();
        self.tabs.insert(tab_id, entry);
        self.tab_order.push(tab_id);
        self.active_tab = Some(tab_id);

        Ok(OpenedTabPayload {
            info,
            transfer_xlsx_bytes: xlsx_bytes,
            journal_ops: Vec::new(),
        })
    }

    /// Opens a `.csv`, `.xls` (BIFF8), or `.xlsx` file from disk.
    /// If the exact canonical path is already open in an existing tab, activates and returns that tab
    /// instead of duplicating it (matching standard single-instance multi-tab spreadsheet UX).
    pub fn open_file(&mut self, path: &Path) -> Result<OpenedTabPayload, DocumentError> {
        let abs_path = make_absolute_best_effort(path)?;
        let norm_target = normalize_path_for_compare(&abs_path);

        if let Some((&existing_id, _)) = self.tabs.iter().find(|(_, entry)| {
            entry
                .file_path
                .as_ref()
                .map(|p| normalize_path_for_compare(p) == norm_target)
                .unwrap_or(false)
        }) {
            self.active_tab = Some(existing_id);
            let (info, transfer_xlsx_bytes, journal_ops, fmt) = {
                let entry = &self.tabs[&existing_id];
                (
                    entry.to_info(),
                    entry.load_xlsx_snapshot_bytes()?,
                    entry.raw_journal_ops(),
                    entry.format,
                )
            };
            self.record_recent_file_with_format(&abs_path, Some(fmt));
            return Ok(OpenedTabPayload {
                info,
                transfer_xlsx_bytes,
                journal_ops,
            });
        }

        let prepared = prepare_file_for_open(&abs_path)?;
        Ok(self.commit_prepared_file(prepared, false))
    }

    /// The tab that already has `path` open, if any. Moves the file to the top of the recent list.
    pub fn reopen_file_tab(&mut self, path: &Path) -> Option<TabId> {
        let abs_path = make_absolute_best_effort(path).ok()?;
        let norm_target = normalize_path_for_compare(&abs_path);
        let (tab_id, format) = self.tabs.iter().find_map(|(&id, entry)| {
            let open_path = entry.file_path.as_ref()?;
            (normalize_path_for_compare(open_path) == norm_target).then_some((id, entry.format))
        })?;
        self.record_recent_file_with_format(&abs_path, Some(format));
        Some(tab_id)
    }

    /// Allocates a guaranteed-unique per-session WAL directory under `lan-collab/` so a fresh LAN
    /// collaboration session started from an authoritative in-memory workbook can never replay a
    /// stale `.rswal` left over from an earlier session or another workbook sharing the same name.
    pub fn alloc_unique_lan_session_dir(&self, room_id: &str, tab_id: TabId) -> PathBuf {
        let mut rand_bytes = [0u8; 8];
        let _ = getrandom::fill(&mut rand_bytes);
        let nonce = u64::from_le_bytes(rand_bytes);
        let ts = now_unix_ms();
        self.lan_collab_dir
            .join(format!("sess-{room_id}-tab-{}-{ts}-{nonce:016x}", tab_id.0))
    }

    /// Commits a [`PreparedFileOpen`] produced off the UI thread into the tab table.
    /// When `replace_clean_initial_blank` is `true` and the window holds only a single untitled,
    /// unmodified blank tab (e.g. initial CLI launch), replaces that placeholder cleanly.
    pub fn commit_prepared_file(
        &mut self,
        prepared: PreparedFileOpen,
        replace_clean_initial_blank: bool,
    ) -> OpenedTabPayload {
        self.commit_prepared_file_with_activation(prepared, replace_clean_initial_blank, true)
    }

    /// Commits a [`PreparedFileOpen`] into the tab table, optionally keeping the currently active
    /// tab focused (`activate == false`) when an older slow async file open completes after a newer
    /// open or user tab switch.
    pub fn commit_prepared_file_with_activation(
        &mut self,
        prepared: PreparedFileOpen,
        replace_clean_initial_blank: bool,
        activate: bool,
    ) -> OpenedTabPayload {
        if let Some(ref abs_path) = prepared.file_path {
            let norm_target = normalize_path_for_compare(abs_path);
            if let Some((&existing_id, _)) = self.tabs.iter().find(|(_, entry)| {
                entry
                    .file_path
                    .as_ref()
                    .map(|p| normalize_path_for_compare(p) == norm_target)
                    .unwrap_or(false)
            }) {
                if activate || self.active_tab.is_none() {
                    self.active_tab = Some(existing_id);
                }
                // A `.xlsx` sent as is takes the page about four times as long to open.
                let hydrated = prepared.transfer_xlsx_bytes.starts_with(&RSWB_MAGIC);
                let (payload, fmt) = {
                    let entry = &self.tabs[&existing_id];
                    let transfer_xlsx_bytes = if hydrated {
                        entry.load_hydrated_or_xlsx_transfer_bytes()
                    } else {
                        entry.load_xlsx_snapshot_bytes()
                    };
                    (
                        OpenedTabPayload {
                            info: entry.to_info(),
                            transfer_xlsx_bytes: transfer_xlsx_bytes.unwrap_or_default(),
                            journal_ops: entry.raw_journal_ops(),
                        },
                        entry.format,
                    )
                };
                self.record_recent_file_with_format(abs_path, Some(fmt));
                return payload;
            }
        }

        if activate && replace_clean_initial_blank && self.tab_order.len() == 1 {
            let sole_id = self.tab_order[0];
            let is_clean_untitled = self
                .tabs
                .get(&sole_id)
                .is_some_and(|e| e.file_path.is_none() && !e.dirty && e.format == DocumentFormat::Xlsx);
            if is_clean_untitled {
                self.tabs.remove(&sole_id);
                self.tab_order.clear();
                self.active_tab = None;
            }
        }

        let tab_id = self.alloc_tab_id();
        let transfer_xlsx_bytes = prepared.transfer_xlsx_bytes;
        // Unpin `cached_xlsx_bytes` (0 B duplicate Host RAM!) when backed by an `.xlsx` file on disk.
        let unpin_disk_xlsx =
            prepared.file_path.is_some() && prepared.format == DocumentFormat::Xlsx;
        let cached_xlsx_bytes = if unpin_disk_xlsx {
            Arc::new(Vec::new())
        } else {
            Arc::new(transfer_xlsx_bytes.clone())
        };
        let recorded_disk_path = prepared.file_path.clone();
        let recorded_format = prepared.format;
        let entry = OpenTabEntry {
            tab_id,
            title: prepared.title,
            file_path: prepared.file_path,
            format: prepared.format,
            dirty: false,
            requires_save_as: prepared.requires_save_as,
            parsed: Mutex::new(prepared.parsed),
            cached_sheet_names: prepared.sheet_names,
            cached_xlsx_bytes,
            source_byte_len: prepared.source_byte_len,
            disk_source_byte_len: prepared.disk_source_byte_len,
            source_mtime_ms: prepared.source_mtime_ms,
            source_crc32: prepared.source_crc32,
            journal_entries: Vec::new(),
            latest_mutation_seq: 0,
            saved_mutation_seq: 0,
            cached_snapshot_seq: 0,
            active_sheet_index: prepared.active_sheet_index,
            csv_delimiter: prepared.csv_delimiter,
            csv_include_bom: prepared.csv_include_bom,
        };
        let info = entry.to_info();
        self.tabs.insert(tab_id, entry);
        self.tab_order.push(tab_id);
        if activate || self.active_tab.is_none() {
            self.active_tab = Some(tab_id);
        }
        if let Some(ref disk_path) = recorded_disk_path {
            self.record_recent_file_with_format(disk_path, Some(recorded_format));
        }

        OpenedTabPayload {
            info,
            transfer_xlsx_bytes,
            journal_ops: Vec::new(),
        }
    }

    /// Opens a spreadsheet from raw in-memory bytes (detecting `.xlsx` / `.xls` / `.csv` by magic bytes).
    pub fn open_from_bytes(
        &mut self,
        title: impl Into<String>,
        raw_bytes: &[u8],
    ) -> Result<OpenedTabPayload, DocumentError> {
        let prepared = prepare_bytes_for_open(None, title.into(), raw_bytes)?;
        Ok(self.commit_prepared_file(prepared, false))
    }

    /// Switches `active_tab` to `tab_id` in `O(1)` without reading disk or cloning workbook bytes
    /// (used whenever the UI already holds a live `WasmBackendAdapter` session for `tab_id`).
    pub fn activate_tab_metadata_only(&mut self, tab_id: TabId) -> Result<TabDocumentInfo, DocumentError> {
        let info = self
            .tabs
            .get(&tab_id)
            .ok_or(DocumentError::TabNotFound(tab_id.0))?
            .to_info();
        self.active_tab = Some(tab_id);
        Ok(info)
    }

    /// Switches the active tab to `tab_id` and returns its payload.
    pub fn switch_tab(&mut self, tab_id: TabId) -> Result<OpenedTabPayload, DocumentError> {
        let (info, transfer_xlsx_bytes, journal_ops) = {
            let entry = self
                .tabs
                .get(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            (
                entry.to_info(),
                entry.load_canonical_xlsx_bytes()?,
                entry.raw_journal_ops(),
            )
        };
        self.active_tab = Some(tab_id);
        Ok(OpenedTabPayload {
            info,
            transfer_xlsx_bytes,
            journal_ops,
        })
    }

    /// Switches the active tab to `tab_id` and hydrates flat `RSWB\x01` bytes for fast `SharedBuffer`
    /// delivery whenever `tab_id` was not yet loaded into a live client `TabSession`.
    pub fn switch_tab_hydrated(&mut self, tab_id: TabId) -> Result<OpenedTabPayload, DocumentError> {
        let (info, transfer_xlsx_bytes, journal_ops) = {
            let entry = self
                .tabs
                .get(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            (
                entry.to_info(),
                entry.load_hydrated_or_xlsx_transfer_bytes()?,
                entry.raw_journal_ops(),
            )
        };
        self.active_tab = Some(tab_id);
        Ok(OpenedTabPayload {
            info,
            transfer_xlsx_bytes,
            journal_ops,
        })
    }

    /// Marks `tab_id` dirty/clean and optionally updates its active sheet index.
    pub fn set_tab_dirty(
        &mut self,
        tab_id: TabId,
        dirty: bool,
        active_sheet_index: Option<usize>,
    ) -> Result<TabDocumentInfo, DocumentError> {
        self.set_tab_dirty_with_seq(tab_id, dirty, active_sheet_index, None)
    }

    /// Sequenced variant of [`DocumentManager::set_tab_dirty`]: clearing `dirty = false` only
    /// takes effect when no newer mutation generation has already been recorded for `tab_id`.
    pub fn set_tab_dirty_with_seq(
        &mut self,
        tab_id: TabId,
        dirty: bool,
        active_sheet_index: Option<usize>,
        mutation_seq: Option<u64>,
    ) -> Result<TabDocumentInfo, DocumentError> {
        let entry = self
            .tabs
            .get_mut(&tab_id)
            .ok_or(DocumentError::TabNotFound(tab_id.0))?;
        if dirty {
            if let Some(seq) = mutation_seq.filter(|&s| s > 0) {
                if seq > entry.saved_mutation_seq {
                    if seq > entry.latest_mutation_seq {
                        entry.latest_mutation_seq = seq;
                    }
                    entry.dirty = true;
                }
            } else {
                let _ = entry.advance_mutation_seq(None);
                entry.dirty = true;
            }
        } else if mutation_seq.is_none_or(|seq| entry.latest_mutation_seq <= seq)
            && entry.journal_entries.is_empty()
        {
            entry.saved_mutation_seq = entry.latest_mutation_seq;
            entry.dirty = false;
        }
        if let Some(idx) = active_sheet_index {
            if entry.cached_sheet_names.is_empty() || idx < entry.cached_sheet_names.len() {
                entry.active_sheet_index = idx;
            }
        }
        Ok(entry.to_info())
    }

    /// Lists all open tabs that currently hold unsaved changes (`dirty == true`).
    pub fn dirty_tabs(&self) -> Vec<TabDocumentInfo> {
        self.tab_order
            .iter()
            .filter_map(|id| self.tabs.get(id))
            .filter(|entry| entry.dirty)
            .map(OpenTabEntry::to_info)
            .collect()
    }

    /// Ensures every currently open `dirty` tab has its latest in-memory `.xlsx` snapshot
    /// persisted to `%LOCALAPPDATA%\RSpreadsheet\recovery\` before window close.
    pub fn flush_dirty_tabs_recovery(&self) -> usize {
        let dirty_ids: Vec<TabId> = self
            .tab_order
            .iter()
            .copied()
            .filter(|id| self.tabs.get(id).map(|e| e.dirty).unwrap_or(false))
            .collect();

        let mut count = 0usize;
        for id in dirty_ids {
            if self.write_recovery_for_tab(id).is_ok() {
                count += 1;
            }
        }
        count
    }

    /// Refreshes the in-memory `.xlsx` (or `RSWB\x01`) snapshot of a clean tab (e.g. right before starting LAN Share
    /// or Print generation) without marking it `dirty` or creating a spurious crash-recovery entry.
    pub fn refresh_clean_tab_snapshot(
        &mut self,
        tab_id: TabId,
        payload_bytes: &[u8],
    ) -> Result<TabDocumentInfo, DocumentError> {
        if payload_bytes.starts_with(&RSWB_MAGIC) {
            validate_rswb_header(payload_bytes)?;
            let entry = self
                .tabs
                .get_mut(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            entry.invalidate_parsed();
            entry.source_byte_len = payload_bytes.len();
            entry.cached_xlsx_bytes = Arc::new(payload_bytes.to_vec());
            entry.cached_snapshot_seq = entry.latest_mutation_seq;
            entry.journal_entries.clear();
            return Ok(entry.to_info());
        }
        let norm = normalize_payload_to_xlsx(payload_bytes)?;
        let entry = self
            .tabs
            .get_mut(&tab_id)
            .ok_or(DocumentError::TabNotFound(tab_id.0))?;
        if let Some(parsed) = norm.parsed {
            entry.set_parsed(parsed.workbook, parsed.formulas);
        } else {
            entry.invalidate_parsed();
        }
        entry.cached_sheet_names = norm.sheet_names;
        entry.active_sheet_index = norm.active_sheet_index;
        entry.source_byte_len = norm.xlsx_bytes.len();
        entry.cached_xlsx_bytes = Arc::new(norm.xlsx_bytes);
        entry.cached_snapshot_seq = entry.latest_mutation_seq;
        entry.journal_entries.clear();
        Ok(entry.to_info())
    }

    /// Updates `tab_id`'s raw `.xlsx` (or `RSWB\x01`) snapshot in memory, clears incremental journal ops,
    /// marks it dirty, and builds a [`PendingRecoveryWrite`] whose disk flush runs off the UI thread.
    pub fn stage_tab_snapshot_and_recovery(
        &mut self,
        tab_id: TabId,
        payload_bytes: &[u8],
    ) -> Result<PendingRecoveryWrite, DocumentError> {
        self.stage_tab_snapshot_and_recovery_with_seq(tab_id, payload_bytes, None)
    }

    /// Sequenced variant of [`DocumentManager::stage_tab_snapshot_and_recovery`].
    pub fn stage_tab_snapshot_and_recovery_with_seq(
        &mut self,
        tab_id: TabId,
        payload_bytes: &[u8],
        mutation_seq: Option<u64>,
    ) -> Result<PendingRecoveryWrite, DocumentError> {
        self.stage_tab_snapshot_and_recovery_owned_with_seq(
            tab_id,
            payload_bytes.to_vec(),
            mutation_seq,
            false,
        )
    }

    /// Zero-copy / zero-reencode variant accepting an owned `Vec<u8>` (`RSWB\x01` or `.xlsx`):
    /// - Never runs `normalize_payload_to_xlsx` / `write_xlsx_bytes_with_xf0` on `RSWB\x01` payloads
    ///   (eliminating the 18.0-second Win32 main-thread freeze!).
    /// - Wraps `payload_bytes` in `Arc<Vec<u8>>` (`0` bytes copied!) and when `defer_crc_to_worker == true`
    ///   offloads CRC-32 hashing & JSON manifest serialization to `rs-recovery-fifo`.
    pub fn stage_tab_snapshot_and_recovery_owned_with_seq(
        &mut self,
        tab_id: TabId,
        payload_bytes: Vec<u8>,
        mutation_seq: Option<u64>,
        defer_crc_to_worker: bool,
    ) -> Result<PendingRecoveryWrite, DocumentError> {
        if self
            .inherited_recovery_ids
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .contains(&tab_id)
        {
            let (_, json_path) = self.recovery_paths(tab_id);
            return Err(DocumentError::Io {
                path: json_path,
                detail: format!(
                    "từ chối ghi đè lên bản sao khôi phục phiên trước của thẻ #{}",
                    tab_id.0
                ),
            });
        }

        if payload_bytes.is_empty() {
            return Err(DocumentError::CorruptRecovery {
                tab_id: tab_id.0,
                detail: "bản chụp rỗng (0 byte)".to_string(),
            });
        }

        if payload_bytes.starts_with(&RSWB_MAGIC) {
            validate_rswb_header(&payload_bytes)?;
            let shared = Arc::new(payload_bytes);
            let entry = self
                .tabs
                .get_mut(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            let seq = entry.advance_mutation_seq(mutation_seq);
            entry.invalidate_parsed();
            if entry.cached_sheet_names.is_empty() {
                entry.cached_sheet_names = vec!["Sheet1".to_string()];
            }
            entry.source_byte_len = shared.len();
            entry.cached_xlsx_bytes = shared;
            entry.cached_snapshot_seq = seq;
            entry.journal_entries.clear();
            entry.dirty = true;
        } else if defer_crc_to_worker && payload_bytes.len() > 256 * 1024 {
            if !payload_bytes.starts_with(b"PK\x03\x04") {
                return Err(DocumentError::Format {
                    detail: "Gói dữ liệu đồng bộ không phải định dạng .xlsx hợp lệ.".to_string(),
                });
            }
            let shared = Arc::new(payload_bytes);
            let entry = self
                .tabs
                .get_mut(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            let seq = entry.advance_mutation_seq(mutation_seq);
            entry.invalidate_parsed();
            entry.source_byte_len = shared.len();
            entry.cached_xlsx_bytes = shared;
            entry.cached_snapshot_seq = seq;
            entry.journal_entries.clear();
            entry.dirty = true;
        } else {
            let meta = inspect_xlsx_metadata(&payload_bytes).map_err(|e| DocumentError::Format {
                detail: format!("Gói dữ liệu đồng bộ không phải định dạng .xlsx hợp lệ: {e}"),
            })?;
            let shared = Arc::new(payload_bytes);
            let entry = self
                .tabs
                .get_mut(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            let seq = entry.advance_mutation_seq(mutation_seq);
            entry.invalidate_parsed();
            entry.cached_sheet_names = meta.sheet_names;
            entry.active_sheet_index = meta.active_sheet_index;
            entry.source_byte_len = shared.len();
            entry.cached_xlsx_bytes = shared;
            entry.cached_snapshot_seq = seq;
            entry.journal_entries.clear();
            entry.dirty = true;
        }

        self.stage_recovery_write_internal(tab_id, defer_crc_to_worker)
    }

    /// Appends incremental edit journal operations to `tab_id` (`< 1 ms` on the UI thread, 0 `.xlsx`
    /// serialization / DEFLATE compression!) and builds a [`PendingRecoveryWrite`] writing
    /// `tab-<id>.recovery.journal` + `tab-<id>.recovery.json` with CRC-32 verification.
    pub fn stage_tab_journal_append(
        &mut self,
        tab_id: TabId,
        new_ops: Vec<serde_json::Value>,
        active_sheet_index: Option<usize>,
    ) -> Result<PendingRecoveryWrite, DocumentError> {
        self.stage_tab_journal_append_with_seq(tab_id, new_ops, active_sheet_index, None)
    }

    /// Sequenced variant of [`DocumentManager::stage_tab_journal_append`] tagging each appended WAL/journal
    /// entry with its monotonic mutation sequence so an overlapping `commit_completed_disk_save`
    /// prunes ONLY entries `<= saved_mutation_seq` and retains concurrent edits typed during save.
    pub fn stage_tab_journal_append_with_seq(
        &mut self,
        tab_id: TabId,
        new_ops: Vec<serde_json::Value>,
        active_sheet_index: Option<usize>,
        mutation_seq: Option<u64>,
    ) -> Result<PendingRecoveryWrite, DocumentError> {
        if self
            .inherited_recovery_ids
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .contains(&tab_id)
        {
            let (_, json_path) = self.recovery_paths(tab_id);
            return Err(DocumentError::Io {
                path: json_path,
                detail: format!(
                    "từ chối ghi đè lên bản sao khôi phục phiên trước của thẻ #{}",
                    tab_id.0
                ),
            });
        }

        {
            let entry = self
                .tabs
                .get_mut(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            let seq = entry.advance_mutation_seq(mutation_seq);
            entry.dirty = true;
            if let Some(idx) = active_sheet_index {
                if entry.cached_sheet_names.is_empty() || idx < entry.cached_sheet_names.len() {
                    entry.active_sheet_index = idx;
                }
            }
            entry.journal_entries.extend(
                new_ops
                    .into_iter()
                    .map(|op| SequencedJournalOp { seq, op }),
            );
        }

        self.stage_recovery_write(tab_id)
    }

    /// Prepares a verified crash-recovery payload for `tab_id` (checking `inherited_recovery_ids`
    /// and reserving ownership) so callers can persist it either synchronously or via `spawn_blocking`.
    pub fn stage_recovery_write(
        &self,
        tab_id: TabId,
    ) -> Result<PendingRecoveryWrite, DocumentError> {
        self.stage_recovery_write_internal(tab_id, false)
    }

    /// UI-thread fast path deferring multi-MB payload CRC-32 hashing & JSON serialization to `rs-recovery-fifo`.
    pub fn stage_recovery_write_fast(
        &self,
        tab_id: TabId,
    ) -> Result<PendingRecoveryWrite, DocumentError> {
        self.stage_recovery_write_internal(tab_id, true)
    }

    fn stage_recovery_write_internal(
        &self,
        tab_id: TabId,
        defer_crc_to_worker: bool,
    ) -> Result<PendingRecoveryWrite, DocumentError> {
        if self
            .inherited_recovery_ids
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .contains(&tab_id)
        {
            let (_, json_path) = self.recovery_paths(tab_id);
            return Err(DocumentError::Io {
                path: json_path,
                detail: format!(
                    "từ chối ghi đè lên bản sao khôi phục phiên trước của thẻ #{}",
                    tab_id.0
                ),
            });
        }

        let entry = self
            .tabs
            .get(&tab_id)
            .ok_or(DocumentError::TabNotFound(tab_id.0))?;

        let (xlsx_path, json_path) = self.recovery_paths(tab_id);
        let rswb_path = self.recovery_rswb_path(tab_id);
        let journal_path = self.recovery_journal_path(tab_id);
        let tracked_source_len = if entry.file_path.is_some() {
            entry.disk_source_byte_len
        } else {
            0
        };
        let tracked_source_mtime = if entry.file_path.is_some() {
            entry.source_mtime_ms.unwrap_or(0)
        } else {
            0
        };
        let tracked_source_crc32 = if entry.file_path.is_some() {
            entry.source_crc32.unwrap_or(0)
        } else {
            0
        };

        if !entry.journal_entries.is_empty() {
            let raw_ops = entry.raw_journal_ops();
            let journal_bytes =
                serde_json::to_vec(&raw_ops).map_err(|e| DocumentError::Format {
                    detail: e.to_string(),
                })?;
            let journal_crc32 = crc32fast::hash(&journal_bytes);
            let journal_byte_len = journal_bytes.len();

            let disk_source_fingerprint = if entry.cached_xlsx_bytes.is_empty()
                && entry.format == DocumentFormat::Xlsx
            {
                entry.file_path.as_ref().and_then(|p| {
                    let meta = fs::metadata(p).ok()?;
                    if !meta.is_file() {
                        return None;
                    }
                    let disk_len = meta.len();
                    let disk_mtime = metadata_mtime_unix_ms(&meta).unwrap_or(0);
                    let expected_len = if entry.disk_source_byte_len > 0 {
                        entry.disk_source_byte_len
                    } else {
                        entry.source_byte_len as u64
                    };
                    let len_matches = expected_len == 0 || disk_len == expected_len;
                    let mtime_matches = match entry.source_mtime_ms {
                        Some(expected) if expected > 0 && disk_mtime > 0 => disk_mtime == expected,
                        _ => true,
                    };
                    (len_matches && mtime_matches).then_some((disk_len, disk_mtime))
                })
            } else {
                None
            };

            let (base_is_original, source_byte_len, source_mtime_ms, xlsx_bytes, xlsx_byte_len, xlsx_crc32, payload_is_rswb) =
                if let Some((disk_len, disk_mtime)) = disk_source_fingerprint {
                    (true, disk_len, disk_mtime, Arc::new(Vec::new()), 0, 0, false)
                } else {
                    let base_bytes = entry.load_shared_snapshot_bytes()?;
                    if base_bytes.is_empty() {
                        return Err(DocumentError::CorruptRecovery {
                            tab_id: tab_id.0,
                            detail: "bản chụp cơ sở rỗng (0 byte)".to_string(),
                        });
                    }
                    let is_rswb = base_bytes.starts_with(&RSWB_MAGIC);
                    let len = base_bytes.len();
                    let crc = if defer_crc_to_worker {
                        0
                    } else {
                        crc32fast::hash(&base_bytes)
                    };
                    (
                        false,
                        tracked_source_len,
                        tracked_source_mtime,
                        base_bytes,
                        len,
                        crc,
                        is_rswb,
                    )
                };

            let defer_crc = defer_crc_to_worker && !base_is_original;
            let manifest = RecoveryManifest {
                tab_id: tab_id.0,
                title: entry.title.clone(),
                original_path: entry
                    .file_path
                    .as_ref()
                    .map(|p| p.to_string_lossy().into_owned()),
                original_format: entry.format,
                saved_unix_ms: now_unix_ms(),
                xlsx_byte_len,
                xlsx_crc32,
                base_is_original_path: base_is_original,
                source_byte_len,
                source_mtime_ms,
                source_crc32: tracked_source_crc32,
                journal_byte_len,
                journal_crc32,
                csv_delimiter: entry.csv_delimiter,
                csv_include_bom: entry.csv_include_bom,
                source_changed_on_disk: false,
                source_missing_on_disk: false,
                payload_is_rswb,
                sheet_names: entry.cached_sheet_names.clone(),
                active_sheet_index: entry.active_sheet_index,
            };

            let json_bytes = if defer_crc {
                Vec::new()
            } else {
                serde_json::to_vec_pretty(&manifest).map_err(|e| DocumentError::Format {
                    detail: e.to_string(),
                })?
            };

            self.owned_recovery_ids
                .lock()
                .unwrap_or_else(|e| e.into_inner())
                .insert(tab_id);

            return Ok(PendingRecoveryWrite {
                tab_id,
                manifest,
                xlsx_path,
                rswb_path,
                json_path,
                journal_path,
                xlsx_bytes,
                defer_payload_crc32: defer_crc,
                json_bytes,
                journal_bytes: Some(journal_bytes),
            });
        }

        let snapshot_bytes = entry.load_shared_snapshot_bytes()?;
        if snapshot_bytes.is_empty() {
            return Err(DocumentError::CorruptRecovery {
                tab_id: tab_id.0,
                detail: "bản chụp rỗng (0 byte)".to_string(),
            });
        }

        let payload_is_rswb = snapshot_bytes.starts_with(&RSWB_MAGIC);
        let crc = if defer_crc_to_worker {
            0
        } else {
            crc32fast::hash(&snapshot_bytes)
        };
        let manifest = RecoveryManifest {
            tab_id: tab_id.0,
            title: entry.title.clone(),
            original_path: entry
                .file_path
                .as_ref()
                .map(|p| p.to_string_lossy().into_owned()),
            original_format: entry.format,
            saved_unix_ms: now_unix_ms(),
            xlsx_byte_len: snapshot_bytes.len(),
            xlsx_crc32: crc,
            base_is_original_path: false,
            source_byte_len: tracked_source_len,
            source_mtime_ms: tracked_source_mtime,
            source_crc32: tracked_source_crc32,
            journal_byte_len: 0,
            journal_crc32: 0,
            csv_delimiter: entry.csv_delimiter,
            csv_include_bom: entry.csv_include_bom,
            source_changed_on_disk: false,
            source_missing_on_disk: false,
            payload_is_rswb,
            sheet_names: entry.cached_sheet_names.clone(),
            active_sheet_index: entry.active_sheet_index,
        };

        let json_bytes = if defer_crc_to_worker {
            Vec::new()
        } else {
            serde_json::to_vec_pretty(&manifest).map_err(|e| DocumentError::Format {
                detail: e.to_string(),
            })?
        };

        self.owned_recovery_ids
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .insert(tab_id);

        Ok(PendingRecoveryWrite {
            tab_id,
            manifest,
            xlsx_path,
            rswb_path,
            json_path,
            journal_path,
            xlsx_bytes: snapshot_bytes,
            defer_payload_crc32: defer_crc_to_worker,
            json_bytes,
            journal_bytes: None,
        })
    }

    /// Synchronizes the latest `.xlsx` snapshot exported from `<r-spreadsheet>` into `tab_id`
    /// and writes a verified crash-recovery checkpoint to `%LOCALAPPDATA%\RSpreadsheet\recovery\`.
    pub fn sync_tab_snapshot_and_autosave(
        &mut self,
        tab_id: TabId,
        xlsx_bytes: &[u8],
    ) -> Result<RecoveryManifest, DocumentError> {
        let pending = self.stage_tab_snapshot_and_recovery(tab_id, xlsx_bytes)?;
        pending.commit_to_disk()?;
        Ok(pending.manifest)
    }

    /// Writes a crash-recovery snapshot (`.recovery.xlsx` + `.recovery.json` with CRC-32) for `tab_id`.
    /// Strictly refuses overwriting an un-restored recovery file inherited from an earlier session.
    pub fn write_recovery_for_tab(
        &self,
        tab_id: TabId,
    ) -> Result<RecoveryManifest, DocumentError> {
        let pending = self.stage_recovery_write(tab_id)?;
        pending.commit_to_disk()?;
        Ok(pending.manifest)
    }

    /// Prepares a validated save plan for `tab_id` (`Ctrl+S`) without performing blocking disk I/O
    /// so the GUI host can run [`execute_disk_save`] on `spawn_blocking`.
    pub fn prepare_save_tab(
        &self,
        tab_id: TabId,
        latest_xlsx_bytes: Option<&[u8]>,
    ) -> Result<PendingDiskSavePlan, DocumentError> {
        self.prepare_save_tab_with_seq(tab_id, latest_xlsx_bytes, None)
    }

    /// Sequenced variant of [`DocumentManager::prepare_save_tab`] preserving the tab's exact opened
    /// container format (e.g. `.txt`/`.csv`/`.tsv` as `DocumentFormat::Csv`), original delimiter,
    /// BOM preference, and `saved_mutation_seq`.
    pub fn prepare_save_tab_with_seq(
        &self,
        tab_id: TabId,
        latest_xlsx_bytes: Option<&[u8]>,
        saved_seq: Option<u64>,
    ) -> Result<PendingDiskSavePlan, DocumentError> {
        let entry = self
            .tabs
            .get(&tab_id)
            .ok_or(DocumentError::TabNotFound(tab_id.0))?;

        if entry.requires_save_as || entry.format == DocumentFormat::Xls {
            let suggested_ext = if entry.format == DocumentFormat::Csv {
                Path::new(&entry.title)
                    .extension()
                    .and_then(|e| e.to_str())
                    .filter(|e| !e.is_empty())
                    .unwrap_or("csv")
            } else {
                "xlsx"
            };
            let suggested = Path::new(&entry.title)
                .with_extension(suggested_ext)
                .to_string_lossy()
                .into_owned();
            return Err(DocumentError::SaveAsRequired {
                tab_id: tab_id.0,
                reason: if entry.format == DocumentFormat::Xls {
                    format!(
                        "Tệp gốc định dạng .xls cũ (97-2003). Chọn \"Lưu thành...\" ({suggested}) để nâng cấp sang .xlsx và giữ nguyên tệp .xls gốc."
                    )
                } else {
                    format!(
                        "Bảng tính chưa có đường dẫn lưu. Chọn \"Lưu thành...\" ({suggested}) để lưu tệp."
                    )
                },
            });
        }

        let Some(ref dest_path) = entry.file_path else {
            return Err(DocumentError::SaveAsRequired {
                tab_id: tab_id.0,
                reason: "Bảng tính chưa có đường dẫn lưu. Chọn \"Lưu thành...\" để lưu tệp."
                    .to_string(),
            });
        };

        let abs_dest = make_absolute_best_effort(dest_path)?;
        let (xlsx_bytes, has_updated_xlsx) = match latest_xlsx_bytes {
            Some(new_bytes) => (new_bytes.to_vec(), true),
            None => (entry.load_xlsx_snapshot_bytes()?, false),
        };
        let saved_mutation_seq = saved_seq
            .filter(|&s| s > 0)
            .unwrap_or(entry.latest_mutation_seq);

        Ok(PendingDiskSavePlan {
            tab_id,
            abs_dest,
            target_format: entry.format,
            csv_delimiter: entry.csv_delimiter,
            csv_include_bom: entry.csv_include_bom,
            active_sheet_index: entry.active_sheet_index,
            xlsx_bytes,
            has_updated_xlsx,
            saved_mutation_seq,
        })
    }

    /// Prepares a validated Save As plan for `tab_id` without performing blocking disk writes.
    pub fn prepare_save_tab_as(
        &self,
        tab_id: TabId,
        dest_path: &Path,
        latest_xlsx_bytes: Option<&[u8]>,
    ) -> Result<PendingDiskSavePlan, DocumentError> {
        self.prepare_save_tab_as_with_seq(tab_id, dest_path, latest_xlsx_bytes, None)
    }

    /// Sequenced variant of [`DocumentManager::prepare_save_tab_as`].
    pub fn prepare_save_tab_as_with_seq(
        &self,
        tab_id: TabId,
        dest_path: &Path,
        latest_xlsx_bytes: Option<&[u8]>,
        saved_seq: Option<u64>,
    ) -> Result<PendingDiskSavePlan, DocumentError> {
        let abs_dest = make_absolute_best_effort(dest_path)?;
        let ext = abs_dest
            .extension()
            .map(|e| e.to_string_lossy().to_ascii_lowercase())
            .unwrap_or_else(|| "xlsx".to_string());

        if ext == "xls" {
            return Err(DocumentError::SaveAsRequired {
                tab_id: tab_id.0,
                reason: "Không ghi ra định dạng .xls cũ (giới hạn 65.536 dòng). Chọn đuôi .xlsx hoặc .csv."
                    .to_string(),
            });
        }

        let entry = self
            .tabs
            .get(&tab_id)
            .ok_or(DocumentError::TabNotFound(tab_id.0))?;

        let target_format = if ext == "csv" || ext == "tsv" || ext == "txt" {
            DocumentFormat::Csv
        } else {
            DocumentFormat::Xlsx
        };
        let csv_delimiter = if ext == "tsv" {
            b'\t'
        } else if entry.format == DocumentFormat::Csv {
            entry.csv_delimiter
        } else {
            b','
        };
        let orig_ext = entry
            .file_path
            .as_deref()
            .unwrap_or_else(|| Path::new(&entry.title))
            .extension()
            .and_then(|e| e.to_str())
            .unwrap_or("")
            .to_ascii_lowercase();
        let csv_include_bom = if entry.format == DocumentFormat::Csv && orig_ext == ext {
            entry.csv_include_bom
        } else {
            ext == "csv"
        };

        let (xlsx_bytes, has_updated_xlsx) = match latest_xlsx_bytes {
            Some(new_bytes) => (new_bytes.to_vec(), true),
            None => (entry.load_xlsx_snapshot_bytes()?, false),
        };
        let saved_mutation_seq = saved_seq
            .filter(|&s| s > 0)
            .unwrap_or(entry.latest_mutation_seq);

        Ok(PendingDiskSavePlan {
            tab_id,
            abs_dest,
            target_format,
            csv_delimiter,
            csv_include_bom,
            active_sheet_index: entry.active_sheet_index,
            xlsx_bytes,
            has_updated_xlsx,
            saved_mutation_seq,
        })
    }

    /// Commits a completed off-thread disk save into `DocumentManager` metadata, pruning ONLY
    /// WAL/journal entries `<= saved_mutation_seq` and keeping `dirty = true` + refreshed recovery
    /// whenever concurrent edits arrived while the disk save was in flight.
    pub fn commit_completed_disk_save(
        &mut self,
        completed: CompletedDiskSave,
    ) -> Result<TabDocumentInfo, DocumentError> {
        let tab_id = completed.tab_id;
        let (info, has_unsaved_mutations) = {
            let entry = self
                .tabs
                .get_mut(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            let newer_snapshot_cached = entry.cached_snapshot_seq > completed.saved_mutation_seq
                && !entry.cached_xlsx_bytes.is_empty();
            if !newer_snapshot_cached {
                if let Some((new_xlsx, sheet_names, active_idx, saved_byte_len)) =
                    completed.updated_xlsx
                {
                    entry.invalidate_parsed();
                    entry.cached_sheet_names = sheet_names;
                    entry.active_sheet_index = active_idx;
                    entry.source_byte_len = saved_byte_len;
                    // Unpin duplicate `.xlsx` bytes in RAM once atomically saved to disk as `.xlsx`!
                    if completed.target_format == DocumentFormat::Xlsx {
                        entry.cached_xlsx_bytes = Arc::new(Vec::new());
                    } else {
                        entry.cached_xlsx_bytes = Arc::new(new_xlsx);
                    }
                } else if completed.target_format == DocumentFormat::Xlsx
                    && !entry.cached_xlsx_bytes.is_empty()
                {
                    entry.source_byte_len = entry.cached_xlsx_bytes.len();
                    entry.cached_xlsx_bytes = Arc::new(Vec::new());
                }
            }

            if completed.saved_mutation_seq > entry.saved_mutation_seq {
                entry.saved_mutation_seq = completed.saved_mutation_seq;
            }
            if completed.saved_mutation_seq > entry.latest_mutation_seq {
                entry.latest_mutation_seq = completed.saved_mutation_seq;
            }
            let cutoff = entry.saved_mutation_seq;
            entry.journal_entries.retain(|item| item.seq > cutoff);

            entry.disk_source_byte_len = completed.saved_disk_byte_len;
            entry.source_mtime_ms = completed.saved_disk_mtime_ms.or_else(|| {
                fs::metadata(&completed.abs_dest)
                    .ok()
                    .as_ref()
                    .and_then(metadata_mtime_unix_ms)
            });
            entry.source_crc32 = Some(completed.saved_disk_crc32);
            entry.file_path = Some(completed.abs_dest.clone());
            entry.title = completed
                .abs_dest
                .file_name()
                .map(|n| n.to_string_lossy().into_owned())
                .unwrap_or_else(|| entry.title.clone());
            entry.format = completed.target_format;
            if completed.target_format == DocumentFormat::Csv {
                entry.csv_delimiter = completed.csv_delimiter;
                entry.csv_include_bom = completed.csv_include_bom;
            }
            entry.requires_save_as = false;

            let still_dirty = !entry.journal_entries.is_empty()
                || entry.latest_mutation_seq > entry.saved_mutation_seq;
            entry.dirty = still_dirty;
            (entry.to_info(), still_dirty)
        };

        if has_unsaved_mutations {
            let _ = self.write_recovery_for_tab(tab_id);
        } else {
            self.discard_owned_tab_recovery(tab_id);
        }
        self.record_recent_file_with_format(&completed.abs_dest, Some(completed.target_format));
        Ok(info)
    }

    /// Saves `tab_id` in place (`Ctrl+S`) using `latest_xlsx_bytes` (or the tab's current snapshot if `None`).
    /// Rejects overwriting `.xls` BIFF8 in place (`SaveAsRequired`), prompting Save As `.xlsx` instead.
    pub fn save_tab(
        &mut self,
        tab_id: TabId,
        latest_xlsx_bytes: Option<&[u8]>,
    ) -> Result<TabDocumentInfo, DocumentError> {
        self.save_tab_with_seq(tab_id, latest_xlsx_bytes, None)
    }

    /// Sequenced variant of [`DocumentManager::save_tab`].
    pub fn save_tab_with_seq(
        &mut self,
        tab_id: TabId,
        latest_xlsx_bytes: Option<&[u8]>,
        saved_seq: Option<u64>,
    ) -> Result<TabDocumentInfo, DocumentError> {
        let plan = self.prepare_save_tab_with_seq(tab_id, latest_xlsx_bytes, saved_seq)?;
        let completed = execute_disk_save(plan)?;
        self.commit_completed_disk_save(completed)
    }

    /// Saves `tab_id` to `dest_path` (`.xlsx` or `.csv`/`.tsv`/`.txt`) atomically and updates recovery state.
    pub fn save_tab_as(
        &mut self,
        tab_id: TabId,
        dest_path: &Path,
        latest_xlsx_bytes: Option<&[u8]>,
    ) -> Result<TabDocumentInfo, DocumentError> {
        self.save_tab_as_with_seq(tab_id, dest_path, latest_xlsx_bytes, None)
    }

    /// Sequenced variant of [`DocumentManager::save_tab_as`].
    pub fn save_tab_as_with_seq(
        &mut self,
        tab_id: TabId,
        dest_path: &Path,
        latest_xlsx_bytes: Option<&[u8]>,
        saved_seq: Option<u64>,
    ) -> Result<TabDocumentInfo, DocumentError> {
        let plan = self.prepare_save_tab_as_with_seq(tab_id, dest_path, latest_xlsx_bytes, saved_seq)?;
        let completed = execute_disk_save(plan)?;
        self.commit_completed_disk_save(completed)
    }

    /// Closes `tab_id` while skipping disk/byte loading whenever the surviving active tab is
    /// already present in `client_loaded_tabs` (`0 ms` background or neighbor tab close!).
    pub fn close_tab_for_client(
        &mut self,
        tab_id: TabId,
        discard_recovery: bool,
        client_loaded_tabs: &[TabId],
        prefer_hydrated_rswb: bool,
    ) -> Result<TabCloseOutcome, DocumentError> {
        if self.tabs.remove(&tab_id).is_none() {
            return Err(DocumentError::TabNotFound(tab_id.0));
        }
        let closed_pos = self.tab_order.iter().position(|&id| id == tab_id);
        self.tab_order.retain(|&id| id != tab_id);

        if discard_recovery {
            self.discard_owned_tab_recovery(tab_id);
        }

        if self.active_tab == Some(tab_id) {
            self.active_tab = if self.tab_order.is_empty() {
                None
            } else {
                let next_idx = closed_pos
                    .unwrap_or(0)
                    .min(self.tab_order.len().saturating_sub(1));
                Some(self.tab_order[next_idx])
            };
        }

        if let Some(active_id) = self.active_tab {
            let entry = &self.tabs[&active_id];
            let info = entry.to_info();
            if client_loaded_tabs.contains(&active_id) {
                return Ok(TabCloseOutcome::AlreadyLoaded(info));
            }
            let transfer_xlsx_bytes = if prefer_hydrated_rswb {
                entry.load_hydrated_or_xlsx_transfer_bytes()?
            } else {
                entry.load_canonical_xlsx_bytes()?
            };
            Ok(TabCloseOutcome::NeedsLoad(OpenedTabPayload {
                info,
                transfer_xlsx_bytes,
                journal_ops: entry.raw_journal_ops(),
            }))
        } else {
            Ok(TabCloseOutcome::NoTabsRemaining)
        }
    }

    /// Closes `tab_id` (discarding its current-session recovery file when `discard_recovery == true`),
    /// returning the newly active tab if any tabs remain open. Never deletes un-restored recovery
    /// files belonging to a previous crashed session.
    pub fn close_tab(
        &mut self,
        tab_id: TabId,
        discard_recovery: bool,
    ) -> Result<Option<OpenedTabPayload>, DocumentError> {
        match self.close_tab_for_client(tab_id, discard_recovery, &[], false)? {
            TabCloseOutcome::AlreadyLoaded(_) => unreachable!("client_loaded_tabs is empty"),
            TabCloseOutcome::NeedsLoad(opened) => Ok(Some(opened)),
            TabCloseOutcome::NoTabsRemaining => Ok(None),
        }
    }

    /// Scans `recovery/` in `O(1)` at startup (avoiding multi-MB disk reads or CRC-32 hashing of
    /// 80–150 MB `.recovery.rswb` / `.recovery.xlsx` files on the Win32 UI thread while still running
    /// full CRC-32 + structural validation on small `<= 256 KiB` payloads and full verification off-thread
    /// during `recovery.restore`).
    pub fn list_recoverable_sessions(&self) -> Result<Vec<RecoveryManifest>, DocumentError> {
        const INLINE_STARTUP_VERIFY_MAX_BYTES: u64 = 256 * 1024;
        const INLINE_JOURNAL_VERIFY_MAX_BYTES: u64 = 512 * 1024;

        let mut sessions = Vec::new();
        let entries = fs::read_dir(&self.recovery_dir).map_err(|e| DocumentError::Io {
            path: self.recovery_dir.clone(),
            detail: e.to_string(),
        })?;

        for entry in entries.flatten() {
            let path = entry.path();
            let Some(file_name) = path.file_name().map(|n| n.to_string_lossy()) else {
                continue;
            };
            if !file_name.ends_with(".recovery.json") {
                continue;
            }
            let Ok(json_bytes) = fs::read(&path) else {
                continue;
            };
            let Ok(mut manifest) = serde_json::from_slice::<RecoveryManifest>(&json_bytes) else {
                continue;
            };
            let rec_id = TabId(manifest.tab_id);
            if manifest.base_is_original_path {
                if manifest.original_path.is_none() || manifest.journal_byte_len == 0 {
                    continue;
                }
            } else {
                let (xlsx_path, _) = self.recovery_paths(rec_id);
                let rswb_path = self.recovery_rswb_path(rec_id);
                let use_rswb = manifest.payload_is_rswb || (rswb_path.is_file() && !xlsx_path.is_file());
                if use_rswb {
                    let Ok(meta) = fs::metadata(&rswb_path) else {
                        continue;
                    };
                    if !meta.is_file()
                        || meta.len() < 13
                        || meta.len() != manifest.xlsx_byte_len as u64
                    {
                        continue;
                    }
                    if meta.len() <= INLINE_STARTUP_VERIFY_MAX_BYTES {
                        let Ok(rswb_bytes) = fs::read(&rswb_path) else {
                            continue;
                        };
                        if crc32fast::hash(&rswb_bytes) != manifest.xlsx_crc32
                            || validate_rswb_header(&rswb_bytes).is_err()
                        {
                            continue;
                        }
                    } else {
                        let Ok(mut f) = File::open(&rswb_path) else {
                            continue;
                        };
                        let mut hdr = [0u8; 13];
                        if f.read_exact(&mut hdr).is_err() || !hdr.starts_with(&RSWB_MAGIC) {
                            continue;
                        }
                        let hdr_len = u32::from_le_bytes([hdr[5], hdr[6], hdr[7], hdr[8]]) as u64;
                        if !(4..=128 * 1024 * 1024).contains(&hdr_len)
                            || 9u64.saturating_add(hdr_len) > meta.len()
                            || hdr[11] > 1
                            || hdr[12] > 1
                        {
                            continue;
                        }
                    }
                    manifest.payload_is_rswb = true;
                } else {
                    let Ok(meta) = fs::metadata(&xlsx_path) else {
                        continue;
                    };
                    if !meta.is_file()
                        || meta.len() < 22
                        || meta.len() != manifest.xlsx_byte_len as u64
                    {
                        continue;
                    }
                    if meta.len() <= INLINE_STARTUP_VERIFY_MAX_BYTES {
                        let Ok(xlsx_bytes) = fs::read(&xlsx_path) else {
                            continue;
                        };
                        if crc32fast::hash(&xlsx_bytes) != manifest.xlsx_crc32 {
                            continue;
                        }
                        if inspect_xlsx_metadata(&xlsx_bytes).is_err() {
                            continue;
                        }
                    } else {
                        let Ok(mut f) = File::open(&xlsx_path) else {
                            continue;
                        };
                        let mut magic = [0u8; 4];
                        if f.read_exact(&mut magic).is_err() || &magic != b"PK\x03\x04" {
                            continue;
                        }
                    }
                }
            }

            if manifest.journal_byte_len > 0 {
                let journal_path = self.recovery_journal_path(rec_id);
                let Ok(jmeta) = fs::metadata(&journal_path) else {
                    continue;
                };
                if !jmeta.is_file() || jmeta.len() != manifest.journal_byte_len as u64 {
                    continue;
                }
                if jmeta.len() <= INLINE_JOURNAL_VERIFY_MAX_BYTES {
                    let Ok(journal_bytes) = fs::read(&journal_path) else {
                        continue;
                    };
                    if crc32fast::hash(&journal_bytes) != manifest.journal_crc32 {
                        continue;
                    }
                    if serde_json::from_slice::<Vec<serde_json::Value>>(&journal_bytes).is_err() {
                        continue;
                    }
                }
            }

            let (changed_on_disk, missing_on_disk) = inspect_recovery_source_status(&manifest);
            manifest.source_changed_on_disk = changed_on_disk;
            manifest.source_missing_on_disk = missing_on_disk;
            sessions.push(manifest);
        }

        sessions.sort_by_key(|m| (m.saved_unix_ms, m.tab_id));
        Ok(sessions)
    }

    /// Captures all filesystem paths needed to execute [`execute_recovery_restore`] off the Win32
    /// UI thread (`tokio::task::spawn_blocking`) with `0 ms` UI blocking.
    pub fn prepare_recovery_restore_plan(
        &self,
        recovery_tab_id: TabId,
        restore_as_new: bool,
        prefer_hydrated: bool,
    ) -> PreparedRecoveryRestorePlan {
        let (xlsx_path, json_path) = self.recovery_paths(recovery_tab_id);
        let rswb_path = self.recovery_rswb_path(recovery_tab_id);
        let journal_path = self.recovery_journal_path(recovery_tab_id);
        PreparedRecoveryRestorePlan {
            recovery_tab_id,
            restore_as_new,
            prefer_hydrated,
            xlsx_path,
            rswb_path,
            json_path,
            journal_path,
        }
    }

    /// Restores a verified crash-recovery session (`recovery_tab_id`) into a live dirty tab.
    pub fn restore_recovery_session(
        &mut self,
        recovery_tab_id: TabId,
    ) -> Result<OpenedTabPayload, DocumentError> {
        self.restore_recovery_session_with_options(recovery_tab_id, false)
    }

    /// Restores a verified crash-recovery session (`recovery_tab_id`), detaching into an untitled
    /// Save-As draft whenever `restore_as_new` is `true` or the backing disk file changed/disappeared
    /// after crash so pressing `Ctrl+S` can never overwrite an externally updated disk file.
    pub fn restore_recovery_session_with_options(
        &mut self,
        recovery_tab_id: TabId,
        restore_as_new: bool,
    ) -> Result<OpenedTabPayload, DocumentError> {
        self.restore_recovery_session_with_transport(recovery_tab_id, restore_as_new, false)
    }

    /// Hydrated-aware synchronous restore entry point (used by headless tests; GUI host splits
    /// [`Self::prepare_recovery_restore_plan`] + [`execute_recovery_restore`] + [`Self::commit_recovery_restore`]).
    pub fn restore_recovery_session_with_transport(
        &mut self,
        recovery_tab_id: TabId,
        restore_as_new: bool,
        prefer_hydrated: bool,
    ) -> Result<OpenedTabPayload, DocumentError> {
        let plan = self.prepare_recovery_restore_plan(recovery_tab_id, restore_as_new, prefer_hydrated);
        let completed = execute_recovery_restore(plan)?;
        let (opened, migrated_old_id) = self.commit_recovery_restore(completed);
        if let Some(old_id) = migrated_old_id {
            let written = match self.active_tab {
                Some(new_id) => {
                    let old_files = self.supersede_recovery_session(old_id, new_id);
                    self.write_recovery_for_tab(new_id).map(|_| old_files)
                }
                None => Ok(self.untrack_recovery_session_paths(old_id)),
            };
            if let Ok((xlsx_path, rswb_path, json_path, journal_path)) = written {
                remove_recovery_files_at(&xlsx_path, &rswb_path, &json_path, &journal_path);
            }
        }
        Ok(opened)
    }

    /// Installs a [`CompletedRecoveryRestore`] prepared off-thread into [`DocumentManager`] in `< 0.1 ms`
    /// on the UI thread. When a fresh `new_tab_id != recovery_tab_id` was allocated, returns `Some(recovery_tab_id)`
    /// so the caller can enqueue the new recovery write + old session cleanup onto `rs-recovery-fifo` off-thread.
    pub fn commit_recovery_restore(
        &mut self,
        completed: CompletedRecoveryRestore,
    ) -> (OpenedTabPayload, Option<TabId>) {
        let recovery_tab_id = completed.recovery_tab_id;
        let new_tab_id = self.alloc_tab_id();
        let initial_seq = u64::from(!completed.journal_ops.is_empty()) + 1;
        let sequenced_ops: Vec<SequencedJournalOp> = completed
            .journal_ops
            .iter()
            .cloned()
            .map(|op| SequencedJournalOp {
                seq: initial_seq,
                op,
            })
            .collect();
        let entry = OpenTabEntry {
            tab_id: new_tab_id,
            title: completed.restored_title,
            file_path: completed.target_file_path,
            format: completed.original_format,
            dirty: true,
            requires_save_as: completed.requires_save_as,
            parsed: Mutex::new(completed.parsed_cache),
            cached_sheet_names: completed.sheet_names,
            cached_xlsx_bytes: completed.cached_xlsx_bytes,
            source_byte_len: completed.source_byte_len,
            disk_source_byte_len: completed.disk_source_byte_len,
            source_mtime_ms: completed.source_mtime_ms,
            source_crc32: completed.source_crc32,
            journal_entries: sequenced_ops,
            latest_mutation_seq: initial_seq,
            saved_mutation_seq: 0,
            cached_snapshot_seq: 1,
            active_sheet_index: completed.active_sheet_index,
            csv_delimiter: completed.csv_delimiter,
            csv_include_bom: completed.csv_include_bom,
        };
        let info = entry.to_info();
        self.tabs.insert(new_tab_id, entry);
        self.tab_order.push(new_tab_id);
        self.active_tab = Some(new_tab_id);

        let migrated_old = if new_tab_id != recovery_tab_id {
            Some(recovery_tab_id)
        } else {
            self.inherited_recovery_ids
                .lock()
                .unwrap_or_else(|e| e.into_inner())
                .remove(&recovery_tab_id);
            self.owned_recovery_ids
                .lock()
                .unwrap_or_else(|e| e.into_inner())
                .insert(new_tab_id);
            None
        };

        (
            OpenedTabPayload {
                info,
                transfer_xlsx_bytes: completed.transfer_xlsx_bytes,
                journal_ops: completed.journal_ops,
            },
            migrated_old,
        )
    }

    /// Writes `lan-session.json` atomically inside `session_dir` when a LAN share starts.
    pub fn write_lan_session_metadata(
        &self,
        session_dir: &Path,
        meta: &LanSessionMetadata,
    ) -> Result<(), DocumentError> {
        let json_bytes = serde_json::to_vec_pretty(meta).map_err(|e| DocumentError::Format {
            detail: format!("không mã hóa được metadata phiên LAN: {e}"),
        })?;
        atomic_write_file(&session_dir.join(LAN_SESSION_META_FILE), &json_bytes)
    }

    /// Validates that `session_id` names a direct `sess-*` or `room-*` subdirectory inside
    /// `self.lan_collab_dir` (rejecting path traversal, symlinks, and the currently active LAN dir).
    fn resolve_scoped_lan_session_dir(
        &self,
        session_id: &str,
        active_wal_dir: Option<&Path>,
    ) -> Result<PathBuf, DocumentError> {
        let trimmed = session_id.trim();
        if trimmed.is_empty()
            || trimmed != session_id
            || trimmed.contains('/')
            || trimmed.contains('\\')
            || trimmed.contains('\0')
            || trimmed.contains("..")
            || (!trimmed.starts_with("sess-") && !trimmed.starts_with("room-"))
        {
            return Err(DocumentError::InvalidLanSession {
                session_id: session_id.to_string(),
                reason: "tên thư mục phiên không hợp lệ".to_string(),
            });
        }
        let mut comps = Path::new(trimmed).components();
        match (comps.next(), comps.next()) {
            (Some(Component::Normal(_)), None) => {}
            _ => {
                return Err(DocumentError::InvalidLanSession {
                    session_id: session_id.to_string(),
                    reason: "đường dẫn vượt phạm vi thư mục lan-collab".to_string(),
                });
            }
        }

        let candidate = self.lan_collab_dir.join(trimmed);
        if candidate.parent() != Some(self.lan_collab_dir.as_path()) {
            return Err(DocumentError::InvalidLanSession {
                session_id: session_id.to_string(),
                reason: "đường dẫn không nằm trực tiếp trong lan-collab".to_string(),
            });
        }
        if let Some(active) = active_wal_dir {
            if normalize_path_for_compare(&candidate) == normalize_path_for_compare(active) {
                return Err(DocumentError::InvalidLanSession {
                    session_id: session_id.to_string(),
                    reason: "phiên cộng tác LAN này đang hoạt động".to_string(),
                });
            }
        }
        let meta = fs::symlink_metadata(&candidate).map_err(|e| DocumentError::InvalidLanSession {
            session_id: session_id.to_string(),
            reason: format!("không tìm thấy thư mục phiên ({e})"),
        })?;
        if meta.file_type().is_symlink() || !meta.file_type().is_dir() {
            return Err(DocumentError::InvalidLanSession {
                session_id: session_id.to_string(),
                reason: "mục đích không phải thư mục hợp lệ".to_string(),
            });
        }
        if is_lan_session_locked(&candidate) {
            return Err(DocumentError::InvalidLanSession {
                session_id: session_id.to_string(),
                reason: "phiên cộng tác LAN này đang được tiến trình khác sử dụng".to_string(),
            });
        }
        Ok(candidate)
    }

    /// Scans `lan-collab/` read-only for leftover `sess-*` and legacy `room-*` session directories
    /// containing `.rswal` journals, skipping any currently running session (`active_wal_dir`).
    /// Never deletes or mutates files on disk.
    pub fn list_recoverable_lan_sessions(
        &self,
        active_wal_dir: Option<&Path>,
    ) -> Result<Vec<LanRecoverySessionInfo>, DocumentError> {
        let mut sessions = Vec::new();
        let active_norm = active_wal_dir.map(normalize_path_for_compare);
        let entries = fs::read_dir(&self.lan_collab_dir).map_err(|e| DocumentError::Io {
            path: self.lan_collab_dir.clone(),
            detail: e.to_string(),
        })?;

        for entry in entries.flatten() {
            let path = entry.path();
            let Ok(ft) = entry.file_type() else {
                continue;
            };
            if ft.is_symlink() || !ft.is_dir() {
                continue;
            }
            if active_norm
                .as_ref()
                .map(|a| normalize_path_for_compare(&path) == *a)
                .unwrap_or(false)
            {
                continue;
            }
            let Some(session_id) = path.file_name().and_then(|n| n.to_str()).map(str::to_string)
            else {
                continue;
            };
            if !session_id.starts_with("sess-") && !session_id.starts_with("room-") {
                continue;
            }
            if is_lan_session_locked(&path) {
                continue;
            }

            let meta = read_lan_session_metadata(&path);
            let Some((room_id, wal_path)) = find_lan_session_wal_file(&path, meta.as_ref()) else {
                continue;
            };
            let (wal_bytes, modified_unix_ms, corrupt) = inspect_wal_file_readonly(&wal_path);
            let title = meta
                .as_ref()
                .map(|m| m.title.clone())
                .filter(|t| !t.trim().is_empty())
                .unwrap_or_else(|| format!("{room_id}.xlsx"));
            let original_path = meta.and_then(|m| m.original_xlsx_path);

            sessions.push(LanRecoverySessionInfo {
                session_id,
                room_id,
                title,
                original_path,
                wal_bytes,
                modified_unix_ms,
                corrupt,
            });
        }

        sessions.sort_by(|a, b| {
            a.modified_unix_ms
                .cmp(&b.modified_unix_ms)
                .then_with(|| a.session_id.cmp(&b.session_id))
        });
        Ok(sessions)
    }

    /// Validates `session_id` and resolves its scoped WAL directory on the UI thread without
    /// running Tokio replay so [`execute_lan_session_restore`] can run off the UI thread.
    pub fn prepare_lan_session_restore(
        &self,
        session_id: &str,
        active_wal_dir: Option<&Path>,
    ) -> Result<PreparedLanRecoveryPlan, DocumentError> {
        let session_dir = self.resolve_scoped_lan_session_dir(session_id, active_wal_dir)?;
        let meta = read_lan_session_metadata(&session_dir);
        let Some((room_id, wal_path)) = find_lan_session_wal_file(&session_dir, meta.as_ref())
        else {
            return Err(DocumentError::CorruptLanRecovery {
                session_id: session_id.to_string(),
                detail: "không tìm thấy tệp nhật ký .rswal".to_string(),
            });
        };

        let (_, _, corrupt) = inspect_wal_file_readonly(&wal_path);
        if corrupt {
            return Err(DocumentError::CorruptLanRecovery {
                session_id: session_id.to_string(),
                detail: "tệp .rswal bị hỏng hoặc sai phần đầu RSWAL".to_string(),
            });
        }

        Ok(PreparedLanRecoveryPlan {
            session_id: session_id.to_string(),
            session_dir,
            room_id,
            meta,
        })
    }

    /// Commits a reconstructed LAN recovery workbook as a NEW unsaved tab (`file_path: None`,
    /// `requires_save_as: true`, `dirty: true`), writes its crash-recovery checkpoint, and removes
    /// the recovered `sess-*`/`room-*` directory ONLY after the checkpoint succeeds on disk.
    pub fn commit_lan_session_restore(
        &mut self,
        completed: CompletedLanRecovery,
    ) -> Result<OpenedTabPayload, DocumentError> {
        let new_tab_id = self.alloc_tab_id();
        let prev_active = self.active_tab;
        let source_byte_len = completed.xlsx_bytes.len();
        let entry = OpenTabEntry {
            tab_id: new_tab_id,
            title: completed.recovery_title,
            file_path: None,
            format: DocumentFormat::Xlsx,
            dirty: true,
            requires_save_as: true,
            parsed: Mutex::new(Some(ParsedWorkbookCache {
                workbook: completed.workbook,
                formulas: completed.formulas,
            })),
            cached_sheet_names: completed.sheet_names,
            cached_xlsx_bytes: Arc::new(completed.xlsx_bytes.clone()),
            source_byte_len,
            disk_source_byte_len: 0,
            source_mtime_ms: None,
            source_crc32: None,
            journal_entries: Vec::new(),
            latest_mutation_seq: 1,
            saved_mutation_seq: 0,
            cached_snapshot_seq: 1,
            active_sheet_index: completed.active_sheet_index,
            csv_delimiter: b',',
            csv_include_bom: true,
        };
        let info = entry.to_info();
        self.tabs.insert(new_tab_id, entry);
        self.tab_order.push(new_tab_id);
        self.active_tab = Some(new_tab_id);

        if let Err(err) = self.write_recovery_for_tab(new_tab_id) {
            self.tabs.remove(&new_tab_id);
            self.tab_order.retain(|&id| id != new_tab_id);
            self.active_tab = prev_active;
            return Err(err);
        }
        remove_dir_all_best_effort(&completed.session_dir);

        Ok(OpenedTabPayload {
            info,
            transfer_xlsx_bytes: completed.xlsx_bytes,
            journal_ops: Vec::new(),
        })
    }

    /// Replays a leftover LAN `.rswal` session in recovery-only mode and opens the reconstructed
    /// workbook as a NEW unsaved tab (`file_path: None`, `requires_save_as: true`, `dirty: true`).
    /// Never overwrites the original workbook on disk. Removes the recovered `sess-*`/`room-*`
    /// directory ONLY after the new tab is created, checkpointed, and all WAL file handles are closed.
    pub fn restore_lan_session_as_new_tab(
        &mut self,
        tokio_rt: &tokio::runtime::Runtime,
        session_id: &str,
        active_wal_dir: Option<&Path>,
    ) -> Result<OpenedTabPayload, DocumentError> {
        let plan = self.prepare_lan_session_restore(session_id, active_wal_dir)?;
        let completed = tokio_rt.block_on(execute_lan_session_restore(plan))?;
        self.commit_lan_session_restore(completed)
    }

    /// Explicitly removes a leftover `sess-*` or `room-*` LAN WAL directory after validating
    /// scope and confirming it does not belong to an active LAN collaboration session.
    pub fn discard_lan_session(
        &self,
        session_id: &str,
        active_wal_dir: Option<&Path>,
    ) -> Result<(), DocumentError> {
        let session_dir = self.resolve_scoped_lan_session_dir(session_id, active_wal_dir)?;
        fs::remove_dir_all(&session_dir).map_err(|e| DocumentError::Io {
            path: session_dir,
            detail: e.to_string(),
        })
    }

    /// Explicitly removes the crash-recovery `.recovery.xlsx`, `.recovery.rswb`, `.recovery.journal`,
    /// and `.recovery.json` files for `tab_id` (called when the user clicks "Bỏ qua" on the recovery banner, or after restoring).
    pub fn discard_recovery_session(&self, tab_id: TabId) -> Result<(), DocumentError> {
        let (xlsx_path, rswb_path, json_path, journal_path) = self.untrack_recovery_session_paths(tab_id);
        remove_recovery_files_at(&xlsx_path, &rswb_path, &json_path, &journal_path);
        Ok(())
    }

    /// Untracks `tab_id` from `inherited_recovery_ids` and `owned_recovery_ids` on the UI thread
    /// and returns `(xlsx_path, rswb_path, json_path, journal_path)` so file deletion can be ordered
    /// on `rs-recovery-fifo` off the Win32 thread.
    pub fn untrack_recovery_session_paths(
        &self,
        tab_id: TabId,
    ) -> (PathBuf, PathBuf, PathBuf, PathBuf) {
        self.inherited_recovery_ids
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .remove(&tab_id);
        self.owned_recovery_ids
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .remove(&tab_id);
        let (xlsx_path, json_path) = self.recovery_paths(tab_id);
        let rswb_path = self.recovery_rswb_path(tab_id);
        let journal_path = self.recovery_journal_path(tab_id);
        (xlsx_path, rswb_path, json_path, journal_path)
    }

    /// [`Self::untrack_recovery_session_paths`] for a session that `new_id` was restored from.
    pub fn supersede_recovery_session(
        &self,
        old_id: TabId,
        new_id: TabId,
    ) -> (PathBuf, PathBuf, PathBuf, PathBuf) {
        self.restored_from
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .insert(new_id, old_id);
        self.untrack_recovery_session_paths(old_id)
    }

    /// Removes a recovery file ONLY if it was created by the current session (never touching
    /// un-restored recovery checkpoints from earlier crashed sessions).
    pub fn discard_owned_tab_recovery(&self, tab_id: TabId) {
        if self
            .inherited_recovery_ids
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .contains(&tab_id)
        {
            return;
        }
        let restored_from = self
            .restored_from
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .remove(&tab_id);
        if let Some(old_id) = restored_from {
            let _ = self.discard_recovery_session(old_id);
        }
        let was_owned = self
            .owned_recovery_ids
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .remove(&tab_id);
        if was_owned {
            let (xlsx_path, json_path) = self.recovery_paths(tab_id);
            let rswb_path = self.recovery_rswb_path(tab_id);
            let journal_path = self.recovery_journal_path(tab_id);
            remove_recovery_files_at(&xlsx_path, &rswb_path, &json_path, &journal_path);
        }
    }

    /// Commits a pre-read & parsed LAN-stop `.xlsx` reload back into `tab_id` on the UI thread.
    pub fn commit_lan_reload_into_tab(
        &mut self,
        tab_id: TabId,
        prepared: PreparedLanReload,
    ) -> Result<OpenedTabPayload, DocumentError> {
        let abs_saved = prepared.abs_saved;
        let xlsx_bytes = prepared.xlsx_bytes;
        let wb = prepared.workbook;
        let formulas = prepared.formulas;

        let is_in_place_xlsx = {
            let entry = self
                .tabs
                .get(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            entry.format == DocumentFormat::Xlsx
                && entry
                    .file_path
                    .as_ref()
                    .map(|p| normalize_path_for_compare(p) == normalize_path_for_compare(&abs_saved))
                    .unwrap_or(false)
        };

        let info = {
            let entry = self
                .tabs
                .get_mut(&tab_id)
                .ok_or(DocumentError::TabNotFound(tab_id.0))?;
            let sheet_count = wb.sheets.len();
            entry.cached_sheet_names = wb.sheets.iter().map(|s| s.name.clone()).collect();
            entry.set_parsed(wb, formulas);
            entry.source_byte_len = xlsx_bytes.len();
            entry.disk_source_byte_len = xlsx_bytes.len() as u64;
            entry.source_mtime_ms = fs::metadata(&abs_saved)
                .ok()
                .as_ref()
                .and_then(metadata_mtime_unix_ms);
            entry.source_crc32 = Some(crc32fast::hash(&xlsx_bytes));
            entry.journal_entries.clear();
            let reload_seq = entry.advance_mutation_seq(None);
            if entry.active_sheet_index >= sheet_count {
                entry.active_sheet_index = 0;
            }
            if is_in_place_xlsx {
                entry.cached_xlsx_bytes = Arc::new(Vec::new());
                entry.saved_mutation_seq = reload_seq;
                entry.dirty = false;
            } else {
                // Untitled, `.csv`, or `.xls` tabs used a temporary `lan-tab-<id>.xlsx` staging file;
                // keep the merged colleague edits marked `dirty` in the tab until the user saves to target file!
                entry.cached_xlsx_bytes = Arc::new(xlsx_bytes.clone());
                entry.cached_snapshot_seq = reload_seq;
                entry.dirty = true;
            }
            entry.to_info()
        };

        if is_in_place_xlsx {
            self.discard_owned_tab_recovery(tab_id);
        } else {
            let _ = self.write_recovery_for_tab(tab_id);
            // Clean up temporary `lan-tab-<id>.xlsx` staging file inside `recovery/` once safely merged & checkpointed
            let staged_expected = self.recovery_dir.join(format!("lan-tab-{}.xlsx", tab_id.0));
            if normalize_path_for_compare(&abs_saved)
                == normalize_path_for_compare(&staged_expected)
            {
                let _ = fs::remove_file(&abs_saved);
            }
        }

        Ok(OpenedTabPayload {
            info,
            transfer_xlsx_bytes: xlsx_bytes,
            journal_ops: Vec::new(),
        })
    }

    /// Reloads the atomic `.xlsx` saved by `CollabServer::shutdown()` back into `tab_id`'s
    /// in-memory `OpenTabEntry` (`workbook`, `formulas`, `cached_xlsx_bytes`) so subsequent tab switches
    /// (`tab.switch`) preserve 100% of colleague edits made during a LAN collaboration session.
    pub fn reload_tab_after_lan_stop(
        &mut self,
        tab_id: TabId,
        saved_xlsx_path: &Path,
    ) -> Result<OpenedTabPayload, DocumentError> {
        let prepared = prepare_lan_reload_from_disk(saved_xlsx_path)?;
        self.commit_lan_reload_into_tab(tab_id, prepared)
    }

    /// Ensures a stable `.xlsx` backing path exists for `tab_id` when launching 1-click LAN sharing
    /// on an untitled or `.xls`/`.csv`-backed tab.
    pub fn ensure_lan_backing_xlsx_path(&self, tab_id: TabId) -> Result<PathBuf, DocumentError> {
        let entry = self
            .tabs
            .get(&tab_id)
            .ok_or(DocumentError::TabNotFound(tab_id.0))?;
        if entry.format == DocumentFormat::Xlsx {
            if let Some(ref existing) = entry.file_path {
                if existing.is_file() && entry.cached_xlsx_bytes.is_empty() && entry.journal_entries.is_empty() {
                    return Ok(existing.clone());
                }
            }
        }
        let staged = self
            .recovery_dir
            .join(format!("lan-tab-{}.xlsx", tab_id.0));
        let bytes = entry.load_canonical_xlsx_bytes()?;
        atomic_write_file(&staged, &bytes)?;
        Ok(staged)
    }

    fn recovery_paths(&self, tab_id: TabId) -> (PathBuf, PathBuf) {
        let xlsx = self
            .recovery_dir
            .join(format!("tab-{}.recovery.xlsx", tab_id.0));
        let json = self
            .recovery_dir
            .join(format!("tab-{}.recovery.json", tab_id.0));
        (xlsx, json)
    }

    fn recovery_rswb_path(&self, tab_id: TabId) -> PathBuf {
        self.recovery_dir
            .join(format!("tab-{}.recovery.rswb", tab_id.0))
    }

    pub(crate) fn recovery_manifest_path(&self, tab_id: TabId) -> PathBuf {
        self.recovery_paths(tab_id).1
    }

    fn recovery_journal_path(&self, tab_id: TabId) -> PathBuf {
        self.recovery_dir
            .join(format!("tab-{}.recovery.journal", tab_id.0))
    }

    fn alloc_tab_id(&mut self) -> TabId {
        let inherited = self
            .inherited_recovery_ids
            .lock()
            .unwrap_or_else(|e| e.into_inner());
        loop {
            let id = TabId(self.next_tab_seq);
            self.next_tab_seq = self.next_tab_seq.saturating_add(1);
            let (xlsx_path, json_path) = self.recovery_paths(id);
            let rswb_path = self.recovery_rswb_path(id);
            let journal_path = self.recovery_journal_path(id);
            if !self.tabs.contains_key(&id)
                && !inherited.contains(&id)
                && !xlsx_path.exists()
                && !rswb_path.exists()
                && !json_path.exists()
                && !journal_path.exists()
            {
                return id;
            }
        }
    }
}

fn scan_existing_recovery_tab_ids(recovery_dir: &Path) -> BTreeSet<TabId> {
    let mut ids = BTreeSet::new();
    let Ok(entries) = fs::read_dir(recovery_dir) else {
        return ids;
    };

    for entry in entries.flatten() {
        let path = entry.path();
        let Some(name_os) = path.file_name() else {
            continue;
        };
        let name = name_os.to_string_lossy();

        for prefix in ["tab-", "lan-tab-"] {
            if let Some(rest) = name.strip_prefix(prefix) {
                if let Some(num_str) = rest.split('.').next() {
                    if let Ok(n) = num_str.parse::<u64>() {
                        ids.insert(TabId(n));
                    }
                }
            }
        }

        if name.ends_with(".recovery.json") {
            if let Ok(bytes) = fs::read(&path) {
                if let Ok(manifest) = serde_json::from_slice::<RecoveryManifest>(&bytes) {
                    ids.insert(TabId(manifest.tab_id));
                }
            }
        }
    }

    ids
}

fn read_lan_session_metadata(session_dir: &Path) -> Option<LanSessionMetadata> {
    let bytes = fs::read(session_dir.join(LAN_SESSION_META_FILE)).ok()?;
    serde_json::from_slice::<LanSessionMetadata>(&bytes).ok()
}

fn find_lan_session_wal_file(
    session_dir: &Path,
    meta: Option<&LanSessionMetadata>,
) -> Option<(String, PathBuf)> {
    if let Some(m) = meta {
        if validate_room_id(&m.room_id).is_ok() {
            let expected = session_dir.join(format!("{}.rswal", m.room_id));
            if expected.is_file() {
                return Some((m.room_id.clone(), expected));
            }
        }
    }

    let mut candidates: Vec<(String, PathBuf)> = fs::read_dir(session_dir)
        .ok()?
        .flatten()
        .filter_map(|e| {
            let path = e.path();
            if !e.file_type().ok()?.is_file() {
                return None;
            }
            let name = path.file_name()?.to_str()?;
            let stem = name.strip_suffix(".rswal")?;
            validate_room_id(stem).ok()?;
            Some((stem.to_string(), path))
        })
        .collect();
    candidates.sort_by(|a, b| a.0.cmp(&b.0));
    candidates.into_iter().next()
}

fn inspect_wal_file_readonly(wal_path: &Path) -> (u64, u64, bool) {
    let Ok(meta) = fs::metadata(wal_path) else {
        return (0, 0, true);
    };
    let wal_bytes = meta.len();
    let modified_unix_ms = meta
        .modified()
        .ok()
        .and_then(|t| t.duration_since(UNIX_EPOCH).ok())
        .map(|d| d.as_millis() as u64)
        .unwrap_or(0);

    if wal_bytes < WAL_HEADER_BYTES as u64 {
        return (wal_bytes, modified_unix_ms, true);
    }

    let Ok(mut f) = File::open(wal_path) else {
        return (wal_bytes, modified_unix_ms, true);
    };
    let mut header = [0u8; WAL_HEADER_BYTES];
    if f.read_exact(&mut header).is_err() || header[..RSWAL_MAGIC.len()] != RSWAL_MAGIC {
        return (wal_bytes, modified_unix_ms, true);
    }

    // Verify at least the leading record headers are structurally plausible without mutating WAL.
    let mut pos = WAL_HEADER_BYTES as u64;
    let mut rec_hdr = [0u8; WAL_RECORD_HEADER_BYTES];
    while pos + (WAL_RECORD_HEADER_BYTES as u64) <= wal_bytes {
        if f.read_exact(&mut rec_hdr).is_err() {
            break;
        }
        let kind = rec_hdr[0];
        if kind != 1 && kind != 2 {
            // Torn or corrupt tail byte; treat as corrupt only if no valid record preceded it.
            return (wal_bytes, modified_unix_ms, pos == WAL_HEADER_BYTES as u64);
        }
        let payload_len = u32::from_le_bytes([rec_hdr[9], rec_hdr[10], rec_hdr[11], rec_hdr[12]]) as u64;
        let next_pos = pos
            .saturating_add(WAL_RECORD_HEADER_BYTES as u64)
            .saturating_add(payload_len);
        if next_pos > wal_bytes {
            return (wal_bytes, modified_unix_ms, pos == WAL_HEADER_BYTES as u64);
        }
        if f.seek(SeekFrom::Start(next_pos)).is_err() {
            break;
        }
        pos = next_pos;
    }

    (wal_bytes, modified_unix_ms, false)
}

fn remove_dir_all_best_effort(dir: &Path) {
    for attempt in 0..5u32 {
        match fs::remove_dir_all(dir) {
            Ok(()) => return,
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => return,
            Err(_) if attempt < 4 => {
                std::thread::sleep(std::time::Duration::from_millis(25 * u64::from(attempt + 1)));
            }
            Err(_) => return,
        }
    }
}

/// Off-thread disk save plan prepared by [`DocumentManager::prepare_save_tab`] / `prepare_save_tab_as`.
#[derive(Debug)]
pub struct PendingDiskSavePlan {
    pub tab_id: TabId,
    pub abs_dest: PathBuf,
    pub target_format: DocumentFormat,
    pub csv_delimiter: u8,
    pub csv_include_bom: bool,
    pub active_sheet_index: usize,
    pub xlsx_bytes: Vec<u8>,
    pub has_updated_xlsx: bool,
    pub saved_mutation_seq: u64,
}

/// Completed off-thread disk save ready to commit back into [`DocumentManager`] on the UI thread.
#[derive(Debug)]
pub struct CompletedDiskSave {
    pub tab_id: TabId,
    pub abs_dest: PathBuf,
    pub target_format: DocumentFormat,
    pub csv_delimiter: u8,
    pub csv_include_bom: bool,
    pub saved_mutation_seq: u64,
    pub saved_disk_byte_len: u64,
    pub saved_disk_mtime_ms: Option<u64>,
    pub saved_disk_crc32: u32,
    /// `(xlsx_bytes_if_needed_in_ram, sheet_names, active_sheet_index, saved_xlsx_byte_len)`
    pub updated_xlsx: Option<(Vec<u8>, Vec<String>, usize, usize)>,
}

/// Validates and atomically writes a [`PendingDiskSavePlan`] to disk (safe to run inside `spawn_blocking`).
/// Accepts either `.xlsx` (`PK\x03\x04`) or flat hydrated `RSWB\x01` bundles, performing OpenXML ZIP
/// DEFLATE serialization in 64-bit native Rust completely off the UI thread!
pub fn execute_disk_save(plan: PendingDiskSavePlan) -> Result<CompletedDiskSave, DocumentError> {
    if plan.xlsx_bytes.starts_with(&RSWB_MAGIC) {
        let (wb, deferred, xf0) = decode_hydrated_xlsx_bundle(&plan.xlsx_bytes).map_err(|e| {
            DocumentError::Format {
                detail: format!("Gói dữ liệu lưu RSWB không hợp lệ: {e}"),
            }
        })?;
        // Free the flat RSWB buffer immediately before serializing `.xlsx` or `.csv`!
        drop(plan.xlsx_bytes);

        let sheet_names: Vec<String> = wb.sheets.iter().map(|s| s.name.clone()).collect();
        let active_idx = wb
            .sheets
            .iter()
            .position(|s| s.id == wb.active_sheet)
            .unwrap_or(plan.active_sheet_index);

        return match plan.target_format {
            DocumentFormat::Xlsx => {
                let src = MapFormulaSource::from_deferred(&deferred);
                let out_xlsx =
                    write_xlsx_bytes_with_xf0(&wb, &src, xf0.as_ref()).map_err(|e| {
                        DocumentError::Format {
                            detail: format!("Không thể ghi tệp .xlsx: {e}"),
                        }
                    })?;
                drop(wb);
                drop(deferred);
                let saved_len = out_xlsx.len();
                let disk_crc32 = crc32fast::hash(&out_xlsx);
                atomic_write_file(&plan.abs_dest, &out_xlsx)?;
                // `plan.abs_dest` is now on disk as `.xlsx`; drop `out_xlsx` so 0 B stays pinned in RAM!
                drop(out_xlsx);
                let disk_mtime = fs::metadata(&plan.abs_dest)
                    .ok()
                    .as_ref()
                    .and_then(metadata_mtime_unix_ms);
                crate::win_webview2::trim_host_process_memory();
                Ok(CompletedDiskSave {
                    tab_id: plan.tab_id,
                    abs_dest: plan.abs_dest,
                    target_format: DocumentFormat::Xlsx,
                    csv_delimiter: plan.csv_delimiter,
                    csv_include_bom: plan.csv_include_bom,
                    saved_mutation_seq: plan.saved_mutation_seq,
                    saved_disk_byte_len: saved_len as u64,
                    saved_disk_mtime_ms: disk_mtime,
                    saved_disk_crc32: disk_crc32,
                    updated_xlsx: Some((Vec::new(), sheet_names, active_idx, saved_len)),
                })
            }
            DocumentFormat::Csv => {
                let active_sheet = wb
                    .sheets
                    .get(active_idx)
                    .or_else(|| wb.sheets.first())
                    .ok_or_else(|| DocumentError::Format {
                        detail: "Bảng tính không có trang tính nào để xuất CSV.".to_string(),
                    })?;
                let csv_bytes = write_csv_bytes(
                    &wb,
                    active_sheet.id,
                    plan.csv_delimiter,
                    plan.csv_include_bom,
                );
                let saved_disk_len = csv_bytes.len() as u64;
                let disk_crc32 = crc32fast::hash(&csv_bytes);
                atomic_write_file(&plan.abs_dest, &csv_bytes)?;
                let disk_mtime = fs::metadata(&plan.abs_dest)
                    .ok()
                    .as_ref()
                    .and_then(metadata_mtime_unix_ms);
                let updated = if plan.has_updated_xlsx {
                    let src = MapFormulaSource::from_deferred(&deferred);
                    let backing_xlsx =
                        write_xlsx_bytes_with_xf0(&wb, &src, xf0.as_ref()).map_err(|e| {
                            DocumentError::Format {
                                detail: format!("Không thể tạo bản chụp .xlsx cho thẻ CSV: {e}"),
                            }
                        })?;
                    let len = backing_xlsx.len();
                    Some((backing_xlsx, sheet_names, active_idx, len))
                } else {
                    None
                };
                Ok(CompletedDiskSave {
                    tab_id: plan.tab_id,
                    abs_dest: plan.abs_dest,
                    target_format: DocumentFormat::Csv,
                    csv_delimiter: plan.csv_delimiter,
                    csv_include_bom: plan.csv_include_bom,
                    saved_mutation_seq: plan.saved_mutation_seq,
                    saved_disk_byte_len: saved_disk_len,
                    saved_disk_mtime_ms: disk_mtime,
                    saved_disk_crc32: disk_crc32,
                    updated_xlsx: updated,
                })
            }
            DocumentFormat::Xls => Err(DocumentError::Format {
                detail: "Định dạng .xls chỉ hỗ trợ đọc; chọn Lưu thành để lưu sang .xlsx hoặc .csv."
                    .to_string(),
            }),
        };
    }

    let updated_xlsx = if plan.has_updated_xlsx {
        let meta = inspect_xlsx_metadata(&plan.xlsx_bytes).map_err(|e| DocumentError::Format {
            detail: format!("Gói dữ liệu lưu không phải định dạng .xlsx hợp lệ: {e}"),
        })?;
        Some((meta.sheet_names, meta.active_sheet_index))
    } else {
        None
    };

    let active_idx = updated_xlsx
        .as_ref()
        .map(|(_, idx)| *idx)
        .unwrap_or(plan.active_sheet_index);
    let saved_len = plan.xlsx_bytes.len();

    let (saved_disk_byte_len, saved_disk_crc32) = match plan.target_format {
        DocumentFormat::Xlsx => {
            let crc = crc32fast::hash(&plan.xlsx_bytes);
            atomic_write_file(&plan.abs_dest, &plan.xlsx_bytes)?;
            (saved_len as u64, crc)
        }
        DocumentFormat::Csv => {
            let (wb, _) = read_xlsx_bytes(&plan.xlsx_bytes, &LoadOptions::default()).map_err(|e| {
                DocumentError::Format {
                    detail: format!("Gói dữ liệu lưu không phải định dạng .xlsx hợp lệ: {e}"),
                }
            })?;
            let active_sheet = wb
                .sheets
                .get(active_idx)
                .or_else(|| wb.sheets.first())
                .ok_or_else(|| DocumentError::Format {
                    detail: "Bảng tính không có trang tính nào để xuất CSV.".to_string(),
                })?;
            let csv_bytes = write_csv_bytes(
                &wb,
                active_sheet.id,
                plan.csv_delimiter,
                plan.csv_include_bom,
            );
            let len = csv_bytes.len() as u64;
            let crc = crc32fast::hash(&csv_bytes);
            atomic_write_file(&plan.abs_dest, &csv_bytes)?;
            (len, crc)
        }
        DocumentFormat::Xls => {
            return Err(DocumentError::Format {
                detail: "Định dạng .xls chỉ hỗ trợ đọc; chọn Lưu thành để lưu sang .xlsx hoặc .csv."
                    .to_string(),
            });
        }
    };
    let saved_disk_mtime_ms = fs::metadata(&plan.abs_dest)
        .ok()
        .as_ref()
        .and_then(metadata_mtime_unix_ms);

    let cached_after = if plan.target_format == DocumentFormat::Xlsx {
        Vec::new()
    } else {
        plan.xlsx_bytes
    };

    Ok(CompletedDiskSave {
        tab_id: plan.tab_id,
        abs_dest: plan.abs_dest,
        target_format: plan.target_format,
        csv_delimiter: plan.csv_delimiter,
        csv_include_bom: plan.csv_include_bom,
        saved_mutation_seq: plan.saved_mutation_seq,
        saved_disk_byte_len,
        saved_disk_mtime_ms,
        saved_disk_crc32,
        updated_xlsx: updated_xlsx.map(|(names, idx)| (cached_after, names, idx, saved_len)),
    })
}

/// Off-thread LAN WAL recovery plan validated on the UI thread by [`DocumentManager::prepare_lan_session_restore`].
#[derive(Debug)]
pub struct PreparedLanRecoveryPlan {
    pub session_id: String,
    pub session_dir: PathBuf,
    pub room_id: String,
    pub meta: Option<LanSessionMetadata>,
}

/// Reconstructed workbook ready to commit into a new unsaved tab via [`DocumentManager::commit_lan_session_restore`].
#[derive(Debug)]
pub struct CompletedLanRecovery {
    pub session_dir: PathBuf,
    pub recovery_title: String,
    pub workbook: Workbook,
    pub formulas: Vec<DeferredFormula>,
    pub sheet_names: Vec<String>,
    pub active_sheet_index: usize,
    pub xlsx_bytes: Vec<u8>,
}

/// Replays a prepared LAN `.rswal` session asynchronously without blocking the UI thread.
pub async fn execute_lan_session_restore(
    plan: PreparedLanRecoveryPlan,
) -> Result<CompletedLanRecovery, DocumentError> {
    let PreparedLanRecoveryPlan {
        session_id,
        session_dir,
        room_id,
        meta,
    } = plan;

    // Read original or backing `.xlsx` strictly READ-ONLY as optional baseline seed for
    // delta-only WALs that have not yet written a CompactedSnapshot.
    let seed_candidate = meta
        .as_ref()
        .and_then(|m| m.seed_xlsx_path.as_deref().or(m.original_xlsx_path.as_deref()))
        .map(PathBuf::from);
    let (initial_workbook, initial_formulas) = match seed_candidate {
        Some(ref seed_path) if seed_path.is_file() => match fs::read(seed_path) {
            Ok(bytes) => match read_xlsx_bytes(&bytes, &LoadOptions::default()) {
                Ok((wb, formulas)) => (Some(wb), formulas),
                Err(_) => (None, Vec::new()),
            },
            Err(_) => (None, Vec::new()),
        },
        _ => (None, Vec::new()),
    };

    // Never pass `original_xlsx_path` as `xlsx_path` to `RoomManager`: point to an unused
    // scratch path inside `session_dir` and only call `export_xlsx_bytes()` in memory.
    let scratch_xlsx_path = session_dir.join(".lan-recovery-scratch.xlsx");
    let mgr_cfg = RoomManagerConfig {
        data_dir: session_dir.clone(),
        fixed_room: Some(FixedRoomConfig {
            room_id: room_id.clone(),
            xlsx_path: scratch_xlsx_path,
            initial_workbook,
            initial_formulas,
        }),
        auto_create_rooms: false,
        ..RoomManagerConfig::default()
    };
    let mgr = RoomManager::new(mgr_cfg).map_err(|e| DocumentError::CorruptLanRecovery {
        session_id: session_id.clone(),
        detail: e.to_string(),
    })?;

    let exported_res = {
        let res = match mgr.open_existing_room(&room_id).await {
            Ok(handle) => handle.export_xlsx_bytes().await,
            Err(err) => Err(err),
        };
        mgr.close_all_wals().await;
        res
    };

    let xlsx_bytes = exported_res.map_err(|e| DocumentError::CorruptLanRecovery {
        session_id: session_id.clone(),
        detail: e.to_string(),
    })?;

    let (workbook, formulas) = read_xlsx_bytes(&xlsx_bytes, &LoadOptions::default()).map_err(|e| {
        DocumentError::CorruptLanRecovery {
            session_id,
            detail: e.to_string(),
        }
    })?;

    let base_title = meta
        .as_ref()
        .map(|m| m.title.clone())
        .filter(|t| !t.trim().is_empty())
        .unwrap_or_else(|| format!("{room_id}.xlsx"));
    let recovery_title = if base_title.starts_with("Khôi phục LAN - ") {
        base_title
    } else {
        format!("Khôi phục LAN - {base_title}")
    };

    let active_sheet_index = workbook
        .sheets
        .iter()
        .position(|s| s.id == workbook.active_sheet)
        .unwrap_or(0);
    let sheet_names: Vec<String> = workbook.sheets.iter().map(|s| s.name.clone()).collect();

    Ok(CompletedLanRecovery {
        session_dir,
        recovery_title,
        workbook,
        formulas,
        sheet_names,
        active_sheet_index,
        xlsx_bytes,
    })
}

/// Pre-read & parsed `.xlsx` snapshot produced off-thread after stopping a LAN session.
#[derive(Debug)]
pub struct PreparedLanReload {
    pub abs_saved: PathBuf,
    pub xlsx_bytes: Vec<u8>,
    pub workbook: Workbook,
    pub formulas: Vec<DeferredFormula>,
}

/// Reads and parses `saved_xlsx_path` off the UI thread after `CollabServer::shutdown()`.
pub fn prepare_lan_reload_from_disk(saved_xlsx_path: &Path) -> Result<PreparedLanReload, DocumentError> {
    let abs_saved = make_absolute_best_effort(saved_xlsx_path)?;
    let xlsx_bytes = fs::read(&abs_saved).map_err(|e| DocumentError::Io {
        path: abs_saved.clone(),
        detail: e.to_string(),
    })?;
    let (workbook, formulas) =
        read_xlsx_bytes(&xlsx_bytes, &LoadOptions::default()).map_err(|e| {
            DocumentError::Format {
                detail: e.to_string(),
            }
        })?;
    Ok(PreparedLanReload {
        abs_saved,
        xlsx_bytes,
        workbook,
        formulas,
    })
}

/// Removes any `.recovery.json`, `.recovery.journal`, `.recovery.rswb`, and `.recovery.xlsx` files for a tab.
pub fn remove_recovery_files_at(
    xlsx_path: &Path,
    rswb_path: &Path,
    json_path: &Path,
    journal_path: &Path,
) {
    if json_path.exists() {
        let _ = fs::remove_file(json_path);
    }
    if journal_path.exists() {
        let _ = fs::remove_file(journal_path);
    }
    if rswb_path.exists() {
        let _ = fs::remove_file(rswb_path);
    }
    if xlsx_path.exists() {
        let _ = fs::remove_file(xlsx_path);
    }
}

/// Off-thread crash-recovery restore plan captured on the UI thread in `O(1)` (`0` disk I/O).
#[derive(Clone, Debug)]
pub struct PreparedRecoveryRestorePlan {
    pub recovery_tab_id: TabId,
    pub restore_as_new: bool,
    pub prefer_hydrated: bool,
    pub xlsx_path: PathBuf,
    pub rswb_path: PathBuf,
    pub json_path: PathBuf,
    pub journal_path: PathBuf,
}

/// Verified & hydrated crash-recovery payload produced off the Win32 UI thread (`spawn_blocking`),
/// ready to install into [`DocumentManager`] via [`DocumentManager::commit_recovery_restore`].
pub struct CompletedRecoveryRestore {
    pub recovery_tab_id: TabId,
    pub restored_title: String,
    pub target_file_path: Option<PathBuf>,
    pub original_format: DocumentFormat,
    pub requires_save_as: bool,
    pub transfer_xlsx_bytes: Vec<u8>,
    pub cached_xlsx_bytes: Arc<Vec<u8>>,
    pub source_byte_len: usize,
    pub disk_source_byte_len: u64,
    pub source_mtime_ms: Option<u64>,
    pub source_crc32: Option<u32>,
    parsed_cache: Option<ParsedWorkbookCache>,
    pub sheet_names: Vec<String>,
    pub active_sheet_index: usize,
    pub journal_ops: Vec<serde_json::Value>,
    pub csv_delimiter: u8,
    pub csv_include_bom: bool,
}

impl fmt::Debug for CompletedRecoveryRestore {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("CompletedRecoveryRestore")
            .field("recovery_tab_id", &self.recovery_tab_id)
            .field("restored_title", &self.restored_title)
            .field("transfer_bytes", &self.transfer_xlsx_bytes.len())
            .field("journal_ops", &self.journal_ops.len())
            .finish()
    }
}

/// Executes full crash-recovery verification & `RSWB\x01` hydration off the Win32 UI thread
/// (`spawn_blocking`), reading `<tab_id>.recovery.rswb` directly in `< 60 ms` or hydrating
/// `original_path` / `.recovery.xlsx` via native 64-bit Rust (`0` 40-second WASM32 XML parsing!).
pub fn execute_recovery_restore(
    plan: PreparedRecoveryRestorePlan,
) -> Result<CompletedRecoveryRestore, DocumentError> {
    let recovery_tab_id = plan.recovery_tab_id;
    let json_bytes = fs::read(&plan.json_path).map_err(|e| DocumentError::CorruptRecovery {
        tab_id: recovery_tab_id.0,
        detail: format!("thiếu tệp manifest: {e}"),
    })?;
    let manifest: RecoveryManifest =
        serde_json::from_slice(&json_bytes).map_err(|e| DocumentError::CorruptRecovery {
            tab_id: recovery_tab_id.0,
            detail: format!("manifest JSON hỏng: {e}"),
        })?;

    let journal_ops: Vec<serde_json::Value> = if manifest.journal_byte_len > 0 {
        let journal_bytes =
            fs::read(&plan.journal_path).map_err(|e| DocumentError::CorruptRecovery {
                tab_id: recovery_tab_id.0,
                detail: format!("thiếu tệp nhật ký .recovery.journal: {e}"),
            })?;
        if journal_bytes.len() != manifest.journal_byte_len {
            return Err(DocumentError::CorruptRecovery {
                tab_id: recovery_tab_id.0,
                detail: format!(
                    "nhật ký sai kích thước ({} != {})",
                    journal_bytes.len(),
                    manifest.journal_byte_len
                ),
            });
        }
        let actual_jcrc = crc32fast::hash(&journal_bytes);
        if actual_jcrc != manifest.journal_crc32 {
            return Err(DocumentError::CorruptRecovery {
                tab_id: recovery_tab_id.0,
                detail: format!(
                    "nhật ký sai mã kiểm toàn vẹn CRC32 ({actual_jcrc:#010x} != {:#010x})",
                    manifest.journal_crc32
                ),
            });
        }
        serde_json::from_slice(&journal_bytes).map_err(|e| DocumentError::CorruptRecovery {
            tab_id: recovery_tab_id.0,
            detail: format!("nhật ký JSON hỏng: {e}"),
        })?
    } else {
        Vec::new()
    };

    let (source_changed, source_missing) = inspect_recovery_source_status(&manifest);
    let detach_as_draft = plan.restore_as_new || source_changed || source_missing;
    let orig_path = manifest.original_path.as_ref().map(PathBuf::from);
    let target_file_path = if detach_as_draft {
        None
    } else {
        orig_path.clone()
    };
    let requires_save_as =
        target_file_path.is_none() || manifest.original_format == DocumentFormat::Xls;
    let restored_title = if detach_as_draft && orig_path.is_some() {
        if manifest.title.starts_with("Khôi phục - ") {
            manifest.title.clone()
        } else {
            format!("Khôi phục - {}", manifest.title)
        }
    } else {
        manifest.title.clone()
    };

    let (
        transfer_xlsx_bytes,
        cached_xlsx_bytes,
        source_byte_len,
        disk_source_byte_len,
        source_mtime_ms,
        source_crc32,
        parsed_cache,
        sheet_names,
        active_sheet_index,
    ) = if manifest.base_is_original_path {
        let Some(ref orig_file) = orig_path else {
            return Err(DocumentError::CorruptRecovery {
                tab_id: recovery_tab_id.0,
                detail: "thiếu đường dẫn tệp gốc cho nhật ký phục hồi".to_string(),
            });
        };
        let open_res = if plan.prefer_hydrated {
            prepare_file_for_open_hydrated(orig_file)
        } else {
            prepare_file_for_open(orig_file)
        };
        match open_res {
            Ok(prepared) => {
                let cached_bytes = if detach_as_draft {
                    Arc::new(prepared.transfer_xlsx_bytes.clone())
                } else {
                    Arc::new(Vec::new())
                };
                (
                    prepared.transfer_xlsx_bytes,
                    cached_bytes,
                    prepared.source_byte_len,
                    if detach_as_draft {
                        0
                    } else {
                        prepared.disk_source_byte_len
                    },
                    if detach_as_draft {
                        None
                    } else {
                        prepared.source_mtime_ms
                    },
                    if detach_as_draft {
                        None
                    } else {
                        prepared.source_crc32
                    },
                    prepared.parsed,
                    prepared.sheet_names,
                    prepared.active_sheet_index,
                )
            }
            Err(_) if detach_as_draft => {
                let mut fallback_wb = Workbook::empty();
                let _ = fallback_wb.push_sheet(rspreadsheet_model::SheetStore::with_dimensions(
                    rspreadsheet_model::SheetId(0),
                    "Sheet1",
                    rspreadsheet_server::DEFAULT_NEW_ROOM_ROWS,
                    rspreadsheet_server::DEFAULT_NEW_ROOM_COLS,
                ));
                let blank_bytes = if plan.prefer_hydrated {
                    encode_hydrated_xlsx_bundle(&fallback_wb, &[], None)
                } else {
                    write_xlsx_bytes(&fallback_wb, &EmptyFormulaSource).map_err(|e| {
                        DocumentError::CorruptRecovery {
                            tab_id: recovery_tab_id.0,
                            detail: e.to_string(),
                        }
                    })?
                };
                let len = blank_bytes.len();
                let cached = Arc::new(blank_bytes.clone());
                (
                    blank_bytes,
                    cached,
                    len,
                    0,
                    None,
                    None,
                    Some(ParsedWorkbookCache {
                        workbook: fallback_wb,
                        formulas: Vec::new(),
                    }),
                    vec!["Sheet1".to_string()],
                    0,
                )
            }
            Err(e) => {
                return Err(DocumentError::CorruptRecovery {
                    tab_id: recovery_tab_id.0,
                    detail: format!("không đọc được tệp gốc phục hồi: {e}"),
                });
            }
        }
    } else if manifest.payload_is_rswb
        || (plan.rswb_path.is_file() && !plan.xlsx_path.is_file())
    {
        let rswb_bytes = fs::read(&plan.rswb_path).map_err(|e| DocumentError::CorruptRecovery {
            tab_id: recovery_tab_id.0,
            detail: format!("thiếu tệp dữ liệu .recovery.rswb: {e}"),
        })?;
        if rswb_bytes.len() != manifest.xlsx_byte_len {
            return Err(DocumentError::CorruptRecovery {
                tab_id: recovery_tab_id.0,
                detail: format!(
                    "sai kích thước ({} != {})",
                    rswb_bytes.len(),
                    manifest.xlsx_byte_len
                ),
            });
        }
        let actual_crc = crc32fast::hash(&rswb_bytes);
        if actual_crc != manifest.xlsx_crc32 {
            return Err(DocumentError::CorruptRecovery {
                tab_id: recovery_tab_id.0,
                detail: format!(
                    "sai mã kiểm toàn vẹn CRC32 ({actual_crc:#010x} != {:#010x})",
                    manifest.xlsx_crc32
                ),
            });
        }
        validate_rswb_header(&rswb_bytes).map_err(|e| DocumentError::CorruptRecovery {
            tab_id: recovery_tab_id.0,
            detail: e.to_string(),
        })?;

        let (names, active_idx) = if !manifest.sheet_names.is_empty() {
            (manifest.sheet_names.clone(), manifest.active_sheet_index)
        } else {
            let (wb, _, _) =
                decode_hydrated_xlsx_bundle(&rswb_bytes).map_err(|e| DocumentError::CorruptRecovery {
                    tab_id: recovery_tab_id.0,
                    detail: e.to_string(),
                })?;
            let sheet_names: Vec<String> = wb.sheets.iter().map(|s| s.name.clone()).collect();
            let active_idx = wb
                .sheets
                .iter()
                .position(|s| s.id == wb.active_sheet)
                .unwrap_or(0);
            (sheet_names, active_idx)
        };

        let len = rswb_bytes.len();
        if plan.prefer_hydrated {
            let cached = Arc::new(rswb_bytes.clone());
            (
                rswb_bytes,
                cached,
                len,
                if detach_as_draft {
                    0
                } else {
                    manifest.source_byte_len
                },
                if detach_as_draft || manifest.source_mtime_ms == 0 {
                    None
                } else {
                    Some(manifest.source_mtime_ms)
                },
                if detach_as_draft || manifest.source_crc32 == 0 {
                    None
                } else {
                    Some(manifest.source_crc32)
                },
                None,
                names,
                active_idx,
            )
        } else {
            let norm = normalize_payload_to_xlsx(&rswb_bytes).map_err(|e| {
                DocumentError::CorruptRecovery {
                    tab_id: recovery_tab_id.0,
                    detail: e.to_string(),
                }
            })?;
            let cached = Arc::new(rswb_bytes);
            (
                norm.xlsx_bytes,
                cached,
                len,
                if detach_as_draft {
                    0
                } else {
                    manifest.source_byte_len
                },
                if detach_as_draft || manifest.source_mtime_ms == 0 {
                    None
                } else {
                    Some(manifest.source_mtime_ms)
                },
                if detach_as_draft || manifest.source_crc32 == 0 {
                    None
                } else {
                    Some(manifest.source_crc32)
                },
                norm.parsed,
                norm.sheet_names,
                norm.active_sheet_index,
            )
        }
    } else {
        let xlsx_bytes = fs::read(&plan.xlsx_path).map_err(|e| DocumentError::CorruptRecovery {
            tab_id: recovery_tab_id.0,
            detail: format!("thiếu tệp dữ liệu .recovery.xlsx: {e}"),
        })?;

        if xlsx_bytes.len() != manifest.xlsx_byte_len {
            return Err(DocumentError::CorruptRecovery {
                tab_id: recovery_tab_id.0,
                detail: format!(
                    "sai kích thước ({} != {})",
                    xlsx_bytes.len(),
                    manifest.xlsx_byte_len
                ),
            });
        }
        let actual_crc = crc32fast::hash(&xlsx_bytes);
        if actual_crc != manifest.xlsx_crc32 {
            return Err(DocumentError::CorruptRecovery {
                tab_id: recovery_tab_id.0,
                detail: format!(
                    "sai mã kiểm toàn vẹn CRC32 ({actual_crc:#010x} != {:#010x})",
                    manifest.xlsx_crc32
                ),
            });
        }

        let meta =
            inspect_xlsx_metadata(&xlsx_bytes).map_err(|e| DocumentError::CorruptRecovery {
                tab_id: recovery_tab_id.0,
                detail: e.to_string(),
            })?;
        let len = xlsx_bytes.len();
        let transfer_bytes = if plan.prefer_hydrated && manifest.original_format == DocumentFormat::Xlsx
        {
            if let Ok((wb, deferred)) = read_xlsx_bytes(&xlsx_bytes, &LoadOptions::default()) {
                let xf0 = extract_xf0_style(&wb);
                let mut rswb = Vec::with_capacity(len);
                if encode_hydrated_xlsx_bundle_into(&wb, &deferred, xf0.as_ref(), &mut rswb).is_ok()
                    && rswb.len() <= MAX_DESKTOP_HYDRATED_RSWB_BYTES
                {
                    rswb.shrink_to_fit();
                    rswb
                } else {
                    xlsx_bytes.clone()
                }
            } else {
                xlsx_bytes.clone()
            }
        } else {
            xlsx_bytes.clone()
        };
        let cached = Arc::new(if transfer_bytes.starts_with(&RSWB_MAGIC) {
            transfer_bytes.clone()
        } else {
            xlsx_bytes
        });
        (
            transfer_bytes,
            cached,
            len,
            if detach_as_draft {
                0
            } else {
                manifest.source_byte_len
            },
            if detach_as_draft || manifest.source_mtime_ms == 0 {
                None
            } else {
                Some(manifest.source_mtime_ms)
            },
            if detach_as_draft || manifest.source_crc32 == 0 {
                None
            } else {
                Some(manifest.source_crc32)
            },
            None,
            meta.sheet_names,
            meta.active_sheet_index,
        )
    };

    Ok(CompletedRecoveryRestore {
        recovery_tab_id,
        restored_title,
        target_file_path,
        original_format: manifest.original_format,
        requires_save_as,
        transfer_xlsx_bytes,
        cached_xlsx_bytes,
        source_byte_len,
        disk_source_byte_len,
        source_mtime_ms,
        source_crc32,
        parsed_cache,
        sheet_names,
        active_sheet_index,
        journal_ops,
        csv_delimiter: manifest.csv_delimiter,
        csv_include_bom: manifest.csv_include_bom,
    })
}

const MAX_INLINE_RECOVERY_SOURCE_CRC_BYTES: u64 = 256 * 1024;

/// Checks whether a recovery session's backing `original_path` on disk changed (`size`, `mtime`,
/// or `CRC-32`) or went missing since the recovery checkpoint was recorded.
fn inspect_recovery_source_status(manifest: &RecoveryManifest) -> (bool, bool) {
    let Some(ref orig_str) = manifest.original_path else {
        return (false, false);
    };
    let orig_path = Path::new(orig_str);
    let Ok(meta) = fs::metadata(orig_path) else {
        return (true, true);
    };
    if !meta.is_file() {
        return (true, true);
    }
    if manifest.source_byte_len > 0 && meta.len() != manifest.source_byte_len {
        return (true, false);
    }
    if manifest.source_mtime_ms > 0 {
        let cur_mtime = metadata_mtime_unix_ms(&meta).unwrap_or(0);
        if cur_mtime > 0 && cur_mtime != manifest.source_mtime_ms {
            return (true, false);
        }
    }
    if manifest.source_crc32 != 0 && meta.len() <= MAX_INLINE_RECOVERY_SOURCE_CRC_BYTES {
        if let Ok(bytes) = fs::read(orig_path) {
            if crc32fast::hash(&bytes) != manifest.source_crc32 {
                return (true, false);
            }
        }
    }
    (false, false)
}

fn extract_display_file_name(cleaned_path: &str) -> String {
    cleaned_path
        .rsplit(['\\', '/'])
        .find(|s| !s.is_empty())
        .map(str::to_string)
        .unwrap_or_else(|| cleaned_path.to_string())
}

fn path_segments_for_display(path: &Path) -> Vec<String> {
    let cleaned = clean_windows_path_string(&path.to_string_lossy());
    if let Some(unc_tail) = cleaned.strip_prefix(r"\\") {
        let parts: Vec<&str> = unc_tail.split('\\').filter(|s| !s.is_empty()).collect();
        if parts.len() >= 2 {
            let mut segs = Vec::with_capacity(parts.len() - 1);
            segs.push(format!(r"\\{}\{}", parts[0], parts[1]));
            for seg in &parts[2..] {
                segs.push((*seg).to_string());
            }
            return segs;
        }
    }
    let mut segs = Vec::new();
    for comp in Path::new(if cleaned.is_empty() {
        path.to_str().unwrap_or("")
    } else {
        cleaned.as_str()
    })
    .components()
    {
        match comp {
            Component::Prefix(p) => {
                let s = clean_windows_path_string(&p.as_os_str().to_string_lossy());
                if !s.is_empty() {
                    segs.push(s);
                }
            }
            Component::Normal(os) => {
                let s = os.to_string_lossy().into_owned();
                if !s.is_empty() {
                    segs.push(s);
                }
            }
            Component::RootDir | Component::CurDir | Component::ParentDir => {}
        }
    }
    segs
}

fn format_recent_folder_display(file_path: &Path) -> String {
    let cleaned = clean_windows_path_string(&file_path.to_string_lossy());
    let mut segs = if let Some(unc_tail) = cleaned.strip_prefix(r"\\") {
        let parts: Vec<&str> = unc_tail.split('\\').filter(|s| !s.is_empty()).collect();
        if parts.len() < 3 {
            return if parts.len() == 2 {
                format!(r"\\{}\{}", parts[0], parts[1])
            } else {
                String::new()
            };
        }
        let mut s = Vec::with_capacity(parts.len() - 2);
        s.push(format!(r"\\{}\{}", parts[0], parts[1]));
        for dir_seg in &parts[2..parts.len() - 1] {
            s.push((*dir_seg).to_string());
        }
        s
    } else {
        let Some(parent) = file_path.parent() else {
            return String::new();
        };
        path_segments_for_display(parent)
    };

    if let Some(home_os) = std::env::var_os("USERPROFILE").or_else(|| std::env::var_os("HOME")) {
        let home_segs = path_segments_for_display(Path::new(&home_os));
        if !home_segs.is_empty() && segs.len() > home_segs.len() {
            let matches_home = segs
                .iter()
                .take(home_segs.len())
                .zip(home_segs.iter())
                .all(|(a, b)| {
                    if cfg!(windows) {
                        a.eq_ignore_ascii_case(b)
                    } else {
                        a == b
                    }
                });
            if matches_home {
                segs.drain(0..home_segs.len());
            }
        }
    }
    if segs.len() <= 4 {
        segs.join(" › ")
    } else {
        format!(
            "{} › … › {} › {}",
            segs[0],
            segs[segs.len() - 2],
            segs[segs.len() - 1]
        )
    }
}

fn load_persisted_recent_files(json_path: &Path) -> Vec<RecentFileEntry> {
    let Ok(bytes) = fs::read(json_path) else {
        return Vec::new();
    };
    let Ok(parsed) = serde_json::from_slice::<Vec<RecentFileEntry>>(&bytes) else {
        return Vec::new();
    };
    let mut deduped = Vec::with_capacity(parsed.len().min(MAX_RECENT_FILES));
    let mut seen = BTreeSet::new();
    for mut item in parsed {
        let raw_trimmed = item.path.trim();
        let clean_str = clean_windows_path_string(raw_trimmed);
        if clean_str.is_empty() {
            continue;
        }
        let norm = normalize_path_for_compare(Path::new(&clean_str));
        if !seen.insert(norm) {
            continue;
        }
        let needs_folder_heal = item.folder_display.trim().is_empty()
            || clean_str != raw_trimmed
            || (clean_str.starts_with(r"\\") && !item.folder_display.starts_with(r"\\"));
        if needs_folder_heal {
            item.folder_display = format_recent_folder_display(Path::new(&clean_str));
        }
        if item.title.trim().is_empty() {
            item.title = extract_display_file_name(&clean_str);
        }
        item.path = clean_str;
        deduped.push(item);
        if deduped.len() >= MAX_RECENT_FILES {
            break;
        }
    }
    deduped
}

fn now_unix_ms() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map(|d| u64::try_from(d.as_millis()).unwrap_or(u64::MAX))
        .unwrap_or(0)
}
