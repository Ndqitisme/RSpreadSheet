//! 1-Click Embedded LAN Collaboration Server (`DesktopLanShare`) wrapping `rspreadsheet_server::CollabServer`,
//! plus a pure-Rust ISO/IEC 18004 QR Code vector SVG generator.
//!
//! Security & lifecycle guarantees:
//! - **OFF by default:** 0 open TCP ports and 0 background server tasks during single-user spreadsheet work.
//! - **1-Click Start:** Binds an ephemeral or user-configured port, generates a fresh 6-digit CSPRNG PIN,
//!   auto-detects the primary LAN IPv4 address, renders a scannable SVG QR code, and hosts the fixed
//!   workbook room (`RSWS v1` CRDT + WAL durability).
//! - **Clean Stop / App Exit:** Drains active WebSocket peers (`Close 1001`), flushes `.rswal`, performs
//!   an atomic `.xlsx` save to disk, and releases all OS ports and file locks with zero zombie tasks.

use std::fmt;
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};
use std::sync::{Arc, Mutex as StdMutex};

use rspreadsheet_model::Workbook;
use rspreadsheet_server::{
    AtomicSaveReport, CollabServer, FixedRoomConfig, RoomManagerConfig, RunningServer,
    ServerConfig, detect_primary_lan_ipv4, validate_room_id,
};
use rspreadsheet_xlsx::DeferredFormula;
use serde::{Deserialize, Serialize};

use crate::document_manager::{acquire_lan_session_lock, validate_persistent_app_dir};

/// Pair of browser HTTP URL and binary `RSWS v1` WebSocket URL for a shared room.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LanEndpointPair {
    pub http_url: String,
    pub ws_url: String,
}

/// Public snapshot of the Desktop LAN collaboration server state sent to the UI modal.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LanShareStatus {
    pub active: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub tab_id: Option<u64>,
    pub room_id: Option<String>,
    pub pin: Option<String>,
    pub bind_addr: Option<String>,
    pub primary_http_url: Option<String>,
    pub primary_ws_url: Option<String>,
    pub local_ws_url: Option<String>,
    pub endpoints: Vec<LanEndpointPair>,
    pub qr_svg: Option<String>,
    pub active_peers: usize,
    pub xlsx_path: Option<String>,
}

impl LanShareStatus {
    pub const fn inactive() -> Self {
        Self {
            active: false,
            tab_id: None,
            room_id: None,
            pin: None,
            bind_addr: None,
            primary_http_url: None,
            primary_ws_url: None,
            local_ws_url: None,
            endpoints: Vec::new(),
            qr_svg: None,
            active_peers: 0,
            xlsx_path: None,
        }
    }
}

/// Parameters for launching a 1-click LAN collaboration session from `apps/desktop`.
#[derive(Clone, Debug)]
pub struct LanShareStartOptions {
    /// Bind address (`0.0.0.0:0` for real LAN sharing, `127.0.0.1:0` for local loopback tests).
    pub bind_addr: SocketAddr,
    /// Persistent WAL directory (`%LOCALAPPDATA%\RSpreadsheet\lan-collab\<session>`; `%TEMP%` rejected!).
    pub data_dir: PathBuf,
    /// Validated room slug (`[a-zA-Z0-9_-]{1,64}`).
    pub room_id: String,
    /// Target `.xlsx` file path on disk to load/persist atomically.
    pub xlsx_path: PathBuf,
    /// Optional current in-memory [`Workbook`] snapshot from the active tab.
    pub initial_workbook: Option<Workbook>,
    /// Optional deferred formulas accompanying `initial_workbook`.
    pub initial_formulas: Vec<DeferredFormula>,
    /// Optional static web UI directory (`ui/`) so colleagues can join directly via browser.
    pub static_dir: Option<PathBuf>,
    /// Periodic atomic auto-save interval in seconds (`30` default).
    pub save_interval_secs: u64,
    /// Room timezone offset in minutes relative to UTC (`-720..=840`; default `0` = UTC).
    pub room_timezone_offset_minutes: i32,
}

impl LanShareStartOptions {
    pub fn for_lan_workbook(
        data_dir: PathBuf,
        room_id: impl Into<String>,
        xlsx_path: PathBuf,
    ) -> Self {
        Self {
            bind_addr: SocketAddr::new(IpAddr::V4(Ipv4Addr::UNSPECIFIED), 0),
            data_dir,
            room_id: room_id.into(),
            xlsx_path,
            initial_workbook: None,
            initial_formulas: Vec::new(),
            static_dir: None,
            save_interval_secs: 30,
            room_timezone_offset_minutes: 0,
        }
    }
}

/// Actionable errors from [`DesktopLanShare`].
#[derive(Debug)]
pub enum LanShareError {
    ForbiddenTempDir(String),
    InvalidRoomId(String),
    QrEncode(String),
    Server(String),
}

impl fmt::Display for LanShareError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match self {
            Self::ForbiddenTempDir(msg) => write!(f, "{msg}"),
            Self::InvalidRoomId(msg) => {
                write!(f, "Mã phòng chia sẻ LAN không hợp lệ: {msg}")
            }
            Self::QrEncode(msg) => write!(f, "Không tạo được mã QR chia sẻ LAN: {msg}"),
            Self::Server(msg) => {
                write!(f, "Không khởi động/dừng được máy chủ cộng tác LAN: {msg}")
            }
        }
    }
}

impl std::error::Error for LanShareError {}

struct ActiveLanSession {
    server: RunningServer,
    tab_id: Option<u64>,
    room_id: String,
    pin: String,
    xlsx_path: PathBuf,
    data_dir: PathBuf,
    qr_svg: String,
    _session_lock: Option<std::fs::File>,
}

#[derive(Clone, Default)]
struct LanShareSummary {
    active: bool,
    tab_id: Option<u64>,
    xlsx_path: Option<PathBuf>,
    data_dir: Option<PathBuf>,
    local_addr: Option<SocketAddr>,
    last_status: Option<LanShareStatus>,
}

/// Lifecycle controller for the embedded Desktop LAN collaboration server (OFF by default).
///
/// Cloneable handle backed by an async `tokio::sync::Mutex` plus a lock-free/instant summary
/// snapshot so GUI callers can spawn `start`/`stop`/`status` asynchronously on Tokio without ever
/// blocking the Win32 event loop thread.
#[derive(Clone)]
pub struct DesktopLanShare {
    active: Arc<tokio::sync::Mutex<Option<ActiveLanSession>>>,
    summary: Arc<StdMutex<LanShareSummary>>,
}

impl Default for DesktopLanShare {
    fn default() -> Self {
        Self::new()
    }
}

/// Result returned when stopping an active LAN session together with its stopped target metadata.
#[derive(Debug)]
pub struct StoppedLanSession {
    pub prev_target: Option<(Option<u64>, PathBuf)>,
    pub prev_wal_dir: Option<PathBuf>,
    pub reports: Vec<AtomicSaveReport>,
}

impl DesktopLanShare {
    /// Creates a new [`DesktopLanShare`] in the default **OFF** state (0 sockets bound).
    pub fn new() -> Self {
        Self {
            active: Arc::new(tokio::sync::Mutex::new(None)),
            summary: Arc::new(StdMutex::new(LanShareSummary::default())),
        }
    }

    /// Returns `true` iff the embedded LAN server is currently listening.
    #[inline]
    pub fn is_running(&self) -> bool {
        self.summary
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .active
    }

    /// Bound local socket address when running (`None` when OFF).
    pub fn local_addr(&self) -> Option<SocketAddr> {
        self.summary
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .local_addr
    }

    /// Returns the associated Desktop `tab_id` and backing `.xlsx` file path for the currently
    /// active LAN collaboration session (so `IpcRouter` can reload merged colleague edits on stop).
    pub fn active_session_target(&self) -> Option<(Option<u64>, PathBuf)> {
        let s = self.summary.lock().unwrap_or_else(|e| e.into_inner());
        if !s.active {
            return None;
        }
        s.xlsx_path.clone().map(|p| (s.tab_id, p))
    }

    /// Returns the WAL directory of the currently active LAN collaboration session, if running.
    pub fn active_session_wal_dir(&self) -> Option<PathBuf> {
        let s = self.summary.lock().unwrap_or_else(|e| e.into_inner());
        if !s.active {
            return None;
        }
        s.data_dir.clone()
    }

    /// Returns the most recently observed status snapshot without awaiting or blocking.
    pub fn cached_status(&self) -> LanShareStatus {
        let s = self.summary.lock().unwrap_or_else(|e| e.into_inner());
        if !s.active {
            return LanShareStatus::inactive();
        }
        s.last_status
            .clone()
            .unwrap_or_else(LanShareStatus::inactive)
    }

    async fn build_session_status(sess: &ActiveLanSession) -> LanShareStatus {
        let pairs: Vec<LanEndpointPair> = sess
            .server
            .share_urls(&sess.room_id)
            .into_iter()
            .map(|(http_url, ws_url)| LanEndpointPair { http_url, ws_url })
            .collect();

        let primary_http = pairs.first().map(|p| p.http_url.clone());
        let primary_ws = pairs.first().map(|p| p.ws_url.clone());
        let port = sess.server.local_addr().port();
        let local_ws = Some(format!("ws://127.0.0.1:{port}/ws/{}", sess.room_id));

        let active_peers = match sess
            .server
            .room_manager()
            .open_existing_room(&sess.room_id)
            .await
        {
            Ok(handle) => handle.info_snapshot().await.active_peers,
            Err(_) => 0,
        };

        LanShareStatus {
            active: true,
            tab_id: sess.tab_id,
            room_id: Some(sess.room_id.clone()),
            pin: Some(sess.pin.clone()),
            bind_addr: Some(sess.server.local_addr().to_string()),
            primary_http_url: primary_http,
            primary_ws_url: primary_ws,
            local_ws_url: local_ws,
            endpoints: pairs,
            qr_svg: Some(sess.qr_svg.clone()),
            active_peers,
            xlsx_path: Some(sess.xlsx_path.to_string_lossy().into_owned()),
        }
    }

    fn clear_summary(&self) {
        let mut s = self.summary.lock().unwrap_or_else(|e| e.into_inner());
        *s = LanShareSummary::default();
    }

    /// Returns a live status snapshot (including real-time connected peer count).
    pub async fn status(&self) -> LanShareStatus {
        let guard = self.active.lock().await;
        let Some(ref sess) = *guard else {
            self.clear_summary();
            return LanShareStatus::inactive();
        };
        let st = Self::build_session_status(sess).await;
        {
            let mut s = self.summary.lock().unwrap_or_else(|e| e.into_inner());
            s.last_status = Some(st.clone());
        }
        st
    }

    /// Starts (or restarts) 1-click LAN sharing with a fresh 6-digit CSPRNG PIN and QR code SVG.
    pub async fn start(
        &mut self,
        opts: LanShareStartOptions,
    ) -> Result<LanShareStatus, LanShareError> {
        self.start_for_tab(None, opts).await
    }

    /// Starts 1-click LAN sharing linked to a specific Desktop `tab_id` so stopping LAN share
    /// reloads the atomically persisted `.xlsx` snapshot back into `DocumentManager`.
    pub async fn start_for_tab(
        &mut self,
        tab_id: Option<u64>,
        opts: LanShareStartOptions,
    ) -> Result<LanShareStatus, LanShareError> {
        let (status, _) = self.start_for_tab_replacing(tab_id, opts).await?;
        Ok(status)
    }

    /// Atomically stops any previous session (returning its stopped target/WAL metadata if one was
    /// running) and starts a new 1-click LAN session linked to `tab_id`.
    pub async fn start_for_tab_replacing(
        &mut self,
        tab_id: Option<u64>,
        opts: LanShareStartOptions,
    ) -> Result<(LanShareStatus, Option<StoppedLanSession>), LanShareError> {
        // Validate `data_dir` strictly against `%TEMP%` BEFORE stopping any running session
        // or opening sockets.
        let validated_data_dir = validate_persistent_app_dir(&opts.data_dir)
            .map_err(|e| LanShareError::ForbiddenTempDir(e.to_string()))?;

        validate_room_id(&opts.room_id)
            .map_err(|e| LanShareError::InvalidRoomId(e.to_string()))?;

        let mut guard = self.active.lock().await;
        let prev_stopped = if let Some(prev) = guard.take() {
            self.clear_summary();
            let prev_target = Some((prev.tab_id, prev.xlsx_path));
            let prev_wal_dir = Some(prev.data_dir);
            match prev.server.shutdown().await {
                Ok(reports) => Some(StoppedLanSession {
                    prev_target,
                    prev_wal_dir,
                    reports,
                }),
                Err(_) => None,
            }
        } else {
            None
        };

        std::fs::create_dir_all(&validated_data_dir)
            .map_err(|e| LanShareError::Server(format!("cannot create LAN WAL dir: {e}")))?;
        let session_lock = Some(acquire_lan_session_lock(&validated_data_dir).ok_or_else(|| {
            LanShareError::Server(format!(
                "cannot acquire LAN session lock in {}",
                validated_data_dir.display()
            ))
        })?);

        let (mut cfg, pin) = ServerConfig::with_generated_pin()
            .map_err(|e| LanShareError::Server(e.to_string()))?;
        cfg.bind_addr = opts.bind_addr;
        cfg.save_interval_secs = opts.save_interval_secs;
        cfg.static_dir = select_isolated_static_dir(
            opts.static_dir.as_deref(),
            &validated_data_dir,
            &opts.xlsx_path,
        );

        let room_id = opts.room_id.clone();
        let session_data_dir = validated_data_dir.clone();
        cfg.rooms = RoomManagerConfig {
            data_dir: validated_data_dir,
            fixed_room: Some(FixedRoomConfig {
                room_id: room_id.clone(),
                xlsx_path: opts.xlsx_path.clone(),
                initial_workbook: opts.initial_workbook,
                initial_formulas: opts.initial_formulas,
            }),
            auto_create_rooms: false,
            room_timezone_offset_minutes: opts.room_timezone_offset_minutes,
            ..RoomManagerConfig::default()
        };

        let server = CollabServer::start(cfg)
            .await
            .map_err(|e| LanShareError::Server(e.to_string()))?;

        let share_urls = server.share_urls(&room_id);
        let qr_target = share_urls
            .first()
            .map(|(http, _)| http.as_str())
            .unwrap_or("http://127.0.0.1");
        let qr_svg = generate_qr_svg(qr_target)?;
        let bound_addr = server.local_addr();

        let sess = ActiveLanSession {
            server,
            tab_id,
            room_id,
            pin,
            xlsx_path: opts.xlsx_path.clone(),
            data_dir: session_data_dir.clone(),
            qr_svg,
            _session_lock: session_lock,
        };
        let status = Self::build_session_status(&sess).await;
        {
            let mut s = self.summary.lock().unwrap_or_else(|e| e.into_inner());
            s.active = true;
            s.tab_id = tab_id;
            s.xlsx_path = Some(opts.xlsx_path);
            s.data_dir = Some(session_data_dir);
            s.local_addr = Some(bound_addr);
            s.last_status = Some(status.clone());
        }
        *guard = Some(sess);
        Ok((status, prev_stopped))
    }

    /// Gracefully stops LAN sharing, flushes WALs, atomically saves `.xlsx`, and closes all sockets.
    pub async fn stop(&mut self) -> Result<Vec<AtomicSaveReport>, LanShareError> {
        Ok(self.stop_with_target().await?.reports)
    }

    /// Gracefully stops LAN sharing and returns both the stopped session metadata and save reports.
    pub async fn stop_with_target(&mut self) -> Result<StoppedLanSession, LanShareError> {
        let mut guard = self.active.lock().await;
        let Some(sess) = guard.take() else {
            self.clear_summary();
            return Ok(StoppedLanSession {
                prev_target: None,
                prev_wal_dir: None,
                reports: Vec::new(),
            });
        };
        self.clear_summary();
        let prev_target = Some((sess.tab_id, sess.xlsx_path));
        let prev_wal_dir = Some(sess.data_dir);
        let reports = sess
            .server
            .shutdown()
            .await
            .map_err(|e| LanShareError::Server(e.to_string()))?;
        Ok(StoppedLanSession {
            prev_target,
            prev_wal_dir,
            reports,
        })
    }
}

/// Sanitizes an arbitrary workbook filename into a valid `RSWS v1` room identifier (`[a-zA-Z0-9_-]{1,64}`),
/// folding Vietnamese diacritics (both NFC precomposed and NFD combining sequences, including `đ`/`Đ`)
/// cleanly to ASCII (`"Bảng tính 1.xlsx"` -> `"bang-tinh-1"`).
pub fn sanitize_room_id_from_title(title: &str) -> String {
    let stem = Path::new(title)
        .file_stem()
        .map(|s| s.to_string_lossy().into_owned())
        .unwrap_or_else(|| title.to_string());

    let mut slug = String::with_capacity(32);
    let mut prev_sep = false;
    for ch in stem.chars() {
        if slug.len() >= 48 {
            break;
        }
        if is_combining_diacritic(ch) {
            // Skip NFD combining tone/horn/breve marks without breaking words into hyphenated fragments.
            continue;
        }
        if let Some(folded) = fold_vietnamese_or_latin_ascii(ch) {
            slug.push(folded);
            prev_sep = false;
        } else if !prev_sep && !slug.is_empty() {
            slug.push('-');
            prev_sep = true;
        }
    }
    while slug.ends_with('-') || slug.ends_with('_') {
        slug.pop();
    }
    if slug.is_empty() {
        "sheet-lan".to_string()
    } else {
        slug
    }
}

#[inline]
fn is_combining_diacritic(ch: char) -> bool {
    matches!(
        ch,
        '\u{0300}'..='\u{036F}'
            | '\u{1AB0}'..='\u{1AFF}'
            | '\u{1DC0}'..='\u{1DFF}'
            | '\u{20D0}'..='\u{20FF}'
            | '\u{FE20}'..='\u{FE2F}'
    )
}

fn fold_vietnamese_or_latin_ascii(ch: char) -> Option<char> {
    if ch.is_ascii_alphanumeric() {
        return Some(ch.to_ascii_lowercase());
    }
    match ch {
        // Vietnamese A / Ă / Â (lowercase + uppercase) + common Latin-1 A variants
        'à' | 'á' | 'ả' | 'ã' | 'ạ' | 'ă' | 'ằ' | 'ắ' | 'ẳ' | 'ẵ' | 'ặ' | 'â' | 'ầ' | 'ấ'
        | 'ẩ' | 'ẫ' | 'ậ' | 'À' | 'Á' | 'Ả' | 'Ã' | 'Ạ' | 'Ă' | 'Ằ' | 'Ắ' | 'Ẳ' | 'Ẵ' | 'Ặ'
        | 'Â' | 'Ầ' | 'Ấ' | 'Ẩ' | 'Ẫ' | 'Ậ' | 'ä' | 'å' | 'Ä' | 'Å' => Some('a'),
        // Vietnamese Đ / đ
        'đ' | 'Đ' => Some('d'),
        // Vietnamese E / Ê (lowercase + uppercase)
        'è' | 'é' | 'ẻ' | 'ẽ' | 'ẹ' | 'ê' | 'ề' | 'ế' | 'ể' | 'ễ' | 'ệ' | 'È' | 'É' | 'Ẻ'
        | 'Ẽ' | 'Ẹ' | 'Ê' | 'Ề' | 'Ế' | 'Ể' | 'Ễ' | 'Ệ' | 'ë' | 'Ë' => Some('e'),
        // Vietnamese I (lowercase + uppercase)
        'ì' | 'í' | 'ỉ' | 'ĩ' | 'ị' | 'Ì' | 'Í' | 'Ỉ' | 'Ĩ' | 'Ị' | 'ï' | 'î' | 'Ï' | 'Î' => {
            Some('i')
        }
        // Vietnamese O / Ô / Ơ (lowercase + uppercase)
        'ò' | 'ó' | 'ỏ' | 'õ' | 'ọ' | 'ô' | 'ồ' | 'ố' | 'ổ' | 'ỗ' | 'ộ' | 'ơ' | 'ờ' | 'ớ'
        | 'ở' | 'ỡ' | 'ợ' | 'Ò' | 'Ó' | 'Ỏ' | 'Õ' | 'Ọ' | 'Ô' | 'Ồ' | 'Ố' | 'Ổ' | 'Ỗ' | 'Ộ'
        | 'Ơ' | 'Ờ' | 'Ớ' | 'Ở' | 'Ỡ' | 'Ợ' | 'ö' | 'Ö' => Some('o'),
        // Vietnamese U / Ư (lowercase + uppercase)
        'ù' | 'ú' | 'ủ' | 'ũ' | 'ụ' | 'ư' | 'ừ' | 'ứ' | 'ử' | 'ữ' | 'ự' | 'Ù' | 'Ú' | 'Ủ'
        | 'Ũ' | 'Ụ' | 'Ư' | 'Ừ' | 'Ứ' | 'Ử' | 'Ữ' | 'Ự' | 'ü' | 'û' | 'Ü' | 'Û' => Some('u'),
        // Vietnamese Y (lowercase + uppercase)
        'ỳ' | 'ý' | 'ỷ' | 'ỹ' | 'ỵ' | 'Ỳ' | 'Ý' | 'Ỷ' | 'Ỹ' | 'Ỵ' | 'ÿ' | 'Ÿ' => Some('y'),
        'ç' | 'Ç' => Some('c'),
        'ñ' | 'Ñ' => Some('n'),
        _ => None,
    }
}

/// Re-exports zero-packet primary LAN IPv4 probe for diagnostics.
#[inline]
pub fn detect_lan_ipv4() -> Option<Ipv4Addr> {
    detect_primary_lan_ipv4()
}

fn select_isolated_static_dir(
    candidate: Option<&Path>,
    data_dir: &Path,
    xlsx_path: &Path,
) -> Option<PathBuf> {
    let dir = candidate?;
    let canon_static = dunce::canonicalize(dir).ok()?;
    let srv = rspreadsheet_server::StaticDirServer::new(&canon_static).ok()?;
    if srv.ensure_storage_isolated(data_dir, Some(xlsx_path)).is_ok() {
        Some(canon_static)
    } else {
        None
    }
}

/* ============================================================================
 * Pure-Rust ISO/IEC 18004 QR Code Generator -> Crisp Vector SVG (0 external crates)
 * ============================================================================ */

struct QrVersionSpec {
    version: usize,
    total_codewords: usize,
    ecc_per_block: usize,
    num_blocks: usize,
    align_centers: &'static [usize],
}

// ISO/IEC 18004 Table 9 & Annex E for ECC Level L (`format_ecc_bits = 0b01`), Versions 1..=8 (up to 192 UTF-8 bytes).
const QR_SPECS_ECC_L: [QrVersionSpec; 8] = [
    QrVersionSpec { version: 1, total_codewords: 26,  ecc_per_block: 7,  num_blocks: 1, align_centers: &[] },
    QrVersionSpec { version: 2, total_codewords: 44,  ecc_per_block: 10, num_blocks: 1, align_centers: &[6, 18] },
    QrVersionSpec { version: 3, total_codewords: 70,  ecc_per_block: 15, num_blocks: 1, align_centers: &[6, 22] },
    QrVersionSpec { version: 4, total_codewords: 100, ecc_per_block: 20, num_blocks: 1, align_centers: &[6, 26] },
    QrVersionSpec { version: 5, total_codewords: 134, ecc_per_block: 26, num_blocks: 1, align_centers: &[6, 30] },
    QrVersionSpec { version: 6, total_codewords: 172, ecc_per_block: 18, num_blocks: 2, align_centers: &[6, 34] },
    QrVersionSpec { version: 7, total_codewords: 196, ecc_per_block: 20, num_blocks: 2, align_centers: &[6, 22, 38] },
    QrVersionSpec { version: 8, total_codewords: 242, ecc_per_block: 24, num_blocks: 2, align_centers: &[6, 24, 42] },
];

/// Encodes `payload` (e.g. `http://192.168.1.25:51234/s/ke-hoach`) into a standards-compliant
/// ISO/IEC 18004 QR Code vector `<svg>` string using Warm Stone ink (`#22252A` on `#FFFFFF`).
pub fn generate_qr_svg(payload: &str) -> Result<String, LanShareError> {
    let bytes = payload.as_bytes();
    if bytes.is_empty() {
        return Err(LanShareError::QrEncode(
            "chuỗi URL tạo mã QR không được rỗng".to_string(),
        ));
    }

    let matrix = encode_qr_matrix(bytes)?;
    let dim = matrix.len();
    let quiet = 4usize;
    let total = dim + quiet * 2;

    let mut path_d = String::with_capacity(dim * dim * 8);
    for (r, row) in matrix.iter().enumerate() {
        for (c, &dark) in row.iter().enumerate() {
            if dark {
                let x = c + quiet;
                let y = r + quiet;
                use std::fmt::Write as _;
                let _ = write!(path_d, "M{x} {y}h1v1h-1z");
            }
        }
    }

    Ok(format!(
        "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 {total} {total}\" width=\"184\" height=\"184\" role=\"img\" aria-label=\"QR Chia sẻ LAN\" shape-rendering=\"crispEdges\">\
         <rect width=\"{total}\" height=\"{total}\" rx=\"2\" fill=\"#FFFFFF\"/>\
         <path fill=\"#22252A\" d=\"{path_d}\"/>\
         </svg>"
    ))
}

/// Computes standard EMVCo / VietQR CRC-16/CCITT-FALSE (`poly = 0x1021`, `init = 0xFFFF`,
/// `refin = false`, `refout = false`, `xorout = 0x0000`).
pub fn crc16_ccitt_false(bytes: &[u8]) -> u16 {
    let mut crc: u16 = 0xFFFF;
    for &b in bytes {
        crc ^= u16::from(b) << 8;
        for _ in 0..8 {
            if (crc & 0x8000) != 0 {
                crc = (crc << 1) ^ 0x1021;
            } else {
                crc <<= 1;
            }
        }
    }
    crc
}

/// Builds the static EMVCo VietQR NAPAS 247 (`QRIBFTTA`) payload for VietinBank (`BIN 970415`)
/// account `106875866606` (`VND 704`, `VN`), containing zero branch, province, or SWIFT fields.
pub fn build_author_vietqr_payload() -> String {
    const PREFIX_WITH_CRC_TAG: &str =
        "00020101021138560010A0000007270126000697041501121068758666060208QRIBFTTA53037045802VN6304";
    let crc = crc16_ccitt_false(PREFIX_WITH_CRC_TAG.as_bytes());
    format!("{PREFIX_WITH_CRC_TAG}{crc:04X}")
}

/// Renders the 100% offline ISO/IEC 18004 vector `<svg>` for [`build_author_vietqr_payload`].
pub fn generate_author_vietqr_svg() -> Result<String, LanShareError> {
    let payload = build_author_vietqr_payload();
    let raw_svg = generate_qr_svg(&payload)?;
    Ok(raw_svg.replace(
        "aria-label=\"QR Chia sẻ LAN\"",
        "aria-label=\"VietQR NAPAS 247\"",
    ))
}

/// Encodes raw bytes into a square `N x N` boolean QR module matrix (`true` = dark module).
pub fn encode_qr_matrix(bytes: &[u8]) -> Result<Vec<Vec<bool>>, LanShareError> {
    // Select smallest QR version 1..=8 (Byte mode: 4-bit mode `0100` + 8-bit length + 8*N bits).
    let spec = QR_SPECS_ECC_L
        .iter()
        .find(|s| {
            let data_codewords = s.total_codewords - s.ecc_per_block * s.num_blocks;
            // Mode (4 bits) + char count (8 bits for V1..9) + 8*len <= data_codewords * 8
            bytes.len() + 2 <= data_codewords
        })
        .ok_or_else(|| {
            LanShareError::QrEncode(format!(
                "URL quá dài ({} byte; hỗ trợ tối đa 192 byte)",
                bytes.len()
            ))
        })?;

    let data_codewords_total = spec.total_codewords - spec.ecc_per_block * spec.num_blocks;
    let mut bit_buf: Vec<bool> = Vec::with_capacity(data_codewords_total * 8);

    // Byte mode indicator `0100`
    push_bits(&mut bit_buf, 0b0100, 4);
    // Character count indicator (8 bits for Versions 1..=9 in Byte mode)
    push_bits(&mut bit_buf, bytes.len() as u32, 8);
    for &b in bytes {
        push_bits(&mut bit_buf, u32::from(b), 8);
    }

    // Terminator (up to 4 zero bits)
    let max_data_bits = data_codewords_total * 8;
    let term = (max_data_bits.saturating_sub(bit_buf.len())).min(4);
    push_bits(&mut bit_buf, 0, term);

    // Pad to byte boundary
    while !bit_buf.len().is_multiple_of(8) {
        bit_buf.push(false);
    }

    let mut data_bytes = Vec::with_capacity(data_codewords_total);
    for chunk in bit_buf.as_chunks::<8>().0 {
        let mut val = 0u8;
        for &bit in chunk {
            val = (val << 1) | u8::from(bit);
        }
        data_bytes.push(val);
    }

    // Alternating pad bytes `0xEC`, `0x11`
    let pads = [0xECu8, 0x11u8];
    let mut pad_idx = 0usize;
    while data_bytes.len() < data_codewords_total {
        data_bytes.push(pads[pad_idx & 1]);
        pad_idx += 1;
    }

    // Split into blocks, compute Reed-Solomon ECC per block, and interleave
    let block_data_len = data_codewords_total / spec.num_blocks;
    let gen_poly = rs_generator_poly(spec.ecc_per_block);
    let mut data_blocks = Vec::with_capacity(spec.num_blocks);
    let mut ecc_blocks = Vec::with_capacity(spec.num_blocks);

    for b in 0..spec.num_blocks {
        let slice = &data_bytes[b * block_data_len..(b + 1) * block_data_len];
        data_blocks.push(slice);
        ecc_blocks.push(rs_compute_remainder(slice, &gen_poly));
    }

    let mut final_codewords = Vec::with_capacity(spec.total_codewords);
    for i in 0..block_data_len {
        for blk in &data_blocks {
            final_codewords.push(blk[i]);
        }
    }
    for i in 0..spec.ecc_per_block {
        for blk in &ecc_blocks {
            final_codewords.push(blk[i]);
        }
    }

    let size = 17 + 4 * spec.version;
    let mut modules = vec![vec![false; size]; size];
    let mut is_function = vec![vec![false; size]; size];

    // 1. Finder patterns + 1-module white separators at 3 corners
    draw_finder_pattern(&mut modules, &mut is_function, 0, 0);
    draw_finder_pattern(&mut modules, &mut is_function, 0, size - 7);
    draw_finder_pattern(&mut modules, &mut is_function, size - 7, 0);

    // 2. Timing patterns on row 6 and col 6
    for i in 8..(size - 8) {
        let dark = i.is_multiple_of(2);
        set_function_module(&mut modules, &mut is_function, 6, i, dark);
        set_function_module(&mut modules, &mut is_function, i, 6, dark);
    }

    // 3. Alignment patterns (skipping any that overlap the 3 finder corners)
    for &cy in spec.align_centers {
        for &cx in spec.align_centers {
            let overlaps_tl = cy <= 8 && cx <= 8;
            let overlaps_tr = cy <= 8 && cx + 8 >= size;
            let overlaps_bl = cy + 8 >= size && cx <= 8;
            if overlaps_tl || overlaps_tr || overlaps_bl {
                continue;
            }
            draw_alignment_pattern(&mut modules, &mut is_function, cy, cx);
        }
    }

    // 4. Dark module + reserve Format Information (and Version Information for V >= 7)
    set_function_module(&mut modules, &mut is_function, 4 * spec.version + 9, 8, true);
    reserve_format_areas(&mut is_function, size);
    if spec.version >= 7 {
        draw_version_info(&mut modules, &mut is_function, spec.version, size);
    }

    // 5. Place data + ECC bits in standard upward/downward 2-column zig-zag scan
    let mut codeword_bits = Vec::with_capacity(final_codewords.len() * 8);
    for cw in final_codewords {
        push_bits(&mut codeword_bits, u32::from(cw), 8);
    }

    let mut bit_idx = 0usize;
    let mut upward = true;
    let mut right_col = (size - 1) as isize;
    while right_col >= 1 {
        if right_col == 6 {
            right_col -= 1; // Skip vertical timing column 6
        }
        for step in 0..size {
            let row = if upward { size - 1 - step } else { step };
            for dx in 0..2 {
                let col = (right_col - dx) as usize;
                if !is_function[row][col] {
                    let dark = codeword_bits.get(bit_idx).copied().unwrap_or(false);
                    modules[row][col] = dark;
                    bit_idx += 1;
                }
            }
        }
        upward = !upward;
        right_col -= 2;
    }

    // 6. Evaluate all 8 ISO/IEC 18004 data masks and pick the lowest penalty score
    let mut best_mask = 0u8;
    let mut best_penalty = u32::MAX;
    let mut best_grid = modules.clone();

    for mask_id in 0..8u8 {
        let mut candidate = modules.clone();
        apply_data_mask(&mut candidate, &is_function, mask_id);
        draw_format_info(&mut candidate, mask_id, size);
        let penalty = compute_mask_penalty(&candidate);
        if penalty < best_penalty {
            best_penalty = penalty;
            best_mask = mask_id;
            best_grid = candidate;
        }
    }
    let _ = best_mask;

    Ok(best_grid)
}

fn push_bits(out: &mut Vec<bool>, val: u32, count: usize) {
    for i in (0..count).rev() {
        out.push(((val >> i) & 1) != 0);
    }
}

fn set_function_module(
    modules: &mut [Vec<bool>],
    is_function: &mut [Vec<bool>],
    r: usize,
    c: usize,
    dark: bool,
) {
    modules[r][c] = dark;
    is_function[r][c] = true;
}

fn draw_finder_pattern(
    modules: &mut [Vec<bool>],
    is_function: &mut [Vec<bool>],
    top: usize,
    left: usize,
) {
    let size = modules.len();
    for dy in -1isize..=7 {
        for dx in -1isize..=7 {
            let r = top as isize + dy;
            let c = left as isize + dx;
            if r < 0 || c < 0 || r >= size as isize || c >= size as isize {
                continue;
            }
            let dark = if !(0..=6).contains(&dy) || !(0..=6).contains(&dx) {
                false // White 1-module separator
            } else {
                let edge = dy == 0 || dy == 6 || dx == 0 || dx == 6;
                let center = (2..=4).contains(&dy) && (2..=4).contains(&dx);
                edge || center
            };
            set_function_module(modules, is_function, r as usize, c as usize, dark);
        }
    }
}

fn draw_alignment_pattern(
    modules: &mut [Vec<bool>],
    is_function: &mut [Vec<bool>],
    center_r: usize,
    center_c: usize,
) {
    for dy in -2isize..=2 {
        for dx in -2isize..=2 {
            let dist = dy.abs().max(dx.abs());
            let dark = dist != 1;
            let r = (center_r as isize + dy) as usize;
            let c = (center_c as isize + dx) as usize;
            set_function_module(modules, is_function, r, c, dark);
        }
    }
}

fn reserve_format_areas(is_function: &mut [Vec<bool>], size: usize) {
    for i in 0..=8 {
        if i != 6 {
            is_function[8][i] = true;
            is_function[i][8] = true;
        }
    }
    for i in 0..8 {
        is_function[8][size - 1 - i] = true;
    }
    for i in 0..7 {
        is_function[size - 1 - i][8] = true;
    }
}

fn draw_version_info(
    modules: &mut [Vec<bool>],
    is_function: &mut [Vec<bool>],
    version: usize,
    size: usize,
) {
    // 18-bit Golay(18,6) version info with generator `0x1F25`
    let mut rem = (version as u32) << 12;
    for bit in (12..18).rev() {
        if ((rem >> bit) & 1) != 0 {
            rem ^= 0x1F25 << (bit - 12);
        }
    }
    let bits18 = ((version as u32) << 12) | rem;
    for i in 0..18usize {
        let dark = ((bits18 >> i) & 1) != 0;
        let a = size - 11 + (i % 3);
        let b = i / 3;
        set_function_module(modules, is_function, b, a, dark);
        set_function_module(modules, is_function, a, b, dark);
    }
}

fn draw_format_info(modules: &mut [Vec<bool>], mask_id: u8, size: usize) {
    // ECC Level L indicator = `0b01`
    let data5 = (0b01u32 << 3) | u32::from(mask_id & 0x07);
    let mut rem = data5 << 10;
    for bit in (10..15).rev() {
        if ((rem >> bit) & 1) != 0 {
            rem ^= 0x537 << (bit - 10);
        }
    }
    // ISO/IEC 18004 Annex C: XOR mask `0x5412` (`101010000010010`)
    let format15 = ((data5 << 10) | rem) ^ 0x5412;

    let bit_at = |idx: usize| -> bool { ((format15 >> idx) & 1) != 0 };

    // Top-left copy (MSB bit 14 at `(8, 0)` ... LSB bit 0 at `(0, 8)`)
    let tl_coords: [(usize, usize); 15] = [
        (0, 8), // bit 0 (LSB)
        (1, 8), // bit 1
        (2, 8), // bit 2
        (3, 8), // bit 3
        (4, 8), // bit 4
        (5, 8), // bit 5
        (7, 8), // bit 6 (skip timing row 6)
        (8, 8), // bit 7
        (8, 7), // bit 8 (skip timing col 6)
        (8, 5), // bit 9
        (8, 4), // bit 10
        (8, 3), // bit 11
        (8, 2), // bit 12
        (8, 1), // bit 13
        (8, 0), // bit 14 (MSB)
    ];
    for (bit_idx, &(r, c)) in tl_coords.iter().enumerate() {
        modules[r][c] = bit_at(bit_idx);
    }

    // Top-right horizontal copy: bits 0..=7 at `(8, size-1 ..= size-8)`
    for bit_idx in 0..=7usize {
        modules[8][size - 1 - bit_idx] = bit_at(bit_idx);
    }
    // Bottom-left vertical copy: bits 8..=14 at `(size-7 ..= size-1, 8)`
    for bit_idx in 8..=14usize {
        let r = size - 15 + bit_idx;
        modules[r][8] = bit_at(bit_idx);
    }
}

fn apply_data_mask(modules: &mut [Vec<bool>], is_function: &[Vec<bool>], mask_id: u8) {
    for r in 0..modules.len() {
        for c in 0..modules[r].len() {
            if is_function[r][c] {
                continue;
            }
            let invert = match mask_id {
                0 => (r + c).is_multiple_of(2),
                1 => r.is_multiple_of(2),
                2 => c.is_multiple_of(3),
                3 => (r + c).is_multiple_of(3),
                4 => (r / 2 + c / 3).is_multiple_of(2),
                5 => ((r * c) % 2 + (r * c) % 3) == 0,
                6 => ((r * c) % 2 + (r * c) % 3).is_multiple_of(2),
                _ => ((r + c) % 2 + (r * c) % 3).is_multiple_of(2),
            };
            if invert {
                modules[r][c] = !modules[r][c];
            }
        }
    }
}

fn compute_mask_penalty(grid: &[Vec<bool>]) -> u32 {
    let n = grid.len();
    let mut penalty = 0u32;

    // Rule 1: Runs of >= 5 same-colored modules horizontally & vertically
    for row in grid.iter().take(n) {
        let mut run_len = 1usize;
        for c in 1..n {
            if row[c] == row[c - 1] {
                run_len += 1;
            } else {
                if run_len >= 5 {
                    penalty += 3 + (run_len - 5) as u32;
                }
                run_len = 1;
            }
        }
        if run_len >= 5 {
            penalty += 3 + (run_len - 5) as u32;
        }
    }
    for c in 0..n {
        let mut run_len = 1usize;
        for r in 1..n {
            if grid[r][c] == grid[r - 1][c] {
                run_len += 1;
            } else {
                if run_len >= 5 {
                    penalty += 3 + (run_len - 5) as u32;
                }
                run_len = 1;
            }
        }
        if run_len >= 5 {
            penalty += 3 + (run_len - 5) as u32;
        }
    }

    // Rule 2: 2x2 solid blocks
    for r in 0..(n - 1) {
        for c in 0..(n - 1) {
            let v = grid[r][c];
            if grid[r][c + 1] == v && grid[r + 1][c] == v && grid[r + 1][c + 1] == v {
                penalty += 3;
            }
        }
    }

    // Rule 4: Dark/light balance deviation from 50%
    let dark_count: usize = grid
        .iter()
        .map(|row| row.iter().filter(|&&d| d).count())
        .sum();
    let total = n * n;
    let pct_diff = ((dark_count * 100) as isize - (total * 50) as isize).unsigned_abs() / total;
    penalty += ((pct_diff / 5) as u32) * 10;

    penalty
}

/* --- GF(256) Reed-Solomon arithmetic (primitive polynomial `x^8 + x^4 + x^3 + x^2 + 1` = `0x11D`) --- */

fn gf_mul(mut a: u8, mut b: u8) -> u8 {
    let mut prod = 0u8;
    for _ in 0..8 {
        if (b & 1) != 0 {
            prod ^= a;
        }
        let hi = (a & 0x80) != 0;
        a <<= 1;
        if hi {
            a ^= 0x1D;
        }
        b >>= 1;
    }
    prod
}

fn rs_generator_poly(degree: usize) -> Vec<u8> {
    let mut poly = vec![0u8; degree];
    poly[degree - 1] = 1;
    let mut root = 1u8;
    for _ in 0..degree {
        for i in 0..degree {
            let next = if i + 1 < degree { poly[i + 1] } else { 0 };
            poly[i] = gf_mul(poly[i], root) ^ next;
        }
        root = gf_mul(root, 0x02);
    }
    poly
}

fn rs_compute_remainder(data: &[u8], gen_poly: &[u8]) -> Vec<u8> {
    let mut rem = vec![0u8; gen_poly.len()];
    for &byte in data {
        let factor = byte ^ rem[0];
        rem.rotate_left(1);
        if let Some(last) = rem.last_mut() {
            *last = 0;
        }
        for (r, &g) in rem.iter_mut().zip(gen_poly.iter()) {
            *r ^= gf_mul(g, factor);
        }
    }
    rem
}
