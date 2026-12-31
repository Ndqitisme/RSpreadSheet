//! `rspreadsheet-server` — Embeddable Rust library and standalone CLI LAN / On-Premise
//! collaboration server implementing the `RSWS v1` binary WebSocket protocol.
//!
//! Designed for dual deployment:
//! 1. **In-Process Desktop Embedding (`apps/desktop` "Chia sẻ LAN"):** Call [`CollabServer::start`]
//!    on a dynamic port (`127.0.0.1:0` or `0.0.0.0:0`) with a 6-digit PIN and shut down cleanly
//!    via [`RunningServer::shutdown`].
//! 2. **Standalone On-Premise / Docker CLI (`rspreadsheet-server`):** Multi-room or single-file
//!    `.xlsx` server with `.rswal` Write-Ahead Log crash recovery, periodic atomic `.xlsx` saves
//!    with `.xlsx.bak` backup verification, Bearer/HMAC-SHA256 auth, and optional static UI hosting.

#![forbid(unsafe_code)]
#![deny(clippy::unwrap_used, clippy::expect_used)]

use std::net::{IpAddr, Ipv4Addr, SocketAddr, UdpSocket};
use std::path::PathBuf;
use std::sync::Arc;
use std::time::Duration;

use tokio::net::TcpListener;
use tokio::sync::Semaphore;
use tokio::task::JoinHandle;
use tokio_util::sync::CancellationToken;
use tokio_util::task::TaskTracker;

pub mod auth;
pub(crate) mod checkpoint;
pub use rspreadsheet_calc::formula_codec as crdt_formula;
pub mod error;
pub mod room;
pub mod static_files;
pub mod storage;
pub mod ws;

pub use auth::{
    AuthConfig, AuthDenial, AuthManager, AuthMethod, DEFAULT_BRUTE_FORCE_LOCKOUT_MS,
    DEFAULT_BRUTE_FORCE_WINDOW_MS, DEFAULT_MAX_FAILED_ATTEMPTS, EndpointScope, HMAC_TOKEN_PREFIX,
    HmacClaims, RoomRole, VerifiedAccess, constant_time_secret_eq, extract_http_credential,
    generate_csprng_pin, is_valid_six_digit_pin, issue_hmac_token,
};
pub use error::{ServerError, StorageError};
pub use room::{
    DEFAULT_AUTO_COMPACT_OPLOG_THRESHOLD, DEFAULT_AUTO_COMPACT_WAL_BYTES,
    DEFAULT_COMPACT_FAILURE_INITIAL_BACKOFF_MS, DEFAULT_COMPACT_FAILURE_MAX_BACKOFF_MS,
    DEFAULT_MAX_PEERS_PER_ROOM, DEFAULT_MAX_ROOMS, DEFAULT_NEW_ROOM_COLS, DEFAULT_NEW_ROOM_ROWS,
    FixedRoomConfig, JoinedPeerSession, MAX_DISPLAY_NAME_BYTES, OpDeltaReject, RoomHandle,
    RoomInfoSnapshot, RoomManager, RoomManagerConfig, sanitize_display_name, unix_now_ms,
};
pub use static_files::{StaticAssetLookup, StaticDirServer};
use static_files::StaticFiles;
pub use storage::{
    AtomicSaveReport, DEFAULT_MAX_DATA_DIR_BYTES, DEFAULT_MAX_WAL_FILE_BYTES,
    DEFAULT_MAX_WAL_SNAPSHOT_BYTES, DEFAULT_MAX_XLSX_FILE_BYTES, MAX_ROOM_ID_LEN, RSWAL_MAGIC,
    StorageLimits, WAL_HEADER_BYTES, WAL_RECORD_HEADER_BYTES, WalEntry, WalFile, WalRecordKind,
    WalRecovery, atomic_save_xlsx, room_storage_paths, validate_room_id,
};
pub use ws::{
    DEFAULT_HANDSHAKE_TIMEOUT_MS, DEFAULT_MAX_PENDING_HANDSHAKES, DEFAULT_MAX_PRE_AUTH_FRAME_BYTES,
    DEFAULT_MAX_WS_CONNECTIONS, DEFAULT_OP_DELTA_BURST, DEFAULT_OP_DELTA_RATE_PER_SEC,
    MIN_SERVER_PRESENCE_INTERVAL_MS, RateLimitConfig, validate_allowed_origin,
};

/// Default periodic `.xlsx` auto-save interval (`30` seconds; `0` disables background timer while
/// preserving graceful-shutdown atomic save).
pub const DEFAULT_SAVE_INTERVAL_SECS: u64 = 30;

/// Minimum allowed collaboration room timezone offset in minutes (`-12:00` = `-720`).
pub const MIN_ROOM_TIMEZONE_OFFSET_MINUTES: i32 = -720;

/// Maximum allowed collaboration room timezone offset in minutes (`+14:00` = `+840`).
pub const MAX_ROOM_TIMEZONE_OFFSET_MINUTES: i32 = 840;

/// Validates a room timezone offset in minutes (`-720..=840`).
pub fn validate_timezone_offset_minutes(offset_minutes: i32) -> Result<i32, ServerError> {
    if !(MIN_ROOM_TIMEZONE_OFFSET_MINUTES..=MAX_ROOM_TIMEZONE_OFFSET_MINUTES)
        .contains(&offset_minutes)
    {
        return Err(ServerError::InvalidConfig(format!(
            "room timezone offset {offset_minutes} minutes is out of range ({MIN_ROOM_TIMEZONE_OFFSET_MINUTES}..={MAX_ROOM_TIMEZONE_OFFSET_MINUTES}, i.e. -12:00..=+14:00)"
        )));
    }
    Ok(offset_minutes)
}

/// Parses a room timezone specification into an offset in minutes relative to UTC (`-720..=840`).
///
/// Accepts:
/// - `"UTC"`, `"GMT"`, `"Z"` -> `0`
/// - `±HH:MM`, `UTC±HH:MM`, `GMT±HH:MM` (e.g. `"+07:00"`, `"-05:00"`, `"UTC+05:30"`)
/// - `UTC±H` / `GMT±H` (e.g. `"UTC+7"`, `"GMT-5"`)
/// - Plain integer minutes (e.g. `"0"`, `"420"`, `"+420"`, `"-300"`)
pub fn parse_timezone_offset_minutes(raw: &str) -> Result<i32, ServerError> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Err(ServerError::InvalidConfig(
            "timezone cannot be empty; expected UTC, ±HH:MM (e.g. +07:00), or minutes (-720..=840)"
                .to_string(),
        ));
    }

    let upper = trimmed.to_ascii_uppercase();
    if upper == "UTC" || upper == "GMT" || upper == "Z" {
        return Ok(0);
    }

    let (had_utc_prefix, rest) = if let Some(r) = upper.strip_prefix("UTC") {
        (true, r)
    } else if let Some(r) = upper.strip_prefix("GMT") {
        (true, r)
    } else {
        (false, upper.as_str())
    };

    if let Some((h_part, m_part)) = rest.split_once(':') {
        let sign: i32 = if h_part.starts_with('+') {
            1
        } else if h_part.starts_with('-') {
            -1
        } else {
            return Err(ServerError::InvalidConfig(format!(
                "invalid timezone {raw:?}: HH:MM offset must start with '+' or '-' (e.g. +07:00)"
            )));
        };
        let h_digits = &h_part[1..];
        if h_digits.is_empty()
            || h_digits.len() > 2
            || !h_digits.bytes().all(|b| b.is_ascii_digit())
            || m_part.len() != 2
            || !m_part.bytes().all(|b| b.is_ascii_digit())
        {
            return Err(ServerError::InvalidConfig(format!(
                "invalid timezone {raw:?}: expected ±HH:MM (e.g. +07:00, -05:00, +05:30)"
            )));
        }
        let hours: i32 = h_digits
            .parse()
            .map_err(|_| ServerError::InvalidConfig(format!("invalid timezone {raw:?}")))?;
        let mins: i32 = m_part
            .parse()
            .map_err(|_| ServerError::InvalidConfig(format!("invalid timezone {raw:?}")))?;
        if mins >= 60 {
            return Err(ServerError::InvalidConfig(format!(
                "invalid timezone {raw:?}: minutes must be in 00..=59"
            )));
        }
        return validate_timezone_offset_minutes(sign * (hours * 60 + mins));
    }

    if had_utc_prefix {
        let sign: i32 = if rest.starts_with('+') {
            1
        } else if rest.starts_with('-') {
            -1
        } else {
            return Err(ServerError::InvalidConfig(format!(
                "invalid timezone {raw:?}: expected UTC, UTC±H, or UTC±HH:MM"
            )));
        };
        let h_digits = &rest[1..];
        if h_digits.is_empty()
            || h_digits.len() > 2
            || !h_digits.bytes().all(|b| b.is_ascii_digit())
        {
            return Err(ServerError::InvalidConfig(format!(
                "invalid timezone {raw:?}: expected UTC±H or UTC±HH:MM"
            )));
        }
        let hours: i32 = h_digits
            .parse()
            .map_err(|_| ServerError::InvalidConfig(format!("invalid timezone {raw:?}")))?;
        return validate_timezone_offset_minutes(sign * hours * 60);
    }

    // Plain integer minutes (e.g. "0", "420", "-300", "+420")
    let minutes: i32 = rest.parse().map_err(|_| {
        ServerError::InvalidConfig(format!(
            "invalid timezone {raw:?}: expected UTC, ±HH:MM (e.g. +07:00), or integer minutes (-720..=840)"
        ))
    })?;
    validate_timezone_offset_minutes(minutes)
}

/// Formats a room timezone offset in minutes into canonical display form (`"UTC"`, `"UTC+07:00"`).
pub fn format_timezone_offset(offset_minutes: i32) -> String {
    if offset_minutes == 0 {
        return "UTC".to_string();
    }
    let sign = if offset_minutes > 0 { '+' } else { '-' };
    let abs = offset_minutes.unsigned_abs();
    let hours = abs / 60;
    let mins = abs % 60;
    format!("UTC{sign}{hours:02}:{mins:02}")
}

/// Top-level configuration for starting an embeddable or standalone [`CollabServer`].
#[derive(Clone, Debug)]
pub struct ServerConfig {
    /// TCP bind address (e.g. `127.0.0.1:0` for tests, `0.0.0.0:8787` for LAN sharing).
    pub bind_addr: SocketAddr,
    /// Authentication & brute-force rate-limiting policy (secrets redacted in `Debug`).
    pub auth: AuthConfig,
    /// Room storage, quotas, and single/multi-room management policy.
    pub rooms: RoomManagerConfig,
    /// Optional local directory containing built web UI assets (`--static-dir`).
    pub static_dir: Option<PathBuf>,
    /// Web UI assets held in memory, used when `static_dir` is not set.
    pub static_assets: Option<StaticAssetLookup>,
    /// Per-connection WebSocket traffic limits (`PRESENCE_UPDATE` <= 20/s, `OP_DELTA` bucket).
    pub rate_limits: RateLimitConfig,
    /// Periodic background `.xlsx` atomic save interval in seconds (`0` = save on shutdown/manual only).
    pub save_interval_secs: u64,
    /// Additional trusted browser WebSocket `Origin` values (exact `http(s)://host[:port]`, no `*`).
    pub allowed_origins: Vec<String>,
}

impl Default for ServerConfig {
    fn default() -> Self {
        Self {
            bind_addr: SocketAddr::new(IpAddr::V4(Ipv4Addr::LOCALHOST), 8787),
            // Never ship a hardcoded predictable default PIN: embedding callers must
            // configure explicit credentials (or call `ServerConfig::with_generated_pin()`).
            auth: AuthConfig::default(),
            rooms: RoomManagerConfig::default(),
            static_dir: None,
            static_assets: None,
            rate_limits: RateLimitConfig::default(),
            save_interval_secs: DEFAULT_SAVE_INTERVAL_SECS,
            allowed_origins: Vec::new(),
        }
    }
}

impl ServerConfig {
    /// Creates a `ServerConfig` protected by a freshly generated CSPRNG 6-digit PIN.
    pub fn with_generated_pin() -> Result<(Self, String), ServerError> {
        let (auth, pin) = AuthConfig::with_generated_pin()?;
        let cfg = Self {
            auth,
            ..Self::default()
        };
        Ok((cfg, pin))
    }
}

/// Entrypoint builder for launching a running `RSWS v1` collaboration server.
pub struct CollabServer;

impl CollabServer {
    /// Validates `config`, binds the TCP listener (supporting port `0` ephemeral allocation),
    /// recovers any configured room WALs, spawns the HTTP/WebSocket + periodic auto-save tasks,
    /// and returns a [`RunningServer`] handle.
    pub async fn start(config: ServerConfig) -> Result<RunningServer, ServerError> {
        Self::start_with_token(config, CancellationToken::new()).await
    }

    /// Starts the server bound to an caller-supplied [`CancellationToken`] (useful when sharing a
    /// parent shutdown tree inside `apps/desktop`).
    pub async fn start_with_token(
        config: ServerConfig,
        shutdown_token: CancellationToken,
    ) -> Result<RunningServer, ServerError> {
        let allowed_origins = Arc::new(ws::parse_allowed_origins(&config.allowed_origins)?);
        let auth = Arc::new(AuthManager::new(config.auth)?);
        let static_server = match config.static_dir {
            Some(ref dir) => {
                let dir_clone = dir.clone();
                let srv = tokio::task::spawn_blocking(move || StaticDirServer::new(&dir_clone))
                    .await
                    .map_err(|e| {
                        ServerError::Io(std::io::Error::other(format!(
                            "blocking static directory init aborted: {e}"
                        )))
                    })??;
                Some(Arc::new(srv))
            }
            None => None,
        };

        // Enforce strict isolation between `--static-dir` and `--data-dir` / `--xlsx` BEFORE
        // creating or touching any room storage files on disk.
        if let Some(ref static_srv) = static_server {
            let fixed_xlsx = config
                .rooms
                .fixed_room
                .as_ref()
                .map(|f| f.xlsx_path.as_path());
            static_srv.ensure_storage_isolated(&config.rooms.data_dir, fixed_xlsx)?;
        }

        let rooms = Arc::new(RoomManager::new_async(config.rooms).await?);

        if let Some(ref static_srv) = static_server {
            static_srv.ensure_storage_isolated(rooms.data_dir(), rooms.fixed_xlsx_path())?;
        }

        let listener = TcpListener::bind(config.bind_addr).await?;
        let local_addr = listener.local_addr()?;

        let sanitized_limits = config.rate_limits.sanitized();
        let static_files = static_server
            .map(StaticFiles::Dir)
            .or(config.static_assets.map(StaticFiles::Memory));
        let ws_tasks = TaskTracker::new();
        let app_state = ws::AppState {
            auth: Arc::clone(&auth),
            rooms: Arc::clone(&rooms),
            static_files,
            rate_limits: sanitized_limits,
            allowed_origins,
            ws_conn_semaphore: Arc::new(Semaphore::new(sanitized_limits.max_ws_connections)),
            ws_handshake_semaphore: Arc::new(Semaphore::new(
                sanitized_limits.max_pending_handshakes,
            )),
            ws_tasks: ws_tasks.clone(),
            shutdown_token: shutdown_token.clone(),
        };

        let router = ws::build_router(app_state);

        let serve_token = shutdown_token.clone();
        let http_task = tokio::spawn(async move {
            let svc = router.into_make_service_with_connect_info::<SocketAddr>();
            axum::serve(listener, svc)
                .with_graceful_shutdown(async move {
                    serve_token.cancelled().await;
                })
                .await
                .map_err(ServerError::Io)
        });

        let autosave_task = if config.save_interval_secs > 0 {
            let save_rooms = Arc::clone(&rooms);
            let save_token = shutdown_token.clone();
            let interval_dur = Duration::from_secs(config.save_interval_secs);
            Some(tokio::spawn(async move {
                let mut ticker = tokio::time::interval_at(
                    tokio::time::Instant::now() + interval_dur,
                    interval_dur,
                );
                ticker.set_missed_tick_behavior(tokio::time::MissedTickBehavior::Delay);
                loop {
                    tokio::select! {
                        biased;
                        () = save_token.cancelled() => break,
                        _ = ticker.tick() => {
                            if let Err(err) = save_rooms.flush_and_save_all(false).await {
                                eprintln!(
                                    "[rspreadsheet-server] Periodic autosave failed: {err}"
                                );
                            }
                            let _compacted = save_rooms.auto_compact_all_if_needed(unix_now_ms()).await;
                        }
                    }
                }
            }))
        } else {
            None
        };

        Ok(RunningServer {
            local_addr,
            auth,
            rooms,
            ws_tasks,
            shutdown_token,
            http_task: Some(http_task),
            autosave_task,
        })
    }
}

/// Handle to an active in-process `rspreadsheet-server` instance.
pub struct RunningServer {
    local_addr: SocketAddr,
    auth: Arc<AuthManager>,
    rooms: Arc<RoomManager>,
    ws_tasks: TaskTracker,
    shutdown_token: CancellationToken,
    http_task: Option<JoinHandle<Result<(), ServerError>>>,
    autosave_task: Option<JoinHandle<()>>,
}

impl std::fmt::Debug for RunningServer {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.debug_struct("RunningServer")
            .field("local_addr", &self.local_addr)
            .field("rooms", &self.rooms)
            .finish()
    }
}

impl RunningServer {
    /// Bound local socket address (with the actual OS-assigned port when started with `:0`).
    #[inline]
    pub const fn local_addr(&self) -> SocketAddr {
        self.local_addr
    }

    /// Active 6-digit PIN if configured (for displaying in Desktop "Chia sẻ LAN" modal or CLI).
    #[inline]
    pub fn pin(&self) -> Option<&str> {
        self.auth.pin()
    }

    /// Shared [`AuthManager`] reference.
    #[inline]
    pub fn auth_manager(&self) -> &Arc<AuthManager> {
        &self.auth
    }

    /// Shared [`RoomManager`] reference.
    #[inline]
    pub fn room_manager(&self) -> &Arc<RoomManager> {
        &self.rooms
    }

    /// [`CancellationToken`] controlling graceful server shutdown.
    #[inline]
    pub fn cancellation_token(&self) -> CancellationToken {
        self.shutdown_token.clone()
    }

    /// Formats WebSocket (`ws://...`) and browser share (`http://.../s/<room>`) URLs reachable
    /// on this machine / LAN for `room_id`.
    pub fn share_urls(&self, room_id: &str) -> Vec<(String, String)> {
        let port = self.local_addr.port();
        let ip = self.local_addr.ip();
        let mut hosts = Vec::new();
        if ip.is_unspecified() {
            if let Some(lan_ip) = detect_primary_lan_ipv4() {
                hosts.push(lan_ip.to_string());
            }
            hosts.push("127.0.0.1".to_string());
        } else if ip.is_ipv6() {
            hosts.push(format!("[{ip}]"));
        } else {
            hosts.push(ip.to_string());
        }

        hosts
            .into_iter()
            .map(|h| {
                let http_url = format!("http://{h}:{port}/s/{room_id}");
                let ws_url = format!("ws://{h}:{port}/ws/{room_id}");
                (http_url, ws_url)
            })
            .collect()
    }

    /// Manually flushes all room WALs and triggers an atomic `.xlsx` save across all active rooms.
    pub async fn save_all(&self, force: bool) -> Result<Vec<AtomicSaveReport>, ServerError> {
        self.rooms.flush_and_save_all(force).await
    }

    /// Initiates graceful shutdown:
    /// 1. Cancels accept loop, periodic timers, and active WebSocket loops (`Close 1001`).
    /// 2. Awaits drain of HTTP/WebSocket tasks.
    /// 3. Flushes & `fsync`s every `.rswal` WAL and runs atomic `.xlsx` save across all rooms.
    pub async fn shutdown(mut self) -> Result<Vec<AtomicSaveReport>, ServerError> {
        self.shutdown_token.cancel();

        if let Some(autosave) = self.autosave_task.take() {
            let _ = autosave.await;
        }
        let mut serve_err_opt: Option<ServerError> = None;
        if let Some(http) = self.http_task.take() {
            if let Ok(Ok(Err(serve_err))) =
                tokio::time::timeout(Duration::from_secs(5), http).await
            {
                serve_err_opt = Some(serve_err);
            }
        }

        // Stop tracking new WebSocket sessions and wait (with a bounded grace timeout) for all
        // active WS tasks to finish sending `Close 1001`, complete any in-flight `handle_op_delta`,
        // and clean up peers BEFORE final durability save & `close_all_wals()`.
        self.ws_tasks.close();
        let _ = tokio::time::timeout(Duration::from_secs(5), self.ws_tasks.wait()).await;

        if let Some(serve_err) = serve_err_opt {
            // Still flush WAL + atomic save + release OS file locks before returning error!
            let _ = self.rooms.flush_and_save_all(true).await;
            self.rooms.close_all_wals().await;
            return Err(serve_err);
        }

        // Final guaranteed durability checkpoint: flush WALs + atomic save dirty/fixed `.xlsx` rooms,
        // then close all `.rswal` handles so OS file locks are immediately released.
        let res = self.rooms.flush_and_save_all(false).await;
        self.rooms.close_all_wals().await;
        res
    }
}

impl Drop for RunningServer {
    fn drop(&mut self) {
        self.shutdown_token.cancel();
        if let Some(autosave) = self.autosave_task.take() {
            autosave.abort();
        }
        if let Some(http) = self.http_task.take() {
            http.abort();
        }
    }
}

/// Best-effort detection of the primary outbound LAN IPv4 address using a zero-packet UDP
/// routing table probe (sends 0 bytes over the network).
pub fn detect_primary_lan_ipv4() -> Option<Ipv4Addr> {
    let sock = UdpSocket::bind((Ipv4Addr::UNSPECIFIED, 0)).ok()?;
    // `connect` on a UDP socket only queries the OS kernel routing table; 0 packets leave the NIC.
    sock.connect((Ipv4Addr::new(192, 168, 1, 1), 80)).ok()?;
    match sock.local_addr().ok()?.ip() {
        IpAddr::V4(v4) if !v4.is_loopback() && !v4.is_unspecified() => Some(v4),
        _ => None,
    }
}
