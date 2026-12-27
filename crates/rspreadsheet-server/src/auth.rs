//! Unified room access control (`verify_room_access`), constant-time 6-digit PIN & Bearer/HMAC-SHA256
//! verification, role enforcement (`ReadOnly` vs `ReadWrite`), and per-IP brute-force protection.
//!
//! Security invariants (`MC1`, `MC6`):
//! - Every HTTP endpoint (`/health`, `/api/rooms/{room}/info`, `/api/rooms/{room}/export.xlsx`,
//!   `/ws`, `/ws/{room}`) AND the WebSocket `CLIENT_HELLO` handshake routes through the single
//!   [`AuthManager::verify_room_access`] gate.
//! - Constant-time comparisons via SHA-256 fixed-width digest equality + `subtle::ConstantTimeEq`
//!   prevent timing side-channels across both PINs and variable-length Bearer tokens.
//! - Custom [`fmt::Debug`] implementations redact all configured secrets (`"<REDACTED>"`) so secrets
//!   are never accidentally emitted into logs.

use std::collections::HashMap;
use std::fmt;
use std::net::IpAddr;
use std::sync::Mutex;

use axum::http::HeaderMap;
use hmac::{Hmac, Mac};
use rspreadsheet_collab::rsws_error_code;
use rspreadsheet_model::utf8::strip_ascii_prefix_ignore_case;
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use subtle::{Choice, ConstantTimeEq};

use crate::error::ServerError;

type HmacSha256 = Hmac<Sha256>;

/// Default maximum consecutive failed auth attempts from one IP before temporary lockout.
pub const DEFAULT_MAX_FAILED_ATTEMPTS: u32 = 5;

/// Default sliding window (`60,000` ms = 60 s) for counting failed authentication attempts.
pub const DEFAULT_BRUTE_FORCE_WINDOW_MS: u64 = 60_000;

/// Default lockout duration (`60,000` ms = 60 s) once `max_failed_attempts` is reached.
pub const DEFAULT_BRUTE_FORCE_LOCKOUT_MS: u64 = 60_000;

/// Maximum number of distinct client IP entries retained in the brute-force table to bound memory.
const MAX_TRACKED_IPS: usize = 16_384;

/// Token prefix for signed HMAC-SHA256 capability tokens (`rsws1.<hex_claims>.<hex_sig>`).
pub const HMAC_TOKEN_PREFIX: &str = "rsws1.";

/// Server-enforced authorization role assigned to an authenticated session.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum RoomRole {
    /// Viewer access: can inspect room info, export `.xlsx`, receive `SERVER_WELCOME`, `OP_DELTA`,
    /// and exchange ephemeral `PRESENCE_UPDATE` cursor frames, but CANNOT submit `OP_DELTA`.
    ReadOnly,
    /// Editor access: full read and write (`OP_DELTA`) privileges.
    ReadWrite,
}

impl RoomRole {
    /// Returns `true` if this session role is permitted to mutate workbook state via `OP_DELTA`.
    #[inline]
    pub const fn can_write(self) -> bool {
        matches!(self, Self::ReadWrite)
    }

    /// Canonical snake_case role label returned in JSON diagnostics.
    #[inline]
    pub const fn as_str(self) -> &'static str {
        match self {
            Self::ReadOnly => "read_only",
            Self::ReadWrite => "read_write",
        }
    }
}

/// Authentication mechanism that satisfied [`AuthManager::verify_room_access`].
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum AuthMethod {
    /// Anonymous access explicitly enabled (`allow_anonymous = true`) or public `/health` check.
    Anonymous,
    /// 6-digit LAN session PIN.
    Pin,
    /// Static Bearer token (`--token` or `--read-only-token`).
    BearerToken,
    /// Time-limited, room-scoped `HMAC-SHA256` capability token (`rsws1.<payload>.<sig>`).
    HmacSha256,
}

/// Verified server-side authorization grant.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct VerifiedAccess {
    pub role: RoomRole,
    pub method: AuthMethod,
}

/// Target endpoint scope evaluated by [`AuthManager::verify_room_access`].
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum EndpointScope<'a> {
    /// Liveness probe (`GET /health`). Checks IP lockout; validates credentials if supplied.
    Health,
    /// Authenticated HTTP read/export (`GET /api/rooms/{room}/info`, `GET /api/rooms/{room}/export.xlsx`).
    RoomRead { room_id: &'a str },
    /// Initial HTTP `GET /ws` or `GET /ws/{room}` upgrade request before `CLIENT_HELLO`.
    ///
    /// Always enforces IP lockout immediately, and validates any HTTP `Authorization` / `X-Room-Pin`
    /// / query credential if supplied. When no HTTP credential is present (standard browser
    /// `new WebSocket("ws://...")` flow), returns `Ok(None)` so the socket enters the timed
    /// handshake sandbox where `CLIENT_HELLO` must pass `EndpointScope::RoomClientHello`.
    RoomWebSocketUpgrade { room_id: Option<&'a str> },
    /// Binary `RSWS v1` `CLIENT_HELLO` handshake inside a WebSocket connection.
    RoomClientHello { room_id: &'a str },
}

/// Structured denial reason returned by [`AuthManager::verify_room_access`].
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum AuthDenial {
    /// Request omitted required PIN or Bearer token.
    MissingCredentials,
    /// Provided PIN, Bearer token, or HMAC signature did not match.
    InvalidCredentials,
    /// Signed HMAC capability token is cryptographically valid but past its `exp_unix_ms`.
    ExpiredToken,
    /// Signed HMAC capability token is valid for a different room, not the requested room.
    RoomMismatch,
    /// Client IP is temporarily locked out after repeated failed authentication attempts.
    RateLimited { retry_after_ms: u64 },
}

impl AuthDenial {
    /// Maps this denial to the canonical `RSWS v1` `ERROR_FRAME` `u16` code.
    #[inline]
    pub const fn rsws_error_code(&self) -> u16 {
        match self {
            Self::MissingCredentials | Self::InvalidCredentials | Self::RoomMismatch => {
                rsws_error_code::AUTH_FAILED
            }
            Self::ExpiredToken => rsws_error_code::AUTH_EXPIRED,
            Self::RateLimited { .. } => rsws_error_code::RATE_LIMITED,
        }
    }

    /// Maps this denial to the appropriate HTTP status code.
    #[inline]
    pub const fn http_status(&self) -> axum::http::StatusCode {
        match self {
            Self::MissingCredentials | Self::InvalidCredentials | Self::ExpiredToken => {
                axum::http::StatusCode::UNAUTHORIZED
            }
            Self::RoomMismatch => axum::http::StatusCode::FORBIDDEN,
            Self::RateLimited { .. } => axum::http::StatusCode::TOO_MANY_REQUESTS,
        }
    }

    /// Actionable, secret-free error description suitable for UI / `ERROR_FRAME.reason`.
    pub fn user_reason(&self) -> String {
        match self {
            Self::MissingCredentials => {
                "Authentication required: please enter the 6-digit room PIN or Bearer token."
                    .to_string()
            }
            Self::InvalidCredentials => {
                "Authentication failed: invalid room PIN or access token.".to_string()
            }
            Self::ExpiredToken => {
                "Authentication token has expired; please request a fresh access token.".to_string()
            }
            Self::RoomMismatch => {
                "Access token is not authorized for the requested collaboration room.".to_string()
            }
            Self::RateLimited { retry_after_ms } => {
                let secs = (*retry_after_ms).div_ceil(1000).max(1);
                format!(
                    "Too many failed authentication attempts; please wait {secs}s before retrying."
                )
            }
        }
    }
}

/// Signed capability claims embedded inside an `rsws1.<hex_claims>.<hex_sig>` HMAC-SHA256 token.
#[derive(Clone, PartialEq, Eq, Debug, Serialize, Deserialize)]
pub struct HmacClaims {
    /// Target `room_id`, or `"*"` to authorize across all rooms on this server.
    pub room: String,
    /// Granted session role (`ReadOnly` or `ReadWrite`).
    pub role: RoomRole,
    /// Expiration timestamp in UTC epoch milliseconds (inclusive).
    pub exp_unix_ms: u64,
}

/// Authentication configuration for [`AuthManager`].
///
/// Custom [`fmt::Debug`] redacts all secret fields so secrets never leak into logs.
#[derive(Clone)]
pub struct AuthConfig {
    /// Optional 6-digit PIN granting `ReadWrite` access (e.g. `"482910"`).
    pub pin: Option<String>,
    /// Optional 6-digit PIN granting `ReadOnly` viewer access.
    pub read_only_pin: Option<String>,
    /// Optional static Bearer token granting `ReadWrite` access.
    pub bearer_token: Option<String>,
    /// Optional static Bearer token granting `ReadOnly` viewer access.
    pub read_only_token: Option<String>,
    /// Optional HMAC-SHA256 secret key (minimum 16 bytes recommended) for verifying signed tokens.
    pub hmac_secret: Option<Vec<u8>>,
    /// When `true` and no credentials are required, permits unauthenticated access (`false` by default).
    pub allow_anonymous: bool,
    /// Maximum failed authentication attempts per IP within `brute_force_window_ms` before lockout.
    pub max_failed_attempts: u32,
    /// Sliding window in milliseconds for counting failed attempts per IP.
    pub brute_force_window_ms: u64,
    /// Lockout duration in milliseconds once an IP exceeds `max_failed_attempts`.
    pub brute_force_lockout_ms: u64,
}

impl Default for AuthConfig {
    fn default() -> Self {
        Self {
            pin: None,
            read_only_pin: None,
            bearer_token: None,
            read_only_token: None,
            hmac_secret: None,
            allow_anonymous: false,
            max_failed_attempts: DEFAULT_MAX_FAILED_ATTEMPTS,
            brute_force_window_ms: DEFAULT_BRUTE_FORCE_WINDOW_MS,
            brute_force_lockout_ms: DEFAULT_BRUTE_FORCE_LOCKOUT_MS,
        }
    }
}

impl fmt::Debug for AuthConfig {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("AuthConfig")
            .field("pin", &redact_opt(self.pin.is_some()))
            .field("read_only_pin", &redact_opt(self.read_only_pin.is_some()))
            .field("bearer_token", &redact_opt(self.bearer_token.is_some()))
            .field(
                "read_only_token",
                &redact_opt(self.read_only_token.is_some()),
            )
            .field("hmac_secret", &redact_opt(self.hmac_secret.is_some()))
            .field("allow_anonymous", &self.allow_anonymous)
            .field("max_failed_attempts", &self.max_failed_attempts)
            .field("brute_force_window_ms", &self.brute_force_window_ms)
            .field("brute_force_lockout_ms", &self.brute_force_lockout_ms)
            .finish()
    }
}

#[inline]
const fn redact_opt(present: bool) -> &'static str {
    if present { "<REDACTED>" } else { "<NONE>" }
}

impl AuthConfig {
    /// Creates an `AuthConfig` protected by a freshly generated CSPRNG 6-digit PIN.
    pub fn with_generated_pin() -> Result<(Self, String), ServerError> {
        let pin = generate_csprng_pin()?;
        let cfg = Self {
            pin: Some(pin.clone()),
            ..Self::default()
        };
        Ok((cfg, pin))
    }

    /// Validates that all configured PINs/tokens are well-formed and at least one authentication
    /// mechanism is active unless `allow_anonymous` was explicitly enabled.
    pub fn validate(&self) -> Result<(), ServerError> {
        if let Some(ref pin) = self.pin {
            if !is_valid_six_digit_pin(pin) {
                return Err(ServerError::InvalidConfig(
                    "PIN must be exactly 6 ASCII digits (000000..999999)".to_string(),
                ));
            }
        }
        if let Some(ref ro_pin) = self.read_only_pin {
            if !is_valid_six_digit_pin(ro_pin) {
                return Err(ServerError::InvalidConfig(
                    "read-only PIN must be exactly 6 ASCII digits (000000..999999)".to_string(),
                ));
            }
        }
        if let Some(ref tok) = self.bearer_token {
            if tok.trim().is_empty() {
                return Err(ServerError::InvalidConfig(
                    "bearer_token cannot be empty or whitespace".to_string(),
                ));
            }
        }
        if let Some(ref ro_tok) = self.read_only_token {
            if ro_tok.trim().is_empty() {
                return Err(ServerError::InvalidConfig(
                    "read_only_token cannot be empty or whitespace".to_string(),
                ));
            }
        }
        if let Some(ref secret) = self.hmac_secret {
            if secret.is_empty() {
                return Err(ServerError::InvalidConfig(
                    "hmac_secret cannot be empty".to_string(),
                ));
            }
        }
        if let (Some(rw_p), Some(ro_p)) = (&self.pin, &self.read_only_pin) {
            if constant_time_secret_eq(rw_p.as_bytes(), ro_p.as_bytes()) {
                return Err(ServerError::InvalidConfig(
                    "read-write PIN and read-only PIN must be distinct".to_string(),
                ));
            }
        }
        if let (Some(rw_t), Some(ro_t)) = (&self.bearer_token, &self.read_only_token) {
            if constant_time_secret_eq(rw_t.trim().as_bytes(), ro_t.trim().as_bytes()) {
                return Err(ServerError::InvalidConfig(
                    "bearer_token and read_only_token must be distinct".to_string(),
                ));
            }
        }
        let has_any_secret = self.pin.is_some()
            || self.read_only_pin.is_some()
            || self.bearer_token.is_some()
            || self.read_only_token.is_some()
            || self.hmac_secret.is_some();

        if !has_any_secret && !self.allow_anonymous {
            return Err(ServerError::InvalidConfig(
                "at least one of pin, bearer_token, read_only_token, or hmac_secret must be configured when allow_anonymous is false".to_string(),
            ));
        }
        if self.max_failed_attempts == 0 {
            return Err(ServerError::InvalidConfig(
                "max_failed_attempts must be >= 1".to_string(),
            ));
        }
        Ok(())
    }
}

/// Returns `true` if `s` consists of exactly 6 ASCII digits (`'0'..='9'`).
#[inline]
pub fn is_valid_six_digit_pin(s: &str) -> bool {
    s.len() == 6 && s.bytes().all(|b| b.is_ascii_digit())
}

/// Generates a cryptographically random 6-digit PIN (`"000000"`..=`"999999"`) using the OS CSPRNG
/// with rejection sampling so every 6-digit code has strictly uniform probability.
pub fn generate_csprng_pin() -> Result<String, ServerError> {
    // Largest multiple of 1,000,000 <= u32::MAX (4,294,967,295) is 4,294,000,000.
    const UNIFORM_LIMIT: u32 = 4_294_000_000;
    let mut buf = [0u8; 4];
    for _ in 0..64 {
        getrandom::fill(&mut buf).map_err(|e| {
            ServerError::Crypto(format!("OS CSPRNG failed while generating PIN: {e}"))
        })?;
        let val = u32::from_le_bytes(buf);
        if val < UNIFORM_LIMIT {
            let pin_num = val % 1_000_000;
            return Ok(format!("{pin_num:06}"));
        }
    }
    Err(ServerError::Crypto(
        "CSPRNG rejection sampling exceeded retry bound".to_string(),
    ))
}

/// Mints a signed `HMAC-SHA256` capability token (`rsws1.<hex_claims>.<hex_sig>`).
pub fn issue_hmac_token(secret: &[u8], claims: &HmacClaims) -> Result<String, ServerError> {
    if secret.is_empty() {
        return Err(ServerError::InvalidConfig(
            "HMAC secret key cannot be empty".to_string(),
        ));
    }
    let json_bytes = serde_json::to_vec(claims)
        .map_err(|e| ServerError::Crypto(format!("failed to serialize HMAC claims: {e}")))?;
    let payload_hex = hex_encode(&json_bytes);
    let mut mac = HmacSha256::new_from_slice(secret)
        .map_err(|e| ServerError::Crypto(format!("failed to initialize HMAC-SHA256: {e}")))?;
    mac.update(payload_hex.as_bytes());
    let tag = mac.finalize().into_bytes();
    let sig_hex = hex_encode(tag.as_slice());
    Ok(format!("{HMAC_TOKEN_PREFIX}{payload_hex}.{sig_hex}"))
}

/// Constant-time byte comparison that hashes both inputs with SHA-256 and folds byte length
/// equality using `subtle::ConstantTimeEq`, preventing both content and length timing leaks.
#[inline]
pub fn constant_time_secret_eq(candidate: &[u8], expected: &[u8]) -> bool {
    bool::from(constant_time_secret_choice(candidate, expected))
}

#[inline]
fn constant_time_secret_choice(candidate: &[u8], expected: &[u8]) -> Choice {
    let cand_digest = Sha256::digest(candidate);
    let exp_digest = Sha256::digest(expected);
    let len_eq = (candidate.len() as u64).ct_eq(&(expected.len() as u64));
    cand_digest.as_slice().ct_eq(exp_digest.as_slice()) & len_eq
}

/// Extracts an authentication credential from HTTP headers (`Authorization: Bearer ...`,
/// `Authorization: Pin ...`, `X-Room-Pin`) or an optional query string parameter.
pub fn extract_http_credential(headers: &HeaderMap, query_token: Option<&str>) -> Option<String> {
    if let Some(auth_val) = headers.get(axum::http::header::AUTHORIZATION) {
        if let Ok(s) = auth_val.to_str() {
            let trimmed = s.trim();
            if !trimmed.is_empty() {
                return Some(trimmed.to_owned());
            }
        }
    }
    if let Some(pin_val) = headers.get("x-room-pin") {
        if let Ok(s) = pin_val.to_str() {
            let trimmed = s.trim();
            if !trimmed.is_empty() {
                return Some(trimmed.to_owned());
            }
        }
    }
    if let Some(q) = query_token {
        let trimmed = q.trim();
        if !trimmed.is_empty() {
            return Some(trimmed.to_owned());
        }
    }
    None
}

#[derive(Clone, Debug)]
struct IpAttemptRecord {
    failures: u32,
    window_started_ms: u64,
    locked_until_ms: Option<u64>,
    last_touched_ms: u64,
}

#[derive(Default)]
struct BruteForceTracker {
    by_ip: HashMap<IpAddr, IpAttemptRecord>,
}

impl BruteForceTracker {
    fn check_locked(&mut self, ip: IpAddr, now_ms: u64) -> Option<u64> {
        let rec = self.by_ip.get_mut(&ip)?;
        rec.last_touched_ms = now_ms;
        if let Some(until) = rec.locked_until_ms {
            if now_ms < until {
                return Some(until - now_ms);
            }
            // Lockout expired -> reset record cleanly.
            self.by_ip.remove(&ip);
        }
        None
    }

    fn record_failure(
        &mut self,
        ip: IpAddr,
        now_ms: u64,
        max_attempts: u32,
        window_ms: u64,
        lockout_ms: u64,
    ) {
        if self.by_ip.len() >= MAX_TRACKED_IPS && !self.by_ip.contains_key(&ip) {
            self.evict_stale_or_oldest(now_ms, window_ms);
        }
        let rec = self.by_ip.entry(ip).or_insert(IpAttemptRecord {
            failures: 0,
            window_started_ms: now_ms,
            locked_until_ms: None,
            last_touched_ms: now_ms,
        });
        rec.last_touched_ms = now_ms;
        if now_ms.saturating_sub(rec.window_started_ms) > window_ms {
            rec.failures = 0;
            rec.window_started_ms = now_ms;
        }
        rec.failures = rec.failures.saturating_add(1);
        if rec.failures >= max_attempts {
            rec.locked_until_ms = Some(now_ms.saturating_add(lockout_ms));
        }
    }

    fn clear_ip(&mut self, ip: IpAddr) {
        self.by_ip.remove(&ip);
    }

    fn evict_stale_or_oldest(&mut self, now_ms: u64, window_ms: u64) {
        self.by_ip.retain(|_, rec| {
            let active_lock = rec.locked_until_ms.is_some_and(|u| now_ms < u);
            let active_window = now_ms.saturating_sub(rec.window_started_ms) <= window_ms;
            active_lock || active_window
        });
        if self.by_ip.len() >= MAX_TRACKED_IPS {
            if let Some((&oldest_ip, _)) = self
                .by_ip
                .iter()
                .min_by_key(|(_, rec)| rec.last_touched_ms)
            {
                self.by_ip.remove(&oldest_ip);
            }
        }
    }
}

/// Thread-safe authentication & authorization gate shared across all HTTP and WebSocket routes.
pub struct AuthManager {
    config: AuthConfig,
    tracker: Mutex<BruteForceTracker>,
}

impl fmt::Debug for AuthManager {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("AuthManager")
            .field("config", &self.config)
            .finish()
    }
}

impl AuthManager {
    /// Constructs and validates an [`AuthManager`], normalizing configured Bearer tokens by
    /// trimming leading/trailing whitespace consistently with [`AuthConfig::validate`].
    pub fn new(mut config: AuthConfig) -> Result<Self, ServerError> {
        config.validate()?;
        config.bearer_token = config.bearer_token.map(|t| t.trim().to_owned());
        config.read_only_token = config.read_only_token.map(|t| t.trim().to_owned());
        Ok(Self {
            config,
            tracker: Mutex::new(BruteForceTracker::default()),
        })
    }

    /// Returns the active 6-digit PIN if configured (for displaying to the host user in CLI/Desktop UI).
    #[inline]
    pub fn pin(&self) -> Option<&str> {
        self.config.pin.as_deref()
    }

    /// Returns the underlying redacted-debug [`AuthConfig`].
    #[inline]
    pub const fn config(&self) -> &AuthConfig {
        &self.config
    }

    /// Single unified access verification function (`MC1`, `MC6`) used by every HTTP endpoint
    /// (`/health`, `/api/rooms/{room}/info`, `/api/rooms/{room}/export.xlsx`, `/ws/{room}`)
    /// AND by the WebSocket `CLIENT_HELLO` handshake.
    pub fn verify_room_access(
        &self,
        scope: EndpointScope<'_>,
        raw_credential: Option<&str>,
        client_ip: IpAddr,
        now_ms: u64,
    ) -> Result<Option<VerifiedAccess>, AuthDenial> {
        // Always enforce per-IP brute-force lockout FIRST across every HTTP endpoint,
        // WebSocket upgrade (even without headers), and `CLIENT_HELLO` handshake.
        if let Some(retry_after_ms) = self.check_ip_lockout(client_ip, now_ms) {
            return Err(AuthDenial::RateLimited { retry_after_ms });
        }

        let normalized = raw_credential
            .map(normalize_raw_credential)
            .filter(|s| !s.is_empty());

        match scope {
            EndpointScope::Health => {
                if let Some(cred) = normalized {
                    let outcome = self.evaluate_credential(cred, None, false, client_ip, now_ms)?;
                    Ok(Some(outcome.access))
                } else {
                    Ok(Some(VerifiedAccess {
                        role: RoomRole::ReadOnly,
                        method: AuthMethod::Anonymous,
                    }))
                }
            }
            EndpointScope::RoomWebSocketUpgrade { room_id } => match normalized {
                Some(cred) => {
                    let allow_clear = room_id.is_some();
                    let outcome =
                        self.evaluate_credential(cred, room_id, allow_clear, client_ip, now_ms)?;
                    if room_id.is_none() && outcome.room_scoped {
                        // Room-scoped HMAC token is cryptographically valid and unexpired, so the
                        // socket may enter the `CLIENT_HELLO` handshake sandbox, MUST NOT receive
                        // an unbound `VerifiedAccess` grant until `CLIENT_HELLO.room_id` is checked!
                        Ok(None)
                    } else {
                        Ok(Some(outcome.access))
                    }
                }
                None => {
                    // Browser WebSocket API cannot attach HTTP Authorization headers; permit
                    // upgrade into the timed handshake sandbox where CLIENT_HELLO must authenticate.
                    Ok(None)
                }
            },
            EndpointScope::RoomRead { room_id } | EndpointScope::RoomClientHello { room_id } => {
                match normalized {
                    Some(cred) => {
                        let outcome = self.evaluate_credential(
                            cred,
                            Some(room_id),
                            true,
                            client_ip,
                            now_ms,
                        )?;
                        Ok(Some(outcome.access))
                    }
                    None if self.config.allow_anonymous && !self.has_any_configured_secret() => {
                        Ok(Some(VerifiedAccess {
                            role: RoomRole::ReadWrite,
                            method: AuthMethod::Anonymous,
                        }))
                    }
                    None => Err(AuthDenial::MissingCredentials),
                }
            }
        }
    }

    fn has_any_configured_secret(&self) -> bool {
        self.config.pin.is_some()
            || self.config.read_only_pin.is_some()
            || self.config.bearer_token.is_some()
            || self.config.read_only_token.is_some()
            || self.config.hmac_secret.is_some()
    }

    fn check_ip_lockout(&self, ip: IpAddr, now_ms: u64) -> Option<u64> {
        let mut guard = match self.tracker.lock() {
            Ok(g) => g,
            Err(poisoned) => poisoned.into_inner(),
        };
        guard.check_locked(ip, now_ms)
    }

    fn record_ip_failure(&self, ip: IpAddr, now_ms: u64) {
        let mut guard = match self.tracker.lock() {
            Ok(g) => g,
            Err(poisoned) => poisoned.into_inner(),
        };
        guard.record_failure(
            ip,
            now_ms,
            self.config.max_failed_attempts,
            self.config.brute_force_window_ms,
            self.config.brute_force_lockout_ms,
        );
    }

    fn clear_ip_failures(&self, ip: IpAddr) {
        let mut guard = match self.tracker.lock() {
            Ok(g) => g,
            Err(poisoned) => poisoned.into_inner(),
        };
        guard.clear_ip(ip);
    }

    fn evaluate_credential(
        &self,
        cred: &str,
        target_room: Option<&str>,
        allow_clear_failures: bool,
        client_ip: IpAddr,
        now_ms: u64,
    ) -> Result<EvaluatedCredential, AuthDenial> {
        let cred_bytes = cred.as_bytes();

        // Evaluate all configured static credentials without early branching to avoid timing leaks.
        let rw_pin_match = match &self.config.pin {
            Some(pin) => constant_time_secret_choice(cred_bytes, pin.as_bytes()),
            None => Choice::from(0u8),
        };
        let ro_pin_match = match &self.config.read_only_pin {
            Some(pin) => constant_time_secret_choice(cred_bytes, pin.as_bytes()),
            None => Choice::from(0u8),
        };
        let rw_tok_match = match &self.config.bearer_token {
            Some(tok) => constant_time_secret_choice(cred_bytes, tok.trim().as_bytes()),
            None => Choice::from(0u8),
        };
        let ro_tok_match = match &self.config.read_only_token {
            Some(tok) => constant_time_secret_choice(cred_bytes, tok.trim().as_bytes()),
            None => Choice::from(0u8),
        };

        if bool::from(rw_tok_match) {
            if allow_clear_failures {
                self.clear_ip_failures(client_ip);
            }
            return Ok(EvaluatedCredential {
                access: VerifiedAccess {
                    role: RoomRole::ReadWrite,
                    method: AuthMethod::BearerToken,
                },
                room_scoped: false,
            });
        }
        if bool::from(rw_pin_match) {
            if allow_clear_failures {
                self.clear_ip_failures(client_ip);
            }
            return Ok(EvaluatedCredential {
                access: VerifiedAccess {
                    role: RoomRole::ReadWrite,
                    method: AuthMethod::Pin,
                },
                room_scoped: false,
            });
        }
        // Lower-privilege `ReadOnly` credentials MUST NEVER clear per-IP brute-force counters,
        // preventing a viewer from resetting failed 6-digit ReadWrite PIN guesses!
        if bool::from(ro_tok_match) {
            return Ok(EvaluatedCredential {
                access: VerifiedAccess {
                    role: RoomRole::ReadOnly,
                    method: AuthMethod::BearerToken,
                },
                room_scoped: false,
            });
        }
        if bool::from(ro_pin_match) {
            return Ok(EvaluatedCredential {
                access: VerifiedAccess {
                    role: RoomRole::ReadOnly,
                    method: AuthMethod::Pin,
                },
                room_scoped: false,
            });
        }

        // Check signed HMAC-SHA256 capability token (`rsws1.<hex_claims>.<hex_sig>`) if configured.
        if let Some(ref secret) = self.config.hmac_secret {
            if let Some(rest) = cred.strip_prefix(HMAC_TOKEN_PREFIX) {
                match verify_hmac_token_inner(secret, rest, target_room, now_ms) {
                    Ok(claims) => {
                        let is_wildcard = claims.room == "*";
                        if allow_clear_failures && claims.role.can_write() && is_wildcard {
                            self.clear_ip_failures(client_ip);
                        }
                        return Ok(EvaluatedCredential {
                            access: VerifiedAccess {
                                role: claims.role,
                                method: AuthMethod::HmacSha256,
                            },
                            room_scoped: !is_wildcard,
                        });
                    }
                    Err(denial @ (AuthDenial::ExpiredToken | AuthDenial::RoomMismatch)) => {
                        // Cryptographic signature succeeded, only temporal/scope claim rejected.
                        return Err(denial);
                    }
                    Err(denial) => {
                        self.record_ip_failure(client_ip, now_ms);
                        return Err(denial);
                    }
                }
            }
        }

        if self.config.allow_anonymous && !self.has_any_configured_secret() {
            return Ok(EvaluatedCredential {
                access: VerifiedAccess {
                    role: RoomRole::ReadWrite,
                    method: AuthMethod::Anonymous,
                },
                room_scoped: false,
            });
        }

        self.record_ip_failure(client_ip, now_ms);
        Err(AuthDenial::InvalidCredentials)
    }
}

struct EvaluatedCredential {
    access: VerifiedAccess,
    room_scoped: bool,
}

fn normalize_raw_credential(raw: &str) -> &str {
    let trimmed = raw.trim();
    if let Some(rest) = strip_ascii_prefix_ignore_case(trimmed, "bearer ") {
        rest.trim()
    } else if let Some(rest) = strip_ascii_prefix_ignore_case(trimmed, "pin ") {
        rest.trim()
    } else {
        trimmed
    }
}

fn verify_hmac_token_inner(
    secret: &[u8],
    rest: &str,
    target_room: Option<&str>,
    now_ms: u64,
) -> Result<HmacClaims, AuthDenial> {
    let Some((payload_hex, sig_hex)) = rest.split_once('.') else {
        return Err(AuthDenial::InvalidCredentials);
    };
    if payload_hex.is_empty() || sig_hex.len() != 64 {
        return Err(AuthDenial::InvalidCredentials);
    };
    let Some(candidate_sig) = hex_decode(sig_hex) else {
        return Err(AuthDenial::InvalidCredentials);
    };
    let Ok(mut mac) = HmacSha256::new_from_slice(secret) else {
        return Err(AuthDenial::InvalidCredentials);
    };
    mac.update(payload_hex.as_bytes());
    let expected_sig = mac.finalize().into_bytes();

    // Constant-time 32-byte MAC verification.
    if !bool::from(candidate_sig.as_slice().ct_eq(expected_sig.as_slice())) {
        return Err(AuthDenial::InvalidCredentials);
    }

    let Some(claims_bytes) = hex_decode(payload_hex) else {
        return Err(AuthDenial::InvalidCredentials);
    };
    let Ok(claims) = serde_json::from_slice::<HmacClaims>(&claims_bytes) else {
        return Err(AuthDenial::InvalidCredentials);
    };

    if now_ms > claims.exp_unix_ms {
        return Err(AuthDenial::ExpiredToken);
    }
    if let Some(req_room) = target_room {
        if claims.room != "*" && claims.room != req_room {
            return Err(AuthDenial::RoomMismatch);
        }
    }
    Ok(claims)
}

fn hex_encode(bytes: &[u8]) -> String {
    const LUT: &[u8; 16] = b"0123456789abcdef";
    let mut out = String::with_capacity(bytes.len() * 2);
    for &b in bytes {
        out.push(LUT[(b >> 4) as usize] as char);
        out.push(LUT[(b & 0x0F) as usize] as char);
    }
    out
}

fn hex_decode(hex_str: &str) -> Option<Vec<u8>> {
    if !hex_str.len().is_multiple_of(2) {
        return None;
    }
    let bytes = hex_str.as_bytes();
    let mut out = Vec::with_capacity(bytes.len() / 2);
    let mut i = 0;
    while i < bytes.len() {
        let hi = hex_nibble(bytes[i])?;
        let lo = hex_nibble(bytes[i + 1])?;
        out.push((hi << 4) | lo);
        i += 2;
    }
    Some(out)
}

#[inline]
const fn hex_nibble(b: u8) -> Option<u8> {
    match b {
        b'0'..=b'9' => Some(b - b'0'),
        b'a'..=b'f' => Some(b - b'a' + 10),
        b'A'..=b'F' => Some(b - b'A' + 10),
        _ => None,
    }
}

#[cfg(test)]
mod utf8_auth_dos_tests {
    use std::net::{IpAddr, Ipv4Addr};

    use super::*;

    #[test]
    fn normalize_and_verify_credentials_never_panic_on_multibyte_utf8_dos_inputs() {
        // Adversarial multi-byte UTF-8 inputs designed to land across byte boundaries 4 (`"pin "`)
        // and 7 (`"bearer "`) — previously panicked and aborted release server (`panic = "abort"`)!
        let samples = [
            "中文名称测试",
            "表格区域",
            "Đơn hàng nhãn mác",
            "📊🚀🎯🔥✅",
            "a中文名称测试",
            "ab中文名称测试",
            "abc中文名称测试",
            "aĐơn hàng",
            "abĐơn hàng",
            "a📊🚀🎯",
            "ab📊🚀🎯",
            "abc📊🚀🎯",
        ];

        let cfg = AuthConfig {
            pin: Some("123456".to_string()),
            bearer_token: Some("valid-secret-token".to_string()),
            max_failed_attempts: 1000,
            ..AuthConfig::default()
        };
        let auth = match AuthManager::new(cfg) {
            Ok(a) => a,
            Err(e) => panic!("valid auth config: {e}"),
        };
        let ip = IpAddr::V4(Ipv4Addr::new(127, 0, 0, 1));

        for sample in samples {
            let bounds: Vec<usize> = sample
                .char_indices()
                .map(|(i, _)| i)
                .chain(std::iter::once(sample.len()))
                .filter(|&len| len > 0)
                .collect();

            for &end in &bounds {
                let raw = &sample[..end];
                assert_eq!(normalize_raw_credential(raw), raw.trim());

                // Verify all endpoint scopes reject cleanly with InvalidCredentials (never panic!)
                assert_eq!(
                    auth.verify_room_access(EndpointScope::Health, Some(raw), ip, 1000),
                    Err(AuthDenial::InvalidCredentials)
                );
                assert_eq!(
                    auth.verify_room_access(
                        EndpointScope::RoomRead { room_id: "r1" },
                        Some(raw),
                        ip,
                        1001,
                    ),
                    Err(AuthDenial::InvalidCredentials)
                );
                assert_eq!(
                    auth.verify_room_access(
                        EndpointScope::RoomClientHello { room_id: "r1" },
                        Some(raw),
                        ip,
                        1002,
                    ),
                    Err(AuthDenial::InvalidCredentials)
                );
                assert_eq!(
                    auth.verify_room_access(
                        EndpointScope::RoomWebSocketUpgrade {
                            room_id: Some("r1"),
                        },
                        Some(raw),
                        ip,
                        1003,
                    ),
                    Err(AuthDenial::InvalidCredentials)
                );

                // Prefixed non-ASCII credentials strip the ASCII scheme safely and fail auth cleanly
                let bearer_raw = format!("BeArEr {raw}");
                assert_eq!(normalize_raw_credential(&bearer_raw), raw.trim());
                let pin_raw = format!("PiN {raw}");
                assert_eq!(normalize_raw_credential(&pin_raw), raw.trim());
            }
        }

        // Valid ASCII credentials still authenticate properly after adversarial attempts
        assert_eq!(normalize_raw_credential("  BeArEr  valid-secret-token "), "valid-secret-token");
        assert_eq!(normalize_raw_credential("  PiN 123456 "), "123456");
        let ok = auth.verify_room_access(
            EndpointScope::RoomClientHello { room_id: "r1" },
            Some("Bearer valid-secret-token"),
            ip,
            2000,
        );
        assert!(ok.is_ok(), "valid Bearer token must still succeed: {ok:?}");
    }
}
