//! HTTP REST routes and `RSWS v1` Binary WebSocket Handler.
//!
//! Enforces:
//! - Unified [`AuthManager::verify_room_access`] across all HTTP routes, WebSocket upgrades (blocking
//!   locked-out IPs immediately even when headers are omitted), AND `CLIENT_HELLO` handshakes
//!   (always re-verifying room scope and `exp_unix_ms` against `CLIENT_HELLO.room_id` to prevent
//!   cross-room HMAC bypass).
//! - Pre-authentication DoS defenses: bounded total WebSocket connection `Semaphore`, bounded
//!   pending-handshake `Semaphore`, and a small pre-auth frame cap (`256 KiB` default) enforced at
//!   the WebSocket frame-header layer BEFORE any multi-megabyte buffer is reserved, upgraded
//!   dynamically to `max_frame_bytes` (`<= 16 MiB`) only after `CLIENT_HELLO` authenticates.
//! - Read-only isolation: `GET /info`, `GET /export.xlsx`, and `ReadOnly` `CLIENT_HELLO` sessions
//!   never create empty rooms on disk or exhaust `max_rooms`.
//! - Clean departure on `PRESENCE_UPDATE (leaving = true)` without spurious `SERVER_BUSY` errors.

use std::future::poll_fn;
use std::io::{self, Read, Write};
use std::net::{Ipv4Addr, Ipv6Addr, SocketAddr};
use std::pin::Pin;
use std::sync::Arc;
use std::task::{Context, Poll, Waker};
use std::time::{Duration, Instant};

use axum::Json;
use axum::Router;
use axum::body::Body;
use axum::extract::{ConnectInfo, OriginalUri, Path, Query, State};
use axum::http::{HeaderMap, HeaderValue, Method, Request, StatusCode, header};
use axum::middleware::{self, Next};
use axum::response::{IntoResponse, Response};
use axum::routing::get;
use bytes::Bytes;
use hyper_util::rt::TokioIo;
use rspreadsheet_collab::{
    ClientHelloFrame, ErrorFrame, MAX_RSWS_FRAME_BYTES, RSWS_PROTOCOL_VERSION, RswsCodecOptions,
    RswsErrorKind, RswsFrame, decode_rsws_frame_with_options, encode_rsws_frame,
    rsws_error_code,
};
use serde::{Deserialize, Serialize};
use tokio::io::{AsyncRead, AsyncReadExt, AsyncWrite, AsyncWriteExt, ReadBuf};
use tokio::sync::{OwnedSemaphorePermit, Semaphore};
use tokio::time::timeout;
use tokio_util::sync::CancellationToken;
use tokio_util::task::TaskTracker;
use tungstenite::Error as WsError;
use tungstenite::handshake::derive_accept_key;
use tungstenite::protocol::frame::coding::CloseCode;
use tungstenite::protocol::{CloseFrame, Message, Role, WebSocket, WebSocketConfig};

use crate::auth::{AuthDenial, AuthManager, EndpointScope, extract_http_credential};
use crate::error::{ServerError, StorageError};
use crate::room::{JoinedPeerSession, OpDeltaReject, RoomHandle, RoomManager, unix_now_ms};
use crate::static_files::{StaticDirServer, contains_raw_traversal_pattern, security_headers};
use crate::storage::validate_room_id;

/// Minimum interval between processed `PRESENCE_UPDATE` frames (`50 ms` = max `20 packets/s/client`).
pub const MIN_SERVER_PRESENCE_INTERVAL_MS: u64 = 50;

/// Default sustained `OP_DELTA` rate limit per client (`200 packets/s`).
pub const DEFAULT_OP_DELTA_RATE_PER_SEC: u32 = 200;

/// Default `OP_DELTA` burst allowance per client (`400 packets`).
pub const DEFAULT_OP_DELTA_BURST: u32 = 400;

/// Default timeout waiting for `CLIENT_HELLO` after WebSocket upgrade (`10,000 ms`).
pub const DEFAULT_HANDSHAKE_TIMEOUT_MS: u64 = 10_000;

/// Default maximum simultaneous WebSocket connections across the server.
pub const DEFAULT_MAX_WS_CONNECTIONS: usize = 1_024;

/// Default maximum simultaneous unauthenticated WebSocket sockets waiting for `CLIENT_HELLO`.
pub const DEFAULT_MAX_PENDING_HANDSHAKES: usize = 128;

/// Default maximum `CLIENT_HELLO` frame size permitted before authentication (`256 KiB`).
pub const DEFAULT_MAX_PRE_AUTH_FRAME_BYTES: usize = 256 * 1024;

/// Post-auth transport headroom above `max_frame_bytes` (`1 MiB`) so frames slightly exceeding
/// `max_frame_bytes` receive a structured `0x7F ERROR_FRAME` (`FRAME_TOO_LARGE = 1003`) while
/// multi-gigabyte streams are rejected immediately at the 10-byte WebSocket header check.
const TRANSPORT_OOM_GUARD_HEADROOM_BYTES: usize = 1024 * 1024;

/// Small pre-auth transport headroom (`4 KiB`) above `max_pre_auth_frame_bytes`.
const PRE_AUTH_HEADROOM_BYTES: usize = 4 * 1024;

/// Per-connection and server-wide WebSocket traffic & resource limits.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub struct RateLimitConfig {
    /// Minimum spacing between `PRESENCE_UPDATE` broadcasts per client (`clamped >= 50 ms` => `<= 20/s`).
    pub presence_min_interval_ms: u64,
    /// Maximum sustained `OP_DELTA` frames per second per client.
    pub op_delta_per_sec: u32,
    /// Maximum burst `OP_DELTA` tokens per client.
    pub op_delta_burst: u32,
    /// Maximum time allowed to receive a valid `CLIENT_HELLO` frame after socket upgrade.
    pub handshake_timeout_ms: u64,
    /// Maximum total concurrent WebSocket connections allowed across the server.
    pub max_ws_connections: usize,
    /// Maximum concurrent pre-authentication connections waiting for `CLIENT_HELLO`.
    pub max_pending_handshakes: usize,
    /// Maximum binary frame size accepted prior to `CLIENT_HELLO` authentication.
    pub max_pre_auth_frame_bytes: usize,
}

impl Default for RateLimitConfig {
    fn default() -> Self {
        Self {
            presence_min_interval_ms: MIN_SERVER_PRESENCE_INTERVAL_MS,
            op_delta_per_sec: DEFAULT_OP_DELTA_RATE_PER_SEC,
            op_delta_burst: DEFAULT_OP_DELTA_BURST,
            handshake_timeout_ms: DEFAULT_HANDSHAKE_TIMEOUT_MS,
            max_ws_connections: DEFAULT_MAX_WS_CONNECTIONS,
            max_pending_handshakes: DEFAULT_MAX_PENDING_HANDSHAKES,
            max_pre_auth_frame_bytes: DEFAULT_MAX_PRE_AUTH_FRAME_BYTES,
        }
    }
}

impl RateLimitConfig {
    pub(crate) fn sanitized(self) -> Self {
        Self {
            presence_min_interval_ms: self
                .presence_min_interval_ms
                .max(MIN_SERVER_PRESENCE_INTERVAL_MS),
            op_delta_per_sec: self.op_delta_per_sec.max(1),
            op_delta_burst: self.op_delta_burst.max(1),
            handshake_timeout_ms: self.handshake_timeout_ms.max(100),
            max_ws_connections: self.max_ws_connections.max(1),
            max_pending_handshakes: self.max_pending_handshakes.max(1),
            max_pre_auth_frame_bytes: self
                .max_pre_auth_frame_bytes
                .clamp(1024, MAX_RSWS_FRAME_BYTES),
        }
    }
}

/// Shared application state injected into Axum HTTP and WebSocket handlers.
#[derive(Clone)]
pub(crate) struct AppState {
    pub auth: Arc<AuthManager>,
    pub rooms: Arc<RoomManager>,
    pub static_server: Option<Arc<StaticDirServer>>,
    pub rate_limits: RateLimitConfig,
    pub allowed_origins: Arc<Vec<AllowedOrigin>>,
    pub ws_conn_semaphore: Arc<Semaphore>,
    pub ws_handshake_semaphore: Arc<Semaphore>,
    pub ws_tasks: TaskTracker,
    pub shutdown_token: CancellationToken,
}

#[derive(Clone, Debug, Default, Deserialize)]
struct AuthQueryParams {
    token: Option<String>,
    pin: Option<String>,
}

impl AuthQueryParams {
    fn credential(&self) -> Option<&str> {
        self.token.as_deref().or(self.pin.as_deref())
    }
}

#[derive(Serialize)]
struct HealthResponse {
    status: &'static str,
    protocol: &'static str,
    protocol_version: u8,
    active_rooms: usize,
}

#[derive(Serialize)]
struct RoomInfoResponse {
    room_id: String,
    active_peers: usize,
    sheet_count: usize,
    oplog_len: usize,
    wal_bytes: u64,
    dirty_since_save: bool,
    role: &'static str,
    room_timezone_offset_minutes: i32,
}

#[derive(Serialize)]
struct ApiErrorBody {
    error: &'static str,
    code: u16,
    message: String,
}

/// Builds the complete Axum router with raw-URI path-traversal guard middleware, REST APIs,
/// `RSWS v1` WebSocket endpoints, and optional static web directory fallback.
pub(crate) fn build_router(state: AppState) -> Router {
    Router::new()
        .route("/health", get(handle_health))
        .route("/api/rooms/{room}/info", get(handle_room_info))
        .route("/api/rooms/{room}/export.xlsx", get(handle_room_export_xlsx))
        .route("/ws", get(handle_ws_without_path_room))
        .route("/ws/{room}", get(handle_ws_with_path_room))
        .fallback(get(handle_fallback))
        .layer(middleware::from_fn(reject_raw_uri_traversal_middleware))
        .with_state(state)
}

/// Pre-routing middleware inspecting `OriginalUri` BEFORE Hyper/Axum path normalization so
/// traversal requests like `/api/rooms/../etc/info`, `/../../secret`, or `/%2e%2e/secret` are
/// unconditionally blocked with `400 Bad Request`.
async fn reject_raw_uri_traversal_middleware(
    OriginalUri(orig_uri): OriginalUri,
    request: Request<Body>,
    next: Next,
) -> Response {
    if contains_raw_traversal_pattern(orig_uri.path()) {
        return json_error_response(
            StatusCode::BAD_REQUEST,
            "PATH_TRAVERSAL_REJECTED",
            rsws_error_code::INVALID_PROTOCOL,
            "Unsafe URI path or directory traversal sequence rejected.".to_string(),
        );
    }
    next.run(request).await
}

async fn handle_health(
    State(state): State<AppState>,
    ConnectInfo(peer_addr): ConnectInfo<SocketAddr>,
    headers: HeaderMap,
    Query(query): Query<AuthQueryParams>,
) -> Response {
    let now_ms = unix_now_ms();
    let cred = extract_http_credential(&headers, query.credential());
    if let Err(denial) = state.auth.verify_room_access(
        EndpointScope::Health,
        cred.as_deref(),
        peer_addr.ip(),
        now_ms,
    ) {
        return auth_denial_http_response(&denial);
    }

    let body = HealthResponse {
        status: "ok",
        protocol: "rsws-v2",
        protocol_version: RSWS_PROTOCOL_VERSION,
        active_rooms: state.rooms.room_count(),
    };
    (StatusCode::OK, security_headers(), Json(body)).into_response()
}

async fn handle_room_info(
    State(state): State<AppState>,
    ConnectInfo(peer_addr): ConnectInfo<SocketAddr>,
    Path(room_id): Path<String>,
    headers: HeaderMap,
    Query(query): Query<AuthQueryParams>,
) -> Response {
    if validate_room_id(&room_id).is_err() {
        return json_error_response(
            StatusCode::BAD_REQUEST,
            "INVALID_ROOM_ID",
            rsws_error_code::INVALID_PROTOCOL,
            format!("Invalid room identifier {room_id:?}: must match [a-zA-Z0-9_-]{{1,64}}."),
        );
    }

    let now_ms = unix_now_ms();
    let cred = extract_http_credential(&headers, query.credential());
    let grant = match state.auth.verify_room_access(
        EndpointScope::RoomRead { room_id: &room_id },
        cred.as_deref(),
        peer_addr.ip(),
        now_ms,
    ) {
        Ok(Some(g)) => g,
        Ok(None) => return auth_denial_http_response(&AuthDenial::MissingCredentials),
        Err(denial) => return auth_denial_http_response(&denial),
    };

    // HTTP `GET /info` is strictly side-effect-free (`#7`): never creates brand-new rooms on disk!
    let room = match state.rooms.open_existing_room(&room_id).await {
        Ok(r) => r,
        Err(err) => return server_error_http_response(err),
    };

    let snap = room.info_snapshot().await;
    let body = RoomInfoResponse {
        room_id: snap.room_id,
        active_peers: snap.active_peers,
        sheet_count: snap.sheet_count,
        oplog_len: snap.oplog_len,
        wal_bytes: snap.wal_bytes,
        dirty_since_save: snap.dirty_since_save,
        role: grant.role.as_str(),
        room_timezone_offset_minutes: snap.room_timezone_offset_minutes,
    };
    (StatusCode::OK, security_headers(), Json(body)).into_response()
}

async fn handle_room_export_xlsx(
    State(state): State<AppState>,
    ConnectInfo(peer_addr): ConnectInfo<SocketAddr>,
    Path(room_id): Path<String>,
    headers: HeaderMap,
    Query(query): Query<AuthQueryParams>,
) -> Response {
    if validate_room_id(&room_id).is_err() {
        return json_error_response(
            StatusCode::BAD_REQUEST,
            "INVALID_ROOM_ID",
            rsws_error_code::INVALID_PROTOCOL,
            format!("Invalid room identifier {room_id:?}: must match [a-zA-Z0-9_-]{{1,64}}."),
        );
    }

    let now_ms = unix_now_ms();
    let cred = extract_http_credential(&headers, query.credential());
    if let Err(denial) = state.auth.verify_room_access(
        EndpointScope::RoomRead { room_id: &room_id },
        cred.as_deref(),
        peer_addr.ip(),
        now_ms,
    ) {
        return auth_denial_http_response(&denial);
    }

    // HTTP `GET /export.xlsx` is strictly side-effect-free (`#7`): never creates brand-new rooms!
    let room = match state.rooms.open_existing_room(&room_id).await {
        Ok(r) => r,
        Err(err) => return server_error_http_response(err),
    };

    let xlsx_bytes = match room.export_xlsx_bytes().await {
        Ok(b) => b,
        Err(err) => return server_error_http_response(err),
    };

    let mut resp_headers = security_headers();
    resp_headers.insert(
        header::CONTENT_TYPE,
        HeaderValue::from_static(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        ),
    );
    let disposition = format!("attachment; filename=\"{room_id}.xlsx\"");
    if let Ok(val) = HeaderValue::from_str(&disposition) {
        resp_headers.insert(header::CONTENT_DISPOSITION, val);
    }

    (StatusCode::OK, resp_headers, Body::from(xlsx_bytes)).into_response()
}

async fn handle_ws_without_path_room(
    State(state): State<AppState>,
    ConnectInfo(peer_addr): ConnectInfo<SocketAddr>,
    Query(query): Query<AuthQueryParams>,
    request: Request<Body>,
) -> Response {
    upgrade_rsws_websocket(state, peer_addr, None, query, request)
}

async fn handle_ws_with_path_room(
    State(state): State<AppState>,
    ConnectInfo(peer_addr): ConnectInfo<SocketAddr>,
    Path(room_id): Path<String>,
    Query(query): Query<AuthQueryParams>,
    request: Request<Body>,
) -> Response {
    if validate_room_id(&room_id).is_err() {
        return json_error_response(
            StatusCode::BAD_REQUEST,
            "INVALID_ROOM_ID",
            rsws_error_code::INVALID_PROTOCOL,
            format!("Invalid room identifier {room_id:?}: must match [a-zA-Z0-9_-]{{1,64}}."),
        );
    }
    upgrade_rsws_websocket(state, peer_addr, Some(room_id), query, request)
}

async fn handle_fallback(
    State(state): State<AppState>,
    OriginalUri(orig_uri): OriginalUri,
) -> Response {
    if let Some(ref static_srv) = state.static_server {
        return static_srv.serve_request(orig_uri.path()).await;
    }
    json_error_response(
        StatusCode::NOT_FOUND,
        "NOT_FOUND",
        rsws_error_code::ROOM_NOT_FOUND,
        "Endpoint not found.".to_string(),
    )
}

/* ============================================================================
 * Zero-Unsafe Single-Task Async WebSocket Adapter with Dynamic Pre/Post-Auth Caps
 * ============================================================================ */

struct BridgeIo<S> {
    inner: S,
    waker: Option<Waker>,
}

impl<S: AsyncRead + Unpin> Read for BridgeIo<S> {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        let Some(ref waker) = self.waker else {
            return Err(io::Error::from(io::ErrorKind::WouldBlock));
        };
        let mut cx = Context::from_waker(waker);
        let mut rbuf = ReadBuf::new(buf);
        match Pin::new(&mut self.inner).poll_read(&mut cx, &mut rbuf) {
            Poll::Ready(Ok(())) => Ok(rbuf.filled().len()),
            Poll::Ready(Err(err)) => Err(err),
            Poll::Pending => Err(io::Error::from(io::ErrorKind::WouldBlock)),
        }
    }
}

impl<S: AsyncWrite + Unpin> Write for BridgeIo<S> {
    fn write(&mut self, buf: &[u8]) -> io::Result<usize> {
        let Some(ref waker) = self.waker else {
            return Err(io::Error::from(io::ErrorKind::WouldBlock));
        };
        let mut cx = Context::from_waker(waker);
        match Pin::new(&mut self.inner).poll_write(&mut cx, buf) {
            Poll::Ready(res) => res,
            Poll::Pending => Err(io::Error::from(io::ErrorKind::WouldBlock)),
        }
    }

    fn flush(&mut self) -> io::Result<()> {
        let Some(ref waker) = self.waker else {
            return Err(io::Error::from(io::ErrorKind::WouldBlock));
        };
        let mut cx = Context::from_waker(waker);
        match Pin::new(&mut self.inner).poll_flush(&mut cx) {
            Poll::Ready(res) => res,
            Poll::Pending => Err(io::Error::from(io::ErrorKind::WouldBlock)),
        }
    }
}

struct ServerWsSocket<S> {
    ws: WebSocket<BridgeIo<S>>,
    ended: bool,
}

impl<S: AsyncRead + AsyncWrite + Unpin> ServerWsSocket<S> {
    fn from_raw_pre_auth(stream: S, pre_auth_transport_cap: usize) -> Self {
        let mut cfg = WebSocketConfig::default();
        cfg.read_buffer_size = 8 * 1024;
        cfg.write_buffer_size = 8 * 1024;
        cfg.max_write_buffer_size = pre_auth_transport_cap.saturating_add(64 * 1024);
        cfg.max_message_size = Some(pre_auth_transport_cap);
        cfg.max_frame_size = Some(pre_auth_transport_cap);
        let bridge = BridgeIo {
            inner: stream,
            waker: None,
        };
        Self {
            ws: WebSocket::from_raw_socket(bridge, Role::Server, Some(cfg)),
            ended: false,
        }
    }

    /// Dynamically raises frame/message size limits once `CLIENT_HELLO` passes `verify_room_access`.
    fn promote_post_auth_limits(&mut self, post_auth_transport_cap: usize) {
        self.ws.set_config(|cfg| {
            cfg.read_buffer_size = 16 * 1024;
            cfg.write_buffer_size = 16 * 1024;
            cfg.max_write_buffer_size = post_auth_transport_cap.saturating_add(64 * 1024);
            cfg.max_message_size = Some(post_auth_transport_cap);
            cfg.max_frame_size = Some(post_auth_transport_cap);
        });
    }

    async fn recv(&mut self) -> Option<Result<Message, WsError>> {
        if self.ended {
            return None;
        }
        poll_fn(|cx| {
            self.ws.get_mut().waker = Some(cx.waker().clone());
            match self.ws.read() {
                Ok(msg) => Poll::Ready(Some(Ok(msg))),
                Err(WsError::Io(ref e)) if e.kind() == io::ErrorKind::WouldBlock => Poll::Pending,
                Err(WsError::ConnectionClosed | WsError::AlreadyClosed) => {
                    self.ended = true;
                    Poll::Ready(None)
                }
                Err(err) => {
                    self.ended = true;
                    Poll::Ready(Some(Err(err)))
                }
            }
        })
        .await
    }

    async fn send(&mut self, msg: Message) -> Result<(), WsError> {
        match self.ws.write(msg) {
            Ok(()) => {}
            Err(WsError::Io(ref e)) if e.kind() == io::ErrorKind::WouldBlock => {}
            Err(err) => return Err(err),
        }
        self.flush().await
    }

    async fn flush(&mut self) -> Result<(), WsError> {
        poll_fn(|cx| {
            self.ws.get_mut().waker = Some(cx.waker().clone());
            match self.ws.flush() {
                Ok(()) | Err(WsError::ConnectionClosed) => Poll::Ready(Ok(())),
                Err(WsError::Io(ref e)) if e.kind() == io::ErrorKind::WouldBlock => Poll::Pending,
                Err(err) => Poll::Ready(Err(err)),
            }
        })
        .await
    }

    /// Half-closes the outbound write direction (`TCP FIN`) and briefly drains up to `256 KiB`
    /// into a stack scratch buffer (`0` heap growth) so Windows/Linux kernels deliver the outgoing
    /// `ERROR_FRAME` + `Close` cleanly instead of aborting with `TCP RST` (`WSAECONNRESET 10054`)
    /// when an oversized incoming frame was rejected at its 10-byte WebSocket header.
    async fn half_close_and_drain(&mut self) {
        self.ended = true;
        let stream = &mut self.ws.get_mut().inner;
        let _ = stream.shutdown().await;
        let _ = timeout(Duration::from_millis(40), async {
            let mut scratch = [0u8; 4096];
            for _ in 0..64 {
                match stream.read(&mut scratch).await {
                    Ok(0) | Err(_) => break,
                    Ok(_) => {}
                }
            }
        })
        .await;
    }
}

fn header_contains_ignore_case(headers: &HeaderMap, name: header::HeaderName, token: &str) -> bool {
    headers
        .get_all(name)
        .iter()
        .filter_map(|v| v.to_str().ok())
        .flat_map(|s| s.split(','))
        .any(|part| part.trim().eq_ignore_ascii_case(token))
}

fn validate_ws_upgrade_headers(method: &Method, headers: &HeaderMap) -> Result<String, Response> {
    if *method != Method::GET {
        return Err(json_error_response(
            StatusCode::METHOD_NOT_ALLOWED,
            "INVALID_WS_UPGRADE",
            rsws_error_code::INVALID_PROTOCOL,
            "WebSocket upgrade requires an HTTP GET request.".to_string(),
        ));
    }
    if !header_contains_ignore_case(headers, header::CONNECTION, "upgrade")
        || !header_contains_ignore_case(headers, header::UPGRADE, "websocket")
    {
        return Err(json_error_response(
            StatusCode::UPGRADE_REQUIRED,
            "INVALID_WS_UPGRADE",
            rsws_error_code::INVALID_PROTOCOL,
            "Missing `Connection: Upgrade` or `Upgrade: websocket` header.".to_string(),
        ));
    }
    let version_ok = headers
        .get(header::SEC_WEBSOCKET_VERSION)
        .and_then(|v| v.to_str().ok())
        .is_some_and(|s| s.trim() == "13");
    if !version_ok {
        return Err(json_error_response(
            StatusCode::BAD_REQUEST,
            "INVALID_WS_UPGRADE",
            rsws_error_code::INVALID_PROTOCOL,
            "WebSocket upgrade requires `Sec-WebSocket-Version: 13`.".to_string(),
        ));
    }
    let Some(sec_key) = headers
        .get(header::SEC_WEBSOCKET_KEY)
        .and_then(|v| v.to_str().ok())
        .map(str::trim)
        .filter(|s| !s.is_empty())
    else {
        return Err(json_error_response(
            StatusCode::BAD_REQUEST,
            "INVALID_WS_UPGRADE",
            rsws_error_code::INVALID_PROTOCOL,
            "Missing `Sec-WebSocket-Key` header.".to_string(),
        ));
    };
    Ok(derive_accept_key(sec_key.as_bytes()))
}

fn parse_authority_host_port(authority: &str) -> Option<(&str, Option<u16>)> {
    if authority.is_empty()
        || authority
            .bytes()
            .any(|b| b.is_ascii_control() || b.is_ascii_whitespace() || matches!(b, b'/' | b'\\' | b'@' | b'?' | b'#'))
    {
        return None;
    }
    if authority.starts_with('[') {
        let close = authority.find(']')?;
        if close <= 1 {
            return None;
        }
        let host = &authority[..=close];
        let rest = &authority[close + 1..];
        if rest.is_empty() {
            return Some((host, None));
        }
        let port_str = rest.strip_prefix(':')?;
        if port_str.is_empty() || !port_str.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        let port = port_str.parse::<u16>().ok()?;
        if port == 0 {
            return None;
        }
        return Some((host, Some(port)));
    }

    match authority.split_once(':') {
        None => {
            if authority.contains('[') || authority.contains(']') {
                return None;
            }
            Some((authority, None))
        }
        Some((host, port_str)) => {
            if host.is_empty()
                || host.contains('[')
                || host.contains(']')
                || port_str.is_empty()
                || !port_str.bytes().all(|b| b.is_ascii_digit())
            {
                return None;
            }
            let port = port_str.parse::<u16>().ok()?;
            if port == 0 {
                return None;
            }
            Some((host, Some(port)))
        }
    }
}

fn is_loopback_origin_host(host: &str) -> bool {
    host.eq_ignore_ascii_case("localhost") || host == "127.0.0.1" || host == "[::1]"
}

fn is_ip_literal_host(host: &str) -> bool {
    if host.parse::<Ipv4Addr>().is_ok() {
        return true;
    }
    host.strip_prefix('[')
        .and_then(|s| s.strip_suffix(']'))
        .is_some_and(|inner| inner.parse::<Ipv6Addr>().is_ok())
}

fn effective_http_port(scheme: &str, explicit: Option<u16>) -> u16 {
    explicit.unwrap_or_else(|| if scheme.eq_ignore_ascii_case("https") { 443 } else { 80 })
}

fn is_valid_origin_host(host: &str) -> bool {
    if host.is_empty() {
        return false;
    }
    if host.starts_with('[') {
        return host
            .strip_prefix('[')
            .and_then(|s| s.strip_suffix(']'))
            .is_some_and(|inner| inner.parse::<Ipv6Addr>().is_ok());
    }
    if host.starts_with('.') || host.ends_with('.') || host.contains("..") {
        return false;
    }
    host.bytes()
        .all(|b| b.is_ascii_alphanumeric() || matches!(b, b'-' | b'.' | b'_'))
}

/// Canonicalizes an origin/request `host` for comparison: bracketed IPv6 literals are parsed via
/// [`Ipv6Addr`] and formatted in RFC 5952 lowercase compressed form (`[2001:0db8:0:0:0:0:0:1]` ->
/// `[2001:db8::1]`), while DNS names and IPv4 literals are lowercased in ASCII.
fn canonicalize_origin_host(host: &str) -> String {
    if let Some(inner) = host.strip_prefix('[').and_then(|s| s.strip_suffix(']')) {
        if let Ok(ipv6) = inner.parse::<Ipv6Addr>() {
            return format!("[{ipv6}]");
        }
    }
    host.to_ascii_lowercase()
}

/// Validated exact WebSocket browser origin (`scheme://host[:port]`, no wildcards).
#[derive(Clone, PartialEq, Eq, Debug)]
pub(crate) struct AllowedOrigin {
    scheme: String,
    host: String,
    port: u16,
}

impl AllowedOrigin {
    fn parse(raw: &str) -> Result<Self, ServerError> {
        let trimmed = raw.trim();
        if trimmed.is_empty() {
            return Err(ServerError::InvalidConfig(
                "allowed origin cannot be empty; expected exact http://host[:port] or https://host[:port]".to_string(),
            ));
        }
        if trimmed.contains('*') {
            return Err(ServerError::InvalidConfig(format!(
                "wildcard '*' is not supported in allowed origin {trimmed:?}; specify an exact http://host[:port] or https://host[:port] origin"
            )));
        }
        let Some((scheme, authority)) = trimmed.split_once("://") else {
            return Err(ServerError::InvalidConfig(format!(
                "invalid allowed origin {trimmed:?}: expected exact http://host[:port] or https://host[:port]"
            )));
        };
        if !(scheme.eq_ignore_ascii_case("http") || scheme.eq_ignore_ascii_case("https")) {
            return Err(ServerError::InvalidConfig(format!(
                "invalid allowed origin {trimmed:?}: only http:// and https:// schemes are supported"
            )));
        }
        let Some((host, explicit_port)) = parse_authority_host_port(authority) else {
            return Err(ServerError::InvalidConfig(format!(
                "invalid allowed origin {trimmed:?}: expected exact scheme://host[:port] without path, query, or userinfo"
            )));
        };
        if !is_valid_origin_host(host) {
            return Err(ServerError::InvalidConfig(format!(
                "invalid allowed origin {trimmed:?}: invalid host {host:?}"
            )));
        }
        let scheme_lower = scheme.to_ascii_lowercase();
        let host_canonical = canonicalize_origin_host(host);
        let port = effective_http_port(&scheme_lower, explicit_port);
        Ok(Self {
            scheme: scheme_lower,
            host: host_canonical,
            port,
        })
    }

    fn matches(&self, scheme: &str, host: &str, effective_port: u16) -> bool {
        self.scheme.eq_ignore_ascii_case(scheme)
            && self.host == canonicalize_origin_host(host)
            && self.port == effective_port
    }
}

/// Validates a single `--allowed-origin` / `RSPREADSHEET_ALLOWED_ORIGINS` entry.
///
/// Requires an exact `http://host[:port]` or `https://host[:port]` origin with no path, query,
/// userinfo, or `*` wildcard.
pub fn validate_allowed_origin(raw: &str) -> Result<String, ServerError> {
    let _parsed = AllowedOrigin::parse(raw)?;
    Ok(raw.trim().to_owned())
}

pub(crate) fn parse_allowed_origins(raw_list: &[String]) -> Result<Vec<AllowedOrigin>, ServerError> {
    let mut parsed = Vec::with_capacity(raw_list.len());
    for raw in raw_list {
        let origin = AllowedOrigin::parse(raw)?;
        if !parsed.contains(&origin) {
            parsed.push(origin);
        }
    }
    Ok(parsed)
}

fn is_ws_origin_allowed(
    headers: &HeaderMap,
    allow_anonymous: bool,
    allowed_origins: &[AllowedOrigin],
) -> bool {
    let mut origins = headers.get_all(header::ORIGIN).iter();
    let Some(first_origin) = origins.next() else {
        // Non-browser WebSocket clients (Rust `tokio-tungstenite`, Node `ws`/`e2e/node`, CLI)
        // omit the `Origin` header per RFC 6455.
        return true;
    };
    if origins.next().is_some() {
        // Reject duplicate `Origin` headers (header smuggling).
        return false;
    }
    let Ok(raw_origin) = first_origin.to_str() else {
        return false;
    };
    let origin = raw_origin.trim();
    if origin.is_empty() || origin.eq_ignore_ascii_case("null") {
        return false;
    }

    let Some((scheme, authority)) = origin.split_once("://") else {
        return false;
    };
    let Some((origin_host, origin_port)) = parse_authority_host_port(authority) else {
        return false;
    };

    // 1. Embedded Desktop WebView custom protocol origins (`rspreadsheet://localhost` on
    //    macOS/Linux and `http(s)://rspreadsheet.localhost` mapped by Windows WebView2) and
    //    embedded WinForms WebView2 virtual host (`https://rspreadsheet.local`, exact https, no port).
    if scheme.eq_ignore_ascii_case("rspreadsheet") {
        return origin_host.eq_ignore_ascii_case("localhost") && origin_port.is_none();
    }
    if !(scheme.eq_ignore_ascii_case("http") || scheme.eq_ignore_ascii_case("https")) {
        return false;
    }
    if origin_host.eq_ignore_ascii_case("rspreadsheet.localhost") && origin_port.is_none() {
        return true;
    }
    if scheme.eq_ignore_ascii_case("https")
        && origin_host.eq_ignore_ascii_case("rspreadsheet.local")
        && origin_port.is_none()
    {
        return true;
    }

    // 2. Local loopback origins (`http(s)://127.0.0.1[:port]`, `localhost`, `[::1]`).
    if is_loopback_origin_host(origin_host) {
        return true;
    }

    // 3. Operator-configured `--allowed-origin` / `RSPREADSHEET_ALLOWED_ORIGINS` exact allowlist.
    let origin_eff_port = effective_http_port(scheme, origin_port);
    if allowed_origins
        .iter()
        .any(|allowed| allowed.matches(scheme, origin_host, origin_eff_port))
    {
        return true;
    }

    // 4. Same-host origin matching the HTTP `Host` header (colleague LAN browser or reverse proxy).
    let Some((req_host, req_port)) = headers
        .get(header::HOST)
        .and_then(|v| v.to_str().ok())
        .map(str::trim)
        .and_then(parse_authority_host_port)
    else {
        return false;
    };

    if canonicalize_origin_host(origin_host) != canonicalize_origin_host(req_host) {
        return false;
    }

    let exact_port_match = match req_port {
        Some(rp) => rp == origin_eff_port,
        None => origin_port.is_none() || origin_eff_port == 80 || origin_eff_port == 443,
    };
    if exact_port_match {
        return true;
    }

    // For raw IP literals on the same LAN host (immune to DNS rebinding), allow a companion
    // local UI port when the server requires authentication (strict port match when anonymous).
    !allow_anonymous && is_ip_literal_host(req_host)
}

fn sanitize_origin_for_log(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len().min(256));
    for ch in raw.trim().chars() {
        let replacement = if ch.is_control() { ' ' } else { ch };
        if out.len().saturating_add(replacement.len_utf8()) > 256 {
            break;
        }
        out.push(replacement);
    }
    out
}

fn format_rejected_ws_origin_log(headers: &HeaderMap) -> String {
    let mut values = Vec::new();
    for val in headers.get_all(header::ORIGIN) {
        match val.to_str() {
            Ok(s) => values.push(sanitize_origin_for_log(s)),
            Err(_) => values.push("<non-utf8>".to_string()),
        }
    }
    if values.len() > 1 {
        return format!(
            "[rspreadsheet-server] Rejected WebSocket upgrade: duplicate Origin headers ({}) are not allowed. Configure trusted http(s)://host[:port] origins with --allowed-origin <origin> or RSPREADSHEET_ALLOWED_ORIGINS.",
            values.join(", ")
        );
    }
    let origin = values.first().map_or("<missing>", String::as_str);
    if AllowedOrigin::parse(origin).is_ok() {
        format!(
            "[rspreadsheet-server] Rejected WebSocket upgrade from Origin {origin:?}. To allow it, restart with `--allowed-origin {origin}` or set `RSPREADSHEET_ALLOWED_ORIGINS`."
        )
    } else {
        format!(
            "[rspreadsheet-server] Rejected WebSocket upgrade from untrusted Origin {origin:?}. Configure trusted http(s)://host[:port] origins with `--allowed-origin <origin>` or `RSPREADSHEET_ALLOWED_ORIGINS`."
        )
    }
}

fn validate_ws_origin(
    headers: &HeaderMap,
    allow_anonymous: bool,
    allowed_origins: &[AllowedOrigin],
) -> Result<(), Response> {
    if is_ws_origin_allowed(headers, allow_anonymous, allowed_origins) {
        Ok(())
    } else {
        eprintln!("{}", format_rejected_ws_origin_log(headers));
        Err(json_error_response(
            StatusCode::FORBIDDEN,
            "ORIGIN_NOT_ALLOWED",
            rsws_error_code::AUTH_FAILED,
            "Cross-origin WebSocket upgrade rejected: untrusted Origin header.".to_string(),
        ))
    }
}

fn upgrade_rsws_websocket(
    state: AppState,
    peer_addr: SocketAddr,
    path_room: Option<String>,
    query: AuthQueryParams,
    mut request: Request<Body>,
) -> Response {
    // 0. Reject new upgrades immediately once graceful shutdown has begun.
    if state.shutdown_token.is_cancelled() || state.ws_tasks.is_closed() {
        return json_error_response(
            StatusCode::SERVICE_UNAVAILABLE,
            "SERVER_SHUTTING_DOWN",
            rsws_error_code::SERVER_BUSY,
            "Collaboration server is shutting down; please reconnect shortly.".to_string(),
        );
    }

    // 1. Validate browser `Origin` header BEFORE auth/brute-force accounting so untrusted
    //    cross-origin web tabs can neither hijack `allow_anonymous` servers (CSWSH) nor lock out
    //    `127.0.0.1` via cross-origin credential probes.
    if let Err(resp) = validate_ws_origin(
        request.headers(),
        state.auth.config().allow_anonymous,
        &state.allowed_origins,
    ) {
        return resp;
    }

    // 2. Check per-IP brute-force lockout & validate any HTTP header/query credential FIRST (#6).
    let now_ms = unix_now_ms();
    let http_cred = extract_http_credential(request.headers(), query.credential());
    if let Err(denial) = state.auth.verify_room_access(
        EndpointScope::RoomWebSocketUpgrade {
            room_id: path_room.as_deref(),
        },
        http_cred.as_deref(),
        peer_addr.ip(),
        now_ms,
    ) {
        return auth_denial_http_response(&denial);
    }

    // 3. Validate RFC 6455 HTTP/1.1 upgrade headers.
    let accept_key = match validate_ws_upgrade_headers(request.method(), request.headers()) {
        Ok(k) => k,
        Err(resp) => return resp,
    };
    let Ok(accept_header_val) = HeaderValue::from_str(&accept_key) else {
        return json_error_response(
            StatusCode::INTERNAL_SERVER_ERROR,
            "INTERNAL_ERROR",
            rsws_error_code::INTERNAL_ERROR,
            "Failed encoding Sec-WebSocket-Accept header.".to_string(),
        );
    };

    // 4. Enforce global connection & pre-auth handshake Semaphores (#6 DoS protection).
    let Ok(conn_permit) = Arc::clone(&state.ws_conn_semaphore).try_acquire_owned() else {
        return json_error_response(
            StatusCode::SERVICE_UNAVAILABLE,
            "SERVER_BUSY",
            rsws_error_code::SERVER_BUSY,
            "Maximum concurrent WebSocket connection limit reached; please retry shortly."
                .to_string(),
        );
    };
    let Ok(handshake_permit) = Arc::clone(&state.ws_handshake_semaphore).try_acquire_owned() else {
        return json_error_response(
            StatusCode::SERVICE_UNAVAILABLE,
            "SERVER_BUSY",
            rsws_error_code::SERVER_BUSY,
            "Too many pending WebSocket handshakes; please retry shortly.".to_string(),
        );
    };

    let max_frame_bytes = state.rooms.max_frame_bytes();
    let rate_cfg = state.rate_limits.sanitized();
    let pre_auth_max = rate_cfg.max_pre_auth_frame_bytes.min(max_frame_bytes);
    let pre_auth_transport_cap = pre_auth_max
        .saturating_add(PRE_AUTH_HEADROOM_BYTES)
        .min(MAX_RSWS_FRAME_BYTES.saturating_add(TRANSPORT_OOM_GUARD_HEADROOM_BYTES));
    let post_auth_transport_cap = max_frame_bytes
        .saturating_add(TRANSPORT_OOM_GUARD_HEADROOM_BYTES)
        .min(MAX_RSWS_FRAME_BYTES.saturating_add(TRANSPORT_OOM_GUARD_HEADROOM_BYTES));

    let on_upgrade = hyper::upgrade::on(&mut request);
    let ws_tasks = state.ws_tasks.clone();
    ws_tasks.spawn(async move {
        let _conn_guard: OwnedSemaphorePermit = conn_permit;
        let upgraded = tokio::select! {
            biased;
            () = state.shutdown_token.cancelled() => return,
            res = on_upgrade => match res {
                Ok(io) => io,
                Err(_) => return,
            },
        };
        let socket =
            ServerWsSocket::from_raw_pre_auth(TokioIo::new(upgraded), pre_auth_transport_cap);
        run_rsws_connection(
            socket,
            state,
            peer_addr,
            path_room,
            http_cred,
            Some(handshake_permit),
            pre_auth_max,
            max_frame_bytes,
            post_auth_transport_cap,
        )
        .await;
    });

    let mut resp_headers = security_headers();
    resp_headers.insert(header::CONNECTION, HeaderValue::from_static("upgrade"));
    resp_headers.insert(header::UPGRADE, HeaderValue::from_static("websocket"));
    resp_headers.insert(header::SEC_WEBSOCKET_ACCEPT, accept_header_val);

    (StatusCode::SWITCHING_PROTOCOLS, resp_headers, Body::empty()).into_response()
}

/// Drop guard guaranteeing that if the WebSocket task exits for ANY reason (client close, panic
/// unwind, cancellation, network reset), `room.remove_peer(peer_id)` always cleans up the peer!
struct ActivePeerCleanupGuard {
    room: Option<RoomHandle>,
    peer_id: u32,
}

impl ActivePeerCleanupGuard {
    fn new(room: RoomHandle, peer_id: u32) -> Self {
        Self {
            room: Some(room),
            peer_id,
        }
    }

    async fn disarm_and_cleanup(&mut self) {
        if let Some(room) = self.room.take() {
            room.remove_peer(self.peer_id).await;
        }
    }
}

impl Drop for ActivePeerCleanupGuard {
    fn drop(&mut self) {
        if let Some(room) = self.room.take() {
            let pid = self.peer_id;
            if let Ok(handle) = tokio::runtime::Handle::try_current() {
                handle.spawn(async move {
                    room.remove_peer(pid).await;
                });
            }
        }
    }
}

/// Token-bucket rate limiter protecting `OP_DELTA` ingestion per WebSocket connection.
struct TokenBucket {
    capacity: f64,
    tokens: f64,
    refill_per_sec: f64,
    last_refill: Instant,
}

impl TokenBucket {
    fn new(rate_per_sec: u32, burst: u32) -> Self {
        let cap = f64::from(burst.max(1));
        Self {
            capacity: cap,
            tokens: cap,
            refill_per_sec: f64::from(rate_per_sec.max(1)),
            last_refill: Instant::now(),
        }
    }

    fn try_acquire(&mut self) -> bool {
        let now = Instant::now();
        let elapsed = now.saturating_duration_since(self.last_refill).as_secs_f64();
        self.last_refill = now;
        self.tokens = (self.tokens + elapsed * self.refill_per_sec).min(self.capacity);
        if self.tokens >= 1.0 {
            self.tokens -= 1.0;
            true
        } else {
            false
        }
    }
}

#[allow(clippy::too_many_arguments)]
async fn run_rsws_connection<S: AsyncRead + AsyncWrite + Unpin>(
    mut socket: ServerWsSocket<S>,
    state: AppState,
    peer_addr: SocketAddr,
    path_room: Option<String>,
    http_upgrade_cred: Option<String>,
    mut handshake_permit: Option<OwnedSemaphorePermit>,
    pre_auth_max_bytes: usize,
    max_frame_bytes: usize,
    post_auth_transport_cap: usize,
) {
    let rate_cfg = state.rate_limits.sanitized();
    let pre_auth_codec_opts = RswsCodecOptions {
        max_frame_bytes: Some(pre_auth_max_bytes),
    };
    let post_auth_codec_opts = RswsCodecOptions {
        max_frame_bytes: Some(max_frame_bytes),
    };

    // =========================================================================
    // Phase 1: Timed `CLIENT_HELLO` Handshake Sandbox (small pre-auth frame cap!)
    // =========================================================================
    let hello_wait = Duration::from_millis(rate_cfg.handshake_timeout_ms);
    let hello_frame = tokio::select! {
        biased;
        () = state.shutdown_token.cancelled() => {
            let _ = timeout(
                Duration::from_millis(500),
                send_close_frame(&mut socket, 1001, "Server shutting down"),
            )
            .await;
            return;
        }
        res = timeout(
            hello_wait,
            wait_for_client_hello(&mut socket, pre_auth_codec_opts, pre_auth_max_bytes),
        ) => {
            match res {
                Ok(Ok(hello)) => hello,
                Ok(Err(())) => return,
                Err(_elapsed) => {
                    let _ = send_error_and_close(
                        &mut socket,
                        rsws_error_code::INVALID_PROTOCOL,
                        format!(
                            "Timed out after {} ms waiting for RSWS CLIENT_HELLO.",
                            rate_cfg.handshake_timeout_ms
                        ),
                    )
                    .await;
                    return;
                }
            }
        }
    };

    // Validate `room_id` format (`[a-zA-Z0-9_-]{1,64}`) and cross-check URL path room if present.
    if validate_room_id(&hello_frame.room_id).is_err() {
        let _ = send_error_and_close(
            &mut socket,
            rsws_error_code::INVALID_PROTOCOL,
            format!(
                "Invalid roomId {:?}: must match [a-zA-Z0-9_-]{{1,64}}.",
                hello_frame.room_id
            ),
        )
        .await;
        return;
    }
    if let Some(ref expected_room) = path_room {
        if expected_room != &hello_frame.room_id {
            let _ = send_error_and_close(
                &mut socket,
                rsws_error_code::INVALID_PROTOCOL,
                format!(
                    "CLIENT_HELLO roomId {:?} does not match WebSocket path room {:?}.",
                    hello_frame.room_id, expected_room
                ),
            )
            .await;
            return;
        }
    }

    // CRITICAL (#1): ALWAYS evaluate `verify_room_access` at `CLIENT_HELLO` time
    // against `EndpointScope::RoomClientHello { room_id: &hello_frame.room_id }` and current
    // `now_ms`, using `CLIENT_HELLO.auth_token_or_pin` if non-empty or falling back to the raw
    // `http_upgrade_cred`. NEVER bypass target-room or expiration checks via a pre-verified grant!
    let now_ms = unix_now_ms();
    let effective_cred = if hello_frame.auth_token_or_pin.trim().is_empty() {
        http_upgrade_cred.as_deref()
    } else {
        Some(hello_frame.auth_token_or_pin.as_str())
    };
    let verified_access = match state.auth.verify_room_access(
        EndpointScope::RoomClientHello {
            room_id: &hello_frame.room_id,
        },
        effective_cred,
        peer_addr.ip(),
        now_ms,
    ) {
        Ok(Some(grant)) => grant,
        Ok(None) => {
            let denial = AuthDenial::MissingCredentials;
            let _ =
                send_error_and_close(&mut socket, denial.rsws_error_code(), denial.user_reason())
                    .await;
            return;
        }
        Err(denial) => {
            let _ =
                send_error_and_close(&mut socket, denial.rsws_error_code(), denial.user_reason())
                    .await;
            return;
        }
    };

    // Authentication succeeded! Release pending-handshake slot and promote WebSocket frame limit
    // to the full post-auth `max_frame_bytes` ceiling (`<= 16 MiB`).
    let _ = handshake_permit.take();
    socket.promote_post_auth_limits(post_auth_transport_cap);

    if state.shutdown_token.is_cancelled() {
        let _ = timeout(
            Duration::from_millis(500),
            send_close_frame(&mut socket, 1001, "Server shutting down"),
        )
        .await;
        return;
    }

    // Open or join target room (`#7`: `ReadOnly` viewers can join existing rooms on RAM/disk,
    // NEVER auto-create empty rooms). Retry once if the room handle raced with idle eviction.
    let mut join_result: Option<(RoomHandle, JoinedPeerSession)> = None;
    for _attempt in 0..2 {
        let open_res = if verified_access.role.can_write() {
            state.rooms.open_or_create_room(&hello_frame.room_id).await
        } else {
            state.rooms.open_existing_room(&hello_frame.room_id).await
        };

        let room = match open_res {
            Ok(r) => r,
            Err(ServerError::RoomNotFound(missing)) => {
                let _ = send_error_and_close(
                    &mut socket,
                    rsws_error_code::ROOM_NOT_FOUND,
                    format!("Collaboration room {missing:?} was not found."),
                )
                .await;
                return;
            }
            Err(ServerError::CapacityExceeded(msg)) => {
                let _ = send_error_and_close(&mut socket, rsws_error_code::SERVER_BUSY, msg).await;
                return;
            }
            Err(err) => {
                let _ = send_error_and_close(
                    &mut socket,
                    rsws_error_code::INTERNAL_ERROR,
                    err.to_string(),
                )
                .await;
                return;
            }
        };

        match room
            .join_peer(
                verified_access.role,
                &hello_frame.state_vector,
                hello_frame.display_name.clone(),
            )
            .await
        {
            Ok(s) => {
                join_result = Some((room, s));
                break;
            }
            Err(ServerError::RoomNotFound(_)) if room.is_evicted() => {
                // Room was concurrently evicted while idle; loop once to re-open cleanly from disk.
                continue;
            }
            Err(ServerError::Collab(err)) => {
                let _ = send_error_and_close(
                    &mut socket,
                    rsws_error_code::MALFORMED_FRAME,
                    format!("Invalid CLIENT_HELLO stateVector: {err}"),
                )
                .await;
                return;
            }
            Err(ServerError::Protocol(err)) => {
                let code = map_protocol_err_code(err.kind);
                let _ = send_error_and_close(&mut socket, code, err.message).await;
                return;
            }
            Err(ServerError::CapacityExceeded(msg)) => {
                let _ = send_error_and_close(&mut socket, rsws_error_code::SERVER_BUSY, msg).await;
                return;
            }
            Err(err) => {
                let _ = send_error_and_close(
                    &mut socket,
                    rsws_error_code::INTERNAL_ERROR,
                    err.to_string(),
                )
                .await;
                return;
            }
        }
    }

    let Some((
        room,
        JoinedPeerSession {
            peer_id,
            welcome_bytes,
            mut outbound_rx,
            ..
        },
    )) = join_result
    else {
        let _ = send_error_and_close(
            &mut socket,
            rsws_error_code::SERVER_BUSY,
            "Failed acquiring active room session; please reconnect.",
        )
        .await;
        return;
    };

    let mut cleanup_guard = ActivePeerCleanupGuard::new(room.clone(), peer_id);

    if socket
        .send(Message::Binary(Bytes::from(welcome_bytes)))
        .await
        .is_err()
    {
        cleanup_guard.disarm_and_cleanup().await;
        return;
    }

    // =========================================================================
    // Phase 2: Authenticated Bi-Directional `RSWS v1` Event Loop
    // =========================================================================
    let mut op_bucket = TokenBucket::new(rate_cfg.op_delta_per_sec, rate_cfg.op_delta_burst);
    let presence_min_gap = Duration::from_millis(rate_cfg.presence_min_interval_ms);
    let mut last_presence_accepted: Option<Instant> = None;

    loop {
        tokio::select! {
            biased;

            () = state.shutdown_token.cancelled() => {
                let _ = timeout(
                    Duration::from_millis(500),
                    send_close_frame(&mut socket, 1001, "Server shutting down"),
                )
                .await;
                break;
            }

            maybe_outbound = outbound_rx.recv() => {
                match maybe_outbound {
                    Some(outbound_bytes) => {
                        if socket.send(Message::Binary(Bytes::from(outbound_bytes))).await.is_err() {
                            break;
                        }
                    }
                    None => {
                        let _ = send_error_and_close(
                            &mut socket,
                            rsws_error_code::SERVER_BUSY,
                            "Outbound sync queue overflowed; please reconnect to resynchronize state vector.",
                        )
                        .await;
                        break;
                    }
                }
            }

            maybe_msg = socket.recv() => {
                let Some(msg_res) = maybe_msg else {
                    break;
                };
                let msg = match msg_res {
                    Ok(m) => m,
                    Err(ws_err) => {
                        let err_text = ws_err.to_string();
                        if is_transport_size_exceeded(&ws_err, &err_text) {
                            let _ = send_error_and_close(
                                &mut socket,
                                rsws_error_code::FRAME_TOO_LARGE,
                                format!(
                                    "WebSocket frame exceeded hard limit of {max_frame_bytes} bytes; rejected without truncation."
                                ),
                            )
                            .await;
                        }
                        break;
                    }
                };

                match msg {
                    Message::Binary(raw_bytes) => {
                        if raw_bytes.len() > max_frame_bytes {
                            let _ = send_error_and_close(
                                &mut socket,
                                rsws_error_code::FRAME_TOO_LARGE,
                                format!(
                                    "RSWS frame size {} bytes exceeds limit of {} bytes; rejected without truncation.",
                                    raw_bytes.len(),
                                    max_frame_bytes
                                ),
                            )
                            .await;
                            break;
                        }

                        let frame = match decode_rsws_frame_with_options(&raw_bytes, post_auth_codec_opts) {
                            Ok(f) => f,
                            Err(err) => {
                                let code = map_protocol_err_code(err.kind);
                                let _ = send_error_and_close(&mut socket, code, err.message).await;
                                break;
                            }
                        };

                        match frame {
                            RswsFrame::OpDelta(op_frame) => {
                                let op_client_seq = op_frame.client_seq;
                                if !op_bucket.try_acquire() {
                                    if send_error_frame_with_seq(
                                        &mut socket,
                                        rsws_error_code::RATE_LIMITED,
                                        "OP_DELTA rate limit exceeded; slow down and retry.",
                                        op_client_seq,
                                    )
                                    .await
                                    .is_err()
                                    {
                                        break;
                                    }
                                    continue;
                                }

                                let now_ms = unix_now_ms();
                                match room.handle_op_delta(peer_id, op_frame, now_ms).await {
                                    Ok(ack_bytes) => {
                                        if socket.send(Message::Binary(Bytes::from(ack_bytes))).await.is_err() {
                                            break;
                                        }
                                    }
                                    Err(OpDeltaReject::ForbiddenWrite) => {
                                        if send_error_frame_with_seq(
                                            &mut socket,
                                            rsws_error_code::FORBIDDEN_WRITE,
                                            "Read-only session is not permitted to modify the workbook.",
                                            op_client_seq,
                                        )
                                        .await
                                        .is_err()
                                        {
                                            break;
                                        }
                                    }
                                    Err(OpDeltaReject::MalformedDelta(reason)) => {
                                        if send_error_frame_with_seq(
                                            &mut socket,
                                            rsws_error_code::MALFORMED_FRAME,
                                            format!("Invalid RSOP delta payload: {reason}"),
                                            op_client_seq,
                                        )
                                        .await
                                        .is_err()
                                        {
                                            break;
                                        }
                                    }
                                    Err(OpDeltaReject::FrameTooLarge(reason)) => {
                                        if send_error_frame_with_seq(
                                            &mut socket,
                                            rsws_error_code::FRAME_TOO_LARGE,
                                            reason,
                                            op_client_seq,
                                        )
                                        .await
                                        .is_err()
                                        {
                                            break;
                                        }
                                    }
                                    Err(OpDeltaReject::Storage(storage_err)) => {
                                        let code = match storage_err {
                                            StorageError::LimitExceeded { .. } => rsws_error_code::SERVER_BUSY,
                                            _ => rsws_error_code::INTERNAL_ERROR,
                                        };
                                        if send_error_frame_with_seq(
                                            &mut socket,
                                            code,
                                            storage_err.to_string(),
                                            op_client_seq,
                                        )
                                        .await
                                        .is_err()
                                        {
                                            break;
                                        }
                                    }
                                    Err(OpDeltaReject::SessionGone) => break,
                                }
                            }
                            RswsFrame::PresenceUpdate(presence_frame) => {
                                if presence_frame.leaving {
                                    // Graceful client departure (`#8`): broadcast `leaving = true`,
                                    // send normal WebSocket Close (1000), and exit loop immediately
                                    // so `outbound_rx.recv() == None` is NEVER mistaken for `3002 SERVER_BUSY`!
                                    room.handle_presence_update(peer_id, presence_frame).await;
                                    let _ = send_close_frame(&mut socket, 1000, "Peer left room").await;
                                    break;
                                }
                                let now_inst = Instant::now();
                                let allowed = match last_presence_accepted {
                                    None => true,
                                    Some(prev) => now_inst.saturating_duration_since(prev) >= presence_min_gap,
                                };
                                if allowed {
                                    last_presence_accepted = Some(now_inst);
                                    room.handle_presence_update(peer_id, presence_frame).await;
                                }
                            }
                            RswsFrame::ClientHello(_) => {
                                let _ = send_error_and_close(
                                    &mut socket,
                                    rsws_error_code::INVALID_PROTOCOL,
                                    "Duplicate CLIENT_HELLO frame is not permitted on an established session.",
                                )
                                .await;
                                break;
                            }
                            RswsFrame::ServerWelcome(_)
                            | RswsFrame::AckCheckpoint(_)
                            | RswsFrame::Error(_) => {
                                let _ = send_error_and_close(
                                    &mut socket,
                                    rsws_error_code::INVALID_PROTOCOL,
                                    "Unexpected server-to-client RSWS frame received from client.",
                                )
                                .await;
                                break;
                            }
                        }
                    }
                    Message::Text(_) => {
                        let _ = send_error_and_close(
                            &mut socket,
                            rsws_error_code::MALFORMED_FRAME,
                            "RSWS requires binary WebSocket frames; text frames are not supported.",
                        )
                        .await;
                        break;
                    }
                    Message::Ping(payload) => {
                        // `tungstenite` automatically queues Pong replies on `read()`; flush eagerly.
                        let _ = payload;
                        if socket.flush().await.is_err() {
                            break;
                        }
                    }
                    Message::Pong(_) | Message::Frame(_) => {}
                    Message::Close(_) => break,
                }
            }
        }
    }

    cleanup_guard.disarm_and_cleanup().await;
}

/// Awaits the very first binary `CLIENT_HELLO` frame under the strict pre-auth frame cap,
/// rejecting any oversized, text, malformed, or out-of-sequence frame with an explicit `ERROR_FRAME`.
async fn wait_for_client_hello<S: AsyncRead + AsyncWrite + Unpin>(
    socket: &mut ServerWsSocket<S>,
    codec_opts: RswsCodecOptions,
    pre_auth_max_bytes: usize,
) -> Result<ClientHelloFrame, ()> {
    loop {
        let Some(msg_res) = socket.recv().await else {
            return Err(());
        };
        let msg = match msg_res {
            Ok(m) => m,
            Err(ws_err) => {
                let err_text = ws_err.to_string();
                if is_transport_size_exceeded(&ws_err, &err_text) {
                    let _ = send_error_and_close(
                        socket,
                        rsws_error_code::FRAME_TOO_LARGE,
                        format!(
                            "CLIENT_HELLO frame exceeded pre-auth limit of {pre_auth_max_bytes} bytes; rejected without truncation."
                        ),
                    )
                    .await;
                }
                return Err(());
            }
        };

        match msg {
            Message::Binary(raw_bytes) => {
                if raw_bytes.len() > pre_auth_max_bytes {
                    let _ = send_error_and_close(
                        socket,
                        rsws_error_code::FRAME_TOO_LARGE,
                        format!(
                            "CLIENT_HELLO frame size {} bytes exceeds pre-auth limit of {} bytes; rejected without truncation.",
                            raw_bytes.len(),
                            pre_auth_max_bytes
                        ),
                    )
                    .await;
                    return Err(());
                }
                match decode_rsws_frame_with_options(&raw_bytes, codec_opts) {
                    Ok(RswsFrame::ClientHello(hello)) => return Ok(hello),
                    Ok(other) => {
                        let _ = send_error_and_close(
                            socket,
                            rsws_error_code::INVALID_PROTOCOL,
                            format!(
                                "Expected CLIENT_HELLO (0x01) as first RSWS frame, got {:?}.",
                                other.frame_type()
                            ),
                        )
                        .await;
                        return Err(());
                    }
                    Err(err) => {
                        let code = map_protocol_err_code(err.kind);
                        let _ = send_error_and_close(socket, code, err.message).await;
                        return Err(());
                    }
                }
            }
            Message::Text(_) => {
                let _ = send_error_and_close(
                    socket,
                    rsws_error_code::MALFORMED_FRAME,
                    "RSWS requires binary WebSocket frames; text frames are not supported.",
                )
                .await;
                return Err(());
            }
            Message::Ping(_) => {
                if socket.flush().await.is_err() {
                    return Err(());
                }
            }
            Message::Pong(_) | Message::Frame(_) => {}
            Message::Close(_) => return Err(()),
        }
    }
}

fn map_protocol_err_code(kind: RswsErrorKind) -> u16 {
    match kind {
        RswsErrorKind::FrameTooLarge => rsws_error_code::FRAME_TOO_LARGE,
        RswsErrorKind::UnsupportedProtocolVersion => rsws_error_code::INVALID_PROTOCOL,
        RswsErrorKind::EmptyFrame
        | RswsErrorKind::UnknownFrameType
        | RswsErrorKind::TruncatedFrame
        | RswsErrorKind::TrailingBytes
        | RswsErrorKind::InvalidUtf8
        | RswsErrorKind::InvalidField => rsws_error_code::MALFORMED_FRAME,
    }
}

fn is_transport_size_exceeded(err: &WsError, err_msg: &str) -> bool {
    if matches!(err, WsError::Capacity(_)) {
        return true;
    }
    let lower = err_msg.to_ascii_lowercase();
    lower.contains("too long")
        || lower.contains("too large")
        || lower.contains("capacity")
        || lower.contains("size limit")
}

async fn send_error_frame<S: AsyncRead + AsyncWrite + Unpin>(
    socket: &mut ServerWsSocket<S>,
    error_code: u16,
    reason: impl Into<String>,
) -> Result<(), ()> {
    send_error_frame_with_seq(socket, error_code, reason, None).await
}

async fn send_error_frame_with_seq<S: AsyncRead + AsyncWrite + Unpin>(
    socket: &mut ServerWsSocket<S>,
    error_code: u16,
    reason: impl Into<String>,
    rejected_client_seq: Option<u64>,
) -> Result<(), ()> {
    let mut reason_str = reason.into();
    if reason_str.len() > 4096 {
        // Truncate safely on a UTF-8 char boundary.
        let mut cut = 4096;
        while cut > 0 && !reason_str.is_char_boundary(cut) {
            cut -= 1;
        }
        reason_str.truncate(cut);
    }
    let frame = RswsFrame::Error(ErrorFrame {
        error_code,
        reason: reason_str,
        rejected_client_seq,
    });
    let Ok(bytes) = encode_rsws_frame(&frame) else {
        return Err(());
    };
    socket
        .send(Message::Binary(Bytes::from(bytes)))
        .await
        .map_err(|_| ())
}

async fn send_error_and_close<S: AsyncRead + AsyncWrite + Unpin>(
    socket: &mut ServerWsSocket<S>,
    error_code: u16,
    reason: impl Into<String>,
) -> Result<(), ()> {
    let _ = send_error_frame(socket, error_code, reason).await;
    let ws_close_code = if error_code == rsws_error_code::FRAME_TOO_LARGE {
        1009
    } else {
        1008
    };
    let res = send_close_frame(socket, ws_close_code, "RSWS error").await;
    socket.half_close_and_drain().await;
    res
}

async fn send_close_frame<S: AsyncRead + AsyncWrite + Unpin>(
    socket: &mut ServerWsSocket<S>,
    code: u16,
    reason: &'static str,
) -> Result<(), ()> {
    let close_msg = Message::Close(Some(CloseFrame {
        code: CloseCode::from(code),
        reason: reason.into(),
    }));
    socket.send(close_msg).await.map_err(|_| ())
}

fn auth_denial_http_response(denial: &AuthDenial) -> Response {
    let status = denial.http_status();
    let label = match denial {
        AuthDenial::MissingCredentials => "AUTH_REQUIRED",
        AuthDenial::InvalidCredentials => "AUTH_FAILED",
        AuthDenial::ExpiredToken => "AUTH_EXPIRED",
        AuthDenial::RoomMismatch => "FORBIDDEN_ROOM",
        AuthDenial::RateLimited { .. } => "RATE_LIMITED",
    };
    json_error_response(status, label, denial.rsws_error_code(), denial.user_reason())
}

fn server_error_http_response(err: ServerError) -> Response {
    match err {
        ServerError::InvalidRoomId(msg) => json_error_response(
            StatusCode::BAD_REQUEST,
            "INVALID_ROOM_ID",
            rsws_error_code::INVALID_PROTOCOL,
            format!("Invalid room identifier: {msg}"),
        ),
        ServerError::RoomNotFound(room) => json_error_response(
            StatusCode::NOT_FOUND,
            "ROOM_NOT_FOUND",
            rsws_error_code::ROOM_NOT_FOUND,
            format!("Collaboration room {room:?} was not found."),
        ),
        ServerError::CapacityExceeded(msg) => json_error_response(
            StatusCode::SERVICE_UNAVAILABLE,
            "SERVER_BUSY",
            rsws_error_code::SERVER_BUSY,
            msg,
        ),
        other => json_error_response(
            StatusCode::INTERNAL_SERVER_ERROR,
            "INTERNAL_ERROR",
            rsws_error_code::INTERNAL_ERROR,
            other.to_string(),
        ),
    }
}

fn json_error_response(
    status: StatusCode,
    error: &'static str,
    code: u16,
    message: String,
) -> Response {
    let body = ApiErrorBody {
        error,
        code,
        message,
    };
    (status, security_headers(), Json(body)).into_response()
}

#[cfg(test)]
mod tests {
    use super::*;

    fn headers_with(host: Option<&str>, origins: &[&str]) -> HeaderMap {
        let mut map = HeaderMap::new();
        if let Some(h) = host {
            if let Ok(v) = HeaderValue::from_str(h) {
                map.insert(header::HOST, v);
            }
        }
        for o in origins {
            if let Ok(v) = HeaderValue::from_str(o) {
                map.append(header::ORIGIN, v);
            }
        }
        map
    }

    #[test]
    fn ws_origin_policy_allows_non_browser_desktop_loopback_and_same_host_lan() {
        // Non-browser client (no Origin header)
        assert!(is_ws_origin_allowed(&headers_with(Some("127.0.0.1:8787"), &[]), true, &[]));
        assert!(is_ws_origin_allowed(&headers_with(Some("127.0.0.1:8787"), &[]), false, &[]));

        // Desktop WebView custom protocol origins (macOS/Linux + Windows WebView2)
        assert!(is_ws_origin_allowed(
            &headers_with(Some("127.0.0.1:54321"), &["rspreadsheet://localhost"]),
            true,
            &[]
        ));
        assert!(is_ws_origin_allowed(
            &headers_with(Some("127.0.0.1:54321"), &["http://rspreadsheet.localhost"]),
            true,
            &[]
        ));
        assert!(is_ws_origin_allowed(
            &headers_with(Some("127.0.0.1:54321"), &["https://rspreadsheet.localhost"]),
            false,
            &[]
        ));

        // WinForms WebView2 virtual host (exact https, no port)
        assert!(is_ws_origin_allowed(
            &headers_with(Some("192.168.1.20:8787"), &["https://rspreadsheet.local"]),
            false,
            &[]
        ));
        assert!(is_ws_origin_allowed(
            &headers_with(Some("192.168.1.20:8787"), &["https://rspreadsheet.local"]),
            true,
            &[]
        ));

        // Loopback browser origins
        for orig in [
            "http://127.0.0.1",
            "http://127.0.0.1:4173",
            "https://127.0.0.1:8443",
            "http://localhost",
            "http://localhost:5173",
            "http://[::1]:8787",
        ] {
            assert!(
                is_ws_origin_allowed(&headers_with(Some("192.168.1.50:8787"), &[orig]), true, &[]),
                "expected loopback origin {orig} to be allowed"
            );
        }

        // Exact same-origin LAN & reverse-proxied origins
        assert!(is_ws_origin_allowed(
            &headers_with(Some("192.168.1.50:8787"), &["http://192.168.1.50:8787"]),
            true,
            &[]
        ));
        assert!(is_ws_origin_allowed(
            &headers_with(Some("sheets.corp.local"), &["https://sheets.corp.local"]),
            true,
            &[]
        ));
        assert!(is_ws_origin_allowed(
            &headers_with(Some("sheets.corp.local:443"), &["https://sheets.corp.local"]),
            true,
            &[]
        ));

        // Same-host LAN IP on companion port allowed when authenticated, rejected when anonymous
        assert!(is_ws_origin_allowed(
            &headers_with(Some("192.168.1.50:8787"), &["http://192.168.1.50:4173"]),
            false,
            &[]
        ));
        assert!(!is_ws_origin_allowed(
            &headers_with(Some("192.168.1.50:8787"), &["http://192.168.1.50:4173"]),
            true,
            &[]
        ));
    }

    #[test]
    fn ws_origin_policy_rejects_untrusted_spoofed_null_and_smuggled_origins() {
        for bad in [
            "https://evil.example",
            "http://attacker.com:8787",
            "http://192.168.1.99:8787",
            "http://localhost.evil.com",
            "http://127.0.0.1.evil.com",
            "http://evil.localhost",
            "http://localhost@evil.com",
            "http://localhost:8787/path",
            "http://localhost:0",
            "http://rspreadsheet.local",
            "https://rspreadsheet.local:8443",
            "https://rspreadsheet.local:443",
            "https://evil-rspreadsheet.local",
            "https://sub.rspreadsheet.local",
            "https://rspreadsheet.local.evil.com",
            "rspreadsheet://evil.com",
            "rspreadsheet://localhost:8080",
            "null",
            "file://",
            "javascript:alert(1)",
            "",
        ] {
            assert!(
                !is_ws_origin_allowed(&headers_with(Some("127.0.0.1:8787"), &[bad]), false, &[]),
                "expected bad origin {bad:?} to be rejected (auth)"
            );
            assert!(
                !is_ws_origin_allowed(&headers_with(Some("127.0.0.1:8787"), &[bad]), true, &[]),
                "expected bad origin {bad:?} to be rejected (anon)"
            );
        }

        // Duplicate Origin header smuggling
        assert!(!is_ws_origin_allowed(
            &headers_with(
                Some("127.0.0.1:8787"),
                &["http://localhost", "https://evil.example"]
            ),
            false,
            &[]
        ));

        // Cross-port DNS rebinding on non-IP domain
        assert!(!is_ws_origin_allowed(
            &headers_with(Some("evil.example:8787"), &["http://evil.example"]),
            false,
            &[]
        ));
    }

    #[test]
    fn allowed_origin_allowlist_enforces_exact_match_and_rejects_wildcards() {
        for invalid in [
            "",
            "   ",
            "*",
            "http://*",
            "https://*.example.com",
            "http://maychu:*",
            "maychu:3000",
            "ws://maychu:3000",
            "http://maychu:3000/app",
            "http://maychu:3000?x=1",
            "http://user@maychu:3000",
            "http://maychu:0",
            "http://[not-ipv6]:3000",
        ] {
            assert!(
                validate_allowed_origin(invalid).is_err(),
                "expected invalid allowed origin {invalid:?} to fail validation"
            );
        }

        let configured = parse_allowed_origins(&[
            "http://maychu:3000".to_string(),
            "http://192.168.1.10:3000".to_string(),
        ])
        .ok()
        .unwrap_or_default();
        assert_eq!(configured.len(), 2);

        // Exact matches allowed
        assert!(is_ws_origin_allowed(
            &headers_with(Some("maychu:8787"), &["http://maychu:3000"]),
            false,
            &configured
        ));
        assert!(is_ws_origin_allowed(
            &headers_with(Some("192.168.1.20:8787"), &["http://192.168.1.10:3000"]),
            false,
            &configured
        ));

        // Scheme/port/host mismatches remain rejected
        for mismatched in [
            "https://maychu:3000",
            "http://maychu:3001",
            "http://maychu",
            "http://maychu.local:3000",
            "https://192.168.1.10:3000",
            "http://192.168.1.10:4000",
            "https://evil.example",
            "null",
        ] {
            assert!(
                !is_ws_origin_allowed(
                    &headers_with(Some("maychu:8787"), &[mismatched]),
                    false,
                    &configured
                ),
                "expected mismatched origin {mismatched:?} to remain rejected"
            );
        }

        // Rejection log names the blocked origin and configuration hint
        let log_line =
            format_rejected_ws_origin_log(&headers_with(Some("maychu:8787"), &["http://maychu:3000"]));
        assert!(log_line.contains("http://maychu:3000"));
        assert!(log_line.contains("--allowed-origin http://maychu:3000"));
        assert!(log_line.contains("RSPREADSHEET_ALLOWED_ORIGINS"));

        let null_log =
            format_rejected_ws_origin_log(&headers_with(Some("maychu:8787"), &["null"]));
        assert!(null_log.contains("null"));
        assert!(null_log.contains("--allowed-origin"));
    }
}
