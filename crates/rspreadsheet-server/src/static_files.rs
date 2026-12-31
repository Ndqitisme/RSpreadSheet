//! Secure static web asset server (`--static-dir`) with defense-in-depth path traversal blocking
//! and strict browser security headers so LAN colleagues can open `http://<lan-ip>:<port>/s/<room>`
//! directly in any browser.

use std::fs;
use std::path::{Component, Path, PathBuf};
use std::sync::Arc;

use axum::body::Body;
use axum::http::{HeaderMap, HeaderValue, StatusCode, header};
use axum::response::{IntoResponse, Response};
use data_encoding::BASE64;
use sha2::{Digest, Sha256};

use crate::error::ServerError;
use crate::storage::validate_room_id;

/// Maximum static asset size served into memory (`32 MiB` — ample for WASM + JS + fonts).
const MAX_STATIC_ASSET_BYTES: u64 = 32 * 1024 * 1024;

const CONTENT_SECURITY_POLICY: &str = "default-src 'self'; connect-src 'self' ws: wss:; img-src 'self' data: blob:; style-src 'self' 'unsafe-inline'; script-src 'self' 'wasm-unsafe-eval'; font-src 'self' data:; frame-ancestors 'self'";

/// Canonicalized root directory for serving the RSpreadsheet web UI over LAN.
#[derive(Clone, Debug)]
pub struct StaticDirServer {
    canonical_root: PathBuf,
}

impl StaticDirServer {
    /// Validates and canonicalizes `root_dir`, failing immediately if the directory does not exist.
    pub fn new(root_dir: &Path) -> Result<Self, ServerError> {
        let meta = fs::metadata(root_dir).map_err(|e| {
            ServerError::InvalidConfig(format!("static directory {:?} is inaccessible: {e}", root_dir))
        })?;
        if !meta.is_dir() {
            return Err(ServerError::InvalidConfig(format!(
                "static directory path {:?} is not a directory",
                root_dir
            )));
        }
        let canonical_root = fs::canonicalize(root_dir).map_err(|e| {
            ServerError::InvalidConfig(format!(
                "failed to canonicalize static directory {:?}: {e}",
                root_dir
            ))
        })?;
        Ok(Self { canonical_root })
    }

    /// Canonicalized filesystem path of the configured `--static-dir` root.
    #[inline]
    pub fn canonical_root(&self) -> &Path {
        &self.canonical_root
    }

    /// Rejects configurations where `--static-dir` overlaps with `--data-dir` (either containing
    /// the other) or matches/contains the parent directory of `--xlsx`, preventing unauthenticated
    /// HTTP exposure of `.rswal`, `.xlsx`, or `.xlsx.bak` files via static asset fallback.
    pub fn ensure_storage_isolated(
        &self,
        data_dir: &Path,
        fixed_xlsx_path: Option<&Path>,
    ) -> Result<(), ServerError> {
        let canonical_data_dir = resolve_canonical_or_ancestor_path(data_dir).map_err(|e| {
            ServerError::InvalidConfig(format!(
                "failed resolving data directory {:?} for static isolation check: {e}",
                data_dir
            ))
        })?;

        if path_is_equal_or_inside(&canonical_data_dir, &self.canonical_root)
            || path_is_equal_or_inside(&self.canonical_root, &canonical_data_dir)
        {
            return Err(ServerError::InvalidConfig(format!(
                "static directory {:?} must not overlap with or contain data directory {:?} (would expose .rswal/.xlsx files without authentication)",
                self.canonical_root, canonical_data_dir
            )));
        }

        if let Some(xlsx_path) = fixed_xlsx_path {
            let raw_parent = xlsx_path
                .parent()
                .filter(|p| !p.as_os_str().is_empty())
                .unwrap_or_else(|| Path::new("."));
            let canonical_xlsx_dir =
                resolve_canonical_or_ancestor_path(raw_parent).map_err(|e| {
                    ServerError::InvalidConfig(format!(
                        "failed resolving target .xlsx directory {:?} for static isolation check: {e}",
                        raw_parent
                    ))
                })?;

            if path_is_equal_or_inside(&canonical_xlsx_dir, &self.canonical_root) {
                return Err(ServerError::InvalidConfig(format!(
                    "static directory {:?} must not match or contain target .xlsx directory {:?} (would expose .xlsx/.xlsx.bak files without authentication)",
                    self.canonical_root, canonical_xlsx_dir
                )));
            }
        }

        Ok(())
    }

    /// Serves a static file (or SPA `index.html` for `/` and `/s/{room}`), rejecting any raw or
    /// percent-encoded path traversal attempt (`..`, `%2e%2e`, `\`, NUL, drive letters, or
    /// symlinks/junctions escaping `canonical_root`).
    pub async fn serve_request(&self, raw_uri_path: &str) -> Response {
        let rel_path = match relative_asset_path(raw_uri_path) {
            Ok(path) => path,
            Err(rejection) => return *rejection,
        };

        let candidate = self.canonical_root.join(&rel_path);
        let canonical_target = match tokio::fs::canonicalize(&candidate).await {
            Ok(p) => p,
            Err(err) if err.kind() == std::io::ErrorKind::NotFound => {
                return text_error_response(StatusCode::NOT_FOUND, "Static asset not found.");
            }
            Err(_) => {
                return text_error_response(
                    StatusCode::FORBIDDEN,
                    "Access to requested static path is forbidden.",
                );
            }
        };

        // Defense-in-depth against symlinks / Windows NTFS junctions escaping `canonical_root`.
        if !canonical_target.starts_with(&self.canonical_root) {
            return text_error_response(
                StatusCode::FORBIDDEN,
                "Static path escapes configured static root.",
            );
        }

        let target_file = if canonical_target.is_dir() {
            let idx = canonical_target.join("index.html");
            match tokio::fs::canonicalize(&idx).await {
                Ok(p) if p.starts_with(&self.canonical_root) => p,
                _ => {
                    return text_error_response(StatusCode::NOT_FOUND, "Directory index not found.");
                }
            }
        } else {
            canonical_target
        };

        let meta = match tokio::fs::metadata(&target_file).await {
            Ok(m) if m.is_file() => m,
            _ => return text_error_response(StatusCode::NOT_FOUND, "Static asset not found."),
        };

        if meta.len() > MAX_STATIC_ASSET_BYTES {
            return text_error_response(
                StatusCode::PAYLOAD_TOO_LARGE,
                "Static asset exceeds 32 MiB serving ceiling.",
            );
        }

        let bytes = match tokio::fs::read(&target_file).await {
            Ok(b) => b,
            Err(_) => {
                return text_error_response(
                    StatusCode::INTERNAL_SERVER_ERROR,
                    "Failed reading static asset.",
                );
            }
        };

        asset_response(&target_file, bytes)
    }
}

/// Returns the contents of a web UI asset by its path below the root, such as `assets/core/index.js`.
pub type StaticAssetLookup = fn(&str) -> Option<Vec<u8>>;

/// Source of the web UI served next to the WebSocket endpoint.
#[derive(Clone)]
pub(crate) enum StaticFiles {
    Dir(Arc<StaticDirServer>),
    Memory(StaticAssetLookup),
}

impl StaticFiles {
    pub(crate) async fn serve_request(&self, raw_uri_path: &str) -> Response {
        let lookup = match self {
            Self::Dir(server) => return server.serve_request(raw_uri_path).await,
            Self::Memory(lookup) => *lookup,
        };
        let path = match relative_asset_path(raw_uri_path) {
            Ok(path) => path,
            Err(rejection) => return *rejection,
        };
        let name = path.to_string_lossy().replace('\\', "/");
        // Lookups may decompress several megabytes.
        match tokio::task::spawn_blocking(move || lookup(&name)).await {
            Ok(Some(bytes)) => asset_response(&path, bytes),
            Ok(None) => text_error_response(StatusCode::NOT_FOUND, "Static asset not found."),
            Err(_) => text_error_response(
                StatusCode::INTERNAL_SERVER_ERROR,
                "Failed reading static asset.",
            ),
        }
    }
}

/// Maps a request path to a path below the web UI root, or to the response that rejects it.
fn relative_asset_path(raw_uri_path: &str) -> Result<PathBuf, Box<Response>> {
    if contains_raw_traversal_pattern(raw_uri_path) {
        return Err(Box::new(text_error_response(
            StatusCode::BAD_REQUEST,
            "Path traversal or unsafe URI characters rejected.",
        )));
    }

    let Some(decoded_path) = percent_decode_utf8(raw_uri_path) else {
        return Err(Box::new(text_error_response(
            StatusCode::BAD_REQUEST,
            "Malformed percent-encoding in request URI.",
        )));
    };

    if contains_decoded_traversal_pattern(&decoded_path) {
        return Err(Box::new(text_error_response(
            StatusCode::BAD_REQUEST,
            "Path traversal rejected.",
        )));
    }

    // Map `/` and valid SPA room URLs `/s/{room}` -> `index.html`.
    Ok(if decoded_path == "/" || decoded_path.is_empty() {
        PathBuf::from("index.html")
    } else if let Some(room_seg) = decoded_path
        .strip_prefix("/s/")
        .map(|s| s.trim_end_matches('/'))
    {
        if validate_room_id(room_seg).is_err() {
            return Err(Box::new(text_error_response(
                StatusCode::BAD_REQUEST,
                "Invalid room identifier in share URL.",
            )));
        }
        PathBuf::from("index.html")
    } else {
        match sanitize_relative_web_path(&decoded_path) {
            Some(p) => p,
            None => {
                return Err(Box::new(text_error_response(
                    StatusCode::BAD_REQUEST,
                    "Unsafe static asset path rejected.",
                )));
            }
        }
    })
}

fn asset_response(path: &Path, bytes: Vec<u8>) -> Response {
    let mut headers = security_headers();
    headers.insert(
        header::CONTENT_TYPE,
        HeaderValue::from_static(content_type_for_path(path)),
    );
    headers.insert(
        header::CACHE_CONTROL,
        HeaderValue::from_static("no-cache"),
    );
    if let Some(policy) = import_map_hash(path, &bytes).and_then(|hash| {
        CONTENT_SECURITY_POLICY
            .replace("script-src 'self'", &format!("script-src 'self' 'sha256-{hash}'"))
            .parse()
            .ok()
    }) {
        headers.insert(header::CONTENT_SECURITY_POLICY, policy);
    }
    (StatusCode::OK, headers, Body::from(bytes)).into_response()
}

/// Base64 SHA-256 of the page's import map. Browsers accept import maps only inline, which the
/// policy forbids, so that one block is allowed by its hash.
fn import_map_hash(path: &Path, page: &[u8]) -> Option<String> {
    if path.extension()? != "html" {
        return None;
    }
    let (_, rest) = std::str::from_utf8(page).ok()?.split_once("<script type=\"importmap\">")?;
    let (map, _) = rest.split_once("</script>")?;
    // The browser hashes the parsed text, where every line ends with LF.
    let digest = Sha256::digest(map.replace("\r\n", "\n"));
    Some(BASE64.encode(&digest))
}

/// Standard security headers applied to every HTTP response emitted by `rspreadsheet-server`.
pub fn security_headers() -> HeaderMap {
    let mut headers = HeaderMap::with_capacity(6);
    headers.insert(
        header::X_CONTENT_TYPE_OPTIONS,
        HeaderValue::from_static("nosniff"),
    );
    headers.insert(
        header::X_FRAME_OPTIONS,
        HeaderValue::from_static("SAMEORIGIN"),
    );
    headers.insert(
        header::REFERRER_POLICY,
        HeaderValue::from_static("no-referrer"),
    );
    headers.insert(
        "cross-origin-resource-policy",
        HeaderValue::from_static("same-origin"),
    );
    headers.insert(
        header::CONTENT_SECURITY_POLICY,
        HeaderValue::from_static(CONTENT_SECURITY_POLICY),
    );
    headers
}

/// Checks raw (un-normalized, un-decoded) HTTP request URI paths for any traversal tokens
/// including `..`, backslashes, NULs, or percent-encoded `%2e` / `%2f` / `%5c` / `%00` tricks.
pub fn contains_raw_traversal_pattern(raw_path: &str) -> bool {
    if raw_path.contains('\\') || raw_path.contains('\0') {
        return true;
    }
    let lower = raw_path.to_ascii_lowercase();
    if lower.contains("%2e")
        || lower.contains("%2f")
        || lower.contains("%5c")
        || lower.contains("%00")
    {
        return true;
    }
    for seg in raw_path.split('/') {
        if seg == "." || seg == ".." {
            return true;
        }
    }
    false
}

fn contains_decoded_traversal_pattern(decoded: &str) -> bool {
    if decoded.contains('\\') || decoded.contains('\0') || decoded.contains(':') {
        return true;
    }
    for seg in decoded.split('/') {
        if seg == "." || seg == ".." {
            return true;
        }
    }
    false
}

fn sanitize_relative_web_path(decoded: &str) -> Option<PathBuf> {
    let trimmed = decoded.trim_start_matches('/');
    if trimmed.is_empty() {
        return Some(PathBuf::from("index.html"));
    }
    let path = Path::new(trimmed);
    let mut clean = PathBuf::new();
    for comp in path.components() {
        match comp {
            Component::Normal(os) => {
                let s = os.to_str()?;
                if s.is_empty()
                    || s == "."
                    || s == ".."
                    || s.contains('\\')
                    || s.contains(':')
                    || s.contains('\0')
                {
                    return None;
                }
                clean.push(s);
            }
            Component::CurDir
            | Component::ParentDir
            | Component::RootDir
            | Component::Prefix(_) => {
                return None;
            }
        }
    }
    if clean.as_os_str().is_empty() {
        None
    } else {
        Some(clean)
    }
}

fn percent_decode_utf8(input: &str) -> Option<String> {
    let bytes = input.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        if bytes[i] == b'%' {
            if i + 2 >= bytes.len() {
                return None;
            }
            let hi = hex_val(bytes[i + 1])?;
            let lo = hex_val(bytes[i + 2])?;
            out.push((hi << 4) | lo);
            i += 3;
        } else {
            out.push(bytes[i]);
            i += 1;
        }
    }
    String::from_utf8(out).ok()
}

#[inline]
const fn hex_val(b: u8) -> Option<u8> {
    match b {
        b'0'..=b'9' => Some(b - b'0'),
        b'a'..=b'f' => Some(b - b'a' + 10),
        b'A'..=b'F' => Some(b - b'A' + 10),
        _ => None,
    }
}

fn content_type_for_path(path: &Path) -> &'static str {
    match path
        .extension()
        .and_then(|e| e.to_str())
        .map(|s| s.to_ascii_lowercase())
        .as_deref()
    {
        Some("html") | Some("htm") => "text/html; charset=utf-8",
        Some("js") | Some("mjs") => "text/javascript; charset=utf-8",
        Some("css") => "text/css; charset=utf-8",
        Some("wasm") => "application/wasm",
        Some("json") | Some("map") => "application/json; charset=utf-8",
        Some("svg") => "image/svg+xml",
        Some("png") => "image/png",
        Some("jpg") | Some("jpeg") => "image/jpeg",
        Some("webp") => "image/webp",
        Some("ico") => "image/x-icon",
        Some("woff2") => "font/woff2",
        Some("woff") => "font/woff",
        Some("ttf") => "font/ttf",
        Some("txt") => "text/plain; charset=utf-8",
        Some("xlsx") => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        _ => "application/octet-stream",
    }
}

fn text_error_response(status: StatusCode, msg: &'static str) -> Response {
    let mut headers = security_headers();
    headers.insert(
        header::CONTENT_TYPE,
        HeaderValue::from_static("text/plain; charset=utf-8"),
    );
    (status, headers, msg).into_response()
}

fn resolve_canonical_or_ancestor_path(path: &Path) -> std::io::Result<PathBuf> {
    let abs = if path.is_absolute() {
        path.to_path_buf()
    } else {
        std::env::current_dir()?.join(path)
    };

    // Normalize lexical `.` and `..` first so non-existent trailing segments cannot escape.
    let mut normalized = PathBuf::new();
    for comp in abs.components() {
        match comp {
            Component::CurDir => {}
            Component::ParentDir => {
                let _ = normalized.pop();
            }
            other => normalized.push(other.as_os_str()),
        }
    }

    if normalized.exists() {
        return fs::canonicalize(&normalized);
    }

    let mut tail: Vec<std::ffi::OsString> = Vec::new();
    let mut cur: &Path = &normalized;
    while !cur.exists() {
        if let Some(name) = cur.file_name() {
            tail.push(name.to_os_string());
        }
        match cur.parent() {
            Some(p) if !p.as_os_str().is_empty() && p != cur => cur = p,
            _ => break,
        }
    }

    let mut resolved = if cur.exists() {
        fs::canonicalize(cur)?
    } else {
        normalized
    };
    for seg in tail.into_iter().rev() {
        resolved.push(seg);
    }
    Ok(resolved)
}

fn path_is_equal_or_inside(child: &Path, parent: &Path) -> bool {
    #[cfg(windows)]
    {
        let child_parts = normalized_windows_components(child);
        let parent_parts = normalized_windows_components(parent);
        if parent_parts.is_empty() || child_parts.len() < parent_parts.len() {
            return false;
        }
        child_parts
            .iter()
            .zip(parent_parts.iter())
            .all(|(c, p)| c == p)
    }
    #[cfg(not(windows))]
    {
        child.starts_with(parent)
    }
}

#[cfg(windows)]
fn normalized_windows_components(path: &Path) -> Vec<String> {
    let raw = path.to_string_lossy();
    let stripped = if let Some(unc) = raw.strip_prefix(r"\\?\UNC\") {
        format!(r"\\{unc}")
    } else if let Some(local) = raw.strip_prefix(r"\\?\") {
        local.to_string()
    } else {
        raw.into_owned()
    };
    Path::new(&stripped)
        .components()
        .filter_map(|c| match c {
            Component::CurDir => None,
            other => Some(other.as_os_str().to_string_lossy().to_lowercase()),
        })
        .collect()
}
