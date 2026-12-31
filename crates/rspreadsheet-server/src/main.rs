//! Standalone CLI binary for the RSpreadsheet LAN / On-Premise Collaboration Server (`RSWS v1`).
//!
//! Supports explicit CLI flags and `RSPREADSHEET_*` environment variables. Prints the LAN share URL
//! and 6-digit PIN directly to the interactive console while NEVER writing PINs, tokens, or HMAC
//! secrets to any persistent log file.

#![forbid(unsafe_code)]
#![deny(clippy::unwrap_used, clippy::expect_used)]

use std::env;
use std::fmt;
use std::io::{self, IsTerminal, Write};
use std::net::{IpAddr, Ipv4Addr, SocketAddr};
use std::path::{Path, PathBuf};
use std::process::ExitCode;

use rspreadsheet_server::{
    AuthConfig, CollabServer, DEFAULT_SAVE_INTERVAL_SECS, FixedRoomConfig, RateLimitConfig,
    RoomManagerConfig, ServerConfig, ServerError, StorageLimits, format_timezone_offset,
    generate_csprng_pin, parse_timezone_offset_minutes, validate_allowed_origin, validate_room_id,
};

const VERSION: &str = env!("CARGO_PKG_VERSION");

struct CliOptions {
    bind: IpAddr,
    port: u16,
    room: Option<String>,
    data_dir: Option<PathBuf>,
    xlsx: Option<PathBuf>,
    pin: Option<String>,
    token: Option<String>,
    read_only_token: Option<String>,
    hmac_secret: Option<String>,
    static_dir: Option<PathBuf>,
    save_interval_secs: u64,
    timezone_offset_minutes: i32,
    allowed_origins: Vec<String>,
    shutdown_on_stdin_eof: bool,
    show_help: bool,
    show_version: bool,
}

impl fmt::Debug for CliOptions {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        const fn redact_opt(present: bool) -> &'static str {
            if present { "<REDACTED>" } else { "<NONE>" }
        }
        f.debug_struct("CliOptions")
            .field("bind", &self.bind)
            .field("port", &self.port)
            .field("room", &self.room)
            .field("data_dir", &self.data_dir)
            .field("xlsx", &self.xlsx)
            .field("pin", &redact_opt(self.pin.is_some()))
            .field("token", &redact_opt(self.token.is_some()))
            .field(
                "read_only_token",
                &redact_opt(self.read_only_token.is_some()),
            )
            .field("hmac_secret", &redact_opt(self.hmac_secret.is_some()))
            .field("static_dir", &self.static_dir)
            .field("save_interval_secs", &self.save_interval_secs)
            .field("timezone_offset_minutes", &self.timezone_offset_minutes)
            .field("allowed_origins", &self.allowed_origins)
            .field("shutdown_on_stdin_eof", &self.shutdown_on_stdin_eof)
            .field("show_help", &self.show_help)
            .field("show_version", &self.show_version)
            .finish()
    }
}

impl Default for CliOptions {
    fn default() -> Self {
        Self {
            bind: IpAddr::V4(Ipv4Addr::UNSPECIFIED),
            port: 8787,
            room: None,
            data_dir: None,
            xlsx: None,
            pin: None,
            token: None,
            read_only_token: None,
            hmac_secret: None,
            static_dir: None,
            save_interval_secs: DEFAULT_SAVE_INTERVAL_SECS,
            timezone_offset_minutes: 0,
            allowed_origins: Vec::new(),
            shutdown_on_stdin_eof: false,
            show_help: false,
            show_version: false,
        }
    }
}

fn print_help() {
    let text = concat!(
        "rspreadsheet-server ",
        env!("CARGO_PKG_VERSION"),
        "\n",
        "LAN / On-Premise Real-Time Spreadsheet Collaboration Server (RSWS v1)\n\n",
        "USAGE:\n",
        "  rspreadsheet-server [OPTIONS]\n\n",
        "OPTIONS (and matching ENVIRONMENT VARIABLES):\n",
        "  --bind <IP>                   Bind IP address [env: RSPREADSHEET_BIND] (default: 0.0.0.0)\n",
        "  --port <PORT>                 TCP port (0 = auto) [env: RSPREADSHEET_PORT] (default: 8787)\n",
        "  --room <ROOM_ID>              Room ID ([a-zA-Z0-9_-]{1,64}) [env: RSPREADSHEET_ROOM]\n",
        "  --data-dir <DIR>              Durable WAL & workbook directory [env: RSPREADSHEET_DATA_DIR]\n",
        "  --xlsx <FILE.xlsx>            Share a specific .xlsx file with atomic backup saves [env: RSPREADSHEET_XLSX]\n",
        "  --pin <6-DIGITS>              6-digit room PIN (auto-generated via CSPRNG if omitted) [env: RSPREADSHEET_PIN]\n",
        "  --token <TOKEN>               Read-write Bearer access token [env: RSPREADSHEET_TOKEN]\n",
        "  --read-only-token <TOKEN>     Read-only viewer Bearer token [env: RSPREADSHEET_READ_ONLY_TOKEN]\n",
        "  --hmac-secret <SECRET>        HMAC-SHA256 secret for signed rsws1.* tokens [env: RSPREADSHEET_HMAC_SECRET]\n",
        "  --static-dir <DIR>            Serve static web spreadsheet UI directory [env: RSPREADSHEET_STATIC_DIR]\n",
        "  --save-interval-secs <SECS>   Periodic atomic .xlsx save interval (0 = on exit) [env: RSPREADSHEET_SAVE_INTERVAL_SECS] (default: 30)\n",
        "  --timezone <OFFSET>           Room timezone for TODAY()/NOW() (UTC, ±HH:MM, or minutes -720..=840) [env: RSPREADSHEET_TIMEZONE] (default: UTC)\n",
        "  --allowed-origin <ORIGIN>     Allow extra WebSocket browser origin (repeatable, exact scheme://host[:port], no *) [env: RSPREADSHEET_ALLOWED_ORIGINS]\n",
        "  --shutdown-on-stdin-eof       Flush WAL, save .xlsx atomically, and exit when stdin closes [env: RSPREADSHEET_SHUTDOWN_ON_STDIN_EOF]\n",
        "  -h, --help                    Print help instructions\n",
        "  -V, --version                 Print version\n"
    );
    let _ = io::stdout().write_all(text.as_bytes());
}

fn parse_allowed_origins_env(raw: &str) -> Result<Vec<String>, String> {
    let mut parsed = Vec::new();
    for entry in raw.split(',') {
        let trimmed = entry.trim();
        if trimmed.is_empty() {
            continue;
        }
        let validated = validate_allowed_origin(trimmed)
            .map_err(|e| format!("invalid RSPREADSHEET_ALLOWED_ORIGINS entry {trimmed:?}: {e}"))?;
        if !parsed.contains(&validated) {
            parsed.push(validated);
        }
    }
    Ok(parsed)
}

fn parse_cli_args<I>(args: I) -> Result<CliOptions, String>
where
    I: IntoIterator<Item = String>,
{
    parse_cli_args_with_env(args, |key| env::var(key).ok())
}

fn parse_cli_args_with_env<I, F>(args: I, mut get_env: F) -> Result<CliOptions, String>
where
    I: IntoIterator<Item = String>,
    F: FnMut(&str) -> Option<String>,
{
    let mut opts = CliOptions::default();

    // 1. Seed from environment variables first (CLI flags override ENV).
    if let Some(v) = get_env("RSPREADSHEET_BIND") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.bind = trimmed.parse::<IpAddr>().map_err(|e| {
                format!("invalid RSPREADSHEET_BIND={trimmed:?}: {e} (expected IPv4/IPv6 address)")
            })?;
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_PORT") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.port = trimmed.parse::<u16>().map_err(|e| {
                format!("invalid RSPREADSHEET_PORT={trimmed:?}: {e} (expected integer 0..65535)")
            })?;
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_ROOM") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.room = Some(trimmed.to_owned());
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_DATA_DIR") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.data_dir = Some(PathBuf::from(trimmed));
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_XLSX") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.xlsx = Some(PathBuf::from(trimmed));
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_PIN") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.pin = Some(trimmed.to_owned());
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_TOKEN") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.token = Some(trimmed.to_owned());
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_READ_ONLY_TOKEN") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.read_only_token = Some(trimmed.to_owned());
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_HMAC_SECRET") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.hmac_secret = Some(trimmed.to_owned());
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_STATIC_DIR") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.static_dir = Some(PathBuf::from(trimmed));
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_SAVE_INTERVAL_SECS") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.save_interval_secs = trimmed.parse::<u64>().map_err(|e| {
                format!("invalid RSPREADSHEET_SAVE_INTERVAL_SECS={trimmed:?}: {e}")
            })?;
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_TIMEZONE") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.timezone_offset_minutes = parse_timezone_offset_minutes(trimmed)
                .map_err(|e| format!("invalid RSPREADSHEET_TIMEZONE={trimmed:?}: {e}"))?;
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_ALLOWED_ORIGINS") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            opts.allowed_origins = parse_allowed_origins_env(trimmed)?;
        }
    }
    if let Some(v) = get_env("RSPREADSHEET_SHUTDOWN_ON_STDIN_EOF") {
        let trimmed = v.trim();
        if !trimmed.is_empty() {
            if trimmed == "1"
                || trimmed.eq_ignore_ascii_case("true")
                || trimmed.eq_ignore_ascii_case("yes")
                || trimmed.eq_ignore_ascii_case("on")
            {
                opts.shutdown_on_stdin_eof = true;
            } else if trimmed == "0"
                || trimmed.eq_ignore_ascii_case("false")
                || trimmed.eq_ignore_ascii_case("no")
                || trimmed.eq_ignore_ascii_case("off")
            {
                opts.shutdown_on_stdin_eof = false;
            } else {
                return Err(format!(
                    "invalid RSPREADSHEET_SHUTDOWN_ON_STDIN_EOF={trimmed:?}: expected 1/0 or true/false"
                ));
            }
        }
    }

    // 2. Parse explicit CLI flags.
    let mut cli_allowed_origins: Vec<String> = Vec::new();
    let mut iter = args.into_iter();
    while let Some(arg) = iter.next() {
        if let Some(eq_val) = arg.strip_prefix("--timezone=") {
            let trimmed = eq_val.trim();
            if trimmed.is_empty() {
                return Err("missing value after --timezone=".to_string());
            }
            opts.timezone_offset_minutes = parse_timezone_offset_minutes(trimmed)
                .map_err(|e| format!("invalid --timezone value {trimmed:?}: {e}"))?;
            continue;
        }
        if let Some(eq_val) = arg.strip_prefix("--allowed-origin=") {
            let trimmed = eq_val.trim();
            if trimmed.is_empty() {
                return Err("missing value after --allowed-origin=".to_string());
            }
            let validated = validate_allowed_origin(trimmed)
                .map_err(|e| format!("invalid --allowed-origin value {trimmed:?}: {e}"))?;
            cli_allowed_origins.push(validated);
            continue;
        }
        match arg.as_str() {
            "-h" | "--help" => {
                opts.show_help = true;
                return Ok(opts);
            }
            "-V" | "--version" => {
                opts.show_version = true;
                return Ok(opts);
            }
            "--bind" => {
                let val = next_value(&mut iter, "--bind")?;
                opts.bind = val.parse::<IpAddr>().map_err(|e| {
                    format!("invalid --bind value {val:?}: {e} (expected IP address like 0.0.0.0 or 127.0.0.1)")
                })?;
            }
            "--port" => {
                let val = next_value(&mut iter, "--port")?;
                opts.port = val.parse::<u16>().map_err(|e| {
                    format!("invalid --port value {val:?}: {e} (expected integer 0..65535)")
                })?;
            }
            "--room" => {
                opts.room = Some(next_value(&mut iter, "--room")?);
            }
            "--data-dir" => {
                opts.data_dir = Some(PathBuf::from(next_value(&mut iter, "--data-dir")?));
            }
            "--xlsx" => {
                opts.xlsx = Some(PathBuf::from(next_value(&mut iter, "--xlsx")?));
            }
            "--pin" => {
                opts.pin = Some(next_value(&mut iter, "--pin")?);
            }
            "--token" => {
                opts.token = Some(next_value(&mut iter, "--token")?);
            }
            "--read-only-token" => {
                opts.read_only_token = Some(next_value(&mut iter, "--read-only-token")?);
            }
            "--hmac-secret" => {
                opts.hmac_secret = Some(next_value(&mut iter, "--hmac-secret")?);
            }
            "--static-dir" => {
                opts.static_dir = Some(PathBuf::from(next_value(&mut iter, "--static-dir")?));
            }
            "--save-interval-secs" => {
                let val = next_value(&mut iter, "--save-interval-secs")?;
                opts.save_interval_secs = val.parse::<u64>().map_err(|e| {
                    format!("invalid --save-interval-secs value {val:?}: {e}")
                })?;
            }
            "--timezone" => {
                let val = next_value(&mut iter, "--timezone")?;
                opts.timezone_offset_minutes = parse_timezone_offset_minutes(&val)
                    .map_err(|e| format!("invalid --timezone value {val:?}: {e}"))?;
            }
            "--allowed-origin" => {
                let val = next_value(&mut iter, "--allowed-origin")?;
                let validated = validate_allowed_origin(&val)
                    .map_err(|e| format!("invalid --allowed-origin value {val:?}: {e}"))?;
                cli_allowed_origins.push(validated);
            }
            "--shutdown-on-stdin-eof" => {
                opts.shutdown_on_stdin_eof = true;
            }
            unknown => {
                return Err(format!(
                    "unrecognized argument {unknown:?}; run `rspreadsheet-server --help` for usage"
                ));
            }
        }
    }

    if !cli_allowed_origins.is_empty() {
        opts.allowed_origins = cli_allowed_origins;
    }

    Ok(opts)
}

fn next_value<I>(iter: &mut I, flag: &str) -> Result<String, String>
where
    I: Iterator<Item = String>,
{
    iter.next()
        .filter(|v| !v.is_empty())
        .ok_or_else(|| format!("missing value after {flag}"))
}

fn derive_room_id_from_xlsx(path: &Path) -> String {
    let raw_stem = path
        .file_stem()
        .and_then(|s| s.to_str())
        .unwrap_or("shared");
    let mut sanitized = String::with_capacity(raw_stem.len().min(64));
    for ch in raw_stem.chars() {
        if sanitized.len() >= 64 {
            break;
        }
        if ch.is_ascii_alphanumeric() || ch == '_' || ch == '-' {
            sanitized.push(ch);
        } else if (ch.is_whitespace() || ch == '.') && !sanitized.ends_with('-') {
            sanitized.push('-');
        }
    }
    let trimmed = sanitized.trim_matches('-');
    if trimmed.is_empty() || validate_room_id(trimmed).is_err() {
        "shared".to_string()
    } else {
        trimmed.to_string()
    }
}

fn build_server_config(opts: CliOptions) -> Result<(ServerConfig, String, bool), ServerError> {
    let primary_room = match (&opts.room, &opts.xlsx) {
        (Some(explicit), _) => {
            validate_room_id(explicit)?;
            explicit.clone()
        }
        (None, Some(xlsx_path)) => derive_room_id_from_xlsx(xlsx_path),
        (None, None) => "default".to_string(),
    };

    // Never default persistent storage to %TEMP%.
    let data_dir = match (&opts.data_dir, &opts.xlsx) {
        (Some(dir), _) => dir.clone(),
        (None, Some(xlsx_path)) => xlsx_path
            .parent()
            .filter(|p| !p.as_os_str().is_empty())
            .map(|p| p.join(".rspreadsheet-wal"))
            .unwrap_or_else(|| PathBuf::from(".rspreadsheet-wal")),
        (None, None) => PathBuf::from("rspreadsheet-data"),
    };

    let has_explicit_auth = opts.pin.is_some()
        || opts.token.is_some()
        || opts.read_only_token.is_some()
        || opts.hmac_secret.is_some();

    let (pin, auto_generated_pin) = if let Some(p) = opts.pin {
        (Some(p), false)
    } else if !has_explicit_auth {
        (Some(generate_csprng_pin()?), true)
    } else {
        (None, false)
    };

    let auth = AuthConfig {
        pin,
        read_only_pin: None,
        bearer_token: opts.token,
        read_only_token: opts.read_only_token,
        hmac_secret: opts.hmac_secret.map(String::into_bytes),
        allow_anonymous: false,
        ..AuthConfig::default()
    };

    let (fixed_room, auto_create_rooms) = match (&opts.xlsx, &opts.room) {
        (Some(xlsx_path), _) => (
            Some(FixedRoomConfig {
                room_id: primary_room.clone(),
                xlsx_path: xlsx_path.clone(),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            false,
        ),
        (None, Some(_)) => (
            Some(FixedRoomConfig {
                room_id: primary_room.clone(),
                xlsx_path: data_dir.join(format!("{primary_room}.xlsx")),
                initial_workbook: None,
                initial_formulas: Vec::new(),
            }),
            false,
        ),
        (None, None) => (None, true),
    };

    let rooms = RoomManagerConfig {
        data_dir,
        fixed_room,
        auto_create_rooms,
        storage_limits: StorageLimits::default(),
        room_timezone_offset_minutes: opts.timezone_offset_minutes,
        ..RoomManagerConfig::default()
    };

    let cfg = ServerConfig {
        bind_addr: SocketAddr::new(opts.bind, opts.port),
        auth,
        rooms,
        static_dir: opts.static_dir,
        static_assets: None,
        rate_limits: RateLimitConfig::default(),
        save_interval_secs: opts.save_interval_secs,
        allowed_origins: opts.allowed_origins,
    };

    Ok((cfg, primary_room, auto_generated_pin))
}

fn format_auth_banner_line(pin: Option<&str>, auto_pin: bool, stdout_is_terminal: bool) -> String {
    match (pin, auto_pin, stdout_is_terminal) {
        (Some(pin), true, true) => {
            format!("  6-Digit PIN    : {pin} (auto-generated CSPRNG)")
        }
        (Some(_), true, false) => {
            "  Auth Mode      : 6-Digit PIN (auto-generated CSPRNG; suppressed on non-interactive stdout; set RSPREADSHEET_PIN/RSPREADSHEET_TOKEN for headless use)".to_string()
        }
        (Some(_), false, _) => "  Auth Mode      : 6-Digit PIN (configured)".to_string(),
        (None, _, _) => "  Auth Mode      : Bearer / HMAC-SHA256 Token".to_string(),
    }
}

#[tokio::main]
async fn main() -> ExitCode {
    let raw_args: Vec<String> = env::args().skip(1).collect();
    let opts = match parse_cli_args(raw_args) {
        Ok(o) => o,
        Err(err_msg) => {
            let _ = writeln!(io::stderr(), "Error: {err_msg}");
            return ExitCode::from(2);
        }
    };

    if opts.show_help {
        print_help();
        return ExitCode::SUCCESS;
    }
    if opts.show_version {
        let _ = writeln!(io::stdout(), "rspreadsheet-server {VERSION}");
        return ExitCode::SUCCESS;
    }

    let shutdown_on_stdin_eof = opts.shutdown_on_stdin_eof;
    let (config, primary_room, auto_pin) = match build_server_config(opts) {
        Ok(v) => v,
        Err(err) => {
            let _ = writeln!(io::stderr(), "Configuration error: {err}");
            return ExitCode::from(2);
        }
    };

    let data_dir_display = config.rooms.data_dir.display().to_string();
    let tz_display = format_timezone_offset(config.rooms.room_timezone_offset_minutes);
    let xlsx_display = config
        .rooms
        .fixed_room
        .as_ref()
        .map(|f| f.xlsx_path.display().to_string());

    let server = match CollabServer::start(config).await {
        Ok(s) => s,
        Err(err) => {
            let _ = writeln!(io::stderr(), "Failed to start rspreadsheet-server: {err}");
            return ExitCode::from(1);
        }
    };

    // Install shutdown signal handlers BEFORE printing the readiness banner so callers that send
    // SIGINT/SIGTERM (or close stdin when `--shutdown-on-stdin-eof` is set) immediately upon
    // observing stdout never race ahead of signal registration.
    let shutdown_wait = install_shutdown_signal(shutdown_on_stdin_eof);

    // Interactive console banner (never written to persistent log files).
    let _ = writeln!(
        io::stdout(),
        "RSpreadsheet LAN Collaboration Server v{VERSION} listening on {}",
        server.local_addr()
    );
    let _ = writeln!(io::stdout(), "  Data directory : {data_dir_display}");
    let _ = writeln!(io::stdout(), "  Room timezone  : {tz_display}");
    if let Some(xlsx) = xlsx_display {
        let _ = writeln!(io::stdout(), "  Target .xlsx   : {xlsx}");
    }
    for (http_url, ws_url) in server.share_urls(&primary_room) {
        let _ = writeln!(io::stdout(), "  Browser URL    : {http_url}");
        let _ = writeln!(io::stdout(), "  RSWS Endpoint  : {ws_url}");
    }
    let auth_line = format_auth_banner_line(server.pin(), auto_pin, io::stdout().is_terminal());
    let _ = writeln!(io::stdout(), "{auth_line}");
    let _ = writeln!(io::stdout(), "Press Ctrl+C to flush WAL, save .xlsx atomically, and exit.");
    let _ = io::stdout().flush();

    shutdown_wait.wait().await;
    let _ = writeln!(
        io::stdout(),
        "\nShutting down gracefully (flushing WAL & saving .xlsx)..."
    );

    match server.shutdown().await {
        Ok(saved) => {
            let _ = writeln!(
                io::stdout(),
                "Shutdown complete ({} workbook(s) saved atomically).",
                saved.len()
            );
            ExitCode::SUCCESS
        }
        Err(err) => {
            let _ = writeln!(io::stderr(), "Error during final atomic save: {err}");
            ExitCode::from(1)
        }
    }
}

struct ShutdownSignal {
    #[cfg(unix)]
    sigint: Option<tokio::signal::unix::Signal>,
    #[cfg(unix)]
    sigterm: Option<tokio::signal::unix::Signal>,
    stdin_eof_rx: Option<tokio::sync::oneshot::Receiver<()>>,
}

fn spawn_stdin_shutdown_watcher() -> Option<tokio::sync::oneshot::Receiver<()>> {
    let (tx, rx) = tokio::sync::oneshot::channel();
    let spawned = std::thread::Builder::new()
        .name("rspreadsheet-stdin-eof".to_string())
        .spawn(move || {
            use std::io::BufRead;
            let stdin = io::stdin();
            let mut reader = io::BufReader::new(stdin.lock());
            let mut line = String::new();
            loop {
                line.clear();
                match reader.read_line(&mut line) {
                    Ok(0) | Err(_) => break,
                    Ok(_) if line.trim().eq_ignore_ascii_case("shutdown") => break,
                    Ok(_) => {}
                }
            }
            let _ = tx.send(());
        });
    match spawned {
        Ok(_) => Some(rx),
        Err(_) => None,
    }
}

fn install_shutdown_signal(shutdown_on_stdin_eof: bool) -> ShutdownSignal {
    let stdin_eof_rx = if shutdown_on_stdin_eof {
        spawn_stdin_shutdown_watcher()
    } else {
        None
    };
    #[cfg(unix)]
    {
        use tokio::signal::unix::{SignalKind, signal};
        ShutdownSignal {
            sigint: signal(SignalKind::interrupt()).ok(),
            sigterm: signal(SignalKind::terminate()).ok(),
            stdin_eof_rx,
        }
    }
    #[cfg(not(unix))]
    {
        ShutdownSignal { stdin_eof_rx }
    }
}

impl ShutdownSignal {
    async fn wait(mut self) {
        let stdin_rx = self.stdin_eof_rx.take();
        let wait_stdin = async move {
            match stdin_rx {
                Some(rx) => {
                    let _ = rx.await;
                }
                None => std::future::pending::<()>().await,
            }
        };
        #[cfg(unix)]
        {
            match (self.sigint, self.sigterm) {
                (Some(mut sigint), Some(mut sigterm)) => {
                    tokio::select! {
                        _ = sigint.recv() => {}
                        _ = sigterm.recv() => {}
                        _ = wait_stdin => {}
                    }
                }
                (Some(mut sigint), None) => {
                    tokio::select! {
                        _ = sigint.recv() => {}
                        _ = wait_stdin => {}
                    }
                }
                (None, Some(mut sigterm)) => {
                    tokio::select! {
                        _ = tokio::signal::ctrl_c() => {}
                        _ = sigterm.recv() => {}
                        _ = wait_stdin => {}
                    }
                }
                (None, None) => {
                    tokio::select! {
                        _ = tokio::signal::ctrl_c() => {}
                        _ = wait_stdin => {}
                    }
                }
            }
        }
        #[cfg(not(unix))]
        {
            tokio::select! {
                _ = tokio::signal::ctrl_c() => {}
                _ = wait_stdin => {}
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cli_options_debug_redacts_all_secrets() {
        let opts = CliOptions {
            pin: Some("987654".to_string()),
            token: Some("super-secret-rw-bearer".to_string()),
            read_only_token: Some("super-secret-ro-bearer".to_string()),
            hmac_secret: Some("super-secret-hmac-key".to_string()),
            ..CliOptions::default()
        };
        let rendered = format!("{opts:?}");
        assert!(!rendered.contains("987654"));
        assert!(!rendered.contains("super-secret-rw-bearer"));
        assert!(!rendered.contains("super-secret-ro-bearer"));
        assert!(!rendered.contains("super-secret-hmac-key"));
        assert!(rendered.contains("<REDACTED>"));
    }

    #[test]
    fn auth_banner_prints_auto_pin_only_on_interactive_terminal() {
        let auto_tty = format_auth_banner_line(Some("852800"), true, true);
        assert!(auto_tty.contains("852800"));
        assert!(auto_tty.contains("auto-generated CSPRNG"));

        let auto_non_tty = format_auth_banner_line(Some("852800"), true, false);
        assert!(!auto_non_tty.contains("852800"));
        assert!(auto_non_tty.contains("suppressed on non-interactive stdout"));

        let configured_tty = format_auth_banner_line(Some("482910"), false, true);
        assert!(!configured_tty.contains("482910"));
        assert!(configured_tty.contains("configured"));

        let configured_non_tty = format_auth_banner_line(Some("482910"), false, false);
        assert!(!configured_non_tty.contains("482910"));
        assert!(configured_non_tty.contains("configured"));

        let token_mode = format_auth_banner_line(None, false, false);
        assert!(token_mode.contains("Bearer / HMAC-SHA256 Token"));
    }

    #[test]
    fn cli_allowed_origin_supports_repeat_env_override_and_rejects_wildcard() {
        let from_env = parse_cli_args_with_env(Vec::<String>::new(), |k| {
            (k == "RSPREADSHEET_ALLOWED_ORIGINS")
                .then(|| "http://maychu:3000, http://192.168.1.10:3000".to_string())
        });
        assert_eq!(
            from_env.map(|o| o.allowed_origins),
            Ok(vec![
                "http://maychu:3000".to_string(),
                "http://192.168.1.10:3000".to_string(),
            ])
        );

        let from_cli = parse_cli_args_with_env(
            vec![
                "--allowed-origin".to_string(),
                "http://maychu:3000".to_string(),
                "--allowed-origin=http://192.168.1.10:3000".to_string(),
            ],
            |k| {
                (k == "RSPREADSHEET_ALLOWED_ORIGINS")
                    .then(|| "https://ignored-by-cli.example".to_string())
            },
        );
        assert_eq!(
            from_cli.map(|o| o.allowed_origins),
            Ok(vec![
                "http://maychu:3000".to_string(),
                "http://192.168.1.10:3000".to_string(),
            ])
        );

        let wildcard_cli = parse_cli_args_with_env(
            vec!["--allowed-origin".to_string(), "*".to_string()],
            |_| None,
        );
        assert!(wildcard_cli.is_err());

        let wildcard_env = parse_cli_args_with_env(Vec::<String>::new(), |k| {
            (k == "RSPREADSHEET_ALLOWED_ORIGINS").then(|| "*".to_string())
        });
        assert!(wildcard_env.is_err());
    }

    #[test]
    fn cli_shutdown_on_stdin_eof_flag_and_env() {
        let default_opts = parse_cli_args_with_env(Vec::<String>::new(), |_| None);
        assert_eq!(default_opts.map(|o| o.shutdown_on_stdin_eof), Ok(false));

        let env_true = parse_cli_args_with_env(Vec::<String>::new(), |k| {
            (k == "RSPREADSHEET_SHUTDOWN_ON_STDIN_EOF").then(|| "true".to_string())
        });
        assert_eq!(env_true.map(|o| o.shutdown_on_stdin_eof), Ok(true));

        let env_zero = parse_cli_args_with_env(Vec::<String>::new(), |k| {
            (k == "RSPREADSHEET_SHUTDOWN_ON_STDIN_EOF").then(|| "0".to_string())
        });
        assert_eq!(env_zero.map(|o| o.shutdown_on_stdin_eof), Ok(false));

        let cli_flag = parse_cli_args_with_env(
            vec!["--shutdown-on-stdin-eof".to_string()],
            |k| (k == "RSPREADSHEET_SHUTDOWN_ON_STDIN_EOF").then(|| "0".to_string()),
        );
        assert_eq!(cli_flag.map(|o| o.shutdown_on_stdin_eof), Ok(true));

        let env_invalid = parse_cli_args_with_env(Vec::<String>::new(), |k| {
            (k == "RSPREADSHEET_SHUTDOWN_ON_STDIN_EOF").then(|| "maybe".to_string())
        });
        assert!(env_invalid.is_err());
    }

    #[test]
    fn cli_timezone_flag_and_env_precedence_and_validation() {
        let default_opts = parse_cli_args_with_env(Vec::<String>::new(), |_| None);
        assert_eq!(default_opts.map(|o| o.timezone_offset_minutes), Ok(0));

        let from_env = parse_cli_args_with_env(Vec::<String>::new(), |k| {
            (k == "RSPREADSHEET_TIMEZONE").then(|| "+07:00".to_string())
        });
        assert_eq!(from_env.map(|o| o.timezone_offset_minutes), Ok(420));

        let cli_overrides_env = parse_cli_args_with_env(
            vec!["--timezone".to_string(), "+08:00".to_string()],
            |k| (k == "RSPREADSHEET_TIMEZONE").then(|| "+07:00".to_string()),
        );
        assert_eq!(cli_overrides_env.map(|o| o.timezone_offset_minutes), Ok(480));

        let cli_eq = parse_cli_args_with_env(
            vec!["--timezone=-05:00".to_string()],
            |_| None,
        );
        assert_eq!(cli_eq.map(|o| o.timezone_offset_minutes), Ok(-300));

        assert!(
            parse_cli_args_with_env(
                vec!["--timezone".to_string(), "+15:00".to_string()],
                |_| None
            )
            .is_err()
        );
        assert!(
            parse_cli_args_with_env(Vec::<String>::new(), |k| {
                (k == "RSPREADSHEET_TIMEZONE").then(|| "invalid".to_string())
            })
            .is_err()
        );
    }
}
