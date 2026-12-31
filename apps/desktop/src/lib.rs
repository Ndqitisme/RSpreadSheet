//! `rspreadsheet-desktop` — Ultra-lightweight standalone native Desktop spreadsheet shell
//! (`wry 0.58` + `tao 0.38`) with zero-copy WebView2 `SharedBuffer`, multi-tab native `.csv`/`.xls`/`.xlsx`
//! I/O, Light-paper Vector PDF printing, HKCU per-user file associations, Single-Instance Named Pipe
//! forwarding, and 1-click embedded LAN CRDT collaboration.

pub mod document_manager;
pub mod embedded_ui;
pub mod file_assoc;
pub mod ipc_router;
pub mod lan_server;
#[cfg(target_os = "macos")]
pub mod macos;
pub mod print_bridge;
pub mod single_instance;
pub mod webview_host;
#[cfg(all(windows, target_env = "gnu", target_arch = "x86_64"))]
mod webview2_static_gnu;
pub mod win_webview2;

use std::path::PathBuf;

use serde_json::json;

use crate::document_manager::{resolve_default_app_data_dir, validate_persistent_app_dir};
use crate::lan_server::detect_lan_ipv4;
use crate::single_instance::default_pipe_name;
use crate::webview_host::UiSource;
use crate::win_webview2::detect_webview2_runtime_version;

/// Parsed command-line action for `rspreadsheet.exe`.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum CliAction {
    /// Print `--help` usage text to stdout and exit `0` without opening any GUI window.
    PrintHelp,
    /// Print `--version` string to stdout and exit `0` without opening any GUI window.
    PrintVersion,
    /// Print both license texts to stdout and exit `0`; the single-file executable has no license files next to it.
    PrintLicenses,
    /// Print headless JSON environment diagnostics (`--check-env`) and exit `0` without opening any GUI window.
    CheckEnv,
    /// Register `.csv`, `.xls`, `.xlsx` into `HKCU\Software\Classes` (`0` Admin) and exit `0`.
    RegisterFiles,
    /// Unregister `.csv`, `.xls`, `.xlsx` from `HKCU` cleanly and exit `0`.
    UnregisterFiles,
    /// Launch (or forward files via Single-Instance Named Pipe to) the Desktop GUI window.
    RunGui { files: Vec<PathBuf> },
}

impl CliAction {
    /// Returns `true` when this CLI invocation runs headlessly and must NEVER open a GUI window.
    #[inline]
    pub const fn is_headless(&self) -> bool {
        !matches!(self, Self::RunGui { .. })
    }
}

/// Parses OS command-line arguments (skipping `argv[0]`).
pub fn parse_cli_args<I, S>(args_after_exe: I) -> Result<CliAction, String>
where
    I: IntoIterator<Item = S>,
    S: AsRef<str>,
{
    let mut files = Vec::new();
    let mut positional_only = false;

    for raw in args_after_exe {
        let arg = raw.as_ref();
        if positional_only {
            if !arg.is_empty() {
                files.push(PathBuf::from(arg));
            }
            continue;
        }
        match arg {
            "--" => {
                positional_only = true;
            }
            "-h" | "--help" => return Ok(CliAction::PrintHelp),
            "-V" | "--version" => return Ok(CliAction::PrintVersion),
            "--licenses" => return Ok(CliAction::PrintLicenses),
            "--check-env" => return Ok(CliAction::CheckEnv),
            "--register-files" => return Ok(CliAction::RegisterFiles),
            "--unregister-files" => return Ok(CliAction::UnregisterFiles),
            flag if flag.starts_with('-') => {
                return Err(format!(
                    "Tham số dòng lệnh không hợp lệ: '{flag}'. Chạy 'rspreadsheet --help' để xem danh sách tham số."
                ));
            }
            path_arg if !path_arg.is_empty() => {
                files.push(PathBuf::from(path_arg));
            }
            _ => {}
        }
    }

    Ok(CliAction::RunGui { files })
}

/// Renders human-readable `--help` usage documentation.
pub fn format_help_text() -> String {
    format!(
        "RSpreadsheet Desktop v{ver} — Ứng dụng bảng tính độc lập siêu nhẹ (.xlsx, .xls, .csv)\n\n\
         CÁCH DÙNG:\n  \
           rspreadsheet [TÙY CHỌN] [TỆP...]\n\n\
         TÙY CHỌN:\n  \
           -h, --help               Hiển thị hướng dẫn sử dụng rồi thoát\n  \
           -V, --version            Hiển thị phiên bản ứng dụng rồi thoát\n  \
               --licenses           Hiển thị giấy phép MIT và Apache-2.0 rồi thoát\n  \
               --check-env          In thông tin môi trường & đường dẫn (JSON) không mở cửa sổ GUI\n  \
               --register-files     Đăng ký định dạng .csv / .xls / .xlsx cho người dùng hiện tại (HKCU, 0 cần Admin)\n  \
               --unregister-files   Gỡ đăng ký định dạng .csv / .xls / .xlsx khỏi HKCU sạch sẽ\n",
        ver = APP_VERSION,
    )
}

/// The version shown to the user. The macOS application is a beta.
pub const APP_VERSION: &str = if cfg!(target_os = "macos") {
    concat!(env!("CARGO_PKG_VERSION"), "-beta")
} else {
    env!("CARGO_PKG_VERSION")
};

/// Renders `--version` output line.
pub fn format_version_text() -> String {
    format!("rspreadsheet-desktop {APP_VERSION}")
}

/// Collects headless environment diagnostics (`--check-env`) as pretty-printed JSON without opening any GUI window.
pub fn build_check_env_json() -> Result<String, String> {
    let app_data = resolve_default_app_data_dir().map_err(|e| e.to_string())?;
    let temp_blocked = validate_persistent_app_dir(&std::env::temp_dir()).is_err();
    let ui_source = UiSource::discover().ok();
    let wv2_ver = detect_webview2_runtime_version();
    let exe_path = std::env::current_exe()
        .ok()
        .map(|p| p.to_string_lossy().into_owned());

    let report = json!({
        "name": "rspreadsheet-desktop",
        "version": APP_VERSION,
        "os": std::env::consts::OS,
        "arch": std::env::consts::ARCH,
        "exePath": exe_path,
        "appDataDir": app_data.to_string_lossy(),
        "webview2UserDataDir": app_data.join("WebView2").to_string_lossy(),
        "recoveryDir": app_data.join("recovery").to_string_lossy(),
        "lanCollabDir": app_data.join("lan-collab").to_string_lossy(),
        "tempDirectoryBlocked": temp_blocked,
        "singleInstancePipe": default_pipe_name(),
        "primaryLanIpv4": detect_lan_ipv4().map(|ip| ip.to_string()),
        "webview2RuntimeVersion": wv2_ver,
        "uiAssets": ui_source.map(|source| source.describe()),
        "lanServerDefaultActive": false,
    });

    serde_json::to_string_pretty(&report).map_err(|e| e.to_string())
}
