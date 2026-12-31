#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]
//! Binary entrypoint for `rspreadsheet.exe`.

use std::env;
use std::io::{self, Write};
use std::process::ExitCode;

use rspreadsheet_desktop::file_assoc::{
    register_current_user_file_associations, unregister_current_user_file_associations,
};
use rspreadsheet_desktop::webview_host::run_desktop_gui;
use rspreadsheet_desktop::win_webview2::attach_parent_console_for_cli;
use rspreadsheet_desktop::{
    CliAction, build_check_env_json, format_help_text, format_version_text, parse_cli_args,
};

fn main() -> ExitCode {
    let raw_args: Vec<String> = env::args().skip(1).collect();
    let action = match parse_cli_args(&raw_args) {
        Ok(act) => act,
        Err(err_msg) => {
            attach_parent_console_for_cli();
            let _ = writeln!(io::stderr(), "{err_msg}");
            let _ = io::stderr().flush();
            return ExitCode::from(2);
        }
    };

    if action.is_headless() {
        attach_parent_console_for_cli();
    }

    match action {
        CliAction::PrintHelp => {
            let _ = write!(io::stdout(), "{}", format_help_text());
            let _ = io::stdout().flush();
            ExitCode::SUCCESS
        }
        CliAction::PrintVersion => {
            let _ = writeln!(io::stdout(), "{}", format_version_text());
            let _ = io::stdout().flush();
            ExitCode::SUCCESS
        }
        CliAction::PrintLicenses => {
            let _ = write!(
                io::stdout(),
                "{}\n{}",
                include_str!("../../../LICENSE-MIT"),
                include_str!("../../../LICENSE-APACHE")
            );
            let _ = io::stdout().flush();
            ExitCode::SUCCESS
        }
        CliAction::CheckEnv => match build_check_env_json() {
            Ok(json_str) => {
                let _ = writeln!(io::stdout(), "{json_str}");
                let _ = io::stdout().flush();
                ExitCode::SUCCESS
            }
            Err(err) => {
                let _ = writeln!(io::stderr(), "Lỗi kiểm tra môi trường: {err}");
                let _ = io::stderr().flush();
                ExitCode::from(1)
            }
        },
        CliAction::RegisterFiles => {
            let exe = match env::current_exe() {
                Ok(p) => p,
                Err(e) => {
                    let _ = writeln!(io::stderr(), "Không lấy được đường dẫn rspreadsheet.exe: {e}");
                    let _ = io::stderr().flush();
                    return ExitCode::from(1);
                }
            };
            match register_current_user_file_associations(&exe) {
                Ok(()) => {
                    let _ = writeln!(
                        io::stdout(),
                        "Đã đăng ký định dạng .csv, .xls, .xlsx vào HKCU cho {:?}",
                        exe
                    );
                    let _ = io::stdout().flush();
                    ExitCode::SUCCESS
                }
                Err(e) => {
                    let _ = writeln!(io::stderr(), "{e}");
                    let _ = io::stderr().flush();
                    ExitCode::from(1)
                }
            }
        }
        CliAction::UnregisterFiles => match unregister_current_user_file_associations() {
            Ok(()) => {
                let _ = writeln!(
                    io::stdout(),
                    "Đã gỡ đăng ký định dạng .csv, .xls, .xlsx khỏi HKCU sạch sẽ."
                );
                let _ = io::stdout().flush();
                ExitCode::SUCCESS
            }
            Err(e) => {
                let _ = writeln!(io::stderr(), "{e}");
                let _ = io::stderr().flush();
                ExitCode::from(1)
            }
        },
        CliAction::RunGui { files } => match run_desktop_gui(files) {
            Ok(()) => ExitCode::SUCCESS,
            Err(err) => {
                attach_parent_console_for_cli();
                let _ = writeln!(io::stderr(), "Lỗi khởi động RSpreadsheet Desktop: {err}");
                let _ = io::stderr().flush();
                #[cfg(windows)]
                rspreadsheet_desktop::win_webview2::show_startup_error(&err);
                #[cfg(target_os = "macos")]
                rspreadsheet_desktop::macos::show_startup_error(&err);
                ExitCode::from(1)
            }
        },
    }
}
