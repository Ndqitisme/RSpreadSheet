//! `rspreadsheet-cli` — Headless batch spreadsheet tool (`inspect`, `eval`, `convert`, `recalc`).

#![forbid(unsafe_code)]
#![deny(clippy::unwrap_used, clippy::expect_used)]

mod commands;

use std::env;
use std::process::ExitCode;

use rspreadsheet::LocaleId;

use crate::commands::{
    ConvertArgs, EvalArgs, InspectArgs, RecalcArgs, run_convert, run_eval, run_inspect, run_recalc,
};

const USAGE: &str = "\
rspreadsheet-cli — Headless spreadsheet batch processor

USAGE:
  rspreadsheet-cli inspect <file> [--json] [--locale <tag>] [--fail-on-error]
  rspreadsheet-cli eval <file> [--cell <Sheet1!A1>]... [--json] [--locale <tag>] [--fail-on-error]
  rspreadsheet-cli convert <input> <output> [--sheet <name|idx>] [--delimiter <char>] [--bom] [--locale <tag>] [--recalc]
  rspreadsheet-cli recalc <input> -o <output> [--locale <tag>] [--fail-on-error]

OPTIONS:
  --locale <tag>     Locale tag (vi-VN, en-US, zh-CN; default: vi-VN)
  --json             Emit machine-readable JSON output
  --fail-on-error    Exit with code 2 if any evaluated cell contains an Excel error
  -h, --help         Show this help message
  -V, --version      Show CLI version";

fn parse_locale_flag(raw: &str) -> Result<LocaleId, String> {
    LocaleId::from_locale_tag(raw)
        .ok_or_else(|| format!("unsupported locale {raw:?}; expected vi-VN, en-US, or zh-CN"))
}

fn next_flag_value(args: &[String], idx: &mut usize, flag: &str) -> Result<String, String> {
    *idx += 1;
    args.get(*idx)
        .cloned()
        .ok_or_else(|| format!("missing value for option {flag}"))
}

fn parse_inspect(args: &[String]) -> Result<InspectArgs, String> {
    let mut input: Option<String> = None;
    let mut json = false;
    let mut fail_on_error = false;
    let mut locale = LocaleId::ViVn;
    let mut i = 0;
    while i < args.len() {
        match args[i].as_str() {
            "--json" => json = true,
            "--fail-on-error" => fail_on_error = true,
            "--locale" => locale = parse_locale_flag(&next_flag_value(args, &mut i, "--locale")?)?,
            flag if flag.starts_with('-') => return Err(format!("unknown option for inspect: {flag}")),
            pos => {
                if input.is_some() {
                    return Err(format!("unexpected extra argument: {pos}"));
                }
                input = Some(pos.to_string());
            }
        }
        i += 1;
    }
    let input = input.ok_or_else(|| "inspect requires <file>".to_string())?;
    Ok(InspectArgs {
        input,
        json,
        fail_on_error,
        locale,
    })
}

fn parse_eval(args: &[String]) -> Result<EvalArgs, String> {
    let mut input: Option<String> = None;
    let mut cells = Vec::new();
    let mut json = false;
    let mut fail_on_error = false;
    let mut locale = LocaleId::ViVn;
    let mut i = 0;
    while i < args.len() {
        match args[i].as_str() {
            "--cell" | "-c" => cells.push(next_flag_value(args, &mut i, "--cell")?),
            "--json" => json = true,
            "--fail-on-error" => fail_on_error = true,
            "--locale" => locale = parse_locale_flag(&next_flag_value(args, &mut i, "--locale")?)?,
            flag if flag.starts_with('-') => return Err(format!("unknown option for eval: {flag}")),
            pos => {
                if input.is_some() {
                    return Err(format!("unexpected extra argument: {pos}"));
                }
                input = Some(pos.to_string());
            }
        }
        i += 1;
    }
    let input = input.ok_or_else(|| "eval requires <file>".to_string())?;
    Ok(EvalArgs {
        input,
        cells,
        json,
        fail_on_error,
        locale,
    })
}

fn parse_convert(args: &[String]) -> Result<ConvertArgs, String> {
    let mut input: Option<String> = None;
    let mut output: Option<String> = None;
    let mut sheet: Option<String> = None;
    let mut delimiter: Option<u8> = None;
    let mut utf8_bom = false;
    let mut recalculate = false;
    let mut locale = LocaleId::ViVn;
    let mut i = 0;
    while i < args.len() {
        match args[i].as_str() {
            "-o" | "--output" => output = Some(next_flag_value(args, &mut i, "-o")?),
            "--sheet" | "-s" => sheet = Some(next_flag_value(args, &mut i, "--sheet")?),
            "--delimiter" | "-d" => {
                let raw = next_flag_value(args, &mut i, "--delimiter")?;
                let bytes = raw.as_bytes();
                if bytes.len() != 1 || !bytes[0].is_ascii() {
                    return Err(format!("delimiter must be a single ASCII character, got {raw:?}"));
                }
                delimiter = Some(bytes[0]);
            }
            "--bom" => utf8_bom = true,
            "--recalc" => recalculate = true,
            "--locale" => locale = parse_locale_flag(&next_flag_value(args, &mut i, "--locale")?)?,
            flag if flag.starts_with('-') => return Err(format!("unknown option for convert: {flag}")),
            pos => {
                if input.is_none() {
                    input = Some(pos.to_string());
                } else if output.is_none() {
                    output = Some(pos.to_string());
                } else {
                    return Err(format!("unexpected extra argument: {pos}"));
                }
            }
        }
        i += 1;
    }
    let input = input.ok_or_else(|| "convert requires <input> <output>".to_string())?;
    let output = output.ok_or_else(|| "convert requires <output> path".to_string())?;
    Ok(ConvertArgs {
        input,
        output,
        sheet,
        delimiter,
        utf8_bom,
        recalculate,
        locale,
    })
}

fn parse_recalc(args: &[String]) -> Result<RecalcArgs, String> {
    let mut input: Option<String> = None;
    let mut output: Option<String> = None;
    let mut fail_on_error = false;
    let mut locale = LocaleId::ViVn;
    let mut i = 0;
    while i < args.len() {
        match args[i].as_str() {
            "-o" | "--output" => output = Some(next_flag_value(args, &mut i, "-o")?),
            "--fail-on-error" => fail_on_error = true,
            "--locale" => locale = parse_locale_flag(&next_flag_value(args, &mut i, "--locale")?)?,
            flag if flag.starts_with('-') => return Err(format!("unknown option for recalc: {flag}")),
            pos => {
                if input.is_none() {
                    input = Some(pos.to_string());
                } else if output.is_none() {
                    output = Some(pos.to_string());
                } else {
                    return Err(format!("unexpected extra argument: {pos}"));
                }
            }
        }
        i += 1;
    }
    let input = input.ok_or_else(|| "recalc requires <input> -o <output>".to_string())?;
    let output = output.ok_or_else(|| "recalc requires -o <output>".to_string())?;
    Ok(RecalcArgs {
        input,
        output,
        fail_on_error,
        locale,
    })
}

fn run(raw_args: &[String]) -> Result<u8, String> {
    let Some(cmd) = raw_args.first().map(String::as_str) else {
        println!("{USAGE}");
        return Ok(0);
    };

    match cmd {
        "-h" | "--help" | "help" => {
            println!("{USAGE}");
            Ok(0)
        }
        "-V" | "--version" => {
            println!("rspreadsheet-cli {}", env!("CARGO_PKG_VERSION"));
            Ok(0)
        }
        "inspect" => run_inspect(&parse_inspect(&raw_args[1..])?),
        "eval" => run_eval(&parse_eval(&raw_args[1..])?),
        "convert" => run_convert(&parse_convert(&raw_args[1..])?),
        "recalc" => run_recalc(&parse_recalc(&raw_args[1..])?),
        other => Err(format!("unknown command {other:?}; run `rspreadsheet-cli --help`")),
    }
}

fn main() -> ExitCode {
    let args: Vec<String> = env::args().skip(1).collect();
    match run(&args) {
        Ok(code) => ExitCode::from(code),
        Err(err) => {
            eprintln!("error: {err}");
            ExitCode::from(1)
        }
    }
}
