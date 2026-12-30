//! Checks every built-in function against expected values that come from outside this code base.
//!
//! The cases live in `tests/conformance/*.tsv`; `tests/conformance/README.md` describes the format.
//! `CONFORMANCE_ONLY=SUMIF` limits a run to one function, and `CONFORMANCE_REPORT=<path>` writes one
//! `function, file, line, status, source` row per case.

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write as _;
use std::path::{Path, PathBuf};

use rspreadsheet_calc::{CalcGraph, SUPPORTED_FUNCTIONS};
use rspreadsheet_locale::LocaleId;
use rspreadsheet_model::{CellError, CellValue, DefinedName, SheetId, Workbook};

/// Case formulas are entered in `AA1`, clear of the grid data and free to spill right and down.
const FORMULA_ROW: u32 = 0;
const FORMULA_COL: u32 = 26;
/// 2026-01-15T10:30:00Z: what `NOW()` reads unless a grid sets `@clock`.
const DEFAULT_CLOCK_MS: f64 = 1_768_473_000_000.0;

#[derive(Clone, Debug)]
enum Expected {
    /// Value and absolute tolerance.
    Number(f64, f64),
    Text(String),
    Bool(bool),
    Error(String),
    Empty,
}

#[derive(Clone, Default)]
struct Grid {
    cells: Vec<(String, u32, u32, String)>,
    names: Vec<(String, String)>,
    culture: Option<String>,
    date1904: bool,
    legacy: bool,
    clock_ms: Option<f64>,
}

struct Case {
    file: String,
    line: usize,
    functions: Vec<String>,
    formula: String,
    expected: Vec<Vec<Expected>>,
    source: String,
    known_bug: Option<String>,
    grid: Grid,
}

fn conformance_dir() -> PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).join("tests/conformance")
}

fn parse_a1(addr: &str) -> (u32, u32) {
    let letters: String = addr.chars().take_while(char::is_ascii_alphabetic).collect();
    let col = letters
        .bytes()
        .fold(0u32, |acc, b| acc * 26 + u32::from(b.to_ascii_uppercase() - b'A') + 1);
    let row: u32 = addr[letters.len()..].parse().expect("row number in cell address");
    (row - 1, col - 1)
}

/// Splits `text` on `sep` outside double quotes.
fn split_outside_quotes(text: &str, sep: char) -> Vec<String> {
    let mut parts = vec![String::new()];
    let mut in_quotes = false;
    for ch in text.chars() {
        if ch == '"' {
            in_quotes = !in_quotes;
        }
        if ch == sep && !in_quotes {
            parts.push(String::new());
        } else if let Some(last) = parts.last_mut() {
            last.push(ch);
        }
    }
    parts
}

fn unquote(text: &str) -> String {
    text[1..text.len() - 1]
        .replace("\"\"", "\"")
        .replace("\\n", "\n")
        .replace("\\t", "\t")
}

/// `{1,"a";TRUE,#N/A}` as rows of raw tokens; anything else is a single token.
fn array_tokens(text: &str) -> Vec<Vec<String>> {
    let text = text.trim();
    match text.strip_prefix('{').and_then(|t| t.strip_suffix('}')) {
        Some(inner) => split_outside_quotes(inner, ';')
            .iter()
            .map(|row| split_outside_quotes(row, ',').iter().map(|t| t.trim().to_string()).collect())
            .collect(),
        None => vec![vec![text.to_string()]],
    }
}

fn parse_expected_token(token: &str, at: &str) -> Expected {
    if token.starts_with('"') {
        return Expected::Text(unquote(token));
    }
    match token {
        "TRUE" => return Expected::Bool(true),
        "FALSE" => return Expected::Bool(false),
        "EMPTY" => return Expected::Empty,
        _ => {}
    }
    if token.starts_with('#') {
        return Expected::Error(token.to_string());
    }
    let parse = |t: &str| -> f64 {
        t.trim().parse().unwrap_or_else(|_| panic!("{at}: cannot read expected value {t:?}"))
    };
    if let Some(rounded) = token.strip_prefix('~') {
        let value = parse(rounded);
        let mantissa = rounded.split(['e', 'E']).next().unwrap_or(rounded);
        let exponent: i32 = rounded
            .split(['e', 'E'])
            .nth(1)
            .map_or(0, |e| e.parse().expect("exponent of a rounded value"));
        let decimals = mantissa.split('.').nth(1).map_or(0, str::len) as i32;
        return Expected::Number(value, 0.5 * 10f64.powi(exponent - decimals) * 1.000_001);
    }
    if let Some((value, tolerance)) = token.split_once('±') {
        return Expected::Number(parse(value), parse(tolerance));
    }
    let value = parse(token);
    Expected::Number(value, (value.abs() * 1e-12).max(1e-300))
}

fn load_cases() -> Vec<Case> {
    let mut files: Vec<PathBuf> = std::fs::read_dir(conformance_dir())
        .expect("tests/conformance exists")
        .filter_map(|entry| entry.ok().map(|e| e.path()))
        .filter(|path| path.extension().is_some_and(|ext| ext == "tsv"))
        .collect();
    files.sort();

    let mut cases = Vec::new();
    for path in files {
        let file = path.file_name().map(|n| n.to_string_lossy().into_owned()).unwrap_or_default();
        let text = std::fs::read_to_string(&path).expect("readable case file");
        let mut grid = Grid::default();
        let mut in_cases = false;
        for (index, raw) in text.lines().enumerate() {
            let line = index + 1;
            let at = format!("{file}:{line}");
            if raw.trim().is_empty() || raw.starts_with("# ") || raw == "#" {
                continue;
            }
            if raw.starts_with("[grid") {
                grid = Grid::default();
                in_cases = false;
                continue;
            }
            if raw.starts_with("[cases") {
                in_cases = true;
                continue;
            }
            let fields: Vec<&str> = raw.split('\t').collect();
            if in_cases {
                assert!(fields.len() >= 4, "{at}: a case needs function, formula, expected, source");
                let note = fields.get(4).copied().unwrap_or_default();
                cases.push(Case {
                    file: file.clone(),
                    line,
                    functions: fields[0].split(',').map(|f| f.trim().to_string()).collect(),
                    formula: fields[1].replace("\\n", "\n").replace("\\t", "\t"),
                    expected: array_tokens(fields[2])
                        .iter()
                        .map(|row| row.iter().map(|t| parse_expected_token(t, &at)).collect())
                        .collect(),
                    source: fields[3].to_string(),
                    known_bug: note.strip_prefix("KNOWN:").map(|n| n.trim().to_string()),
                    grid: grid.clone(),
                });
                continue;
            }
            assert!(fields.len() >= 2, "{at}: a grid line needs an address and a value");
            match fields[0] {
                "@name" => grid.names.push((fields[1].to_string(), fields[2].to_string())),
                "@locale" => grid.culture = Some(fields[1].to_string()),
                "@date1904" => grid.date1904 = fields[1] == "TRUE",
                "@legacy" => grid.legacy = fields[1] == "TRUE",
                "@clock" => grid.clock_ms = Some(fields[1].parse().expect("unix milliseconds")),
                address => {
                    let (sheet, local) = address.split_once('!').unwrap_or(("Sheet1", address));
                    let start = local.split(':').next().unwrap_or(local);
                    let (row, col) = parse_a1(start);
                    if fields[1].starts_with('=') || !fields[1].starts_with('{') {
                        grid.cells.push((sheet.to_string(), row, col, fields[1].to_string()));
                    } else {
                        for (dr, tokens) in array_tokens(fields[1]).into_iter().enumerate() {
                            for (dc, token) in tokens.into_iter().enumerate() {
                                grid.cells.push((
                                    sheet.to_string(),
                                    row + dr as u32,
                                    col + dc as u32,
                                    token,
                                ));
                            }
                        }
                    }
                }
            }
        }
    }
    cases
}

fn error_from_code(code: &str) -> CellError {
    [
        CellError::Null,
        CellError::Div0,
        CellError::Value,
        CellError::Ref,
        CellError::Name,
        CellError::Num,
        CellError::NA,
    ]
    .into_iter()
    .find(|e| e.as_str() == code)
    .unwrap_or_else(|| panic!("grid cells cannot hold {code}"))
}

fn show_value(wb: &Workbook, value: CellValue) -> String {
    match value {
        CellValue::Empty => "EMPTY".to_string(),
        CellValue::Number(n) => format!("{n}"),
        CellValue::Bool(b) => b.to_string().to_uppercase(),
        CellValue::Text(id) => format!("{:?}", wb.strings.get(id)),
        CellValue::Error(e) => e.as_str().to_string(),
    }
}

fn matches_expected(wb: &Workbook, value: CellValue, expected: &Expected) -> bool {
    match (value, expected) {
        (CellValue::Number(got), Expected::Number(want, tolerance)) => (got - want).abs() <= *tolerance,
        (CellValue::Bool(got), Expected::Bool(want)) => got == *want,
        (CellValue::Text(id), Expected::Text(want)) => wb.strings.get(id) == want.as_str(),
        (CellValue::Error(got), Expected::Error(want)) => got.as_str() == want,
        (CellValue::Empty, Expected::Empty) => true,
        // A formula that returns an empty string may be stored as a blank cell.
        (CellValue::Empty, Expected::Text(want)) => want.is_empty(),
        _ => false,
    }
}

fn run_case(case: &Case) -> Result<(), String> {
    let mut wb = Workbook::new();
    let main_sheet = wb.active_sheet;
    if wb.sheet(main_sheet).is_some_and(|s| s.name != "Sheet1") {
        wb.rename_sheet(main_sheet, "Sheet1").map_err(|e| format!("rename: {e:?}"))?;
    }
    wb.date_system_1904 = case.grid.date1904;
    let culture = match case.grid.culture.as_deref() {
        None | Some("en-US") => LocaleId::EnUs.culture(),
        Some("vi-VN") => LocaleId::ViVn.culture(),
        Some("zh-CN") => LocaleId::ZhCn.culture(),
        Some(other) => panic!("unknown locale {other}"),
    };
    let mut calc = CalcGraph::with_culture(culture);
    calc.set_clock_unix_ms(case.grid.clock_ms.unwrap_or(DEFAULT_CLOCK_MS));
    calc.set_timezone_offset_minutes(0);
    calc.set_random_seed(20_260_115);

    let mut formulas: Vec<(SheetId, u32, u32, String)> = Vec::new();
    for (sheet_name, row, col, token) in &case.grid.cells {
        let sheet = match wb.sheet_by_name(sheet_name).map(|s| s.id) {
            Some(id) => id,
            None => wb.add_sheet(sheet_name).map_err(|e| format!("sheet {sheet_name}: {e:?}"))?,
        };
        let value = if token.is_empty() || token == "EMPTY" {
            continue;
        } else if token.starts_with('=') {
            formulas.push((sheet, *row, *col, token.clone()));
            continue;
        } else if token.starts_with('"') {
            CellValue::Text(wb.strings.intern(&unquote(token)))
        } else if token.starts_with('#') {
            CellValue::Error(error_from_code(token))
        } else if token == "TRUE" || token == "FALSE" {
            CellValue::Bool(token == "TRUE")
        } else {
            let number = token.parse().map_err(|_| format!("grid value {token:?}: text needs quotes"))?;
            CellValue::Number(number)
        };
        let store = wb.sheet_mut(sheet).ok_or("missing sheet")?;
        store.set_value_at(*row, *col, value).map_err(|e| format!("set cell: {e:?}"))?;
    }
    for (name, refers_to) in &case.grid.names {
        wb.set_defined_name(DefinedName::new(name.as_str(), None, refers_to.as_str()));
    }
    formulas.push((main_sheet, FORMULA_ROW, FORMULA_COL, case.formula.clone()));
    for (sheet, row, col, formula) in &formulas {
        let store = wb.sheet_mut(*sheet).ok_or("missing sheet")?;
        let (rid, cid) = store.ensure_cell_ids(*row, *col).map_err(|e| format!("cell: {e:?}"))?;
        let fid = calc
            .set_cell_formula(&mut wb, (*sheet, rid, cid), formula)
            .map_err(|e| format!("does not parse: {e:?}"))?;
        calc.set_legacy_implicit_intersection(fid, case.grid.legacy);
    }
    calc.recalculate_all(&mut wb);

    let store = wb.sheet(main_sheet).ok_or("missing sheet")?;
    let rows = case.expected.len() as u32;
    let cols = case.expected.iter().map(Vec::len).max().unwrap_or(1) as u32;
    let read = |r: u32, c: u32| store.get_value_at(FORMULA_ROW + r, FORMULA_COL + c);
    let mut matches = true;
    for (r, row) in case.expected.iter().enumerate() {
        for (c, want) in row.iter().enumerate() {
            matches &= matches_expected(&wb, read(r as u32, c as u32), want);
        }
    }
    // The result must end where the expected value ends.
    let spill_free = (0..=rows).all(|r| read(r, cols).is_empty()) && (0..=cols).all(|c| read(rows, c).is_empty());
    if matches && spill_free {
        return Ok(());
    }
    let mut got = String::new();
    for r in 0..=rows {
        for c in 0..=cols {
            if r == rows && read(r, 0).is_empty() || c == cols && read(0, c).is_empty() {
                continue;
            }
            let _ = write!(got, "{}{}", if c > 0 { "," } else { "" }, show_value(&wb, read(r, c)));
        }
        if r < rows && (r + 1 < rows || !read(rows, 0).is_empty()) {
            got.push(';');
        }
    }
    Err(format!("got {got}"))
}

#[test]
fn every_function_matches_its_reference_values() {
    let only = std::env::var("CONFORMANCE_ONLY").ok();
    let mut report = String::from("function\tfile\tline\tstatus\tsource\n");
    let mut failures = String::new();
    let mut failure_count = 0usize;
    for case in load_cases() {
        if only.as_ref().is_some_and(|name| !case.functions.contains(name)) {
            continue;
        }
        let outcome = run_case(&case);
        let status = match (&outcome, &case.known_bug) {
            (Ok(()), None) => "pass",
            (Err(_), Some(_)) => "known-bug",
            (Err(_), None) => "fail",
            (Ok(()), Some(_)) => "unexpected-pass",
        };
        for function in &case.functions {
            let _ = writeln!(report, "{function}\t{}\t{}\t{status}\t{}", case.file, case.line, case.source);
        }
        if status == "fail" || status == "unexpected-pass" {
            failure_count += 1;
            let _ = writeln!(
                failures,
                "{}:{} {} -> {} [{}] {}",
                case.file,
                case.line,
                case.formula,
                outcome.err().unwrap_or_else(|| "now passes: remove KNOWN".to_string()),
                case.source,
                status
            );
        }
    }
    if let Ok(path) = std::env::var("CONFORMANCE_REPORT") {
        std::fs::write(path, report).expect("report is writable");
    }
    assert!(failure_count == 0, "{failure_count} cases differ from their reference:\n{failures}");
}

#[test]
fn every_supported_function_has_a_reference_case() {
    let supported: BTreeSet<&str> = SUPPORTED_FUNCTIONS.iter().copied().collect();
    let mut covered: BTreeMap<String, usize> = BTreeMap::new();
    for case in load_cases() {
        for function in case.functions {
            assert!(
                supported.contains(function.as_str()) || function.starts_with('_'),
                "{}:{}: {function} is not a built-in function",
                case.file,
                case.line
            );
            *covered.entry(function).or_default() += 1;
        }
    }
    let missing: Vec<&str> = supported.iter().copied().filter(|f| !covered.contains_key(*f)).collect();
    assert!(missing.is_empty(), "{} functions have no reference case: {missing:?}", missing.len());
}
