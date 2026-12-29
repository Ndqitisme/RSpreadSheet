//! Subcommand implementations for `rspreadsheet-cli`.

use std::collections::HashMap;
use std::path::Path;

use rspreadsheet::{CellData, LocaleId, OpenOptions, Spreadsheet, atomic_write_file};
use serde::Serialize;
use serde_json::{Map, Value};

pub(crate) struct InspectArgs {
    pub input: String,
    pub json: bool,
    pub fail_on_error: bool,
    pub locale: LocaleId,
}

pub(crate) struct EvalArgs {
    pub input: String,
    pub cells: Vec<String>,
    pub json: bool,
    pub fail_on_error: bool,
    pub locale: LocaleId,
}

pub(crate) struct ConvertArgs {
    pub input: String,
    pub output: String,
    pub sheet: Option<String>,
    pub delimiter: Option<u8>,
    pub utf8_bom: bool,
    pub recalculate: bool,
    pub locale: LocaleId,
}

pub(crate) struct RecalcArgs {
    pub input: String,
    pub output: String,
    pub fail_on_error: bool,
    pub locale: LocaleId,
}

#[derive(Serialize)]
struct EvaluatedCellOutput {
    address: String,
    value: CellData,
    formatted: String,
    formula: Option<String>,
}

#[derive(Serialize)]
struct EvalSummaryOutput {
    evaluated_formulas: usize,
    error_count: usize,
    errors: Vec<rspreadsheet::CellErrorLocation>,
}

pub(crate) fn run_inspect(args: &InspectArgs) -> Result<u8, String> {
    let opts = OpenOptions::with_locale(args.locale);
    let wb = Spreadsheet::open_file_with_options(&args.input, &opts)
        .map_err(|err| format!("failed to open {:?}: {err}", args.input))?;
    let summary = wb.summary();

    if args.json {
        let out = serde_json::to_string_pretty(&summary)
            .map_err(|err| format!("failed to serialize summary JSON: {err}"))?;
        println!("{out}");
    } else {
        println!(
            "Workbook: {} (locale={}, sheets={}, cells={}, formulas={}, errors={})",
            args.input,
            summary.locale,
            summary.sheet_count,
            summary.total_populated_cells,
            summary.total_formula_cells,
            summary.total_error_cells
        );
        for sh in &summary.sheets {
            let range = sh.used_range.as_deref().unwrap_or("-");
            println!(
                "  [{}] {} | range={} | cells={} | formulas={} | errors={}",
                sh.index, sh.name, range, sh.populated_cells, sh.formula_cells, sh.error_cells
            );
        }
        if !summary.errors.is_empty() {
            println!("Errors:");
            for err in &summary.errors {
                println!("  {} -> {}", err.address, err.error_code);
            }
        }
        if summary.warnings.has_warnings() {
            println!(
                "Save warnings: controls={}, oleObjects={}, unshiftedFormulas={}, staleExternal={}",
                summary.warnings.control_count,
                summary.warnings.ole_object_count,
                summary.warnings.unshifted_formula_count,
                summary.warnings.stale_external_formula_count
            );
        }
    }

    if args.fail_on_error && summary.total_error_cells > 0 {
        return Ok(2);
    }
    Ok(0)
}

pub(crate) fn run_eval(args: &EvalArgs) -> Result<u8, String> {
    let opts = OpenOptions::with_locale(args.locale);
    let mut wb = Spreadsheet::open_file_with_options(&args.input, &opts)
        .map_err(|err| format!("failed to open {:?}: {err}", args.input))?;
    let report = wb.recalculate();

    if !args.cells.is_empty() {
        let mut results = Vec::with_capacity(args.cells.len());
        let mut any_error = false;
        for addr in &args.cells {
            let value = wb
                .get_value_a1(addr)
                .map_err(|err| format!("failed to read {addr:?}: {err}"))?;
            if value.as_error().is_some() {
                any_error = true;
            }
            let formatted = wb
                .get_formatted_a1(addr)
                .map_err(|err| format!("failed to format {addr:?}: {err}"))?;
            let formula = wb
                .get_formula_a1(addr)
                .map_err(|err| format!("failed to read formula at {addr:?}: {err}"))?;
            results.push(EvaluatedCellOutput {
                address: addr.clone(),
                value,
                formatted,
                formula,
            });
        }

        if args.json {
            let out = serde_json::to_string_pretty(&results)
                .map_err(|err| format!("failed to serialize eval JSON: {err}"))?;
            println!("{out}");
        } else {
            for item in &results {
                println!("{} = {}", item.address, item.formatted);
            }
        }

        if args.fail_on_error && any_error {
            return Ok(2);
        }
        return Ok(0);
    }

    let errors = wb.find_errors();
    let error_count = errors.len();
    if args.json {
        let payload = EvalSummaryOutput {
            evaluated_formulas: report.evaluated_count,
            error_count,
            errors,
        };
        let out = serde_json::to_string_pretty(&payload)
            .map_err(|err| format!("failed to serialize eval summary JSON: {err}"))?;
        println!("{out}");
    } else {
        println!(
            "Evaluated {} formulas ({} errors).",
            report.evaluated_count, error_count
        );
        for err in &errors {
            println!("  {} -> {}", err.address, err.error_code);
        }
    }

    if args.fail_on_error && error_count > 0 {
        return Ok(2);
    }
    Ok(0)
}

fn resolve_sheet_index(wb: &Spreadsheet, spec: Option<&str>) -> Result<usize, String> {
    let Some(raw) = spec else {
        return Ok(0);
    };
    if let Some(idx) = wb.sheet_index(raw) {
        return Ok(idx);
    }
    if let Ok(parsed) = raw.parse::<usize>() {
        if parsed < wb.sheet_count() {
            return Ok(parsed);
        }
    }
    Err(format!("worksheet {raw:?} not found"))
}

fn cell_data_to_json(data: CellData) -> Value {
    match data {
        CellData::Empty => Value::Null,
        CellData::Bool(b) => Value::Bool(b),
        CellData::Text(s) => Value::String(s),
        CellData::Number(n) => serde_json::Number::from_f64(n)
            .map_or(Value::Null, Value::Number),
        CellData::Error(err) => {
            let mut obj = Map::new();
            obj.insert("error".to_string(), Value::String(err.as_str().to_string()));
            Value::Object(obj)
        }
    }
}

fn sheet_to_json_objects(wb: &Spreadsheet, sheet_idx: usize) -> Result<Vec<Value>, String> {
    let Some(bounds) = wb
        .used_bounds(sheet_idx)
        .map_err(|err| format!("failed to read sheet bounds: {err}"))?
    else {
        return Ok(Vec::new());
    };

    let mut headers = Vec::with_capacity(bounds.col_span() as usize);
    let mut seen: HashMap<String, usize> = HashMap::new();
    for vc in bounds.left_col..=bounds.right_col {
        let raw = wb
            .get_formatted(sheet_idx, bounds.top_row, vc)
            .map_err(|err| err.to_string())?;
        let base = if raw.trim().is_empty() {
            format!("col_{}", vc + 1)
        } else {
            raw.trim().to_string()
        };
        let count = seen.entry(base.clone()).or_insert(0);
        *count += 1;
        let key = if *count == 1 {
            base
        } else {
            format!("{base}_{count}")
        };
        headers.push(key);
    }

    let mut rows = Vec::new();
    for vr in (bounds.top_row + 1)..=bounds.bottom_row {
        let mut obj = Map::new();
        let mut any_non_empty = false;
        for (offset, vc) in (bounds.left_col..=bounds.right_col).enumerate() {
            let val = wb
                .get_value(sheet_idx, vr, vc)
                .map_err(|err| err.to_string())?;
            if !val.is_empty() {
                any_non_empty = true;
            }
            let key = headers
                .get(offset)
                .cloned()
                .unwrap_or_else(|| format!("col_{}", vc + 1));
            obj.insert(key, cell_data_to_json(val));
        }
        if any_non_empty {
            rows.push(Value::Object(obj));
        }
    }
    Ok(rows)
}

pub(crate) fn run_convert(args: &ConvertArgs) -> Result<u8, String> {
    let opts = OpenOptions::with_locale(args.locale).with_recalculate_on_load(args.recalculate);
    let wb = Spreadsheet::open_file_with_options(&args.input, &opts)
        .map_err(|err| format!("failed to open {:?}: {err}", args.input))?;

    let ext = Path::new(&args.output)
        .extension()
        .and_then(|s| s.to_str())
        .unwrap_or("")
        .to_ascii_lowercase();

    match ext.as_str() {
        "xlsx" => {
            wb.save_xlsx(&args.output)
                .map_err(|err| format!("failed to write {:?}: {err}", args.output))?;
        }
        "csv" | "tsv" => {
            let sheet_idx = resolve_sheet_index(&wb, args.sheet.as_deref())?;
            let delim = args
                .delimiter
                .unwrap_or(if ext == "tsv" { b'\t' } else { b',' });
            wb.save_csv(sheet_idx, &args.output, delim, args.utf8_bom)
                .map_err(|err| format!("failed to write {:?}: {err}", args.output))?;
        }
        "json" => {
            let sheet_idx = resolve_sheet_index(&wb, args.sheet.as_deref())?;
            let objects = sheet_to_json_objects(&wb, sheet_idx)?;
            let encoded = serde_json::to_string_pretty(&objects)
                .map_err(|err| format!("failed to encode JSON: {err}"))?;
            atomic_write_file(&args.output, encoded.as_bytes())
                .map_err(|err| format!("failed to write {:?}: {err}", args.output))?;
        }
        _ => {
            return Err(format!(
                "unsupported output extension {ext:?} for {:?}; expected .xlsx, .csv, .tsv, or .json",
                args.output
            ));
        }
    }

    Ok(0)
}

pub(crate) fn run_recalc(args: &RecalcArgs) -> Result<u8, String> {
    let opts = OpenOptions::with_locale(args.locale);
    let mut wb = Spreadsheet::open_file_with_options(&args.input, &opts)
        .map_err(|err| format!("failed to open {:?}: {err}", args.input))?;
    let report = wb.recalculate();
    let errors = wb.find_errors();

    wb.save_xlsx(&args.output)
        .map_err(|err| format!("failed to write {:?}: {err}", args.output))?;

    println!(
        "Recalculated {} formulas ({} errors) -> {}",
        report.evaluated_count,
        errors.len(),
        args.output
    );

    if args.fail_on_error && !errors.is_empty() {
        return Ok(2);
    }
    Ok(0)
}
