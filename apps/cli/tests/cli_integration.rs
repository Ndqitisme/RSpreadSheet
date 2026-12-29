use std::env;
use std::fs;
use std::path::PathBuf;
use std::process::Command;
use std::time::{SystemTime, UNIX_EPOCH};

use rspreadsheet::{LocaleId, Spreadsheet};

fn cli_bin() -> &'static str {
    env!("CARGO_BIN_EXE_rspreadsheet-cli")
}

fn temp_dir(tag: &str) -> PathBuf {
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map_or(0, |d| d.as_nanos());
    let dir = env::temp_dir().join(format!(
        "rspreadsheet_cli_{}_{}_{}",
        std::process::id(),
        nanos,
        tag
    ));
    fs::create_dir_all(&dir).expect("create temp dir");
    dir
}

#[test]
fn inspect_eval_convert_and_recalc_real_binary() {
    let dir = temp_dir("e2e");
    let in_xlsx = dir.join("sample.xlsx");
    let out_csv = dir.join("sample.csv");
    let out_json = dir.join("sample.json");
    let out_xlsx = dir.join("recalced.xlsx");

    let mut wb = Spreadsheet::with_locale(LocaleId::EnUs);
    wb.set_value_a1("Sheet1!A1", "Item").expect("header");
    wb.set_value_a1("Sheet1!B1", "Qty").expect("header");
    wb.set_value_a1("Sheet1!C1", "Total").expect("header");
    wb.set_value_a1("Sheet1!A2", "Printer").expect("item");
    wb.set_value_a1("Sheet1!B2", 4.0).expect("qty");
    wb.set_formula_a1("Sheet1!C2", "=B2*150").expect("formula");
    wb.set_value_a1("Sheet1!A3", "Monitor").expect("item");
    wb.set_value_a1("Sheet1!B3", 2.0).expect("qty");
    wb.set_formula_a1("Sheet1!C3", "=B3*200").expect("formula");
    wb.save_xlsx(&in_xlsx).expect("save sample");

    // 1. inspect --json
    let inspect_out = Command::new(cli_bin())
        .args(["inspect", in_xlsx.to_str().expect("path"), "--json", "--locale", "en-US"])
        .output()
        .expect("run inspect");
    assert!(inspect_out.status.success());
    let inspect_json: serde_json::Value =
        serde_json::from_slice(&inspect_out.stdout).expect("valid inspect json");
    assert_eq!(inspect_json["sheet_count"], 1);
    assert_eq!(inspect_json["total_formula_cells"], 2);
    assert_eq!(inspect_json["total_error_cells"], 0);

    // 2. eval --cell --json
    let eval_out = Command::new(cli_bin())
        .args([
            "eval",
            in_xlsx.to_str().expect("path"),
            "--cell",
            "Sheet1!C2",
            "--cell",
            "Sheet1!C3",
            "--json",
            "--locale",
            "en-US",
            "--fail-on-error",
        ])
        .output()
        .expect("run eval");
    assert!(eval_out.status.success());
    let eval_json: serde_json::Value =
        serde_json::from_slice(&eval_out.stdout).expect("valid eval json");
    assert_eq!(eval_json[0]["formatted"], "600");
    assert_eq!(eval_json[1]["formatted"], "400");

    // 3. convert xlsx -> csv & json
    let conv_csv = Command::new(cli_bin())
        .args([
            "convert",
            in_xlsx.to_str().expect("path"),
            out_csv.to_str().expect("csv"),
            "--locale",
            "en-US",
        ])
        .output()
        .expect("run convert csv");
    assert!(conv_csv.status.success());
    let csv_text = fs::read_to_string(&out_csv).expect("read csv");
    assert!(csv_text.contains("Printer,4,600"));

    let conv_json = Command::new(cli_bin())
        .args([
            "convert",
            in_xlsx.to_str().expect("path"),
            out_json.to_str().expect("json"),
            "--locale",
            "en-US",
        ])
        .output()
        .expect("run convert json");
    assert!(conv_json.status.success());
    let rows_json: serde_json::Value =
        serde_json::from_str(&fs::read_to_string(&out_json).expect("read json"))
            .expect("valid json");
    assert_eq!(rows_json[0]["Item"], "Printer");
    assert_eq!(rows_json[0]["Total"], 600.0);
    assert_eq!(rows_json[1]["Item"], "Monitor");
    assert_eq!(rows_json[1]["Total"], 400.0);

    // 4. recalc -o out.xlsx
    let recalc_out = Command::new(cli_bin())
        .args([
            "recalc",
            in_xlsx.to_str().expect("path"),
            "-o",
            out_xlsx.to_str().expect("out"),
            "--locale",
            "en-US",
        ])
        .output()
        .expect("run recalc");
    assert!(recalc_out.status.success());
    let reopened = Spreadsheet::from_xlsx_file(&out_xlsx).expect("reopen recalced xlsx");
    assert_eq!(reopened.get_formatted_a1("Sheet1!C2").expect("C2"), "600");

    let _ = fs::remove_dir_all(&dir);
}

#[test]
fn eval_fail_on_error_returns_exit_code_2() {
    let dir = temp_dir("err");
    let err_xlsx = dir.join("broken.xlsx");

    let mut wb = Spreadsheet::with_locale(LocaleId::EnUs);
    wb.set_formula_a1("Sheet1!A1", "=1/0").expect("div0");
    wb.save_xlsx(&err_xlsx).expect("save broken");

    let out = Command::new(cli_bin())
        .args([
            "eval",
            err_xlsx.to_str().expect("path"),
            "--cell",
            "Sheet1!A1",
            "--fail-on-error",
        ])
        .output()
        .expect("run eval on error workbook");
    assert_eq!(out.status.code(), Some(2));
    assert!(String::from_utf8_lossy(&out.stdout).contains("#DIV/0!"));

    let _ = fs::remove_dir_all(&dir);
}

#[test]
fn b10_cli_convert_and_recalc_write_atomically_over_hidden_and_preserve_locked_targets() {
    let dir = temp_dir("b10_atomic_cli");
    let in_xlsx = dir.join("input.xlsx");
    let out_json = dir.join("hidden_out.json");
    let out_csv = dir.join("hidden_out.csv");
    let out_xlsx = dir.join("hidden_recalc.xlsx");

    let mut wb = Spreadsheet::with_locale(LocaleId::EnUs);
    wb.set_value_a1("Sheet1!A1", "Name").expect("header");
    wb.set_value_a1("Sheet1!B1", "Score").expect("header");
    wb.set_value_a1("Sheet1!A2", "Alice").expect("name");
    wb.set_formula_a1("Sheet1!B2", "=40+2").expect("formula");
    wb.save_xlsx(&in_xlsx).expect("save input");

    fs::write(&out_json, b"[{\"stale\":true}]").expect("seed json");
    fs::write(&out_csv, b"stale\n").expect("seed csv");
    fs::write(&out_xlsx, b"stale-bytes").expect("seed xlsx");

    // Hard-link observers pointing to the original inodes: in-place `fs::write` mutates the same
    // inode (corrupting the observer), whereas atomic temp-file + rename leaves old inodes intact!
    let obs_json = dir.join("obs_json.bak");
    let obs_csv = dir.join("obs_csv.bak");
    let obs_xlsx = dir.join("obs_xlsx.bak");
    fs::hard_link(&out_json, &obs_json).expect("hard_link json");
    fs::hard_link(&out_csv, &obs_csv).expect("hard_link csv");
    fs::hard_link(&out_xlsx, &obs_xlsx).expect("hard_link xlsx");

    #[cfg(windows)]
    {
        for p in [&out_json, &out_csv, &out_xlsx] {
            let st = Command::new("attrib")
                .args(["+H", p.to_str().expect("utf8")])
                .status()
                .expect("attrib +H");
            assert!(st.success());
        }
    }

    let c_json = Command::new(cli_bin())
        .args([
            "convert",
            in_xlsx.to_str().expect("in"),
            out_json.to_str().expect("json"),
            "--locale",
            "en-US",
        ])
        .output()
        .expect("convert json");
    assert!(
        c_json.status.success(),
        "CLI convert -> hidden json failed: {}",
        String::from_utf8_lossy(&c_json.stderr)
    );

    let c_csv = Command::new(cli_bin())
        .args([
            "convert",
            in_xlsx.to_str().expect("in"),
            out_csv.to_str().expect("csv"),
            "--locale",
            "en-US",
        ])
        .output()
        .expect("convert csv");
    assert!(
        c_csv.status.success(),
        "CLI convert -> hidden csv failed: {}",
        String::from_utf8_lossy(&c_csv.stderr)
    );

    let c_recalc = Command::new(cli_bin())
        .args([
            "recalc",
            in_xlsx.to_str().expect("in"),
            "-o",
            out_xlsx.to_str().expect("xlsx"),
            "--locale",
            "en-US",
        ])
        .output()
        .expect("recalc xlsx");
    assert!(
        c_recalc.status.success(),
        "CLI recalc -> hidden xlsx failed: {}",
        String::from_utf8_lossy(&c_recalc.stderr)
    );

    #[cfg(windows)]
    {
        use std::os::windows::fs::MetadataExt;
        const FILE_ATTRIBUTE_HIDDEN: u32 = 0x2;
        for p in [&out_json, &out_csv, &out_xlsx] {
            let attrs = fs::metadata(p).expect("stat").file_attributes();
            assert_ne!(
                attrs & FILE_ATTRIBUTE_HIDDEN,
                0,
                "CLI atomic output {p:?} must preserve FILE_ATTRIBUTE_HIDDEN"
            );
        }
    }

    let parsed_json: serde_json::Value =
        serde_json::from_str(&fs::read_to_string(&out_json).expect("read json"))
            .expect("parse json");
    assert_eq!(parsed_json[0]["Name"], "Alice");
    assert_eq!(parsed_json[0]["Score"], 42.0);

    // Prove true atomic rename (not in-place truncation) across all 3 CLI write paths:
    assert_eq!(
        fs::read(&obs_json).expect("read obs_json"),
        b"[{\"stale\":true}]",
        "CLI JSON output must replace atomically instead of truncating existing inode in-place"
    );
    assert_eq!(
        fs::read(&obs_csv).expect("read obs_csv"),
        b"stale\n",
        "CLI CSV output must replace atomically instead of truncating existing inode in-place"
    );
    assert_eq!(
        fs::read(&obs_xlsx).expect("read obs_xlsx"),
        b"stale-bytes",
        "CLI recalc XLSX output must replace atomically instead of truncating existing inode in-place"
    );

    let _ = fs::remove_dir_all(&dir);
}
