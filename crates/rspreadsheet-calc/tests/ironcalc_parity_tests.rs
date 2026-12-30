//! Integration tests for all 12 IronCalc formula accuracy & 227k-row performance improvements (T3).

use rspreadsheet_calc::CalcGraph;
use rspreadsheet_model::{CellError, CellValue, SheetId, Workbook};

fn new_wb(rows: u32, cols: u32) -> (Workbook, CalcGraph, SheetId) {
    let mut wb = Workbook::new();
    let sid = wb.sheets[0].id;
    wb.sheet_mut(sid).unwrap().ensure_grid_size(rows, cols).unwrap();
    (wb, CalcGraph::new(), sid)
}

fn set_num(wb: &mut Workbook, sid: SheetId, r: u32, c: u32, v: f64) {
    let sh = wb.sheet_mut(sid).unwrap();
    let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
    sh.set_value(rid, cid, CellValue::Number(v));
}

fn set_text(wb: &mut Workbook, sid: SheetId, r: u32, c: u32, s: &str) {
    let tid = wb.strings.intern(s);
    let sh = wb.sheet_mut(sid).unwrap();
    let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
    sh.set_value(rid, cid, CellValue::Text(tid));
}

fn set_formula(wb: &mut Workbook, g: &mut CalcGraph, sid: SheetId, r: u32, c: u32, f: &str) {
    let (rid, cid) = wb.sheet(sid).unwrap().cell_ids_at(r, c).unwrap();
    g.set_cell_formula(wb, (sid, rid, cid), f).unwrap();
}

fn val_at(wb: &Workbook, sid: SheetId, r: u32, c: u32) -> CellValue {
    wb.sheet(sid).unwrap().get_value_at(r, c)
}

fn num_at(wb: &Workbook, sid: SheetId, r: u32, c: u32) -> f64 {
    match val_at(wb, sid, r, c) {
        CellValue::Number(n) => n,
        other => panic!("expected Number at ({r},{c}), got {other:?}"),
    }
}

fn text_at(wb: &Workbook, sid: SheetId, r: u32, c: u32) -> String {
    match val_at(wb, sid, r, c) {
        CellValue::Text(id) => wb.strings.get(id).to_string(),
        other => panic!("expected Text at ({r},{c}), got {other:?}"),
    }
}

#[test]
fn t3_01_cached_sorted_column_rank_percentile_and_inequality_ifs_accuracy_and_speed() {
    let n = 500u32;
    let (mut wb, mut g, s) = new_wb(n + 5, 10);
    for i in 0..n {
        // Unsorted keys with duplicates: 10, 20, ..., 100 repeating
        let key = ((i % 10) + 1) as f64 * 10.0;
        let val = (i + 1) as f64;
        set_num(&mut wb, s, i, 0, key);
        set_num(&mut wb, s, i, 1, val);
    }
    // 500 RANK formulas + inequality SUMIFS / COUNTIFS / AVERAGEIFS / MINIFS / MAXIFS / PERCENTILE / QUARTILE / LARGE / SMALL
    for i in 0..n {
        let r1 = i + 1;
        set_formula(&mut wb, &mut g, s, i, 2, &format!("=RANK.EQ(A{r1}, $A$1:$A${n}, 1)"));
        set_formula(&mut wb, &mut g, s, i, 3, &format!("=SUMIFS($B$1:$B${n}, $A$1:$A${n}, \">=\" & A{r1})"));
        set_formula(&mut wb, &mut g, s, i, 4, &format!("=COUNTIF($A$1:$A${n}, \"<=\" & A{r1})"));
    }
    set_formula(&mut wb, &mut g, s, 0, 5, &format!("=AVERAGEIFS($B$1:$B${n}, $A$1:$A${n}, \">50\")"));
    set_formula(&mut wb, &mut g, s, 1, 5, &format!("=MINIFS($B$1:$B${n}, $A$1:$A${n}, \">80\")"));
    set_formula(&mut wb, &mut g, s, 2, 5, &format!("=MAXIFS($B$1:$B${n}, $A$1:$A${n}, \"<=20\")"));
    set_formula(&mut wb, &mut g, s, 3, 5, &format!("=SUMIFS($B$1:$B${n}, $A$1:$A${n}, \">=30\", $A$1:$A${n}, \"<=40\")"));
    set_formula(&mut wb, &mut g, s, 4, 5, &format!("=PERCENTILE.INC($A$1:$A${n}, 0.5)"));
    set_formula(&mut wb, &mut g, s, 5, 5, &format!("=QUARTILE.INC($A$1:$A${n}, 3)"));
    set_formula(&mut wb, &mut g, s, 6, 5, &format!("=LARGE($B$1:$B${n}, 2)"));
    set_formula(&mut wb, &mut g, s, 7, 5, &format!("=SMALL($B$1:$B${n}, 3)"));

    g.recalculate_all(&mut wb);

    // Row 0 has A1=10 (50 ties at 10 -> ascending rank = 1)
    assert_eq!(num_at(&wb, s, 0, 2), 1.0);
    // Row 1 has A2=20 (50 values of 10 before it -> ascending rank = 51)
    assert_eq!(num_at(&wb, s, 1, 2), 51.0);
    // SUMIFS(B, A, ">=10") = sum(1..=500) = 125250
    assert_eq!(num_at(&wb, s, 0, 3), 125_250.0);
    // COUNTIF(A, "<=20") = 100
    assert_eq!(num_at(&wb, s, 1, 4), 100.0);
    // MINIFS(B, A, ">80"): keys 90 (i=8,18,...) & 100 (i=9,19,...) -> min B = 9
    assert_eq!(num_at(&wb, s, 1, 5), 9.0);
    // MAXIFS(B, A, "<=20"): keys 10 (i=490 -> B=491) & 20 (i=491 -> B=492) -> max B = 492
    assert_eq!(num_at(&wb, s, 2, 5), 492.0);
    // Two-sided SUMIFS(B, A, ">=30", A, "<=40"): keys 30 (i=2,12,..,492) & 40 (i=3,13,..,493)
    let expected_30_40: f64 = (0..n)
        .filter(|&i| matches!((i % 10) + 1, 3 | 4))
        .map(|i| (i + 1) as f64)
        .sum();
    assert_eq!(num_at(&wb, s, 3, 5), expected_30_40);
    assert_eq!(num_at(&wb, s, 4, 5), 55.0);
    assert_eq!(num_at(&wb, s, 5, 5), 80.0);
    assert_eq!(num_at(&wb, s, 6, 5), 499.0);
    assert_eq!(num_at(&wb, s, 7, 5), 3.0);
}

#[test]
fn t3_02_vlookup_match_empty_coercion_and_binary_search_with_headers_blanks_and_duplicates() {
    let (mut wb, mut g, s) = new_wb(20, 6);
    // Row 0 = text header "Key", rows 1..=6 = sorted numbers with duplicates & a blank gap, rows 7..15 = trailing blanks
    set_text(&mut wb, s, 0, 0, "Key");
    set_text(&mut wb, s, 0, 1, "Val");
    set_num(&mut wb, s, 1, 0, 0.0);
    set_text(&mut wb, s, 1, 1, "ZeroHit");
    set_num(&mut wb, s, 2, 0, 10.0);
    set_text(&mut wb, s, 2, 1, "TenFirst");
    // Row 3 is blank!
    set_num(&mut wb, s, 4, 0, 10.0);
    set_text(&mut wb, s, 4, 1, "TenLast");
    set_num(&mut wb, s, 5, 0, 20.0);
    set_text(&mut wb, s, 5, 1, "Twenty");

    // Empty cell C1 -> VLOOKUP/MATCH coerces Empty -> 0.0!
    set_formula(&mut wb, &mut g, s, 0, 3, "=VLOOKUP(C1, A1:B15, 2, FALSE)");
    set_formula(&mut wb, &mut g, s, 1, 3, "=MATCH(C1, A1:A15, 0)");
    // Approximate VLOOKUP/MATCH with header & blank gap & trailing blanks: returns rightmost <= 10 -> row 5 ("TenLast")
    set_formula(&mut wb, &mut g, s, 2, 3, "=VLOOKUP(15, A1:B15, 2, TRUE)");
    set_formula(&mut wb, &mut g, s, 3, 3, "=MATCH(10, A1:A15, 1)");
    // XMATCH binary search ascending (search_mode=2) returns FIRST duplicate (row 3 = index 3)
    set_formula(&mut wb, &mut g, s, 4, 3, "=XMATCH(10, A1:A15, 0, 2)");
    // XLOOKUP with empty needle still matches Empty cell (row 4 -> blank), NOT 0!
    set_formula(&mut wb, &mut g, s, 5, 3, "=XMATCH(C1, A1:A15, 0, 1)");

    g.recalculate_all(&mut wb);

    assert_eq!(text_at(&wb, s, 0, 3), "ZeroHit");
    assert_eq!(num_at(&wb, s, 1, 3), 2.0);
    assert_eq!(text_at(&wb, s, 2, 3), "TenLast");
    assert_eq!(num_at(&wb, s, 3, 3), 5.0);
    assert_eq!(num_at(&wb, s, 4, 3), 3.0);
    assert_eq!(num_at(&wb, s, 5, 3), 4.0);
}

#[test]
fn t3_03_cross_sheet_implicit_intersection() {
    let (mut wb, mut g, s1) = new_wb(10, 10);
    let s2 = wb.add_sheet("Sheet2").unwrap();
    wb.sheet_mut(s2).unwrap().ensure_grid_size(10, 10).unwrap();

    for r in 0..5u32 {
        set_num(&mut wb, s2, r, 3, (r + 1) as f64 * 100.0); // Sheet2!D1:D5 = 100..500
    }
    // On Sheet1!C3 (row index 2), =@Sheet2!D1:D5 must resolve to Sheet2!D3 = 300!
    set_formula(&mut wb, &mut g, s1, 2, 2, "=@Sheet2!D1:D5");
    // Out-of-range row Sheet1!C8 -> #VALUE!
    set_formula(&mut wb, &mut g, s1, 7, 2, "=@Sheet2!D1:D5");

    g.recalculate_all(&mut wb);
    assert_eq!(num_at(&wb, s1, 2, 2), 300.0);
    assert_eq!(val_at(&wb, s1, 7, 2), CellValue::Error(CellError::Value));
}

#[test]
fn t3_04_dbcs_byte_text_functions_gate_by_locale() {
    // 1. zh-CN (DBCS): 2 bytes per CJK character
    let (mut wb_zh, mut g_zh, s_zh) = new_wb(10, 4);
    g_zh.set_culture(rspreadsheet_locale::NumberCulture::ZH_CN);
    set_text(&mut wb_zh, s_zh, 0, 0, "a中文b");
    set_text(&mut wb_zh, s_zh, 1, 0, "销售订单明细");

    set_formula(&mut wb_zh, &mut g_zh, s_zh, 0, 1, "=LENB(A1)");        // 1 + 2 + 2 + 1 = 6
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 1, 1, "=LEFTB(A1, 3)");    // "a中" (1+2=3)
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 2, 1, "=RIGHTB(A1, 3)");   // "文b" (2+1=3)
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 3, 1, "=MIDB(A1, 2, 4)");  // "中文"
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 4, 1, "=FINDB(\"文\", A1)"); // 1(a)+2(中)+1 = 4
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 5, 1, "=SEARCHB(\"b\", A1)"); // 1+2+2+1 = 6
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 6, 1, "=REPLACEB(A1, 2, 4, \"XY\")"); // "aXYb"
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 7, 1, "=LENB(A2)");        // 6 * 2 = 12

    g_zh.recalculate_all(&mut wb_zh);
    assert_eq!(num_at(&wb_zh, s_zh, 0, 1), 6.0);
    assert_eq!(text_at(&wb_zh, s_zh, 1, 1), "a中");
    assert_eq!(text_at(&wb_zh, s_zh, 2, 1), "文b");
    assert_eq!(text_at(&wb_zh, s_zh, 3, 1), "中文");
    assert_eq!(num_at(&wb_zh, s_zh, 4, 1), 4.0);
    assert_eq!(num_at(&wb_zh, s_zh, 5, 1), 6.0);
    assert_eq!(text_at(&wb_zh, s_zh, 6, 1), "aXYb");
    assert_eq!(num_at(&wb_zh, s_zh, 7, 1), 12.0);

    // 2. en-US (SBCS): 1 byte per char, matching real Excel en-US
    let (mut wb_en, mut g_en, s_en) = new_wb(10, 4);
    set_text(&mut wb_en, s_en, 0, 0, "a中文b");
    set_text(&mut wb_en, s_en, 1, 0, "销售订单明细");

    set_formula(&mut wb_en, &mut g_en, s_en, 0, 1, "=LENB(A1)");        // 4
    set_formula(&mut wb_en, &mut g_en, s_en, 1, 1, "=LEFTB(A2, 3)");    // "销售订"
    set_formula(&mut wb_en, &mut g_en, s_en, 2, 1, "=RIGHTB(A2, 2)");   // "明细"
    set_formula(&mut wb_en, &mut g_en, s_en, 3, 1, "=MIDB(A1, 2, 2)");  // "中文"
    set_formula(&mut wb_en, &mut g_en, s_en, 4, 1, "=FINDB(\"文\", A1)"); // 3
    set_formula(&mut wb_en, &mut g_en, s_en, 5, 1, "=SEARCHB(\"b\", A1)"); // 4
    set_formula(&mut wb_en, &mut g_en, s_en, 6, 1, "=REPLACEB(A1, 2, 2, \"XY\")"); // "aXYb"
    set_formula(&mut wb_en, &mut g_en, s_en, 7, 1, "=LENB(A2)");        // 6

    g_en.recalculate_all(&mut wb_en);
    assert_eq!(num_at(&wb_en, s_en, 0, 1), 4.0);
    assert_eq!(text_at(&wb_en, s_en, 1, 1), "销售订");
    assert_eq!(text_at(&wb_en, s_en, 2, 1), "明细");
    assert_eq!(text_at(&wb_en, s_en, 3, 1), "中文");
    assert_eq!(num_at(&wb_en, s_en, 4, 1), 3.0);
    assert_eq!(num_at(&wb_en, s_en, 5, 1), 4.0);
    assert_eq!(text_at(&wb_en, s_en, 6, 1), "aXYb");
    assert_eq!(num_at(&wb_en, s_en, 7, 1), 6.0);
}

#[test]
fn t3_06_pow_odd_roots_zero_and_negative_exponent_overflow() {
    let (mut wb, mut g, s) = new_wb(10, 2);
    set_formula(&mut wb, &mut g, s, 0, 0, "=(-8)^(1/3)");
    set_formula(&mut wb, &mut g, s, 1, 0, "=(-8)^(2/3)");
    set_formula(&mut wb, &mut g, s, 2, 0, "=(-4)^(1/2)");
    set_formula(&mut wb, &mut g, s, 3, 0, "=0^0");
    set_formula(&mut wb, &mut g, s, 4, 0, "=0^(-1)");
    set_formula(&mut wb, &mut g, s, 5, 0, "=0.5^(-2000)");
    set_formula(&mut wb, &mut g, s, 6, 0, "=10^400");

    g.recalculate_all(&mut wb);
    assert!((num_at(&wb, s, 0, 0) - (-2.0)).abs() < 1e-12);
    // Excel only takes the real root of a negative number for the exponents 1/3, 1/5, ...:
    // `POWER(-2, 0.8)` is `#NUM!` in IronCalc's ATAN2_POWER.xlsx (Sheet1!C9).
    assert_eq!(val_at(&wb, s, 1, 0), CellValue::Error(CellError::Num));
    assert_eq!(val_at(&wb, s, 2, 0), CellValue::Error(CellError::Num));
    assert_eq!(val_at(&wb, s, 3, 0), CellValue::Error(CellError::Num));
    assert_eq!(val_at(&wb, s, 4, 0), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s, 5, 0), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s, 6, 0), CellValue::Error(CellError::Num));
}

#[test]
fn t3_07_financial_solvers_analytic_derivatives_and_error_guards() {
    let (mut wb, mut g, s) = new_wb(10, 4);
    set_num(&mut wb, s, 0, 0, -1000.0);
    set_num(&mut wb, s, 1, 0, 300.0);
    set_num(&mut wb, s, 2, 0, 420.0);
    set_num(&mut wb, s, 3, 0, 680.0);
    set_num(&mut wb, s, 0, 1, 45292.0); // 2024-01-01
    set_num(&mut wb, s, 1, 1, 45474.0);
    set_num(&mut wb, s, 2, 1, 45658.0);
    set_num(&mut wb, s, 3, 1, 45840.0);

    set_formula(&mut wb, &mut g, s, 0, 2, "=RATE(48, -200, 8000)");
    set_formula(&mut wb, &mut g, s, 1, 2, "=RATE(48, -200, 8000, 0, 0, -1.5)");
    set_formula(&mut wb, &mut g, s, 2, 2, "=IRR(A1:A4)");
    set_formula(&mut wb, &mut g, s, 3, 2, "=IRR(A1:A4, -1)");
    set_formula(&mut wb, &mut g, s, 4, 2, "=XIRR(A1:A4, B1:B4)");
    set_formula(&mut wb, &mut g, s, 5, 2, "=XIRR(A1:A4, B1:B4, -1.2)");
    set_formula(&mut wb, &mut g, s, 6, 2, "=XNPV(0, A1:A4, B1:B4)");
    set_formula(&mut wb, &mut g, s, 7, 2, "=XNPV(-0.1, A1:A4, B1:B4)");
    set_formula(&mut wb, &mut g, s, 8, 2, "=XNPV(0.1, A1:A4, B1:B4)");

    g.recalculate_all(&mut wb);
    assert!((num_at(&wb, s, 0, 2) - 0.0077014724882).abs() < 1e-8);
    assert_eq!(val_at(&wb, s, 1, 2), CellValue::Error(CellError::Value));
    assert!((num_at(&wb, s, 2, 2) - 0.163405626).abs() < 1e-6);
    assert_eq!(val_at(&wb, s, 3, 2), CellValue::Error(CellError::Value));
    assert!(num_at(&wb, s, 4, 2) > 0.2);
    assert_eq!(val_at(&wb, s, 5, 2), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s, 6, 2), CellValue::Error(CellError::Num));
    assert_eq!(val_at(&wb, s, 7, 2), CellValue::Error(CellError::Num));
    assert!(num_at(&wb, s, 8, 2) > 0.0);
}

#[test]
fn t3_08_date_time_days360_us_feb1900_and_timevalue() {
    let (mut wb, mut g, s) = new_wb(10, 2);
    // DAYS360 US: Feb 28 2023 -> Feb 28 2024: start bumped to 30, end stays 28 -> 358!
    set_formula(&mut wb, &mut g, s, 0, 0, "=DAYS360(DATE(2023,2,28), DATE(2024,2,28), FALSE)");
    // EOMONTH / EDATE Feb 1900 = serial 59 (1900-02-28, matching real Excel 2013),
    // while DATE(1900,2,29) = 60 and DAY(60) = 29 remain intact!
    set_formula(&mut wb, &mut g, s, 1, 0, "=EOMONTH(DATE(1900,1,15), 1)");
    set_formula(&mut wb, &mut g, s, 2, 0, "=EDATE(DATE(1900,1,31), 1)");
    set_formula(&mut wb, &mut g, s, 6, 0, "=DATE(1900,2,29)");
    set_formula(&mut wb, &mut g, s, 7, 0, "=DAY(60)");
    // Standalone time strings including overflow & AM/PM
    set_formula(&mut wb, &mut g, s, 3, 0, "=TIMEVALUE(\"24:00:00\")");
    set_formula(&mut wb, &mut g, s, 4, 0, "=TIMEVALUE(\"23:60:00\")");
    set_formula(&mut wb, &mut g, s, 5, 0, "=TIMEVALUE(\"3:30 PM\")");

    g.recalculate_all(&mut wb);
    assert_eq!(num_at(&wb, s, 0, 0), 358.0);
    assert_eq!(num_at(&wb, s, 1, 0), 59.0);
    assert_eq!(num_at(&wb, s, 2, 0), 59.0);
    assert_eq!(num_at(&wb, s, 6, 0), 60.0);
    assert_eq!(num_at(&wb, s, 7, 0), 29.0);
    assert!((num_at(&wb, s, 3, 0) - 0.0).abs() < 1e-12);
    assert!((num_at(&wb, s, 4, 0) - 0.0).abs() < 1e-12);
    assert!((num_at(&wb, s, 5, 0) - 15.5 / 24.0).abs() < 1e-12);
}

#[test]
fn t3_09_dynamic_array_lifting_text_date_and_rank_percentile() {
    let (mut wb, mut g, s) = new_wb(10, 10);
    set_text(&mut wb, s, 0, 0, "a-1");
    set_text(&mut wb, s, 1, 0, "b-2");
    set_num(&mut wb, s, 0, 1, 10.0);
    set_num(&mut wb, s, 1, 1, 20.0);
    set_num(&mut wb, s, 2, 1, 30.0);

    // TEXTBEFORE lifted over A1:A2 -> spills into C1:C2
    set_formula(&mut wb, &mut g, s, 0, 2, "=TEXTBEFORE(A1:A2, \"-\")");
    // DATE lifted over {2025;2026} -> spills into D1:D2
    set_formula(&mut wb, &mut g, s, 0, 3, "=DATE({2025;2026}, 1, 1)");
    // EDATE lifted over D1:D2 -> spills into E1:E2
    set_formula(&mut wb, &mut g, s, 0, 4, "=EDATE(D1:D2, 1)");
    // RANK lifted over B1:B3 -> spills into F1:F3
    set_formula(&mut wb, &mut g, s, 0, 5, "=RANK(B1:B3, B1:B3)");
    // PERCENTILE lifted over {0;0.5;1} -> spills into G1:G3
    set_formula(&mut wb, &mut g, s, 0, 6, "=PERCENTILE.INC(B1:B3, {0;0.5;1})");

    g.recalculate_all(&mut wb);
    assert_eq!(text_at(&wb, s, 0, 2), "a");
    assert_eq!(text_at(&wb, s, 1, 2), "b");
    assert_eq!(num_at(&wb, s, 1, 3) - num_at(&wb, s, 0, 3), 365.0);
    assert_eq!(num_at(&wb, s, 0, 4) - num_at(&wb, s, 0, 3), 31.0);
    assert_eq!(num_at(&wb, s, 0, 5), 3.0);
    assert_eq!(num_at(&wb, s, 1, 5), 2.0);
    assert_eq!(num_at(&wb, s, 2, 5), 1.0);
    assert_eq!(num_at(&wb, s, 0, 6), 10.0);
    assert_eq!(num_at(&wb, s, 1, 6), 20.0);
    assert_eq!(num_at(&wb, s, 2, 6), 30.0);
}

#[test]
fn t3_10_currency_thousands_time_coercion_and_exact_numeric_15_sig() {
    let (mut wb, mut g, s) = new_wb(10, 2);
    set_formula(&mut wb, &mut g, s, 0, 0, "=\"$1,234.50\" + 0.50");
    set_formula(&mut wb, &mut g, s, 1, 0, "=\"($1,000.00)\" + 250");
    set_formula(&mut wb, &mut g, s, 2, 0, "=\"12:30\" * 24");
    set_formula(&mut wb, &mut g, s, 3, 0, "=EXACT(0.1 + 0.2, 0.3)");

    g.recalculate_all(&mut wb);
    assert!((num_at(&wb, s, 0, 0) - 1235.0).abs() < 1e-9);
    assert!((num_at(&wb, s, 1, 0) - (-750.0)).abs() < 1e-9);
    assert!((num_at(&wb, s, 2, 0) - 12.5).abs() < 1e-9);
    assert_eq!(val_at(&wb, s, 3, 0), CellValue::Bool(true));
}

#[test]
fn t3_11_cached_criteria_index_normalizes_neg_zero() {
    let (mut wb, mut g, s) = new_wb(10, 3);
    set_num(&mut wb, s, 0, 0, -0.0);
    set_num(&mut wb, s, 1, 0, 0.0);
    set_formula(&mut wb, &mut g, s, 2, 0, "=-1*0"); // produces -0.0 before normalization
    set_formula(&mut wb, &mut g, s, 0, 1, "=COUNTIF(A1:A3, 0)");
    set_formula(&mut wb, &mut g, s, 1, 1, "=COUNTIF(A1:A3, -0)");

    g.recalculate_all(&mut wb);
    assert_eq!(num_at(&wb, s, 0, 1), 3.0);
    assert_eq!(num_at(&wb, s, 1, 1), 3.0);
}

#[test]
fn t3_12_cross_sheet_union_error_and_full_column_spill_empty_tail_wakeup() {
    let (mut wb, mut g, s1) = new_wb(5, 4);
    let s2 = wb.add_sheet("Sheet2").unwrap();
    wb.sheet_mut(s2).unwrap().ensure_grid_size(5, 4).unwrap();

    // Cross-sheet reference union -> #VALUE!
    set_formula(&mut wb, &mut g, s1, 0, 3, "=AREAS((A1:A2, Sheet2!A1:A2))");

    // Full-column SUM(A:A) watching dynamic array in A1 that grows into previously empty tail rows!
    set_num(&mut wb, s1, 0, 2, 3.0); // C1 = 3
    set_formula(&mut wb, &mut g, s1, 0, 0, "=SEQUENCE(C1)");
    set_formula(&mut wb, &mut g, s1, 0, 1, "=SUM(A:A)");
    g.recalculate_all(&mut wb);
    assert_eq!(val_at(&wb, s1, 0, 3), CellValue::Error(CellError::Value));
    assert_eq!(num_at(&wb, s1, 0, 1), 6.0); // 1+2+3

    // Expand C1 from 3 -> 10 (spilling beyond initial 5 rows into empty tail A6:A10!)
    let (r0, c2) = wb.sheet(s1).unwrap().cell_ids_at(0, 2).unwrap();
    wb.sheet_mut(s1).unwrap().set_value(r0, c2, CellValue::Number(10.0));
    g.recalculate_dirty(&mut wb, &[(s1, r0, c2)]);
    assert_eq!(num_at(&wb, s1, 0, 1), 55.0); // 1+..+10 = 55!
}

#[test]
fn t4_d1_legacy_implicit_intersection_and_sumproduct_and_no_bogus_array_export() {
    let (mut wb, mut g, s_ent) = new_wb(25, 10);
    wb.rename_sheet(s_ent, "Calc_Enterprise").unwrap();
    let s_ic = wb.add_sheet("Calc_IronCalc12").unwrap();
    wb.sheet_mut(s_ic).unwrap().ensure_grid_size(25, 10).unwrap();

    // Populate Calc_Enterprise!B1:C13 matching excel_duel_suite.xlsx structure
    set_text(&mut wb, s_ent, 0, 1, "Kho");
    set_text(&mut wb, s_ent, 0, 2, "SoLuong");
    let rows_data = [
        ("KHO-HN", 100.0),
        ("KHO-HCM", 150.0),
        ("KHO-HN", 200.0), // row 4 (index 3) -> I4
        ("KHO-DN", 60.0),  // row 5 (index 4) -> I5 (*10 = 600)
        ("KHO-HCM", 80.0), // row 6 (index 5) -> I6 ("KHO-HCM")
    ];
    for (idx, (kho, qty)) in rows_data.iter().enumerate() {
        set_text(&mut wb, s_ent, (idx + 1) as u32, 1, kho);
        set_num(&mut wb, s_ent, (idx + 1) as u32, 2, *qty);
    }

    let bind_legacy = |wb: &mut Workbook, g: &mut CalcGraph, s: SheetId, r: u32, c: u32, f: &str| {
        let (rid, cid) = wb.sheet(s).unwrap().cell_ids_at(r, c).unwrap();
        let fid = g.set_cell_formula(wb, (s, rid, cid), f).unwrap();
        g.set_legacy_implicit_intersection(fid, true);
        fid
    };

    let f_i4 = bind_legacy(&mut wb, &mut g, s_ic, 3, 8, "=Calc_Enterprise!C:C");
    let f_i5 = bind_legacy(&mut wb, &mut g, s_ic, 4, 8, "=Calc_Enterprise!C2:C6*10");
    let f_i6 = bind_legacy(&mut wb, &mut g, s_ic, 5, 8, "=Calc_Enterprise!B:B");
    let f_i22 = bind_legacy(&mut wb, &mut g, s_ic, 21, 8, "=Calc_Enterprise!C2:C6");
    // SUMPRODUCT inside legacy workbook MUST still evaluate array expressions in args!
    let f_sp = bind_legacy(
        &mut wb,
        &mut g,
        s_ic,
        7,
        8,
        "=SUMPRODUCT((Calc_Enterprise!B2:B6=\"KHO-HN\")*(Calc_Enterprise!C2:C6))",
    );

    g.recalculate_all(&mut wb);
    assert_eq!(num_at(&wb, s_ic, 3, 8), 200.0);
    assert_eq!(num_at(&wb, s_ic, 4, 8), 600.0);
    assert_eq!(text_at(&wb, s_ic, 5, 8), "KHO-HCM");
    assert_eq!(val_at(&wb, s_ic, 21, 8), CellValue::Error(CellError::Value));
    assert_eq!(num_at(&wb, s_ic, 7, 8), 300.0); // 100 + 200

    // BUG-RT1: none of these legacy scalar formulas may export `is_dynamic_array = true` or `spill_ref`!
    for fid in [f_i4, f_i5, f_i6, f_i22, f_sp] {
        let exp = g.formula_export(&wb, fid).unwrap();
        assert!(!exp.is_dynamic_array, "legacy formula must not export as dynamic array: {exp:?}");
        assert_eq!(exp.spill_ref, None, "legacy formula must not export spill_ref: {exp:?}");
    }
}

#[test]
fn t4_d4_match_descending_duplicate_returns_first_index() {
    let (mut wb, mut g, s) = new_wb(12, 4);
    // H1:H9 descending with duplicate 50 at positions 4 & 5
    for (r, &v) in [100.0, 90.0, 70.0, 50.0, 50.0, 30.0, 20.0, 10.0, 5.0]
        .iter()
        .enumerate()
    {
        set_num(&mut wb, s, r as u32, 0, v);
    }
    set_formula(&mut wb, &mut g, s, 0, 1, "=MATCH(50, A1:A9, -1)");
    set_formula(&mut wb, &mut g, s, 1, 1, "=MATCH(55, A1:A9, -1)");
    set_formula(&mut wb, &mut g, s, 2, 1, "=MATCH(100, A1:A9, -1)");
    set_formula(&mut wb, &mut g, s, 3, 1, "=MATCH(105, A1:A9, -1)");

    g.recalculate_all(&mut wb);
    assert_eq!(num_at(&wb, s, 0, 1), 4.0); // first 50, NOT 5
    assert_eq!(num_at(&wb, s, 1, 1), 3.0); // smallest value >= 55 is 70 at pos 3
    assert_eq!(num_at(&wb, s, 2, 1), 1.0);
    assert_eq!(val_at(&wb, s, 3, 1), CellValue::Error(CellError::NA));
}

#[test]
fn pr_high2_cached_sorted_agg_pair_no_cancellation_or_inf_minus_inf() {
    // 1. 1e16 cancellation and bounded two-sided window across > 64 rows (exercising block_sums)
    let (mut wb, mut g, s) = new_wb(160, 6);
    set_num(&mut wb, s, 0, 0, 1.0);
    set_num(&mut wb, s, 0, 1, 1e16);
    set_num(&mut wb, s, 1, 0, 2.0);
    set_num(&mut wb, s, 1, 1, 1.0);
    set_num(&mut wb, s, 2, 0, 3.0);
    set_num(&mut wb, s, 2, 1, 1.0);

    set_formula(&mut wb, &mut g, s, 0, 2, "=SUMIF(A1:A3, \">1\", B1:B3)");
    set_formula(&mut wb, &mut g, s, 1, 2, "=AVERAGEIF(A1:A3, \">1\", B1:B3)");

    // 2. 1e308 + 1e308 = Inf in excluded rows must NOT turn SUMIF(">2") into Inf - Inf = NaN (#NUM!)
    set_num(&mut wb, s, 10, 0, 1.0);
    set_num(&mut wb, s, 10, 1, 1e308);
    set_num(&mut wb, s, 11, 0, 2.0);
    set_num(&mut wb, s, 11, 1, 1e308);
    set_num(&mut wb, s, 12, 0, 3.0);
    set_num(&mut wb, s, 12, 1, 5.0);
    set_num(&mut wb, s, 13, 0, 4.0);
    set_num(&mut wb, s, 13, 1, 1e308);

    set_formula(&mut wb, &mut g, s, 10, 2, "=SUMIF(A11:A13, \">2\", B11:B13)");
    set_formula(
        &mut wb,
        &mut g,
        s,
        11,
        2,
        "=SUMIFS(B11:B14, A11:A14, \">2\", A11:A14, \"<4\")",
    );

    // 3. Large 140-row bounded two-sided query exercising head tail + middle 64-element blocks + tail
    set_num(&mut wb, s, 20, 3, 0.0);
    set_num(&mut wb, s, 20, 4, 1e16);
    for i in 1..=130u32 {
        set_num(&mut wb, s, 20 + i, 3, f64::from(i));
        set_num(&mut wb, s, 20 + i, 4, 1.0);
    }
    set_num(&mut wb, s, 151, 3, 200.0);
    set_num(&mut wb, s, 151, 4, 1e16);

    set_formula(
        &mut wb,
        &mut g,
        s,
        0,
        5,
        "=SUMIFS(E21:E152, D21:D152, \">=5\", D21:D152, \"<=125\")",
    );

    g.recalculate_all(&mut wb);
    assert_eq!(num_at(&wb, s, 0, 2), 2.0);
    assert_eq!(num_at(&wb, s, 1, 2), 1.0);
    assert_eq!(num_at(&wb, s, 10, 2), 5.0);
    assert_eq!(num_at(&wb, s, 11, 2), 5.0);
    assert_eq!(num_at(&wb, s, 0, 5), 121.0);
}

#[test]
fn pr_high3_leftb_rightb_dbcs_mid_char_pads_space_in_zh_cn_only() {
    // zh-CN (DBCS): cutting inside a 2-byte CJK char pads with a half-width space " "
    let (mut wb_zh, mut g_zh, s_zh) = new_wb(10, 4);
    g_zh.set_culture(rspreadsheet_locale::NumberCulture::ZH_CN);
    set_text(&mut wb_zh, s_zh, 0, 0, "销售");
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 0, 1, "=LEFTB(A1, 1)");
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 1, 1, "=LEFTB(A1, 2)");
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 2, 1, "=LEFTB(A1, 3)");
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 3, 1, "=RIGHTB(A1, 1)");
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 4, 1, "=RIGHTB(A1, 2)");
    set_formula(&mut wb_zh, &mut g_zh, s_zh, 5, 1, "=RIGHTB(A1, 3)");

    g_zh.recalculate_all(&mut wb_zh);
    assert_eq!(text_at(&wb_zh, s_zh, 0, 1), " ");
    assert_eq!(text_at(&wb_zh, s_zh, 1, 1), "销");
    assert_eq!(text_at(&wb_zh, s_zh, 2, 1), "销 ");
    assert_eq!(text_at(&wb_zh, s_zh, 3, 1), " ");
    assert_eq!(text_at(&wb_zh, s_zh, 4, 1), "售");
    assert_eq!(text_at(&wb_zh, s_zh, 5, 1), " 售");

    // en-US (SBCS): 1 byte/char, no space padding
    let (mut wb_en, mut g_en, s_en) = new_wb(6, 4);
    set_text(&mut wb_en, s_en, 0, 0, "销售");
    set_formula(&mut wb_en, &mut g_en, s_en, 0, 1, "=LEFTB(A1, 1)");
    set_formula(&mut wb_en, &mut g_en, s_en, 1, 1, "=RIGHTB(A1, 1)");

    g_en.recalculate_all(&mut wb_en);
    assert_eq!(text_at(&wb_en, s_en, 0, 1), "销");
    assert_eq!(text_at(&wb_en, s_en, 1, 1), "售");
}
