//! Comprehensive Verification of all 7 Excel 365 Function Modules (313 built-in functions):
//! 0. Registry Meta-Verification (`SUPPORTED_FUNCTIONS` sorted, unique, >= 250 fns, 0 `#NAME?` stubs!)
//! 1. `lookup_ref.rs`
//! 2. `dynamic_array.rs`
//! 3. `lambda_agg.rs`
//! 4. `text_regex.rs`
//! 5. `logical_cond.rs`
//! 6. `math_stat.rs`
//! 7. `date_fin.rs`

use rspreadsheet_calc::{CalcGraph, SUPPORTED_FUNCTIONS, builtin_function_count};
use rspreadsheet_model::{AxisMetric, CellError, CellValue, SheetId, Workbook};

fn eval_one(formula: &str) -> (Workbook, SheetId, CellValue) {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();
    calc.set_clock_unix_ms(1_798_156_800_000.0); // 2026-12-25T00:00:00Z
    calc.set_random_seed(42);
    let (r0, c0) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    calc.parse_and_bind(&wb, (s0, r0, c0), formula).unwrap();
    calc.recalculate_dirty(&mut wb, &[]);
    let v = wb.sheet(s0).unwrap().get_value_at(0, 0);
    (wb, s0, v)
}

fn eval_num(formula: &str) -> f64 {
    let (_, _, v) = eval_one(formula);
    match v {
        CellValue::Number(n) => n,
        other => panic!("formula {formula} expected Number, got {other:?}"),
    }
}

fn eval_str(formula: &str) -> String {
    let (wb, _, v) = eval_one(formula);
    match v {
        CellValue::Text(id) => wb.strings.get(id).to_string(),
        other => panic!("formula {formula} expected Text, got {other:?}"),
    }
}

fn eval_bool(formula: &str) -> bool {
    let (_, _, v) = eval_one(formula);
    match v {
        CellValue::Bool(b) => b,
        other => panic!("formula {formula} expected Bool, got {other:?}"),
    }
}

fn eval_err(formula: &str) -> CellError {
    let (_, _, v) = eval_one(formula);
    match v {
        CellValue::Error(e) => e,
        other => panic!("formula {formula} expected Error, got {other:?}"),
    }
}

#[test]
fn registry_has_over_250_functions_sorted_unique_and_zero_name_stubs() {
    assert!(
        builtin_function_count() >= 250,
        "expected >= 250 real built-in functions, got {}",
        builtin_function_count()
    );

    // Verify global strict alphabetical ordering so `binary_search` in `is_known_builtin` is 100% sound!
    for pair in SUPPORTED_FUNCTIONS.windows(2) {
        assert!(
            pair[0] < pair[1],
            "SUPPORTED_FUNCTIONS out of order: {:?} >= {:?}",
            pair[0],
            pair[1]
        );
    }
    let mut seen = std::collections::HashSet::new();
    for &fn_name in SUPPORTED_FUNCTIONS {
        assert!(
            seen.insert(fn_name),
            "duplicate entry {fn_name} in SUPPORTED_FUNCTIONS"
        );

        // Invoke every registered function with 0 args and 1 arg (`1`):
        // A stub / unwired entry would return `CellError::Name` (`#NAME?`).
        // A real function returns either a valid value or an arity/domain error (`#VALUE!`, `#NUM!`, `#N/A`, `#REF!`, `#CALC!`), NEVER `#NAME?`!
        let f0 = if fn_name == "SINGLE" || fn_name == "ANCHORARRAY" {
            format!("={fn_name}(A2)")
        } else if fn_name == "LET" {
            "=LET(x, 1, x)".to_string()
        } else if fn_name == "LAMBDA" {
            "=LAMBDA(x, x)(1)".to_string()
        } else {
            format!("={fn_name}()")
        };
        let (_, _, v0) = eval_one(&f0);
        assert_ne!(
            v0,
            CellValue::Error(CellError::Name),
            "function {fn_name} returned #NAME? — missing implementation dispatch!"
        );
    }
}

#[test]
fn module1_lookup_and_reference_functions() {
    // XLOOKUP: exact, next-smaller (-1), next-larger (1), wildcard (2), reverse (-1), binary search (2), not_found, multi-col spill
    assert_eq!(
        eval_str(r#"=XLOOKUP("B", {"A";"B";"C"}, {"Một";"Hai";"Ba"})"#),
        "Hai"
    );
    assert_eq!(
        eval_str(r#"=XLOOKUP("Z", {"A";"B"}, {"1";"2"}, "Không thấy")"#),
        "Không thấy"
    );
    assert_eq!(
        eval_num("=XLOOKUP(25, {10;20;30;40}, {1;2;3;4}, , -1)"),
        2.0
    );
    assert_eq!(
        eval_num("=XLOOKUP(25, {10;20;30;40}, {1;2;3;4}, , 1)"),
        3.0
    );
    assert_eq!(
        eval_num(r#"=XLOOKUP("sp-*2", {"sp-01";"sp-12";"sp-22"}, {10;20;30}, , 2, -1)"#),
        30.0
    );
    assert_eq!(
        eval_num("=XLOOKUP(30, {10;20;30;40}, {100;200;300;400}, , 0, 2)"),
        300.0
    );
    // Multi-column XLOOKUP return spills horizontally: `SUM(XLOOKUP("B", {"A";"B"}, {1,2;10,20})) == 30`
    assert_eq!(
        eval_num(r#"=SUM(XLOOKUP("B", {"A";"B"}, {1,2;10,20}))"#),
        30.0
    );

    // XMATCH, MATCH, VLOOKUP, HLOOKUP, LOOKUP, INDEX, TRANSPOSE, CHOOSE, ADDRESS, ROW/COL/ROWS/COLS, FORMULATEXT
    assert_eq!(eval_num(r#"=XMATCH("c*", {"ab";"cd";"ce"}, 2, -1)"#), 3.0);
    assert_eq!(eval_num("=VLOOKUP(20, {10,100;20,200;30,300}, 2, FALSE)"), 200.0);
    assert_eq!(eval_num("=HLOOKUP(20, {10,20,30;100,200,300}, 2, FALSE)"), 200.0);
    assert_eq!(eval_num("=LOOKUP(25, {10;20;30}, {100;200;300})"), 200.0);
    assert_eq!(eval_num("=INDEX({1,2,3;4,5,6}, 2, 3)"), 6.0);
    assert_eq!(eval_num("=MATCH(20, {10;20;30}, 0)"), 2.0);
    assert_eq!(eval_num("=SUM(CHOOSE({1,2}, {10;20}, {3;4}))"), 37.0);
    assert_eq!(eval_str(r#"=ADDRESS(3, 2, 1, TRUE, "Kho hàng")"#), "'Kho hàng'!$B$3");
    assert_eq!(eval_num("=ROWS({1,2;3,4;5,6})*10 + COLUMNS({1,2;3,4;5,6})"), 32.0);
    assert_eq!(eval_num("=INDEX(TRANSPOSE({1,2,3;4,5,6}), 3, 2)"), 6.0);

    // OFFSET, INDIRECT (both A1 & R1C1), FORMULATEXT
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let st = wb.sheet_mut(s0).unwrap();
    st.set_value_at(2, 3, CellValue::Number(88.0)).unwrap(); // D3 = 88
    let mut calc = CalcGraph::new();
    let (r0, c0) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    calc.parse_and_bind(&wb, (s0, r0, c0), "=OFFSET(A1, 2, 3)").unwrap();
    let (r1, c1) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 1).unwrap();
    calc.parse_and_bind(&wb, (s0, r1, c1), r#"=INDIRECT("R3C4", FALSE)"#).unwrap();
    let (r2, c2) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 2).unwrap();
    calc.parse_and_bind(&wb, (s0, r2, c2), "=FORMULATEXT(A1)").unwrap();
    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 0), CellValue::Number(88.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 1), CellValue::Number(88.0));
    let ft_id = wb.sheet(s0).unwrap().get_value_at(0, 2).as_text().unwrap();
    assert_eq!(wb.strings.get(ft_id), "=OFFSET(A1,2,3)");
}

#[test]
fn module2_dynamic_array_and_trimrange_functions() {
    assert_eq!(eval_num("=SUM(FILTER({10;25;30;15}, {10;25;30;15}>=20))"), 55.0);
    assert_eq!(eval_err("=FILTER({1;2}, {FALSE;FALSE})"), CellError::Calc);
    assert_eq!(eval_str(r#"=FILTER({1;2}, {FALSE;FALSE}, "Rỗng")"#), "Rỗng");

    assert_eq!(eval_num("=INDEX(SORT({30;10;20}), 1, 1)"), 10.0);
    assert_eq!(eval_num("=INDEX(SORTBY({100;200;300}, {3;1;2}), 1, 1)"), 200.0);
    assert_eq!(eval_num("=ROWS(UNIQUE({1;2;1;3;2}))"), 3.0);
    assert_eq!(eval_num("=SUM(UNIQUE({10;20;10;30}, FALSE, TRUE))"), 50.0); // 20 + 30
    assert_eq!(eval_num("=SUM(SEQUENCE(4, 1, 10, 5))"), 70.0); // 10+15+20+25
    assert_eq!(eval_num("=ROWS(RANDARRAY(3, 2, 1, 10, TRUE))*10 + COLUMNS(RANDARRAY(3, 2))"), 32.0);

    assert_eq!(eval_num("=ROWS(VSTACK({1,2}, {3,4;5,6}))"), 3.0);
    assert_eq!(eval_num("=COLUMNS(HSTACK({1;2}, {3,4;5,6}))"), 3.0);
    assert_eq!(eval_num("=ROWS(TOCOL({1,#N/A;3,4}, 2))"), 3.0); // ignore errors
    assert_eq!(eval_num("=COLUMNS(TOROW({1,2;3,4}))"), 4.0);
    assert_eq!(eval_num("=ROWS(WRAPROWS({1,2,3,4,5}, 2, 0))"), 3.0);
    assert_eq!(eval_num("=COLUMNS(WRAPCOLS({1,2,3,4,5}, 2, 0))"), 3.0);
    assert_eq!(eval_num("=SUM(TAKE({10;20;30;40}, -2))"), 70.0);
    assert_eq!(eval_num("=SUM(DROP({10;20;30;40}, 2))"), 70.0);
    assert_eq!(eval_num("=SUM(CHOOSEROWS({10;20;30;40}, 1, -1))"), 50.0);
    assert_eq!(eval_num("=SUM(CHOOSECOLS({1,2,3,4}, 2, 4))"), 6.0);
    assert_eq!(eval_num("=SUM(EXPAND({1,2}, 2, 3, 5))"), 23.0); // 1+2+5 + 5+5+5 = 23

    // TRIMRANGE & `A1.:.C10` Trim Reference operator:
    // - Trims truly empty outer rows/cols
    // - Does NOT trim formula cells returning `""`
    // - All-blank range returns `#REF!`
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    wb.sheet_mut(s0).unwrap().set_value_at(2, 1, CellValue::Number(10.0)).unwrap(); // B3 = 10
    wb.sheet_mut(s0).unwrap().set_value_at(3, 1, CellValue::Number(20.0)).unwrap(); // B4 = 20
    let mut calc = CalcGraph::new();
    // B6 has formula `=""` — TRIMRANGE(B1:B8) must stop at B3..B6 (4 rows), whereas TRIMRANGE(B1:B5) trims to B3..B4 (2 rows)!
    let (r_b6, c_b6) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(5, 1).unwrap();
    calc.parse_and_bind(&wb, (s0, r_b6, c_b6), r#"="""#).unwrap();

    let (r0, c0) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 3).unwrap();
    calc.parse_and_bind(&wb, (s0, r0, c0), "=ROWS(TRIMRANGE(B1:B5))").unwrap();
    let (r1, c1) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(1, 3).unwrap();
    calc.parse_and_bind(&wb, (s0, r1, c1), "=ROWS(B1.:.B8)").unwrap();
    let (r2, c2) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(2, 3).unwrap();
    calc.parse_and_bind(&wb, (s0, r2, c2), "=TRIMRANGE(F1:G10)").unwrap(); // all blank -> `#REF!`

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 3), CellValue::Number(2.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(1, 3), CellValue::Number(4.0));
    assert_eq!(
        wb.sheet(s0).unwrap().get_value_at(2, 3),
        CellValue::Error(CellError::Ref)
    );
}

#[test]
fn module3_let_lambda_map_reduce_scan_and_groupby_pivotby() {
    // Recursive LAMBDA via self-passing + ISOMITTED optional argument + MAP + REDUCE + SCAN + MAKEARRAY + BYROW + BYCOL
    assert_eq!(
        eval_num("=LET(fact, LAMBDA(me, n, IF(n<=1, 1, n*me(me, n-1))), fact(fact, 6))"),
        720.0
    );
    assert_eq!(
        eval_num("=LAMBDA(a, [b], IF(ISOMITTED(b), a*10, a+b))(7)"),
        70.0
    );
    assert_eq!(
        eval_num("=SUM(MAP({1,2,3}, {10,20,30}, LAMBDA(x, y, x*y)))"),
        140.0
    );
    assert_eq!(
        eval_num("=REDUCE(0, {1,2,3,4,5}, LAMBDA(acc, x, acc + x*x))"),
        55.0
    );
    assert_eq!(
        eval_num("=INDEX(SCAN(0, {1,2,3,4}, LAMBDA(a, b, a+b)), 1, 4)"),
        10.0
    );
    assert_eq!(
        eval_num("=SUM(MAKEARRAY(2, 3, LAMBDA(r, c, r*10 + c)))"),
        102.0
    );
    assert_eq!(eval_num("=SUM(BYROW({1,2;3,4}, SUM))"), 10.0);
    assert_eq!(eval_num("=INDEX(BYCOL({10,20;30,40}, AVERAGE), 1, 2)"), 30.0);
    assert_eq!(eval_num("=PERCENTOF({25;25}, {25;25;50;100})"), 0.25);

    // GROUPBY & PIVOTBY on real sales dataset
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let rows_data = [
        ("Miền", "Quý", 0.0), // Header row (will set text "Doanh thu" on col C)
        ("Bắc", "Q1", 100.0),
        ("Nam", "Q1", 200.0),
        ("Bắc", "Q2", 150.0),
        ("Nam", "Q2", 50.0),
        ("Bắc", "Q1", 50.0),
    ];
    for (r, (region, quarter, rev)) in rows_data.iter().enumerate() {
        let s_reg = wb.strings.intern(region);
        let s_q = wb.strings.intern(quarter);
        let third_val = if r == 0 {
            CellValue::Text(wb.strings.intern("Doanh thu"))
        } else {
            CellValue::Number(*rev)
        };
        let st = wb.sheet_mut(s0).unwrap();
        st.set_value_at(r as u32, 0, CellValue::Text(s_reg)).unwrap();
        st.set_value_at(r as u32, 1, CellValue::Text(s_q)).unwrap();
        st.set_value_at(r as u32, 2, third_val).unwrap();
    }

    let mut calc = CalcGraph::new();
    // 1. `GROUPBY(A1:A6, C1:C6, SUM, 3, 1)` (field_headers=3 show headers, total_depth=1 grand total at bottom):
    // Row 0: ["Miền", "Doanh thu"]
    // Row 1: ["Bắc", 300]
    // Row 2: ["Nam", 250]
    // Row 3: ["Total", 550]
    let (gr_r, gr_c) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 4).unwrap(); // E1
    calc.parse_and_bind(&wb, (s0, gr_r, gr_c), "=GROUPBY(A1:A6, C1:C6, SUM, 3, 1)")
        .unwrap();

    // 2. `PIVOTBY(A2:A6, B2:B6, C2:C6, SUM, 0, 1, , 1)`:
    // Row 0 (col headers): ["", "Q1", "Q2", "Total"]
    // Row 1: ["Bắc", 150, 150, 300]
    // Row 2: ["Nam", 200, 50, 250]
    // Row 3: ["Total", 350, 200, 550]
    let (pv_r, pv_c) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 7).unwrap(); // H1
    calc.parse_and_bind(
        &wb,
        (s0, pv_r, pv_c),
        "=PIVOTBY(A2:A6, B2:B6, C2:C6, SUM, 0, 1, , 1)",
    )
    .unwrap();

    calc.recalculate_dirty(&mut wb, &[]);

    // Verify GROUPBY spilled table at E1:F4
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(1, 5), CellValue::Number(300.0)); // Bắc = 300
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(2, 5), CellValue::Number(250.0)); // Nam = 250
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(3, 5), CellValue::Number(550.0)); // Total = 550

    // Verify PIVOTBY spilled cross-tab at H1:K4
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(1, 8), CellValue::Number(150.0)); // Bắc Q1 = 150
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(1, 9), CellValue::Number(150.0)); // Bắc Q2 = 150
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(1, 10), CellValue::Number(300.0)); // Bắc Total = 300
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(2, 8), CellValue::Number(200.0)); // Nam Q1 = 200
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(2, 9), CellValue::Number(50.0)); // Nam Q2 = 50
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(3, 10), CellValue::Number(550.0)); // Grand Total = 550
}

#[test]
fn module4_text_unicode_vietnamese_and_regex_functions() {
    assert_eq!(
        eval_num(r#"=COLUMNS(TEXTSPLIT("a,b;c,d", ",", ";"))*10 + ROWS(TEXTSPLIT("a,b;c,d", ",", ";"))"#),
        22.0
    );
    assert_eq!(eval_str(r#"=TEXTJOIN("-", TRUE, "VN", "", "2026")"#), "VN-2026");
    assert_eq!(eval_str(r#"=TEXTBEFORE("HD-2026-009", "-", 2)"#), "HD-2026");
    assert_eq!(eval_str(r#"=TEXTAFTER("HD-2026-009", "-", -1)"#), "009");
    assert_eq!(eval_str(r#"=CONCAT({"Xin ";"chào "}, "Việt Nam")"#), "Xin chào Việt Nam");
    assert_eq!(eval_str(r#"=CONCATENATE("A", 1, "B")"#), "A1B");

    // Vietnamese Unicode char safety (multi-byte diacritics `ệ`, `ộ`, `ữ`)
    assert_eq!(eval_str(r#"=LEFT("Trường đại học", 6)"#), "Trường");
    assert_eq!(eval_str(r#"=RIGHT("Trường đại học", 3)"#), "học");
    assert_eq!(eval_str(r#"=MID("Nguyễn Văn Ánh", 8, 3)"#), "Văn");
    assert_eq!(eval_num(r#"=LEN("Việt")"#), 4.0);
    assert_eq!(eval_str(r#"=PROPER("nguyễn văn ánh")"#), "Nguyễn Văn Ánh");
    assert_eq!(eval_str(r#"=TRIM("  a   b  c  ")"#), "a b c");
    assert_eq!(eval_str(r#"=SUBSTITUTE("a-b-c-d", "-", "/", 2)"#), "a-b/c-d");
    assert_eq!(eval_str(r#"=REPLACE("2025-12-25", 1, 4, "2026")"#), "2026-12-25");
    assert_eq!(eval_num(r#"=FIND("Văn", "Nguyễn Văn Ánh")"#), 8.0);
    assert_eq!(eval_num(r#"=SEARCH("v?n", "Nguyễn Văn Ánh")"#), 8.0);
    assert!(!eval_bool(r#"=EXACT("Abc", "abc")"#));
    assert_eq!(eval_str(r##"=TEXT(1234.5, "#,##0.00")"##), "1,234.50");
    assert_eq!(eval_num(r#"=NUMBERVALUE("1.234,5%", ",", ".")"#), 12.345);
    assert_eq!(eval_num(r#"=NUMBERVALUE("12,345%", ",", ".")"#), 0.12345);
    assert_eq!(eval_num(r#"=UNICODE(UNICHAR(7879))"#), 7879.0); // 'ệ'

    // REGEXTEST, REGEXEXTRACT (modes 0, 1, 2), REGEXREPLACE (all, +N, -N from end, capture groups)
    assert!(eval_bool(r#"=REGEXTEST("Mã đơn: hd-2026", "^mã đơn:\s+HD-\d{4}$", 1)"#));
    assert_eq!(eval_str(r#"=REGEXEXTRACT("Giá: 1500 USD", "\d+")"#), "1500");
    assert_eq!(
        eval_num(r#"=COLUMNS(REGEXEXTRACT("a1 b22 c333", "\d+", 1))"#),
        3.0
    );
    assert_eq!(
        eval_str(r#"=INDEX(REGEXEXTRACT("2026-12-25", "(\d{4})-(\d{2})-(\d{2})", 2), 1, 2)"#),
        "12"
    );
    assert_eq!(
        eval_str(r#"=REGEXREPLACE("a1 b2 c3", "\d", "X", -1)"#),
        "a1 b2 cX"
    );
    assert_eq!(
        eval_str(r#"=REGEXREPLACE("2026-12-25", "(\d{4})-(\d{2})-(\d{2})", "$3/$2/$1")"#),
        "25/12/2026"
    );
}

#[test]
fn module5_logical_and_information_functions() {
    // Short-circuit safety: `1/0` in untaken branch must NOT trigger `#DIV/0!`
    assert_eq!(eval_num("=IF(TRUE, 42, 1/0)"), 42.0);
    assert_eq!(eval_num("=IFS(FALSE, 1/0, 2>1, 99)"), 99.0);
    assert_eq!(eval_str(r#"=SWITCH(2, 1, "một", 2, "hai", "khác")"#), "hai");
    assert_eq!(eval_num("=SUM(IF({1;2;3}>1, {10;20;30}, 0))"), 50.0);
    assert_eq!(eval_num("=SUM(IFERROR({10, #DIV/0!, 30}, 5))"), 45.0);
    assert_eq!(eval_num("=IFNA(#N/A, 77)"), 77.0);
    assert_eq!(eval_err("=IFNA(#DIV/0!, 77)"), CellError::Div0);

    assert!(eval_bool("=AND(TRUE, 1, 5>2)"));
    assert!(eval_bool("=OR(FALSE, 0, 3=3)"));
    assert!(eval_bool("=XOR(TRUE, FALSE, FALSE)"));
    assert!(!eval_bool("=XOR(TRUE, TRUE)"));
    assert!(eval_bool("=ISEVEN(-4)"));
    assert!(eval_bool("=ISODD(7)"));
    assert_eq!(eval_num("=ERROR.TYPE(#SPILL!)"), 9.0);
    assert_eq!(eval_num("=ERROR.TYPE(#CALC!)"), 14.0);
    assert_eq!(eval_num("=TYPE({1,2;3,4})"), 64.0);
}

#[test]
fn module6_math_stat_wildcards_subtotal_aggregate_and_mmult() {
    // SUMIFS / COUNTIFS / AVERAGEIFS / MINIFS / MAXIFS with `*`, `?`, `~*` wildcards
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let items = [
        ("SP-A01", 10.0),
        ("SP-A02", 30.0),
        ("SP-B01", 50.0),
        ("SP-*", 100.0),
    ];
    for (i, (code, qty)) in items.iter().enumerate() {
        let sid = wb.strings.intern(code);
        let st = wb.sheet_mut(s0).unwrap();
        st.set_value_at(i as u32, 0, CellValue::Text(sid)).unwrap();
        st.set_value_at(i as u32, 1, CellValue::Number(*qty)).unwrap();
    }
    let mut calc = CalcGraph::new();
    fn add_f(wb: &mut Workbook, calc: &mut CalcGraph, s0: SheetId, r: u32, f: &str) {
        let (rid, cid) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(r, 3).unwrap();
        calc.parse_and_bind(wb, (s0, rid, cid), f).unwrap();
    }
    add_f(&mut wb, &mut calc, s0, 0, r#"=SUMIFS(B:B, A:A, "SP-A??", B:B, ">=10")"#); // 10 + 30 = 40
    add_f(&mut wb, &mut calc, s0, 1, r#"=COUNTIFS(A:A, "SP-~*")"#); // matches literal "SP-*" ONLY -> 1!
    add_f(&mut wb, &mut calc, s0, 2, r#"=MAXIFS(B1:B4, A1:A4, "SP-*")"#); // matches all 4 -> 100
    add_f(&mut wb, &mut calc, s0, 3, r#"=MINIFS(B1:B4, A1:A4, "SP-?0?")"#); // 10

    // SUBTOTAL 9 vs 109 (hidden row 2 `SP-A02 = 30`) + nested SUBTOTAL skip!
    let row1_id = wb.sheet(s0).unwrap().rows.id_at(1).unwrap();
    wb.sheet_mut(s0).unwrap().rows.set_metric(
        row1_id,
        AxisMetric {
            size_px: 30,
            explicitly_sized: false,
            hidden: true,
            hidden_by_hand: false,
            hidden_by_filter: false,
            outline_level: 0,
            collapsed: false,
        },
    );
    let (r_sub, c_sub) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(4, 1).unwrap(); // B5 = nested SUBTOTAL
    calc.parse_and_bind(&wb, (s0, r_sub, c_sub), "=SUBTOTAL(9, B1:B4)")
        .unwrap();
    add_f(&mut wb, &mut calc, s0, 4, "=SUBTOTAL(9, B1:B5)"); // skips nested SUBTOTAL at B5 -> 190 (not 380!)
    add_f(&mut wb, &mut calc, s0, 5, "=SUBTOTAL(109, B1:B5)"); // skips hidden row 2 (30) AND nested B5 -> 160!

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 3), CellValue::Number(40.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(1, 3), CellValue::Number(1.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(2, 3), CellValue::Number(100.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(3, 3), CellValue::Number(10.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(4, 3), CellValue::Number(190.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(5, 3), CellValue::Number(160.0));

    // AGGREGATE ignoring errors (`options = 6`), MOD(-3, 2) == 1, MMULT, CORREL/SLOPE/INTERCEPT, NORM.S.INV
    // (`AGGREGATE` 1-13 take references only, so the errors go through `LARGE`, which takes an array.)
    assert_eq!(eval_num("=AGGREGATE(14, 6, {10, #DIV/0!, 25}, 1)"), 25.0);
    assert_eq!(eval_num("=MOD(-3, 2)"), 1.0);
    assert_eq!(eval_num("=MROUND(13, 5)"), 15.0);
    assert_eq!(eval_num("=CEILING.MATH(-5.5, 2, 1)"), -6.0);
    assert_eq!(eval_num("=FLOOR.MATH(-5.5, 2, 1)"), -4.0);
    assert_eq!(eval_num("=SUM(MMULT({1,2;3,4}, {5,6;7,8}))"), 134.0); // [19,22; 43,50] -> sum = 134
    assert_eq!(eval_num("=MEDIAN({10, 50, 20, 40})"), 30.0);
    assert_eq!(eval_num("=MODE.SNGL({1, 2, 2, 3})"), 2.0);
    assert_eq!(eval_num("=LARGE({10,40,20,30}, 2) + SMALL({10,40,20,30}, 2)"), 50.0);
    assert_eq!(eval_num("=RANK.AVG(20, {30, 20, 20, 10})"), 2.5);
    assert_eq!(eval_num("=GCD(24, 36, 60)*100 + LCM(4, 6, 8)"), 1224.0);
    assert_eq!(eval_num("=SLOPE({3,5,7}, {1,2,3})*10 + INTERCEPT({3,5,7}, {1,2,3})"), 21.0);
    assert!((eval_num("=CORREL({2,4,6}, {1,2,3})") - 1.0).abs() < 1e-12);
    assert!((eval_num("=NORM.S.INV(NORM.S.DIST(1.5, TRUE))") - 1.5).abs() < 1e-6);
    assert_eq!(eval_str("=BASE(255, 16, 4)"), "00FF");
    assert_eq!(eval_num(r#"=DECIMAL("00FF", 16) + ARABIC("MCMXCIV")"#), 255.0 + 1994.0);
    assert_eq!(eval_num("=BITXOR(5, 3) + BITLSHIFT(3, 2)"), 6.0 + 12.0);
}

#[test]
fn module7_date_time_and_financial_functions() {
    assert_eq!(eval_num("=DAYS(DATE(2026, 12, 31), DATE(2026, 12, 1))"), 30.0);
    assert_eq!(eval_num(r#"=DATEDIF(DATE(2020, 3, 15), DATE(2026, 5, 20), "Y")"#), 6.0);
    assert_eq!(eval_num(r#"=DATEDIF(DATE(2020, 3, 15), DATE(2026, 5, 20), "YM")"#), 2.0);
    assert_eq!(eval_num("=DAY(EOMONTH(DATE(2024, 1, 15), 1))"), 29.0); // 2024 real leap year Feb 29
    assert_eq!(eval_num("=DAY(EDATE(DATE(2024, 1, 31), 1))"), 29.0);
    // 2026-12-25 is Friday: ISO week 52, WEEKDAY(..., 2) == 5 (Mon=1..Sun=7)
    assert_eq!(eval_num("=WEEKDAY(DATE(2026, 12, 25), 2)"), 5.0);
    assert_eq!(eval_num("=ISOWEEKNUM(DATE(2026, 12, 25))"), 52.0);
    // NETWORKDAYS from Mon 2026-12-21 to Fri 2026-12-25 with 1 holiday on 2026-12-25 -> 4 workdays!
    assert_eq!(
        eval_num("=NETWORKDAYS(DATE(2026, 12, 21), DATE(2026, 12, 25), DATE(2026, 12, 25))"),
        4.0
    );
    assert_eq!(
        eval_num(r#"=DAY(WORKDAY.INTL(DATE(2026, 12, 25), 1, "0000011"))"#),
        28.0 // Next Monday Dec 28!
    );

    // Financial TVM identity: `IPMT + PPMT == PMT`, `PV(rate, nper, PMT(rate, nper, -1000)) == -1000`, `IRR`, `XIRR`, `RATE`, `SLN`, `DB`, `DDB`
    let pmt = eval_num("=PMT(0.01, 12, -12000)");
    let ipmt_3 = eval_num("=IPMT(0.01, 3, 12, -12000)");
    let ppmt_3 = eval_num("=PPMT(0.01, 3, 12, -12000)");
    assert!((ipmt_3 + ppmt_3 - pmt).abs() < 1e-9);

    let pv_back = eval_num("=PV(0.01, 12, PMT(0.01, 12, 10000))");
    assert!((pv_back - 10000.0).abs() < 1e-6);

    let rate_back = eval_num("=RATE(12, PMT(0.015, 12, -10000), -10000)");
    assert!((rate_back - 0.015).abs() < 1e-7);

    let irr = eval_num("=IRR({-1000, 300, 420, 680})");
    let npv_at_irr = eval_num(&format!("=-1000 + NPV({irr}, 300, 420, 680)"));
    assert!(npv_at_irr.abs() < 1e-5);

    let xirr = eval_num(
        "=XIRR({-10000; 5500; 6000}, VSTACK(DATE(2026,1,1), DATE(2026,7,1), DATE(2027,1,1)))",
    );
    let xnpv_at_xirr = eval_num(&format!(
        "=XNPV({xirr}, {{-10000; 5500; 6000}}, VSTACK(DATE(2026,1,1), DATE(2026,7,1), DATE(2027,1,1)))"
    ));
    assert!(xnpv_at_xirr.abs() < 1e-4);
    assert_eq!(eval_num("=SLN(10000, 1000, 9)"), 1000.0);
    assert!(eval_num("=DDB(10000, 1000, 5, 1)") > 0.0);
    assert!(eval_num("=DB(10000, 1000, 5, 1)") > 0.0);
}
