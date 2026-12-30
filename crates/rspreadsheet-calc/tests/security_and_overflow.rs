//! Formula string-length ceiling (Excel 32,767 characters) and extreme integer overflow tests.

use rspreadsheet_calc::{CalcGraph, parse_formula};
use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{CellCoord, CellError, CellValue, SheetId, SheetStore, Workbook};

fn eval_single(formula: &str) -> CellValue {
    let mut wb = Workbook::empty();
    let sheet = SheetStore::with_dimensions(SheetId(0), "Sheet1", 8, 8);
    wb.push_sheet(sheet).unwrap();

    let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);
    let sid = wb.sheets[0].id;
    let r0 = wb.sheets[0].rows.id_at(0).unwrap();
    let c0 = wb.sheets[0].cols.id_at(0).unwrap();
    let coord = CellCoord::new(sid, r0, c0);

    let ast = parse_formula(&wb, sid, formula).unwrap();
    let fid = calc.install_bound_ast(&wb, coord, ast);
    wb.sheets[0].set_formula(r0, c0, Some(fid));
    calc.recalculate_all(&mut wb);
    wb.sheets[0].get_value(r0, c0)
}

#[test]
fn enforces_excel_32767_char_limit_across_string_builders() {
    // Exact boundary (32,767 characters) remains valid across string builders.
    assert_eq!(eval_single("=LEN(REPT(\"a\",32767))"), CellValue::Number(32767.0));
    assert_eq!(
        eval_single("=LEN(REPT(\"a\",32766)&\"b\")"),
        CellValue::Number(32767.0)
    );
    assert_eq!(
        eval_single("=LEN(CONCAT(REPT(\"a\",16384),REPT(\"b\",16383)))"),
        CellValue::Number(32767.0)
    );
    assert_eq!(
        eval_single("=LEN(SUBSTITUTE(\"ab\",\"b\",REPT(\"c\",32766)))"),
        CellValue::Number(32767.0)
    );
    assert_eq!(
        eval_single("=LEN(REGEXREPLACE(\"ab\",\"b\",REPT(\"c\",32766)))"),
        CellValue::Number(32767.0)
    );
    assert_eq!(
        eval_single("=LEN(REPLACE(\"a\",1,0,REPT(\"b\",32766)))"),
        CellValue::Number(32767.0)
    );

    // Exceeding 32,767 characters must return #VALUE! without allocating unbounded memory.
    let overflow_cases = [
        "=REPT(\"a\",32767)&\"b\"",
        "=CONCAT(REPT(\"a\",20000),REPT(\"b\",20000))",
        "=CONCATENATE(REPT(\"a\",20000),REPT(\"b\",20000))",
        "=JOIN(REPT(\"a\",1000),SEQUENCE(40))",
        "=SUBSTITUTE(REPT(\"a\",500),\"a\",REPT(\"b\",500))",
        "=SUBSTITUTE(REPT(\"a\",20000),\"a\",REPT(\"b\",20000),1)",
        "=REGEXREPLACE(REPT(\"a\",500),\"a\",REPT(\"b\",500))",
        "=REGEXREPLACE(REPT(\"a\",20000),\"a\",REPT(\"b\",20000),1)",
        "=REPLACE(REPT(\"a\",20000),1,0,REPT(\"b\",20000))",
        "=ARRAYTOTEXT(EXPAND(REPT(\"A\",32767),5,1,REPT(\"A\",32767)))",
        "=ARRAYTOTEXT(EXPAND(REPT(\"A\",32767),5,1,REPT(\"A\",32767)),1)",
        "=TEXT(REPT(\"A\",32767),\"@@@@@\")",
        "=TEXT(REPT(\"A\",32767),REPT(\"@\",32767))",
        "=VALUETOTEXT(REPT(\"\"\"\",32767),1)",
    ];
    // Excel reads a day outside the 16-bit range as 32767.
    assert_eq!(
        eval_single("=DATE(2000,1,-9223372036854775808)"),
        eval_single("=DATE(2000,1,32767)")
    );
    for formula in overflow_cases {
        assert_eq!(
            eval_single(formula),
            CellValue::Error(CellError::Value),
            "expected #VALUE! for string overflow in {formula}"
        );
    }

    // Excel alone returns #CALC! for TEXTJOIN (TEXTJOIN_check_issue_1852.xlsx, cell B22).
    assert_eq!(
        eval_single("=TEXTJOIN(REPT(\"a\",1000),FALSE,SEQUENCE(40))"),
        CellValue::Error(CellError::Calc)
    );
    // Case mapping is one to one and cannot make a text longer (UPPER_LOWER_issue_1823.xlsx).
    for (formula, expected) in [
        ("=LEN(UPPER(REPT(\"ß\",20000)))", 20_000.0),
        ("=LEN(UPPER(REPT(\"ﬃ\",20000)))", 20_000.0),
        ("=LEN(LOWER(REPT(UNICHAR(304),20000)))", 20_000.0),
        ("=LEN(PROPER(REPT(\"ﬃ \",15000)))", 30_000.0),
    ] {
        assert_eq!(eval_single(formula), CellValue::Number(expected), "{formula}");
    }

    // SSF formatting must cap datetime, numeric, and scientific outputs to 32,767 chars on all paths.
    let culture = rspreadsheet_locale::NumberCulture::from_locale_id("en-US");
    let long_dt = "dddd ".repeat(6553);
    assert!(
        rspreadsheet_locale::try_format_excel_value(1.0, &long_dt, &culture, false, 32_767).is_none(),
        "datetime format expanding beyond 32,767 chars must return None"
    );
    assert_eq!(
        rspreadsheet_locale::format_excel_value(1.0, &long_dt, &culture, false).text,
        "#VALUE!"
    );

    let long_num = format!("#,{}", "0".repeat(32_765));
    assert!(
        rspreadsheet_locale::try_format_excel_value(1.0, &long_num, &culture, false, 32_767).is_none(),
        "numeric format with thousands separators expanding beyond 32,767 chars must return None"
    );
    assert_eq!(
        rspreadsheet_locale::format_excel_value(1.0, &long_num, &culture, false).text,
        "#VALUE!"
    );

    let long_elapsed = format!("[{}]", "h".repeat(40_000));
    assert!(
        rspreadsheet_locale::try_format_excel_value(1.0, &long_elapsed, &culture, false, 32_767)
            .is_none()
    );
    assert_eq!(
        rspreadsheet_locale::format_excel_value(1.0, &long_elapsed, &culture, false).text,
        "#VALUE!"
    );
}

#[test]
fn rejects_extreme_integer_overflow_inputs_with_num_error() {
    let overflow_cases = [
        "=BITLSHIFT(42,-1E100)",
        "=BITRSHIFT(42,-1E100)",
        "=BITLSHIFT(42,1E100)",
        "=WORKDAY(1,-9223372036854775808)",
        "=WORKDAY.INTL(1,-9223372036854775808)",
        "=TIME(-9223372036854775808,0,0)",
        "=TIME(0,-9223372036854775808,0)",
        "=TIME(0,0,-9223372036854775808)",
        "=DATE(2000,51539607553,1)",
        "=DATE(2000,-9223372036854775808,1)",
        "=EDATE(DATE(2000,1,1),51539607552)",
        "=EOMONTH(DATE(2000,1,1),51539607552)",
        "=EDATE(DATE(2000,1,1),-9223372036854775808)",
    ];
    for formula in overflow_cases {
        assert_eq!(
            eval_single(formula),
            CellValue::Error(CellError::Num),
            "expected #NUM! for overflow input in {formula}"
        );
    }
}
