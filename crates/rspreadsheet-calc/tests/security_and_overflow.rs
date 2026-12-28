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
        "=TEXTJOIN(REPT(\"a\",1000),FALSE,SEQUENCE(40))",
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
        "=TEXT(1234567890,REPT(\"@\",10000))",
        "=VALUETOTEXT(REPT(\"\"\"\",32767),1)",
    ];
    for formula in overflow_cases {
        assert_eq!(
            eval_single(formula),
            CellValue::Error(CellError::Value),
            "expected #VALUE! for string overflow in {formula}"
        );
    }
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
        "=DATE(2000,1,-9223372036854775808)",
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
