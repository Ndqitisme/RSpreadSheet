//! Comprehensive tests for G1 Excel 365 & Google Sheets Formula Functions:
//! 1. `REGEXMATCH(text, regular_expression)`
//! 2. `SPLIT(text, delimiter, [split_by_each], [remove_empty_text])`
//! 3. `JOIN(delimiter, value_or_array1, ...)`
//! 4. `FLATTEN(range1, ...)`
//! 5. `COUNTUNIQUE(value1, ...)`
//! 6. `COUNTUNIQUEIFS(count_range, criteria_range1, criterion1, ...)`
//! 7. `SORTN(range, [n], [display_ties_mode], [sort_column1, is_ascending1], ...)`
//! 8. `MODE.MULT(number1, ...)`
//! 9. `FREQUENCY(data_array, bins_array)`
//! 10. `ARRAYFORMULA(expr)`
//! 11. `XLOOKUP` & `XMATCH` `match_mode = 3` (Excel 365 regex match mode)

use rspreadsheet_calc::{
    CalcGraph, FormulaDialect, is_dynamic_array_function_name, openxml_function_prefix,
};
use rspreadsheet_model::{CellError, CellValue, FormulaId, SheetId, Workbook};

fn set_val(wb: &mut Workbook, sheet: SheetId, r: u32, c: u32, v: CellValue) {
    wb.sheet_mut(sheet).unwrap().set_value_at(r, c, v).unwrap();
}

fn set_text(wb: &mut Workbook, sheet: SheetId, r: u32, c: u32, s: &str) {
    let sid = wb.strings.intern(s);
    set_val(wb, sheet, r, c, CellValue::Text(sid));
}

fn set_formula(
    wb: &mut Workbook,
    calc: &mut CalcGraph,
    sheet: SheetId,
    r: u32,
    c: u32,
    formula: &str,
) -> FormulaId {
    let (rid, cid) = wb.sheet_mut(sheet).unwrap().ensure_cell_ids(r, c).unwrap();
    let fid = calc.parse_and_bind(wb, (sheet, rid, cid), formula).unwrap();
    wb.sheet_mut(sheet).unwrap().set_formula(rid, cid, Some(fid));
    fid
}

fn val_at(wb: &Workbook, sheet: SheetId, r: u32, c: u32) -> CellValue {
    wb.sheet(sheet).unwrap().get_value_at(r, c)
}

fn str_at(wb: &Workbook, sheet: SheetId, r: u32, c: u32) -> String {
    match val_at(wb, sheet, r, c) {
        CellValue::Text(sid) => wb.strings.get(sid).to_string(),
        other => panic!("expected Text at ({r},{c}), got {other:?}"),
    }
}

fn num_at(wb: &Workbook, sheet: SheetId, r: u32, c: u32) -> f64 {
    match val_at(wb, sheet, r, c) {
        CellValue::Number(n) => n,
        other => panic!("expected Number at ({r},{c}), got {other:?}"),
    }
}

fn eval_single(formula: &str) -> (Workbook, SheetId, CellValue) {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();
    set_formula(&mut wb, &mut calc, s0, 0, 0, formula);
    calc.recalculate_dirty(&mut wb, &[]);
    let v = val_at(&wb, s0, 0, 0);
    (wb, s0, v)
}

// ============================================================================
// 1. REGEXMATCH
// ============================================================================

#[test]
fn regexmatch_normal_unicode_array_lift_errors_and_cycles() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // Populate A1:A5 with normal, Vietnamese Unicode, numeric, error, and empty cells
    set_text(&mut wb, s0, 0, 0, "Order-2026-VN");
    set_text(&mut wb, s0, 1, 0, "Nguyễn Văn An");
    set_val(&mut wb, s0, 2, 0, CellValue::Number(12345.0));
    set_val(&mut wb, s0, 3, 0, CellValue::Error(CellError::Div0));
    // A5 left empty

    // Scalar tests: case-sensitive by default, (?i) inline case-insensitive, Vietnamese Unicode, numbers
    set_formula(&mut wb, &mut calc, s0, 0, 1, r#"=REGEXMATCH(A1, "^Order-\d{4}-[A-Z]{2}$")"#);
    set_formula(&mut wb, &mut calc, s0, 1, 1, r#"=REGEXMATCH(A1, "^order-")"#);
    set_formula(&mut wb, &mut calc, s0, 2, 1, r#"=REGEXMATCH(A1, "(?i)^order-")"#);
    set_formula(&mut wb, &mut calc, s0, 3, 1, r#"=REGEXMATCH(A2, "^Nguyễn.*An$")"#);
    set_formula(&mut wb, &mut calc, s0, 4, 1, r#"=REGEXMATCH(A3, "^\d{5}$")"#);
    set_formula(&mut wb, &mut calc, s0, 5, 1, r#"=REGEXMATCH(A5, "^$")"#);

    // Array lifting on text range (C1:C5)
    set_formula(&mut wb, &mut calc, s0, 0, 2, r#"=REGEXMATCH(A1:A5, "\d+")"#);

    // Array lifting on pattern array (D1:F1)
    set_formula(&mut wb, &mut calc, s0, 0, 3, r#"=REGEXMATCH("abc123", {"\d+", "[A-Z]+", "abc"})"#);

    // Invalid regex and error handling
    set_formula(&mut wb, &mut calc, s0, 2, 3, r#"=REGEXMATCH("hello", "[unclosed")"#);
    set_formula(&mut wb, &mut calc, s0, 0, 6, r#"=REGEXMATCH(A1:A3, "[unclosed")"#);
    set_formula(&mut wb, &mut calc, s0, 4, 3, r#"=REGEXMATCH(A4, "[unclosed")"#);
    set_formula(&mut wb, &mut calc, s0, 5, 3, r#"=REGEXMATCH("a")"#);
    set_formula(&mut wb, &mut calc, s0, 6, 3, r#"=REGEXMATCH("a", "a", 1)"#);

    // Circular reference safety (plain + IFERROR-wrapped)
    set_formula(&mut wb, &mut calc, s0, 0, 7, r#"=REGEXMATCH(H1, ".*")"#);
    set_formula(&mut wb, &mut calc, s0, 1, 7, r#"=IFERROR(REGEXMATCH(H2, ".*"), FALSE)"#);

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Bool(true));
    assert_eq!(val_at(&wb, s0, 1, 1), CellValue::Bool(false));
    assert_eq!(val_at(&wb, s0, 2, 1), CellValue::Bool(true));
    assert_eq!(val_at(&wb, s0, 3, 1), CellValue::Bool(true));
    assert_eq!(val_at(&wb, s0, 4, 1), CellValue::Bool(true));
    assert_eq!(val_at(&wb, s0, 5, 1), CellValue::Bool(true));

    // Spilled C1:C5
    assert_eq!(val_at(&wb, s0, 0, 2), CellValue::Bool(true));
    assert_eq!(val_at(&wb, s0, 1, 2), CellValue::Bool(false));
    assert_eq!(val_at(&wb, s0, 2, 2), CellValue::Bool(true));
    assert_eq!(val_at(&wb, s0, 3, 2), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 4, 2), CellValue::Bool(false));

    // Spilled D1:F1
    assert_eq!(val_at(&wb, s0, 0, 3), CellValue::Bool(true));
    assert_eq!(val_at(&wb, s0, 0, 4), CellValue::Bool(false));
    assert_eq!(val_at(&wb, s0, 0, 5), CellValue::Bool(true));

    // Invalid regex & error propagation (G1:G3 spills per-element #VALUE! matching array pattern!)
    assert_eq!(val_at(&wb, s0, 2, 3), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 0, 6), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 1, 6), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 2, 6), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 4, 3), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 5, 3), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 6, 3), CellValue::Error(CellError::Value));

    // Circular refs never escape
    assert_eq!(val_at(&wb, s0, 0, 7), CellValue::Error(CellError::Calc));
    assert_eq!(val_at(&wb, s0, 1, 7), CellValue::Error(CellError::Calc));
}

// ============================================================================
// 2. SPLIT
// ============================================================================

#[test]
fn split_horizontal_spill_modes_unicode_and_errors() {
    assert!(is_dynamic_array_function_name("SPLIT"));

    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // Row 0: default split_by_each=TRUE, remove_empty_text=TRUE -> 4 cols
    set_formula(&mut wb, &mut calc, s0, 0, 0, r#"=SPLIT("a,b;c:d", ",;:")"#);
    // Row 1: consecutive/leading/trailing delimiters with remove_empty=TRUE -> 2 cols
    set_formula(&mut wb, &mut calc, s0, 1, 0, r#"=SPLIT(",a,,b,", ",", TRUE, TRUE)"#);
    // Row 2: consecutive/leading/trailing delimiters with remove_empty=FALSE -> 5 cols
    set_formula(&mut wb, &mut calc, s0, 2, 0, r#"=SPLIT(",a,,b,", ",", TRUE, FALSE)"#);
    // Row 3: split_by_each=FALSE (whole delimiter) -> 3 cols
    set_formula(&mut wb, &mut calc, s0, 3, 0, r#"=SPLIT("a--b-c--d", "--", FALSE)"#);
    // Row 4: split_by_each=FALSE, remove_empty=FALSE -> 3 cols ("a", "", "b")
    set_formula(&mut wb, &mut calc, s0, 4, 0, r#"=SPLIT("a----b", "--", FALSE, FALSE)"#);
    // Row 5: split_by_each=FALSE, remove_empty=TRUE -> 2 cols ("a", "b")
    set_formula(&mut wb, &mut calc, s0, 5, 0, r#"=SPLIT("a----b", "--", FALSE, TRUE)"#);
    // Row 6: Vietnamese Unicode text & multi-byte delimiter
    set_formula(&mut wb, &mut calc, s0, 6, 0, r#"=SPLIT("Hà Nội — Đà Nẵng — TP.HCM", " — ", FALSE)"#);
    // Row 7: Vietnamese Unicode char delimiters (split_by_each=TRUE)
    set_formula(&mut wb, &mut calc, s0, 7, 0, r#"=SPLIT("Phở•Bún–Cơm", "•–")"#);
    // Row 8: empty text with remove_empty=FALSE -> single ""
    set_formula(&mut wb, &mut calc, s0, 8, 0, r#"=SPLIT("", ",", TRUE, FALSE)"#);
    // Row 9: empty delimiter -> #VALUE!
    set_formula(&mut wb, &mut calc, s0, 9, 0, r#"=SPLIT("a,b", "")"#);
    // Row 10: all parts empty & removed -> #CALC!
    set_formula(&mut wb, &mut calc, s0, 10, 0, r#"=SPLIT(",,,", ",", TRUE, TRUE)"#);
    // Row 11: Spill obstruction test (blocker in B12)
    set_text(&mut wb, s0, 11, 1, "BLOCKER");
    set_formula(&mut wb, &mut calc, s0, 11, 0, r#"=SPLIT("x,y", ",")"#);
    // Row 12: Error propagation + invalid arity
    set_formula(&mut wb, &mut calc, s0, 12, 0, r#"=SPLIT(1/0, ",")"#);
    set_formula(&mut wb, &mut calc, s0, 12, 1, r#"=SPLIT("a,b", 1/0)"#);
    set_formula(&mut wb, &mut calc, s0, 12, 2, r#"=SPLIT("a,b")"#);

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(str_at(&wb, s0, 0, 0), "a");
    assert_eq!(str_at(&wb, s0, 0, 1), "b");
    assert_eq!(str_at(&wb, s0, 0, 2), "c");
    assert_eq!(str_at(&wb, s0, 0, 3), "d");
    assert_eq!(val_at(&wb, s0, 0, 4), CellValue::Empty);

    assert_eq!(str_at(&wb, s0, 1, 0), "a");
    assert_eq!(str_at(&wb, s0, 1, 1), "b");
    assert_eq!(val_at(&wb, s0, 1, 2), CellValue::Empty);

    assert_eq!(str_at(&wb, s0, 2, 0), "");
    assert_eq!(str_at(&wb, s0, 2, 1), "a");
    assert_eq!(str_at(&wb, s0, 2, 2), "");
    assert_eq!(str_at(&wb, s0, 2, 3), "b");
    assert_eq!(str_at(&wb, s0, 2, 4), "");

    assert_eq!(str_at(&wb, s0, 3, 0), "a");
    assert_eq!(str_at(&wb, s0, 3, 1), "b-c");
    assert_eq!(str_at(&wb, s0, 3, 2), "d");

    assert_eq!(str_at(&wb, s0, 4, 0), "a");
    assert_eq!(str_at(&wb, s0, 4, 1), "");
    assert_eq!(str_at(&wb, s0, 4, 2), "b");

    assert_eq!(str_at(&wb, s0, 5, 0), "a");
    assert_eq!(str_at(&wb, s0, 5, 1), "b");
    assert_eq!(val_at(&wb, s0, 5, 2), CellValue::Empty);

    assert_eq!(str_at(&wb, s0, 6, 0), "Hà Nội");
    assert_eq!(str_at(&wb, s0, 6, 1), "Đà Nẵng");
    assert_eq!(str_at(&wb, s0, 6, 2), "TP.HCM");

    assert_eq!(str_at(&wb, s0, 7, 0), "Phở");
    assert_eq!(str_at(&wb, s0, 7, 1), "Bún");
    assert_eq!(str_at(&wb, s0, 7, 2), "Cơm");

    assert_eq!(str_at(&wb, s0, 8, 0), "");
    assert_eq!(val_at(&wb, s0, 9, 0), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 10, 0), CellValue::Error(CellError::Calc));
    assert_eq!(val_at(&wb, s0, 11, 0), CellValue::Error(CellError::Spill));
    assert_eq!(str_at(&wb, s0, 11, 1), "BLOCKER");
    assert_eq!(val_at(&wb, s0, 12, 0), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 12, 1), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 12, 2), CellValue::Error(CellError::Value));
}

// ============================================================================
// 3. JOIN
// ============================================================================

#[test]
fn join_scalars_ranges_2d_row_major_empty_unicode_and_errors() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // 2x2 grid in A1:B2 with an empty cell in B1
    set_text(&mut wb, s0, 0, 0, "Hà Nội");
    // (0, 1) empty!
    set_text(&mut wb, s0, 1, 0, "Đà Nẵng");
    set_val(&mut wb, s0, 1, 1, CellValue::Number(42.0));
    // Error cell in C1
    set_val(&mut wb, s0, 0, 2, CellValue::Error(CellError::NA));

    set_formula(&mut wb, &mut calc, s0, 3, 0, r#"=JOIN("-", A1:B2)"#);
    set_formula(&mut wb, &mut calc, s0, 4, 0, r#"=JOIN(" • ", "Đầu", A1:B2, "Cuối")"#);
    set_formula(&mut wb, &mut calc, s0, 5, 0, r#"=JOIN(",", "a", , "c")"#);
    set_formula(&mut wb, &mut calc, s0, 6, 0, r#"=JOIN("", {1, 2; 3, 4})"#);
    set_formula(&mut wb, &mut calc, s0, 7, 0, r#"=JOIN("-", A1:C1)"#);
    set_formula(&mut wb, &mut calc, s0, 8, 0, r#"=JOIN(1/0, "a", "b")"#);
    set_formula(&mut wb, &mut calc, s0, 9, 0, r#"=JOIN("-")"#);
    // Circular ref
    set_formula(&mut wb, &mut calc, s0, 10, 0, r#"=JOIN("-", A10:A11)"#);

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(str_at(&wb, s0, 3, 0), "Hà Nội--Đà Nẵng-42");
    assert_eq!(str_at(&wb, s0, 4, 0), "Đầu • Hà Nội •  • Đà Nẵng • 42 • Cuối");
    assert_eq!(str_at(&wb, s0, 5, 0), "a,,c");
    assert_eq!(str_at(&wb, s0, 6, 0), "1234");
    assert_eq!(val_at(&wb, s0, 7, 0), CellValue::Error(CellError::NA));
    assert_eq!(val_at(&wb, s0, 8, 0), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 9, 0), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 10, 0), CellValue::Error(CellError::Calc));
}

// ============================================================================
// 4. FLATTEN
// ============================================================================

#[test]
fn flatten_single_column_row_major_multi_arg_unicode_and_max_array_cells() {
    assert!(is_dynamic_array_function_name("FLATTEN"));

    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // A1:B2 = [["Phở", 10], ["Bún", <empty>]]
    set_text(&mut wb, s0, 0, 0, "Phở");
    set_val(&mut wb, s0, 0, 1, CellValue::Number(10.0));
    set_text(&mut wb, s0, 1, 0, "Bún");
    // B2 empty

    // Spill FLATTEN(A1:B2, {"Cơm", 20}, "Trà") into D1:D7
    set_formula(&mut wb, &mut calc, s0, 0, 3, r#"=FLATTEN(A1:B2, {"Cơm", 20}, "Trà")"#);

    // Nested FLATTEN preserves empty cells for JOIN & COUNTA
    set_formula(&mut wb, &mut calc, s0, 0, 4, r#"=JOIN("|", FLATTEN(A1:B2))"#);
    set_formula(&mut wb, &mut calc, s0, 1, 4, r#"=COUNTA(FLATTEN(A1:B2))"#);

    // Error values preserved inside flattened column (not aborting other rows)
    set_formula(&mut wb, &mut calc, s0, 0, 5, r#"=FLATTEN(1, #N/A, 3)"#);

    // MAX_ARRAY_CELLS guard placed on a separate sheet so it never self-cycles:
    // single range (16.38M > 4_194_304) AND cumulative multi-arg (6.55M > 4_194_304) -> #NUM!
    let s2 = wb.add_sheet("Bounds").unwrap();
    set_formula(&mut wb, &mut calc, s2, 0, 0, "=FLATTEN(Sheet1!A1:XFD1000)");
    set_formula(&mut wb, &mut calc, s2, 1, 0, "=FLATTEN(Sheet1!A1:XFD200, Sheet1!A1:XFD200)");
    set_formula(&mut wb, &mut calc, s0, 6, 4, "=FLATTEN(MissingSheet!A1:B2)");
    set_formula(&mut wb, &mut calc, s0, 7, 4, "=FLATTEN()");
    // Circular ref
    set_formula(&mut wb, &mut calc, s0, 8, 4, "=FLATTEN(E8:E9)");

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(str_at(&wb, s0, 0, 3), "Phở");
    assert_eq!(num_at(&wb, s0, 1, 3), 10.0);
    assert_eq!(str_at(&wb, s0, 2, 3), "Bún");
    assert_eq!(num_at(&wb, s0, 3, 3), 0.0); // empty cell spilled to grid becomes 0 like Excel
    assert_eq!(str_at(&wb, s0, 4, 3), "Cơm");
    assert_eq!(num_at(&wb, s0, 5, 3), 20.0);
    assert_eq!(str_at(&wb, s0, 6, 3), "Trà");
    assert_eq!(val_at(&wb, s0, 7, 3), CellValue::Empty);

    assert_eq!(str_at(&wb, s0, 0, 4), "Phở|10|Bún|");
    assert_eq!(num_at(&wb, s0, 1, 4), 3.0);

    assert_eq!(num_at(&wb, s0, 0, 5), 1.0);
    assert_eq!(val_at(&wb, s0, 1, 5), CellValue::Error(CellError::NA));
    assert_eq!(num_at(&wb, s0, 2, 5), 3.0);

    assert_eq!(val_at(&wb, s2, 0, 0), CellValue::Error(CellError::Num));
    assert_eq!(val_at(&wb, s2, 1, 0), CellValue::Error(CellError::Num));
    assert_eq!(val_at(&wb, s0, 6, 4), CellValue::Error(CellError::Ref));
    assert_eq!(val_at(&wb, s0, 7, 4), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 8, 4), CellValue::Error(CellError::Calc));
}

// ============================================================================
// 5. COUNTUNIQUE
// ============================================================================

#[test]
fn countunique_types_unicode_float_eq_sparse_overlay_and_cycles() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // A1:A9 with duplicates, Vietnamese case folding, cross-type distinct, float precision, blank
    set_text(&mut wb, s0, 0, 0, "Đà Nẵng");
    set_text(&mut wb, s0, 1, 0, "đà nẵng"); // duplicate (case-insensitive Unicode)
    set_val(&mut wb, s0, 2, 0, CellValue::Number(1.0));
    set_text(&mut wb, s0, 3, 0, "1"); // distinct from Number(1.0)
    set_val(&mut wb, s0, 4, 0, CellValue::Bool(true)); // distinct from Number(1.0) and "1"
    set_val(&mut wb, s0, 5, 0, CellValue::Number(0.3));
    set_formula(&mut wb, &mut calc, s0, 6, 0, "=0.1+0.2"); // matches 0.3 via excel_float_eq!
    // A8 empty (ignored!)
    set_val(&mut wb, s0, 8, 0, CellValue::Number(0.0));

    // Unique in A1:A9: {"đà nẵng", 1, "1", TRUE, 0.3, 0} -> 6!
    set_formula(&mut wb, &mut calc, s0, 0, 2, "=COUNTUNIQUE(A1:A9)");
    // Adding duplicate -0.0 and scalar "ĐÀ NẴNG" keeps count = 6; adding "Huế" raises to 7
    set_formula(&mut wb, &mut calc, s0, 1, 2, r#"=COUNTUNIQUE(A1:A9, -0, "ĐÀ NẴNG", "Huế")"#);
    // All-empty range -> 0
    set_formula(&mut wb, &mut calc, s0, 2, 2, "=COUNTUNIQUE(Z1:Z10)");
    // Full-column sparse scan
    set_formula(&mut wb, &mut calc, s0, 3, 2, "=COUNTUNIQUE(A:A)");
    // Empty string `""` ignored (Google Sheets canonical `COUNTUNIQUE(IFERROR(FILTER(...), "")) == 0`),
    // while errors like `#N/A` count as distinct values (matching Google Sheets)!
    set_formula(&mut wb, &mut calc, s0, 4, 2, r#"=COUNTUNIQUE(IFERROR(FILTER(A1:A3, A1:A3="NONE"), ""))"#);
    set_formula(&mut wb, &mut calc, s0, 5, 2, "=COUNTUNIQUE()");
    set_formula(&mut wb, &mut calc, s0, 8, 2, r#"=COUNTUNIQUE("a", "", "a", #N/A, #N/A)"#);
    // Circular ref (direct & IFERROR-wrapped)
    set_formula(&mut wb, &mut calc, s0, 6, 2, "=COUNTUNIQUE(C7:C8)");
    set_formula(&mut wb, &mut calc, s0, 7, 2, "=IFERROR(COUNTUNIQUE(C7:C8), 99)");

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(num_at(&wb, s0, 0, 2), 6.0);
    assert_eq!(num_at(&wb, s0, 1, 2), 7.0);
    assert_eq!(num_at(&wb, s0, 2, 2), 0.0);
    assert_eq!(num_at(&wb, s0, 3, 2), 6.0);
    assert_eq!(num_at(&wb, s0, 4, 2), 0.0);
    assert_eq!(val_at(&wb, s0, 5, 2), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 6, 2), CellValue::Error(CellError::Calc));
    assert_eq!(val_at(&wb, s0, 7, 2), CellValue::Error(CellError::Calc));
    assert_eq!(num_at(&wb, s0, 8, 2), 2.0); // "a" and #N/A (empty string "" ignored!)

    // Incremental update: populate previously-empty A8 with new unique value "Sài Gòn" -> count 6 -> 7
    let (r7, c0) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(7, 0).unwrap();
    set_text(&mut wb, s0, 7, 0, "Sài Gòn");
    calc.recalculate_dirty(&mut wb, &[(s0, r7, c0)]);
    assert_eq!(num_at(&wb, s0, 0, 2), 7.0);
    assert_eq!(num_at(&wb, s0, 3, 2), 7.0);
}

// ============================================================================
// 6. COUNTUNIQUEIFS
// ============================================================================

#[test]
fn countuniqueifs_criteria_wildcards_sparse_and_cycle_safety() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // Col A: Item, Col B: Region, Col C: Amount
    let rows: &[(&str, &str, f64)] = &[
        ("Phở", "Miền Bắc", 120.0),
        ("phở", "Miền Bắc", 150.0), // duplicate item (case-insensitive Unicode)
        ("Bún", "Miền Bắc", 200.0),
        ("Cơm", "Miền Bắc", 50.0),  // amount <= 100
        ("Phở", "Miền Nam", 180.0),
        ("Hủ tiếu", "Miền Nam", 130.0),
        ("", "Miền Bắc", 300.0),    // empty cell below (row 6 left truly empty in col A!)
    ];
    for (i, &(item, region, amt)) in rows.iter().enumerate() {
        if !item.is_empty() {
            set_text(&mut wb, s0, i as u32, 0, item);
        }
        set_text(&mut wb, s0, i as u32, 1, region);
        set_val(&mut wb, s0, i as u32, 2, CellValue::Number(amt));
    }
    // Row 7: empty string formula `=""` in count_range must ALSO be ignored on both indexed & unindexed paths!
    set_formula(&mut wb, &mut calc, s0, 7, 0, r#"="""#);
    set_text(&mut wb, s0, 7, 1, "Miền Nam");
    set_val(&mut wb, s0, 7, 2, CellValue::Number(250.0));

    // Multi-criteria: Miền Bắc AND >100 -> unique non-empty items are {"Phở", "Bún"} = 2 (row 6 blank ignored!)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        4,
        r#"=COUNTUNIQUEIFS(A1:A8, B1:B8, "Miền Bắc", C1:C8, ">100")"#,
    );
    // Single exact criterion (hits indexed exact criteria fast-path): Miền Nam -> {"Phở", "Hủ tiếu"} = 2 (row 7 `""` ignored!)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        1,
        4,
        r#"=COUNTUNIQUEIFS(A1:A8, B1:B8, "Miền Nam")"#,
    );
    // Wildcard criterion (unindexed path): "Miền *" -> {"Phở", "Bún", "Cơm", "Hủ tiếu"} = 4 (row 6 blank & row 7 `""` ignored!)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        2,
        4,
        r#"=COUNTUNIQUEIFS(A1:A8, B1:B8, "Miền *")"#,
    );
    // Zero matches -> 0
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        3,
        4,
        r#"=COUNTUNIQUEIFS(A1:A8, B1:B8, "Miền Trung")"#,
    );
    // Full-column sparse scan
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        4,
        4,
        r#"=COUNTUNIQUEIFS(A:A, B:B, "Miền Bắc", C:C, ">=50")"#,
    );
    // Dimension mismatch & bad arity -> #VALUE!
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        5,
        4,
        r#"=COUNTUNIQUEIFS(A1:A8, B1:B5, "Miền Bắc")"#,
    );
    set_formula(&mut wb, &mut calc, s0, 6, 4, r#"=COUNTUNIQUEIFS(A1:A8, B1:B8)"#);

    // Circular ref safety via `record_active_cycles_in_area`: EVEN WHEN 0 ROWS MATCH criteria,
    // cycle inside count_range OR criteria_range (even wrapped in IFERROR) MUST return #CALC!
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        6,
        r#"=COUNTUNIQUEIFS(G1:G3, B1:B3, "NO_MATCH_EVER")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        1,
        6,
        r#"=IFERROR(COUNTUNIQUEIFS(A1:A3, G1:G3, "NO_MATCH_EVER"), 0)"#,
    );

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(num_at(&wb, s0, 0, 4), 2.0);
    assert_eq!(num_at(&wb, s0, 1, 4), 2.0);
    assert_eq!(num_at(&wb, s0, 2, 4), 4.0);
    assert_eq!(num_at(&wb, s0, 3, 4), 0.0);
    assert_eq!(num_at(&wb, s0, 4, 4), 3.0);
    assert_eq!(val_at(&wb, s0, 5, 4), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 6, 4), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 0, 6), CellValue::Error(CellError::Calc));
    assert_eq!(val_at(&wb, s0, 1, 6), CellValue::Error(CellError::Calc));
}

// ============================================================================
// 7. SORTN
// ============================================================================

#[test]
fn sortn_all_four_ties_modes_multi_col_external_keys_unicode_and_errors() {
    assert!(is_dynamic_array_function_name("SORTN"));

    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // Dataset A1:C6 (Rep, Region, Sales) containing BOTH ties (90) AND an exact duplicate row (Bob, South, 90)
    let data = [
        ("Alice", "Bắc", 100.0),
        ("Bob", "Nam", 90.0),
        ("Châu", "Trung", 90.0),
        ("Bob", "Nam", 90.0), // exact duplicate of row 1
        ("Dũng", "Tây", 80.0),
        ("An", "Đông", 70.0),
    ];
    for (r, &(rep, reg, sales)) in data.iter().enumerate() {
        set_text(&mut wb, s0, r as u32, 0, rep);
        set_text(&mut wb, s0, r as u32, 1, reg);
        set_val(&mut wb, s0, r as u32, 2, CellValue::Number(sales));
    }

    // Mode 0: strict first n=2 rows by col 3 desc -> (Alice, 100), (Bob, 90) -> E1:G2
    set_formula(&mut wb, &mut calc, s0, 0, 4, "=SORTN(A1:C6, 2, 0, 3, FALSE)");
    // Mode 1: first n=2 rows + all ties with 2nd row (sales=90) -> 4 rows -> I1:K4
    set_formula(&mut wb, &mut calc, s0, 0, 8, "=SORTN(A1:C6, 2, 1, 3, FALSE)");
    // Rows with the same sort keys are duplicates, whatever is in their other columns: with scores
    // 100, 75, 80, 100, 80 the example at support.google.com/docs/answer/7354624 returns one row a score.
    // Mode 2: first n=3 unique rows -> (Alice, 100), (Bob, 90), (Dũng, 80) -> M1:O3
    set_formula(&mut wb, &mut calc, s0, 0, 12, "=SORTN(A1:C6, 3, 2, 3, FALSE)");
    // Mode 3: first n=2 unique rows + ALL duplicates of those rows -> (Alice, 100), (Bob, 90), (Châu, 90), (Bob, 90) -> Q1:S4
    set_formula(&mut wb, &mut calc, s0, 0, 16, "=SORTN(A1:C6, 2, 3, 3, FALSE)");

    // Multi-column sort: col 3 desc, then col 1 asc -> (Alice, 100), (Bob, 90), (Bob, 90), (Châu, 90) -> E6:G9
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        5,
        4,
        "=SORTN(A1:C6, 4, 0, 3, FALSE, 1, TRUE)",
    );

    // Default n=1, mode=0, col 1 asc -> ("Alice", "Bắc", 100) -> E11:G11
    set_formula(&mut wb, &mut calc, s0, 10, 4, "=SORTN(A1:C6)");

    // Single-column duplicates across mode 2 & mode 3 -> I6:I10 and K6:K10
    set_formula(&mut wb, &mut calc, s0, 5, 8, "=SORTN({10;10;20;20;20;30}, 2, 2)");
    set_formula(&mut wb, &mut calc, s0, 5, 10, "=SORTN({10;10;20;20;20;30}, 2, 3)");

    // External sort key column (C1:C6) descending, n=2 -> M6:N7
    set_formula(&mut wb, &mut calc, s0, 5, 12, "=SORTN(A1:B6, 2, 0, C1:C6, FALSE)");

    // Huge n > rows (and wasm32 > u32::MAX) safely returns all rows
    set_formula(&mut wb, &mut calc, s0, 12, 4, "=ROWS(SORTN(A1:C6, 4294967297, 0, 3, FALSE))");

    // Validation errors
    set_formula(&mut wb, &mut calc, s0, 13, 4, "=SORTN(A1:C6, 0)");
    set_formula(&mut wb, &mut calc, s0, 14, 4, "=SORTN(A1:C6, -2)");
    set_formula(&mut wb, &mut calc, s0, 15, 4, "=SORTN(A1:C6, 2, 4)");
    set_formula(&mut wb, &mut calc, s0, 16, 4, "=SORTN(A1:C6, 2, 0, 4, TRUE)");
    set_formula(&mut wb, &mut calc, s0, 17, 4, "=SORTN(A1:C6, 2, 0, 3)"); // missing is_ascending
    set_formula(&mut wb, &mut calc, s0, 18, 4, "=SORTN(A1:C6, 2, 0, 4294967297, TRUE)");
    // Circular ref safety in SORTN
    set_formula(&mut wb, &mut calc, s0, 19, 4, "=SORTN(E19:E20, 1)");

    calc.recalculate_dirty(&mut wb, &[]);

    // Mode 0 (2 rows)
    assert_eq!(str_at(&wb, s0, 0, 4), "Alice");
    assert_eq!(num_at(&wb, s0, 0, 6), 100.0);
    assert_eq!(str_at(&wb, s0, 1, 4), "Bob");
    assert_eq!(num_at(&wb, s0, 1, 6), 90.0);
    assert_eq!(val_at(&wb, s0, 2, 4), CellValue::Empty);

    // Mode 1 (4 rows: Alice 100, Bob 90, Châu 90, Bob 90)
    assert_eq!(str_at(&wb, s0, 0, 8), "Alice");
    assert_eq!(str_at(&wb, s0, 1, 8), "Bob");
    assert_eq!(str_at(&wb, s0, 2, 8), "Châu");
    assert_eq!(str_at(&wb, s0, 3, 8), "Bob");
    assert_eq!(val_at(&wb, s0, 4, 8), CellValue::Empty);

    // Mode 2 (3 unique sales figures: Alice, Bob, Dũng)
    assert_eq!(str_at(&wb, s0, 0, 12), "Alice");
    assert_eq!(str_at(&wb, s0, 1, 12), "Bob");
    assert_eq!(str_at(&wb, s0, 2, 12), "Dũng");
    assert_eq!(val_at(&wb, s0, 3, 12), CellValue::Empty);

    // Mode 3 (top 2 unique sales figures + all their duplicates: Alice, Bob, Châu, Bob)
    assert_eq!(str_at(&wb, s0, 0, 16), "Alice");
    assert_eq!(str_at(&wb, s0, 1, 16), "Bob");
    assert_eq!(str_at(&wb, s0, 2, 16), "Châu");
    assert_eq!(str_at(&wb, s0, 3, 16), "Bob");
    assert_eq!(val_at(&wb, s0, 4, 16), CellValue::Empty);

    // Multi-col tie-break (3 desc, 1 asc)
    assert_eq!(str_at(&wb, s0, 5, 4), "Alice");
    assert_eq!(str_at(&wb, s0, 6, 4), "Bob");
    assert_eq!(str_at(&wb, s0, 7, 4), "Bob");
    assert_eq!(str_at(&wb, s0, 8, 4), "Châu");

    // Default args -> ("Alice", "Bắc", 100)
    assert_eq!(str_at(&wb, s0, 10, 4), "Alice");
    assert_eq!(str_at(&wb, s0, 10, 5), "Bắc");
    assert_eq!(num_at(&wb, s0, 10, 6), 100.0);

    // Single-column mode 2 -> {10; 20}
    assert_eq!(num_at(&wb, s0, 5, 8), 10.0);
    assert_eq!(num_at(&wb, s0, 6, 8), 20.0);
    assert_eq!(val_at(&wb, s0, 7, 8), CellValue::Empty);

    // Single-column mode 3 -> {10; 10; 20; 20; 20}
    assert_eq!(num_at(&wb, s0, 5, 10), 10.0);
    assert_eq!(num_at(&wb, s0, 6, 10), 10.0);
    assert_eq!(num_at(&wb, s0, 7, 10), 20.0);
    assert_eq!(num_at(&wb, s0, 8, 10), 20.0);
    assert_eq!(num_at(&wb, s0, 9, 10), 20.0);
    assert_eq!(val_at(&wb, s0, 10, 10), CellValue::Empty);

    // External sort key range
    assert_eq!(str_at(&wb, s0, 5, 12), "Alice");
    assert_eq!(str_at(&wb, s0, 6, 12), "Bob");

    // wasm32-safe large n & error cases
    assert_eq!(num_at(&wb, s0, 12, 4), 6.0);
    for r in 13..=18 {
        assert_eq!(val_at(&wb, s0, r, 4), CellValue::Error(CellError::Value));
    }
    assert_eq!(val_at(&wb, s0, 19, 4), CellValue::Error(CellError::Calc));
}

// ============================================================================
// 8. MODE.MULT
// ============================================================================

#[test]
fn mode_mult_vertical_spill_ties_float_eq_errors_and_openxml() {
    assert!(is_dynamic_array_function_name("MODE.MULT"));
    assert_eq!(openxml_function_prefix("MODE.MULT"), "_xlfn.");

    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // A1:A8 contains ties (5 and 3 both appear twice; 5 appears before 3), text, bool, and empty ignored
    set_val(&mut wb, s0, 0, 0, CellValue::Number(5.0));
    set_text(&mut wb, s0, 1, 0, "text");
    set_val(&mut wb, s0, 2, 0, CellValue::Number(3.0));
    set_val(&mut wb, s0, 3, 0, CellValue::Bool(true));
    set_val(&mut wb, s0, 4, 0, CellValue::Number(2.0));
    set_val(&mut wb, s0, 5, 0, CellValue::Number(3.0));
    // A7 empty
    set_val(&mut wb, s0, 7, 0, CellValue::Number(5.0));

    let fid_mm = set_formula(&mut wb, &mut calc, s0, 0, 2, "=MODE.MULT(A1:A8)");
    // Single mode
    set_formula(&mut wb, &mut calc, s0, 0, 3, "=MODE.MULT({1, 7, 2, 7, 3})");
    // No duplicates -> #N/A
    set_formula(&mut wb, &mut calc, s0, 0, 4, "=MODE.MULT({1, 2, 3, 4})");
    // IEEE 754 float equality tie (0.3 == 0.1+0.2, 0.0 == -0.0) -> {0.3; 0}
    set_formula(&mut wb, &mut calc, s0, 0, 5, "=MODE.MULT(0.3, 0.1+0.2, 0, -0, 9)");
    // Error propagation & circular ref
    set_formula(&mut wb, &mut calc, s0, 4, 2, "=MODE.MULT({1, 1, #DIV/0!})");
    set_formula(&mut wb, &mut calc, s0, 5, 2, "=MODE.MULT(C6:C7)");

    // Check OpenXML export metadata BEFORE recalc
    let exp = calc.formula_export(&wb, fid_mm).unwrap();
    assert!(exp.is_dynamic_array);
    assert_eq!(exp.xml_formula, "_xlfn.MODE.MULT(A1:A8)");
    assert_eq!(
        calc.format_formula(&wb, fid_mm, FormulaDialect::DisplayLocale),
        "=MODE.MULT(A1:A8)"
    );

    calc.recalculate_dirty(&mut wb, &[]);

    // Tied modes in order of first appearance: {5; 3}
    assert_eq!(num_at(&wb, s0, 0, 2), 5.0);
    assert_eq!(num_at(&wb, s0, 1, 2), 3.0);
    assert_eq!(val_at(&wb, s0, 2, 2), CellValue::Empty);

    assert_eq!(num_at(&wb, s0, 0, 3), 7.0);
    assert_eq!(val_at(&wb, s0, 1, 3), CellValue::Empty);

    assert_eq!(val_at(&wb, s0, 0, 4), CellValue::Error(CellError::NA));

    assert!((num_at(&wb, s0, 0, 5) - 0.3).abs() < 1e-12);
    assert_eq!(num_at(&wb, s0, 1, 5), 0.0);
    assert_eq!(val_at(&wb, s0, 2, 5), CellValue::Empty);

    assert_eq!(val_at(&wb, s0, 4, 2), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 5, 2), CellValue::Error(CellError::Calc));
}

// ============================================================================
// 9. FREQUENCY
// ============================================================================

#[test]
fn frequency_sorted_unsorted_duplicate_bins_empty_text_errors_and_cycles() {
    assert!(is_dynamic_array_function_name("FREQUENCY"));
    assert_eq!(openxml_function_prefix("FREQUENCY"), "");

    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // Standard Microsoft Excel doc example: data = {79,85,78,85,50,81,95,88,97}, bins = {70,79,89}
    // Mix in text, bool, and empty cells inside A1:A12 and B1:B5 to verify they are ignored!
    let data_vals = [
        CellValue::Number(79.0),
        CellValue::Number(85.0),
        CellValue::Text(wb.strings.intern("bỏ qua")),
        CellValue::Number(78.0),
        CellValue::Number(85.0),
        CellValue::Bool(true),
        CellValue::Number(50.0),
        CellValue::Number(81.0),
        CellValue::Empty,
        CellValue::Number(95.0),
        CellValue::Number(88.0),
        CellValue::Number(97.0),
    ];
    for (i, v) in data_vals.into_iter().enumerate() {
        if !v.is_empty() {
            set_val(&mut wb, s0, i as u32, 0, v);
        }
    }
    set_val(&mut wb, s0, 0, 1, CellValue::Number(70.0));
    set_text(&mut wb, s0, 1, 1, "skip");
    set_val(&mut wb, s0, 2, 1, CellValue::Number(79.0));
    // B4 empty
    set_val(&mut wb, s0, 4, 1, CellValue::Number(89.0));

    // C1:C4 -> {1; 2; 4; 2}
    set_formula(&mut wb, &mut calc, s0, 0, 2, "=FREQUENCY(A1:A12, B1:B5)");

    // Unsorted bins {20; 10} with data {5; 15; 25} -> D1:D3 = {1; 1; 1}
    set_formula(&mut wb, &mut calc, s0, 0, 3, "=FREQUENCY({5;15;25}, {20;10})");

    // Duplicate bins {5; 5; 10} with data {1; 5; 5; 10} -> E1:E4 = {3; 0; 1; 0}
    set_formula(&mut wb, &mut calc, s0, 0, 4, "=FREQUENCY({1;5;5;10}, {5;5;10})");

    // Classic Excel unique numeric count using unsorted+duplicate bins:
    // FREQUENCY({30,10,20,10,30}, {30,10,20,10,30}) -> {2; 2; 1; 0; 0; 0} -> 3 positive bins!
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        5,
        "=SUM(--(FREQUENCY({30,10,20,10,30}, {30,10,20,10,30})>0))",
    );

    // IEEE 754 float boundary: 0.1+0.2 <= 0.3 falls in first bin -> G1:G2 = {1; 0}
    set_formula(&mut wb, &mut calc, s0, 0, 6, "=FREQUENCY(0.1+0.2, {0.3})");

    // Empty/non-numeric bins -> single-element [count_of_numbers] -> H1 = 3
    set_formula(&mut wb, &mut calc, s0, 0, 7, r#"=FREQUENCY({1,2,3}, {"text"})"#);

    // Empty/non-numeric data -> zeros of len(bins)+1 -> I1:I3 = {0; 0; 0}
    set_formula(&mut wb, &mut calc, s0, 0, 8, r#"=FREQUENCY({"a", TRUE}, {10, 20})"#);

    // Error propagation & circular ref
    set_formula(&mut wb, &mut calc, s0, 6, 2, "=FREQUENCY({1, #N/A}, {10})");
    set_formula(&mut wb, &mut calc, s0, 7, 2, "=FREQUENCY({1, 2}, {10, #DIV/0!})");
    set_formula(&mut wb, &mut calc, s0, 8, 2, "=FREQUENCY(C9:C10, {10})");
    set_formula(&mut wb, &mut calc, s0, 9, 2, "=FREQUENCY({1, 2}, C10:C11)");

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(num_at(&wb, s0, 0, 2), 1.0);
    assert_eq!(num_at(&wb, s0, 1, 2), 2.0);
    assert_eq!(num_at(&wb, s0, 2, 2), 4.0);
    assert_eq!(num_at(&wb, s0, 3, 2), 2.0);
    assert_eq!(val_at(&wb, s0, 4, 2), CellValue::Empty);

    assert_eq!(num_at(&wb, s0, 0, 3), 1.0);
    assert_eq!(num_at(&wb, s0, 1, 3), 1.0);
    assert_eq!(num_at(&wb, s0, 2, 3), 1.0);

    assert_eq!(num_at(&wb, s0, 0, 4), 3.0);
    assert_eq!(num_at(&wb, s0, 1, 4), 0.0);
    assert_eq!(num_at(&wb, s0, 2, 4), 1.0);
    assert_eq!(num_at(&wb, s0, 3, 4), 0.0);

    assert_eq!(num_at(&wb, s0, 0, 5), 3.0);

    assert_eq!(num_at(&wb, s0, 0, 6), 1.0);
    assert_eq!(num_at(&wb, s0, 1, 6), 0.0);

    assert_eq!(num_at(&wb, s0, 0, 7), 3.0);
    assert_eq!(val_at(&wb, s0, 1, 7), CellValue::Empty);

    assert_eq!(num_at(&wb, s0, 0, 8), 0.0);
    assert_eq!(num_at(&wb, s0, 1, 8), 0.0);
    assert_eq!(num_at(&wb, s0, 2, 8), 0.0);

    assert_eq!(val_at(&wb, s0, 6, 2), CellValue::Error(CellError::NA));
    assert_eq!(val_at(&wb, s0, 7, 2), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 8, 2), CellValue::Error(CellError::Calc));
    assert_eq!(val_at(&wb, s0, 9, 2), CellValue::Error(CellError::Calc));
}

// ============================================================================
// 10. ARRAYFORMULA
// ============================================================================

#[test]
fn arrayformula_preserves_dynamic_arrays_spills_nested_and_cycles() {
    assert!(is_dynamic_array_function_name("ARRAYFORMULA"));

    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // A1:A3 = [5, 15, 25], B1:B3 = [2, 3, 4]
    set_val(&mut wb, s0, 0, 0, CellValue::Number(5.0));
    set_val(&mut wb, s0, 1, 0, CellValue::Number(15.0));
    set_val(&mut wb, s0, 2, 0, CellValue::Number(25.0));
    set_val(&mut wb, s0, 0, 1, CellValue::Number(2.0));
    set_val(&mut wb, s0, 1, 1, CellValue::Number(3.0));
    set_val(&mut wb, s0, 2, 1, CellValue::Number(4.0));

    // Arithmetic spill C1:C3 -> [10, 45, 100]
    set_formula(&mut wb, &mut calc, s0, 0, 2, "=ARRAYFORMULA(A1:A3 * B1:B3)");
    // IF broadcasting spill D1:D3 -> ["Thấp", "Cao", "Cao"]
    set_formula(&mut wb, &mut calc, s0, 0, 3, r#"=ARRAYFORMULA(IF(A1:A3 > 10, "Cao", "Thấp"))"#);
    // Direct range spill E1:F3 -> copies A1:B3 without scalar-collapsing
    set_formula(&mut wb, &mut calc, s0, 0, 4, "=ARRAYFORMULA(A1:B3)");
    // Nested inside SUM without scalar-collapsing -> 10 + 45 + 100 = 155
    set_formula(&mut wb, &mut calc, s0, 4, 0, "=SUM(ARRAYFORMULA(A1:A3 * B1:B3))");
    // Scalar passthrough
    set_formula(&mut wb, &mut calc, s0, 4, 1, "=ARRAYFORMULA(7 + 8)");
    // ARRAYFORMULA combined with REGEXMATCH & JOIN/SPLIT roundtrip
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        5,
        0,
        r#"=JOIN("|", ARRAYFORMULA(SPLIT("Phở,Bún,Cơm", ",")))"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        6,
        r#"=ARRAYFORMULA(REGEXMATCH({"VN-01";"US-02";"VN-99"}, "^VN-\d+"))"#,
    );
    // Wrong arity & error propagation
    set_formula(&mut wb, &mut calc, s0, 4, 2, "=ARRAYFORMULA()");
    set_formula(&mut wb, &mut calc, s0, 4, 3, "=ARRAYFORMULA(1, 2)");
    set_formula(&mut wb, &mut calc, s0, 4, 4, "=ARRAYFORMULA(1/0)");
    // Circular ref wrapped in ARRAYFORMULA (and IFERROR)
    set_formula(&mut wb, &mut calc, s0, 6, 0, "=ARRAYFORMULA(A6:A8)");
    set_formula(&mut wb, &mut calc, s0, 6, 1, "=IFERROR(ARRAYFORMULA(B6:B8), 0)");

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(num_at(&wb, s0, 0, 2), 10.0);
    assert_eq!(num_at(&wb, s0, 1, 2), 45.0);
    assert_eq!(num_at(&wb, s0, 2, 2), 100.0);

    assert_eq!(str_at(&wb, s0, 0, 3), "Thấp");
    assert_eq!(str_at(&wb, s0, 1, 3), "Cao");
    assert_eq!(str_at(&wb, s0, 2, 3), "Cao");

    assert_eq!(num_at(&wb, s0, 0, 4), 5.0);
    assert_eq!(num_at(&wb, s0, 2, 4), 25.0);
    assert_eq!(num_at(&wb, s0, 2, 5), 4.0);

    assert_eq!(num_at(&wb, s0, 4, 0), 155.0);
    assert_eq!(num_at(&wb, s0, 4, 1), 15.0);
    assert_eq!(str_at(&wb, s0, 5, 0), "Phở|Bún|Cơm");
    assert_eq!(val_at(&wb, s0, 0, 6), CellValue::Bool(true));
    assert_eq!(val_at(&wb, s0, 1, 6), CellValue::Bool(false));
    assert_eq!(val_at(&wb, s0, 2, 6), CellValue::Bool(true));
    assert_eq!(val_at(&wb, s0, 4, 2), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 4, 3), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 4, 4), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 6, 0), CellValue::Error(CellError::Calc));
    assert_eq!(val_at(&wb, s0, 6, 1), CellValue::Error(CellError::Calc));
}

// ============================================================================
// 11. XLOOKUP & XMATCH match_mode = 3 (Excel 365 Regex Match Mode)
// ============================================================================

#[test]
fn xlookup_and_xmatch_match_mode_3_regex_forward_reverse_unicode_errors_and_cycles() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // Lookup table in A1:C7 (A: code/name, B: label, C: score)
    // Row 6 (A7) is empty to confirm empty cells do NOT hijack reverse `".*"` search!
    set_text(&mut wb, s0, 0, 0, "INV-100");
    set_text(&mut wb, s0, 0, 1, "First Invoice");
    set_val(&mut wb, s0, 0, 2, CellValue::Number(10.0));

    set_text(&mut wb, s0, 1, 0, "Nguyễn Văn An");
    set_text(&mut wb, s0, 1, 1, "Hà Nội");
    set_val(&mut wb, s0, 1, 2, CellValue::Number(20.0));

    set_text(&mut wb, s0, 2, 0, "inv-200");
    set_text(&mut wb, s0, 2, 1, "Lowercase Invoice");
    set_val(&mut wb, s0, 2, 2, CellValue::Number(30.0));

    set_val(&mut wb, s0, 3, 0, CellValue::Number(98765.0));
    set_text(&mut wb, s0, 3, 1, "Numeric ZIP");
    set_val(&mut wb, s0, 3, 2, CellValue::Number(40.0));

    set_text(&mut wb, s0, 4, 0, "INV-999");
    set_text(&mut wb, s0, 4, 1, "Last Invoice");
    set_val(&mut wb, s0, 4, 2, CellValue::Number(50.0));

    set_val(&mut wb, s0, 5, 0, CellValue::Bool(true));
    set_text(&mut wb, s0, 5, 1, "Boolean Row");
    set_val(&mut wb, s0, 5, 2, CellValue::Number(60.0));
    // Row 6 (A7) left empty

    // XLOOKUP direct-ref path: forward (1), reverse (-1), case-sensitive, inline (?i), Vietnamese, numeric, bool
    set_formula(&mut wb, &mut calc, s0, 0, 4, r#"=XLOOKUP("^INV-\d+$", A1:A7, B1:B7, "none", 3, 1)"#);
    set_formula(&mut wb, &mut calc, s0, 1, 4, r#"=XLOOKUP("^INV-\d+$", A1:A7, B1:B7, "none", 3, -1)"#);
    set_formula(&mut wb, &mut calc, s0, 2, 4, r#"=XLOOKUP("^inv-\d+$", A1:A7, B1:B7, "none", 3)"#);
    set_formula(&mut wb, &mut calc, s0, 3, 4, r#"=XLOOKUP("(?i)^inv-\d+$", A1:A7, B1:B7, "none", 3, -1)"#);
    set_formula(&mut wb, &mut calc, s0, 4, 4, r#"=XLOOKUP("^Nguyễn", A1:A7, B1:B7, "none", 3)"#);
    set_formula(&mut wb, &mut calc, s0, 5, 4, r#"=XLOOKUP("^\d{5}$", A1:A7, B1:B7, "none", 3)"#);
    set_formula(&mut wb, &mut calc, s0, 6, 4, r#"=XLOOKUP("^TRUE$", A1:A7, B1:B7, "none", 3)"#);
    // Reverse ".*" must match row 5 (Boolean Row), NOT empty row 6!
    set_formula(&mut wb, &mut calc, s0, 7, 4, r#"=XLOOKUP(".*", A1:A7, B1:B7, "none", 3, -1)"#);
    // No match -> fallback / #N/A
    set_formula(&mut wb, &mut calc, s0, 8, 4, r#"=XLOOKUP("^MISSING$", A1:A7, B1:B7, "Không thấy", 3)"#);
    set_formula(&mut wb, &mut calc, s0, 9, 4, r#"=XLOOKUP("^MISSING$", A1:A7, B1:B7, , 3)"#);
    // Invalid regex -> #VALUE! (must NOT return if_not_found fallback!)
    set_formula(&mut wb, &mut calc, s0, 10, 4, r#"=XLOOKUP("[bad", A1:A7, B1:B7, "fallback", 3)"#);
    // Binary search forbidden with match_mode=3 -> #VALUE!
    set_formula(&mut wb, &mut calc, s0, 11, 4, r#"=XLOOKUP("^INV", A1:A7, B1:B7, "fallback", 3, 2)"#);
    set_formula(&mut wb, &mut calc, s0, 12, 4, r#"=XLOOKUP("^INV", A1:A7, B1:B7, "fallback", 3, -2)"#);

    // XMATCH direct-ref path: forward, reverse, case-sensitive, no match, invalid regex, binary search error
    set_formula(&mut wb, &mut calc, s0, 0, 5, r#"=XMATCH("^INV-\d+$", A1:A7, 3, 1)"#);
    set_formula(&mut wb, &mut calc, s0, 1, 5, r#"=XMATCH("^INV-\d+$", A1:A7, 3, -1)"#);
    set_formula(&mut wb, &mut calc, s0, 2, 5, r#"=XMATCH("^inv-\d+$", A1:A7, 3)"#);
    set_formula(&mut wb, &mut calc, s0, 3, 5, r#"=XMATCH("^Nguyễn", A1:A7, 3)"#);
    set_formula(&mut wb, &mut calc, s0, 4, 5, r#"=XMATCH("^NONE$", A1:A7, 3)"#);
    set_formula(&mut wb, &mut calc, s0, 5, 5, r#"=XMATCH("[bad", A1:A7, 3)"#);
    set_formula(&mut wb, &mut calc, s0, 6, 5, r#"=XMATCH("^INV", A1:A7, 3, 2)"#);

    // Multi-column XLOOKUP spill with match_mode=3 (G1:H1)
    set_formula(&mut wb, &mut calc, s0, 0, 6, r#"=XLOOKUP("^Nguyễn", A1:A7, B1:C7, , 3)"#);
    // Array-literal path (non-reference) for XLOOKUP & XMATCH with multi-needle spill (G3:G4 and H3:H4)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        2,
        6,
        r#"=XLOOKUP({"^A\d+$";"^B\d+$"}, {"A1";"B2";"A3"}, {10;20;30}, , 3, -1)"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        2,
        7,
        r#"=XMATCH({"^A\d+$";"^Z$"}, {"A1";"B2";"A3"}, 3, -1)"#,
    );

    // Circular ref safety via `record_active_cycles_in_area` for BOTH XLOOKUP & XMATCH match_mode=3
    // (including when pattern has no match AND wrapped in IFERROR!)
    set_formula(&mut wb, &mut calc, s0, 0, 9, r#"=XLOOKUP("^NEVER$", J1:J2, B1:B2, "ok", 3)"#);
    set_formula(&mut wb, &mut calc, s0, 1, 9, r#"=IFERROR(XMATCH("^NEVER$", J1:J2, 3), 0)"#);
    set_formula(&mut wb, &mut calc, s0, 2, 9, r#"=XLOOKUP("^INV", A1:A2, J3:J4, "ok", 3)"#);

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(str_at(&wb, s0, 0, 4), "First Invoice");
    assert_eq!(str_at(&wb, s0, 1, 4), "Last Invoice");
    assert_eq!(str_at(&wb, s0, 2, 4), "Lowercase Invoice");
    assert_eq!(str_at(&wb, s0, 3, 4), "Last Invoice");
    assert_eq!(str_at(&wb, s0, 4, 4), "Hà Nội");
    assert_eq!(str_at(&wb, s0, 5, 4), "Numeric ZIP");
    assert_eq!(str_at(&wb, s0, 6, 4), "Boolean Row");
    assert_eq!(str_at(&wb, s0, 7, 4), "Boolean Row");
    assert_eq!(str_at(&wb, s0, 8, 4), "Không thấy");
    assert_eq!(val_at(&wb, s0, 9, 4), CellValue::Error(CellError::NA));
    assert_eq!(val_at(&wb, s0, 10, 4), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 11, 4), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 12, 4), CellValue::Error(CellError::Value));

    assert_eq!(num_at(&wb, s0, 0, 5), 1.0);
    assert_eq!(num_at(&wb, s0, 1, 5), 5.0);
    assert_eq!(num_at(&wb, s0, 2, 5), 3.0);
    assert_eq!(num_at(&wb, s0, 3, 5), 2.0);
    assert_eq!(val_at(&wb, s0, 4, 5), CellValue::Error(CellError::NA));
    assert_eq!(val_at(&wb, s0, 5, 5), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 6, 5), CellValue::Error(CellError::Value));

    assert_eq!(str_at(&wb, s0, 0, 6), "Hà Nội");
    assert_eq!(num_at(&wb, s0, 0, 7), 20.0);

    assert_eq!(num_at(&wb, s0, 2, 6), 30.0);
    assert_eq!(num_at(&wb, s0, 3, 6), 20.0);
    assert_eq!(num_at(&wb, s0, 2, 7), 3.0);
    assert_eq!(val_at(&wb, s0, 3, 7), CellValue::Error(CellError::NA));

    assert_eq!(val_at(&wb, s0, 0, 9), CellValue::Error(CellError::Calc));
    assert_eq!(val_at(&wb, s0, 1, 9), CellValue::Error(CellError::Calc));
    assert_eq!(val_at(&wb, s0, 2, 9), CellValue::Error(CellError::Calc));

    // Also confirm scalar single-eval invalid regex on array literal returns #VALUE!
    let (_, _, v) = eval_single(r#"=XMATCH("[bad", {"a","b"}, 3)"#);
    assert_eq!(v, CellValue::Error(CellError::Value));

    // Horizontal 1D XLOOKUP/XMATCH with match_mode=3 (forward + reverse)
    let (_, _, vh_fwd) = eval_single(r#"=XMATCH("^VN-\d+", {"US-1", "VN-10", "VN-20"}, 3, 1)"#);
    assert_eq!(vh_fwd, CellValue::Number(2.0));
    let (_, _, vh_rev) = eval_single(r#"=XMATCH("^VN-\d+", {"US-1", "VN-10", "VN-20"}, 3, -1)"#);
    assert_eq!(vh_rev, CellValue::Number(3.0));
    let (_, _, vh_xl) = eval_single(
        r#"=XLOOKUP("^VN-\d+", {"US-1", "VN-10", "VN-20"}, {100, 200, 300}, , 3, -1)"#,
    );
    assert_eq!(vh_xl, CellValue::Number(300.0));
}

// ============================================================================
// 12. Phase 3 Regressions: MODE.MULT/SNGL Spill Order, ARRAYFORMULA Lifting & REGEXMATCH Errors
// ============================================================================

#[test]
fn mode_mult_and_mode_sngl_deterministic_row_major_tie_order_with_spill_ghosts() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // Exact repro from Phase 3 audit (#68-2):
    // A1 = =HSTACK(5, 20) spills ghost B1=20 (empty underlying cell!).
    // A2=10, B2=10, A3=20. True row-major order over A1:B3 is [5, 20, 10, 10, 20] -> 20 appears before 10!
    set_formula(&mut wb, &mut calc, s0, 0, 0, "=HSTACK(5, 20)");
    set_val(&mut wb, s0, 1, 0, CellValue::Number(10.0));
    set_val(&mut wb, s0, 1, 1, CellValue::Number(10.0));
    set_val(&mut wb, s0, 2, 0, CellValue::Number(20.0));

    // D1:D2 = MODE.MULT(A1:B3) -> [20; 10]
    set_formula(&mut wb, &mut calc, s0, 0, 3, "=MODE.MULT(A1:B3)");
    // E1 = MODE.SNGL(A1:B3) -> 20
    set_formula(&mut wb, &mut calc, s0, 0, 4, "=MODE.SNGL(A1:B3)");
    // F1 = AGGREGATE(13, 4, A1:B3) -> 20
    set_formula(&mut wb, &mut calc, s0, 0, 5, "=AGGREGATE(13, 4, A1:B3)");

    // Multi-column horizontal spill over wide range (row 5, cols A..J) so `rect.col_span() > by_col.len()`
    // would previously hit randomized HashMap iteration order.
    set_formula(&mut wb, &mut calc, s0, 5, 0, "=HSTACK(1, 77, 2, 88, 3, 99)");
    set_val(&mut wb, s0, 6, 0, CellValue::Number(99.0));
    set_val(&mut wb, s0, 6, 1, CellValue::Number(88.0));
    set_val(&mut wb, s0, 6, 2, CellValue::Number(77.0));
    set_formula(&mut wb, &mut calc, s0, 8, 0, "=MODE.MULT(A6:Z7)");

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(num_at(&wb, s0, 0, 3), 20.0);
    assert_eq!(num_at(&wb, s0, 1, 3), 10.0);
    assert_eq!(num_at(&wb, s0, 0, 4), 20.0);
    assert_eq!(num_at(&wb, s0, 0, 5), 20.0);

    // Wide spill tie order: 77 (col 1) -> 88 (col 3) -> 99 (col 5)
    assert_eq!(num_at(&wb, s0, 8, 0), 77.0);
    assert_eq!(num_at(&wb, s0, 9, 0), 88.0);
    assert_eq!(num_at(&wb, s0, 10, 0), 99.0);
}

#[test]
fn arrayformula_lifts_mid_substitute_replace_find_search_ifs_and_switch() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // A1:A3 text inputs, B1:B3 numeric inputs
    set_text(&mut wb, s0, 0, 0, "VN-alpha-01");
    set_text(&mut wb, s0, 1, 0, "US-beta-02");
    set_text(&mut wb, s0, 2, 0, "JP-gamma-03");

    set_val(&mut wb, s0, 0, 1, CellValue::Number(12.0));
    set_val(&mut wb, s0, 1, 1, CellValue::Number(7.0));
    set_val(&mut wb, s0, 2, 1, CellValue::Number(2.0));

    // C1:C3: MID
    set_formula(&mut wb, &mut calc, s0, 0, 2, "=ARRAYFORMULA(MID(A1:A3, 1, 2))");
    // D1:D3: SUBSTITUTE (3-arg) & E1:E3: SUBSTITUTE (4-arg instance_num)
    set_formula(&mut wb, &mut calc, s0, 0, 3, r#"=ARRAYFORMULA(SUBSTITUTE(A1:A3, "-", "_"))"#);
    set_formula(&mut wb, &mut calc, s0, 0, 4, r#"=ARRAYFORMULA(SUBSTITUTE(A1:A3, "-", ":", 2))"#);
    // F1:F3: REPLACE
    set_formula(&mut wb, &mut calc, s0, 0, 5, r#"=ARRAYFORMULA(REPLACE(A1:A3, 1, 2, "XX"))"#);
    // G1:G3: FIND & H1:H3: SEARCH (with wildcard, case-insensitive)
    set_formula(&mut wb, &mut calc, s0, 0, 6, r#"=ARRAYFORMULA(FIND("-", A1:A3))"#);
    set_formula(&mut wb, &mut calc, s0, 0, 7, r#"=ARRAYFORMULA(SEARCH("a*", A1:A3))"#);
    // I1:I3: IFS (lazy VM path)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        8,
        r#"=ARRAYFORMULA(IFS(B1:B3>10, "High", B1:B3>5, "Mid", TRUE, "Low"))"#,
    );
    // J1:J3: SWITCH (lazy VM path with default)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        9,
        r#"=ARRAYFORMULA(SWITCH(MID(A1:A3, 1, 2), "VN", "Việt Nam", "US", "Hoa Kỳ", "Khác"))"#,
    );
    // K1:K3: SWITCH without default -> #N/A for unmatched element
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        10,
        r#"=SWITCH(B1:B3, 12, "Twelve", 2, "Two")"#,
    );
    // L1:L3: IFS & SWITCH via LAMBDA (eager path)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        11,
        r#"=LAMBDA(r, IFS(r>10, 100, r>5, 50, TRUE, 0))(B1:B3)"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        12,
        r#"=LAMBDA(r, SWITCH(r, 12, "A", 7, "B", "C"))(B1:B3)"#,
    );

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(str_at(&wb, s0, 0, 2), "VN");
    assert_eq!(str_at(&wb, s0, 1, 2), "US");
    assert_eq!(str_at(&wb, s0, 2, 2), "JP");

    assert_eq!(str_at(&wb, s0, 0, 3), "VN_alpha_01");
    assert_eq!(str_at(&wb, s0, 1, 3), "US_beta_02");
    assert_eq!(str_at(&wb, s0, 2, 3), "JP_gamma_03");

    assert_eq!(str_at(&wb, s0, 0, 4), "VN-alpha:01");
    assert_eq!(str_at(&wb, s0, 1, 4), "US-beta:02");
    assert_eq!(str_at(&wb, s0, 2, 4), "JP-gamma:03");

    assert_eq!(str_at(&wb, s0, 0, 5), "XX-alpha-01");
    assert_eq!(str_at(&wb, s0, 1, 5), "XX-beta-02");
    assert_eq!(str_at(&wb, s0, 2, 5), "XX-gamma-03");

    assert_eq!(num_at(&wb, s0, 0, 6), 3.0);
    assert_eq!(num_at(&wb, s0, 1, 6), 3.0);
    assert_eq!(num_at(&wb, s0, 2, 6), 3.0);

    // "VN-alpha-01" -> 'a' at 4; "US-beta-02" -> 'a' at 7; "JP-gamma-03" -> 'a' at 5
    assert_eq!(num_at(&wb, s0, 0, 7), 4.0);
    assert_eq!(num_at(&wb, s0, 1, 7), 7.0);
    assert_eq!(num_at(&wb, s0, 2, 7), 5.0);

    assert_eq!(str_at(&wb, s0, 0, 8), "High");
    assert_eq!(str_at(&wb, s0, 1, 8), "Mid");
    assert_eq!(str_at(&wb, s0, 2, 8), "Low");

    assert_eq!(str_at(&wb, s0, 0, 9), "Việt Nam");
    assert_eq!(str_at(&wb, s0, 1, 9), "Hoa Kỳ");
    assert_eq!(str_at(&wb, s0, 2, 9), "Khác");

    assert_eq!(str_at(&wb, s0, 0, 10), "Twelve");
    assert_eq!(val_at(&wb, s0, 1, 10), CellValue::Error(CellError::NA));
    assert_eq!(str_at(&wb, s0, 2, 10), "Two");

    assert_eq!(num_at(&wb, s0, 0, 11), 100.0);
    assert_eq!(num_at(&wb, s0, 1, 11), 50.0);
    assert_eq!(num_at(&wb, s0, 2, 11), 0.0);

    assert_eq!(str_at(&wb, s0, 0, 12), "A");
    assert_eq!(str_at(&wb, s0, 1, 12), "B");
    assert_eq!(str_at(&wb, s0, 2, 12), "C");
}

#[test]
fn regexmatch_scalar_and_array_pattern_error_precedence_match() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // Exact repro from #68-17: scalar invalid regex vs 1-elem array invalid regex on `{#DIV/0!, "a"}`
    set_formula(&mut wb, &mut calc, s0, 0, 0, r#"=REGEXMATCH({#DIV/0!, "a"}, "[bad")"#);
    set_formula(&mut wb, &mut calc, s0, 1, 0, r#"=REGEXMATCH({#DIV/0!, "a"}, {"[bad"})"#);
    // Error pattern scalar vs array
    set_formula(&mut wb, &mut calc, s0, 2, 0, r#"=REGEXMATCH({#DIV/0!, "a"}, #N/A)"#);
    set_formula(&mut wb, &mut calc, s0, 3, 0, r#"=REGEXMATCH({#DIV/0!, "a"}, {#N/A})"#);

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Value));
    assert_eq!(val_at(&wb, s0, 1, 0), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 1, 1), CellValue::Error(CellError::Value));

    assert_eq!(val_at(&wb, s0, 2, 0), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 2, 1), CellValue::Error(CellError::NA));
    assert_eq!(val_at(&wb, s0, 3, 0), CellValue::Error(CellError::Div0));
    assert_eq!(val_at(&wb, s0, 3, 1), CellValue::Error(CellError::NA));
}
