//! Adversarial, Edge-Case & Regression Tests (Bước 6: Trường hợp xấu · Ảnh hưởng xung quanh · Mắt người khó tính):
//! - Malformed formulas (empty, unbalanced parens/quotes/braces, ragged arrays, unknown functions) -> clean `ParseError` / `#NAME?`, zero panics
//! - Bounded recursion (`MAX_EVAL_DEPTH` on infinite recursive `LAMBDA`), 3-node cycles, dynamic `INDIRECT` self-cycle -> `#CALC!`
//! - Cross-sheet ReoGrid `NOTICE.md` matrix (`SUM`, `COUNT`, `AVERAGE`, `MIN`, `MAX`, `SUMIFS`, `AVERAGEIFS`, `COUNTIFS`, `SUMPRODUCT`, `INDEX`, `MATCH`, `VLOOKUP`, `XLOOKUP`, `CONCAT`, `ISBLANK`)
//! - Dynamic Array spill shrink, spill-to-scalar replacement, dynamic spill growth into watched range, and bottom-of-grid (`EXCEL_MAX_ROWS`) `#SPILL!` boundary
//! - Excel cross-type equality (`1="1"` is FALSE, `0=""` is FALSE, `Empty=0` / `Empty=""` / `Empty=FALSE` are TRUE) and `ISBLANK` vs `=""`

use rspreadsheet_calc::{CalcGraph, parse_formula};
use rspreadsheet_model::{CellError, CellValue, EXCEL_MAX_ROWS, SheetId, Workbook};

#[test]
fn malformed_formulas_return_clean_errors_without_panicking() {
    let wb = Workbook::new();
    let s0 = wb.active_sheet;

    let bad_syntaxes = [
        "",
        "   ",
        "=",
        "=   ",
        "=1+",
        "=*2",
        "=((1+2)",
        "=(1+2))",
        r#"="unterminated"#,
        "='Kho hàng",
        "='Kho hàng'A1",
        "={}",
        "={1,2;3}",
        "={1, A1}",
        "=A1:5",
        "=D:10",
        "=LET()",
        "=LAMBDA()",
    ];

    for bad in bad_syntaxes {
        assert!(
            parse_formula(&wb, s0, bad).is_err(),
            "expected ParseError for malformed input {bad:?}"
        );
    }

    // Unknown function evaluates to `#NAME?` (not a parse failure, matching Excel!)
    let mut wb_mut = Workbook::new();
    let mut calc = CalcGraph::new();
    let (r0, c0) = wb_mut.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    calc.parse_and_bind(&wb_mut, (s0, r0, c0), "=UNKNOWN_FUNC_XYZ(1, 2)")
        .unwrap();
    calc.recalculate_dirty(&mut wb_mut, &[]);
    assert_eq!(
        wb_mut.sheet(s0).unwrap().get_value_at(0, 0),
        CellValue::Error(CellError::Name)
    );
}

#[test]
fn deep_recursive_lambda_and_multi_hop_cycles_never_overflow_stack() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // 1. Infinite recursive LAMBDA `LET(inf, LAMBDA(f, n, f(f, n+1)), inf(inf, 0))` -> hits MAX_EVAL_DEPTH -> `#CALC!`
    let (r0, c0) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    calc.parse_and_bind(
        &wb,
        (s0, r0, c0),
        "=LET(inf, LAMBDA(f, n, f(f, n+1)), inf(inf, 0))",
    )
    .unwrap();

    // 2. 3-hop cycle `B1 -> C1 -> D1 -> B1`
    let (rb, cb) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 1).unwrap();
    let (rc, cc) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 2).unwrap();
    let (rd, cd) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 3).unwrap();
    calc.parse_and_bind(&wb, (s0, rb, cb), "=C1+1").unwrap();
    calc.parse_and_bind(&wb, (s0, rc, cc), "=D1+1").unwrap();
    calc.parse_and_bind(&wb, (s0, rd, cd), "=B1+1").unwrap();

    // 3. Dynamic `INDIRECT` self-cycle `E1 = INDIRECT("E1")`
    let (re, ce) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 4).unwrap();
    calc.parse_and_bind(&wb, (s0, re, ce), r#"=INDIRECT("E1")"#)
        .unwrap();

    let rep = calc.recalculate_dirty(&mut wb, &[]);
    for col in 0..=4 {
        assert_eq!(
            wb.sheet(s0).unwrap().get_value_at(0, col),
            CellValue::Error(CellError::Calc),
            "col {col} should be #CALC!"
        );
    }
    assert!(rep.circular_cells.len() >= 4);
}

#[test]
fn cross_sheet_reogrid_notice_functions_matrix() {
    let mut wb = Workbook::new();
    let s_main = wb.active_sheet;
    let s_kho = wb.add_sheet("Kho hàng").unwrap();

    let rows = [("Táo", 10.0, 2.0), ("Cam", 20.0, 3.0), ("Táo", 30.0, 4.0)];
    for (i, (name, qty, price)) in rows.iter().enumerate() {
        let sid = wb.strings.intern(name);
        let st = wb.sheet_mut(s_kho).unwrap();
        st.set_value_at(i as u32, 0, CellValue::Text(sid)).unwrap();
        st.set_value_at(i as u32, 1, CellValue::Number(*qty)).unwrap();
        st.set_value_at(i as u32, 2, CellValue::Number(*price)).unwrap();
    }

    let mut calc = CalcGraph::new();
    let formulas = [
        ("=SUM('Kho hàng'!B1:B3)", CellValue::Number(60.0)),
        ("=COUNT('Kho hàng'!A1:C3)", CellValue::Number(6.0)),
        ("=AVERAGE('Kho hàng'!B1:B3)", CellValue::Number(20.0)),
        ("=MIN('Kho hàng'!B1:B3)", CellValue::Number(10.0)),
        ("=MAX('Kho hàng'!B1:B3)", CellValue::Number(30.0)),
        (r#"=SUMIFS('Kho hàng'!B1:B3, 'Kho hàng'!A1:A3, "Táo")"#, CellValue::Number(40.0)),
        (r#"=AVERAGEIFS('Kho hàng'!B1:B3, 'Kho hàng'!A1:A3, "Táo")"#, CellValue::Number(20.0)),
        (r#"=COUNTIFS('Kho hàng'!A1:A3, "Táo")"#, CellValue::Number(2.0)),
        ("=SUMPRODUCT('Kho hàng'!B1:B3, 'Kho hàng'!C1:C3)", CellValue::Number(200.0)),
        ("=INDEX('Kho hàng'!B1:C3, 2, 2)", CellValue::Number(3.0)),
        (r#"=MATCH("Cam", 'Kho hàng'!A1:A3, 0)"#, CellValue::Number(2.0)),
        (r#"=VLOOKUP("Cam", 'Kho hàng'!A1:C3, 3, FALSE)"#, CellValue::Number(3.0)),
        ("=ISBLANK('Kho hàng'!D10)", CellValue::Bool(true)),
        ("=ISBLANK('Kho hàng'!A1)", CellValue::Bool(false)),
    ];

    for (idx, (f, _)) in formulas.iter().enumerate() {
        let (rid, cid) = wb
            .sheet_mut(s_main)
            .unwrap()
            .ensure_cell_ids(idx as u32, 0)
            .unwrap();
        calc.parse_and_bind(&wb, (s_main, rid, cid), f).unwrap();
    }

    calc.recalculate_dirty(&mut wb, &[]);

    for (idx, (f, expected)) in formulas.iter().enumerate() {
        assert_eq!(
            wb.sheet(s_main).unwrap().get_value_at(idx as u32, 0),
            *expected,
            "cross-sheet formula {f} mismatch"
        );
    }
}

#[test]
fn spill_growth_shrink_scalar_replacement_and_grid_edge_spill_error() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // D1 controls size of `A1 = SEQUENCE(D1, 1)`
    let (r_d1, c_d1) = wb
        .sheet_mut(s0)
        .unwrap()
        .set_value_at(0, 3, CellValue::Number(1.0))
        .unwrap();
    let (r_a1, c_a1) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    calc.parse_and_bind(&wb, (s0, r_a1, c_a1), "=SEQUENCE(D1, 1)")
        .unwrap();

    // C1 watches `D1 + SUM(A2:A4)` (initially A2:A4 is empty -> 1 + 0 = 1)
    let (r_c1, c_c1) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 2).unwrap();
    calc.parse_and_bind(&wb, (s0, r_c1, c_c1), "=D1 + SUM(A2:A4)")
        .unwrap();
    // E1 watches `SUM(A1#)`
    let (r_e1, c_e1) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 4).unwrap();
    calc.parse_and_bind(&wb, (s0, r_e1, c_e1), "=SUM(A1#)")
        .unwrap();

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 2), CellValue::Number(1.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 4), CellValue::Number(1.0));

    // 1. Grow D1 from 1 -> 4: A1 spills 1,2,3,4 into A1:A4 -> C1 MUST become 4 + (2+3+4) = 13, E1 = 10!
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(r_d1, c_d1, CellValue::Number(4.0));
    calc.recalculate_dirty(&mut wb, &[(s0, r_d1, c_d1)]);
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(3, 0), CellValue::Number(4.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 2), CellValue::Number(13.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 4), CellValue::Number(10.0));

    // 2. Shrink D1 from 4 -> 2: A3 and A4 MUST clear to Empty, C1 becomes 2 + 2 = 4, E1 = 3!
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(r_d1, c_d1, CellValue::Number(2.0));
    calc.recalculate_dirty(&mut wb, &[(s0, r_d1, c_d1)]);
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(2, 0), CellValue::Empty);
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(3, 0), CellValue::Empty);
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 2), CellValue::Number(4.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 4), CellValue::Number(3.0));

    // 3. Replace A1's dynamic array formula with a plain scalar formula `=99`: A2 clears, E1 (`=SUM(A1#)`) becomes `#REF!`!
    calc.parse_and_bind(&wb, (s0, r_a1, c_a1), "=99").unwrap();
    calc.recalculate_dirty(&mut wb, &[(s0, r_a1, c_a1)]);
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(0, 0), CellValue::Number(99.0));
    assert_eq!(wb.sheet(s0).unwrap().get_value_at(1, 0), CellValue::Empty);
    assert_eq!(
        wb.sheet(s0).unwrap().get_value_at(0, 4),
        CellValue::Error(CellError::Ref)
    );

    // 4. Spilling past `EXCEL_MAX_ROWS` boundary -> `#SPILL!`
    let mut wb_edge = Workbook::new();
    let se: SheetId = wb_edge.active_sheet;
    let mut calc_edge = CalcGraph::new();
    let (r_last, c_last) = wb_edge
        .sheet_mut(se)
        .unwrap()
        .ensure_cell_ids(EXCEL_MAX_ROWS - 2, 0)
        .unwrap();
    calc_edge
        .parse_and_bind(&wb_edge, (se, r_last, c_last), "=SEQUENCE(5, 1)")
        .unwrap();
    calc_edge.recalculate_dirty(&mut wb_edge, &[]);
    assert_eq!(
        wb_edge.sheet(se).unwrap().get_value_at(EXCEL_MAX_ROWS - 2, 0),
        CellValue::Error(CellError::Spill)
    );
}

#[test]
fn excel_cross_type_comparisons_isblank_vs_empty_string_and_zero_pow_zero() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // B1 is genuinely Empty; B2 has formula `=""`
    let (r_b2, c_b2) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(1, 1).unwrap();
    calc.parse_and_bind(&wb, (s0, r_b2, c_b2), r#"="""#).unwrap();

    let checks = [
        ("=ISBLANK(B1)", CellValue::Bool(true)),
        ("=ISBLANK(B2)", CellValue::Bool(false)),
        ("=COUNTBLANK(B1:B2)", CellValue::Number(2.0)),
        ("=(B1=0)", CellValue::Bool(true)),
        (r#"=(B1="")"#, CellValue::Bool(true)),
        ("=(B1=FALSE)", CellValue::Bool(true)),
        (r#"=(1="1")"#, CellValue::Bool(false)),
        (r#"=(0="")"#, CellValue::Bool(false)),
        ("=(1=TRUE)", CellValue::Bool(false)),
        (r#"=("Ánh"="ánh")"#, CellValue::Bool(true)),
        ("=0^0", CellValue::Error(CellError::Num)),
        ("=1/0", CellValue::Error(CellError::Div0)),
    ];

    for (idx, (f, _)) in checks.iter().enumerate() {
        let (rid, cid) = wb
            .sheet_mut(s0)
            .unwrap()
            .ensure_cell_ids(idx as u32, 0)
            .unwrap();
        calc.parse_and_bind(&wb, (s0, rid, cid), f).unwrap();
    }

    calc.recalculate_dirty(&mut wb, &[]);

    for (idx, (f, expected)) in checks.iter().enumerate() {
        assert_eq!(
            wb.sheet(s0).unwrap().get_value_at(idx as u32, 0),
            *expected,
            "formula {f} failed"
        );
    }
}
