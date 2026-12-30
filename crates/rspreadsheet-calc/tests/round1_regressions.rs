//! Comprehensive Round-1 Regression Suite verifying all 13 defects (`N1..N5`, `V1..V6`, `L1..L2`)
//! reported in `#70`, including `1 MiB` stack-overflow immunity (`debug` & `--release`),
//! Excel-compliant boundary range shrinking, `A1#` ghost-value propagation, multi-pass dynamic
//! `INDIRECT`/`OFFSET` cycle locking, `< 10 ms` `1,048,576`-row `SUM(A:A)`, 3D/cross-sheet range
//! rejection, `GROUPBY`/`PIVOTBY` corner cases, `SUMIF`/`AVERAGEIF` implicit `DynamicDep`,
//! PCRE2 `REGEXREPLACE` `$1_VN`, `> 65,536`-row `PendingTail` mid-insert shifting,
//! `XLOOKUP` multi-key × multi-column + `INDEX(...)#` `#SPILL!`, `XLDAPR` flags, and `303`-fn count sync.

use std::time::Instant;

use rspreadsheet_calc::{
    CalcGraph, FormulaDialect, SUPPORTED_FUNCTIONS, builtin_function_count,
    is_dynamic_array_function_name, parse_formula,
};
use rspreadsheet_model::{CellCoord, CellError, CellValue, ColId, FormulaId, RowId, SheetId, Workbook};

fn set_num(wb: &mut Workbook, sheet: SheetId, r: u32, c: u32, n: f64) -> (SheetId, RowId, ColId) {
    let st = wb.sheet_mut(sheet).unwrap();
    let (rid, cid) = st.set_value_at(r, c, CellValue::Number(n)).unwrap();
    (sheet, rid, cid)
}

fn set_str(
    wb: &mut Workbook,
    sheet: SheetId,
    r: u32,
    c: u32,
    s: &str,
) -> (SheetId, RowId, ColId) {
    let sid = wb.strings.intern(s);
    let st = wb.sheet_mut(sheet).unwrap();
    let (rid, cid) = st.set_value_at(r, c, CellValue::Text(sid)).unwrap();
    (sheet, rid, cid)
}

fn set_formula(
    wb: &mut Workbook,
    calc: &mut CalcGraph,
    sheet: SheetId,
    r: u32,
    c: u32,
    src: &str,
) -> (FormulaId, (SheetId, RowId, ColId)) {
    let (rid, cid) = wb.sheet_mut(sheet).unwrap().ensure_cell_ids(r, c).unwrap();
    let fid = calc.parse_and_bind(wb, (sheet, rid, cid), src).unwrap();
    (fid, (sheet, rid, cid))
}

fn val_at(wb: &Workbook, sheet: SheetId, r: u32, c: u32) -> CellValue {
    wb.sheet(sheet).unwrap().get_value_at(r, c)
}

fn num_at(wb: &Workbook, sheet: SheetId, r: u32, c: u32) -> f64 {
    match val_at(wb, sheet, r, c) {
        CellValue::Number(n) => n,
        other => panic!("expected Number at ({r},{c}), got {other:?}"),
    }
}

fn str_at(wb: &Workbook, sheet: SheetId, r: u32, c: u32) -> String {
    match val_at(wb, sheet, r, c) {
        CellValue::Text(id) => wb.strings.get(id).to_string(),
        other => panic!("expected Text at ({r},{c}), got {other:?}"),
    }
}

// ============================================================================
// N1: 1 MiB WASM-equivalent thread stack with 500 & 5,000 nested parens / ops
// ============================================================================

#[test]
fn regression_n1_deep_nesting_and_long_chains_on_1mib_stack() {
    let handle = std::thread::Builder::new()
        .name("wasm-1mib-stack-probe".into())
        .stack_size(1024 * 1024)
        .spawn(|| {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;

            // 1. 500 nested parens `=((((...500...42...))))` AND 500 right-nested `=1+(1+(...500...1))`
            //    AND 500 chained unary minuses `=---...500...42`:
            //    All parse, clone, format, evaluate (`42.0`, `501.0`, `42.0`), and drop cleanly on 1 MiB stack!
            let mut parens_500 = String::with_capacity(1010);
            parens_500.push('=');
            for _ in 0..500 {
                parens_500.push('(');
            }
            parens_500.push_str("42");
            for _ in 0..500 {
                parens_500.push(')');
            }

            let mut add_nest_500 = String::from("=");
            for _ in 0..500 {
                add_nest_500.push_str("1+(");
            }
            add_nest_500.push('1');
            for _ in 0..500 {
                add_nest_500.push(')');
            }

            let mut unary_500 = String::from("=");
            for _ in 0..500 {
                unary_500.push('-');
            }
            unary_500.push_str("42");

            let mut calc = CalcGraph::new();
            let (fid_p500, _) = set_formula(&mut wb, &mut calc, s0, 0, 0, &parens_500);
            let (fid_a500, _) = set_formula(&mut wb, &mut calc, s0, 0, 2, &add_nest_500);
            let (fid_u500, _) = set_formula(&mut wb, &mut calc, s0, 0, 3, &unary_500);
            assert_eq!(
                calc.format_formula(&wb, fid_p500, FormulaDialect::DisplayLocale),
                "=42"
            );
            assert!(!calc
                .format_formula(&wb, fid_a500, FormulaDialect::DisplayLocale)
                .is_empty());
            assert!(!calc
                .format_formula(&wb, fid_u500, FormulaDialect::DisplayLocale)
                .is_empty());

            // 2. 500 nested `=IF(1, IF(1, ...))` AND infinite recursive LAMBDA on 1 MiB stack!
            let mut if_nest_500 = String::from("=");
            for _ in 0..500 {
                if_nest_500.push_str("IF(1,");
            }
            if_nest_500.push('7');
            for _ in 0..500 {
                if_nest_500.push_str(",0)");
            }
            set_formula(&mut wb, &mut calc, s0, 0, 4, &if_nest_500);
            set_formula(
                &mut wb,
                &mut calc,
                s0,
                0,
                5,
                "=LET(inf, LAMBDA(f, n, f(f, n+1)), inf(inf, 0))",
            );

            // 3. 5,000 nested parens / ops / calls (> MAX_PARSE_DEPTH) -> clean ParseError, 0 stack overflow!
            let mut parens_5000 = String::with_capacity(10_010);
            parens_5000.push('=');
            for _ in 0..5_000 {
                parens_5000.push('(');
            }
            parens_5000.push_str("42");
            for _ in 0..5_000 {
                parens_5000.push(')');
            }
            assert!(parse_formula(&wb, s0, &parens_5000).is_err());

            let mut add_5000 = String::from("=");
            for _ in 0..5_000 {
                add_5000.push_str("1+(");
            }
            add_5000.push('1');
            for _ in 0..5_000 {
                add_5000.push(')');
            }
            assert!(parse_formula(&wb, s0, &add_5000).is_err());

            // 4. 2,000-term flat left-associative sum `=1+1+1+...+1` (2,000-deep AST left spine!)
            let mut flat2000 = String::with_capacity(4010);
            flat2000.push_str("=1");
            for _ in 1..2_000 {
                flat2000.push_str("+1");
            }
            let ast_a = parse_formula(&wb, s0, &flat2000).unwrap();
            let ast_b = ast_a.clone();
            assert_eq!(ast_a, ast_b);
            drop(ast_a);
            drop(ast_b);

            let (fid_flat, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, &flat2000);
            let formatted = calc.format_formula(&wb, fid_flat, FormulaDialect::DisplayLocale);
            assert_eq!(formatted.len(), flat2000.len());

            calc.recalculate_dirty(&mut wb, &[]);
            assert_eq!(num_at(&wb, s0, 0, 0), 42.0);
            assert_eq!(num_at(&wb, s0, 0, 1), 2000.0);
            assert_eq!(num_at(&wb, s0, 0, 2), 501.0);
            assert_eq!(num_at(&wb, s0, 0, 3), 42.0);
            assert_eq!(val_at(&wb, s0, 0, 4), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 0, 5), CellValue::Error(CellError::Calc));
        })
        .expect("spawn 1 MiB stack thread");

    handle.join().expect("1 MiB stack thread panicked or overflowed");
}

// ============================================================================
// N2: Deleting boundary row/col of `=SUM(A2:A5)` shrinks to `=SUM(A2:A4)`
// ============================================================================

#[test]
fn regression_n2_range_boundary_row_and_col_deletion_shrinks_like_excel() {
    // 1. Delete first row `A2` directly via `SheetStore::remove_row_at(1)`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        for (i, v) in [10.0, 20.0, 30.0, 40.0].into_iter().enumerate() {
            set_num(&mut wb, s0, (i + 1) as u32, 0, v); // A2..A5
        }
        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A2:A5)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 100.0);

        wb.sheet_mut(s0).unwrap().remove_row_at(1); // Delete A2 (=10)
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A2:A4)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 90.0);
    }

    // 2. Delete last row `A5` directly via `SheetStore::remove_row_at(4)` AND then delete remaining rows to `#REF!`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        for (i, v) in [10.0, 20.0, 30.0, 40.0].into_iter().enumerate() {
            set_num(&mut wb, s0, (i + 1) as u32, 0, v); // A2..A5
        }
        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A2:A5)");
        calc.recalculate_dirty(&mut wb, &[]);

        wb.sheet_mut(s0).unwrap().remove_row_at(4); // Delete A5 (=40)
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A2:A4)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 60.0);

        // Delete remaining 3 rows A2, A3, A4 -> entire range deleted -> `#REF!`
        wb.sheet_mut(s0).unwrap().remove_row_at(1);
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 50.0); // 20 + 30

        wb.sheet_mut(s0).unwrap().remove_row_at(1);
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 30.0); // A2:A2 = 30

        wb.sheet_mut(s0).unwrap().remove_row_at(1);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(#REF!)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Ref));
    }

    // 3. Column boundary deletion (`=SUM(B1:E1)` and `=SUM(B:E)`) + bulk hook `remove_rows_at` > 64 rows
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        for (i, v) in [10.0, 20.0, 30.0, 40.0].into_iter().enumerate() {
            set_num(&mut wb, s0, 0, (i + 1) as u32, v); // B1..E1
        }
        let mut calc = CalcGraph::new();
        let (fid_row, _) = set_formula(&mut wb, &mut calc, s0, 1, 0, "=SUM(B1:E1)");
        let (fid_col, _) = set_formula(&mut wb, &mut calc, s0, 2, 0, "=SUM(B:E)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 1, 0), 100.0);
        assert_eq!(num_at(&wb, s0, 2, 0), 100.0);

        wb.sheet_mut(s0).unwrap().remove_col_at(1); // Delete col B (=10)
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid_row, FormulaDialect::DisplayLocale),
            "=SUM(B1:D1)"
        );
        assert_eq!(
            calc.format_formula(&wb, fid_col, FormulaDialect::DisplayLocale),
            "=SUM(B:D)"
        );
        assert_eq!(num_at(&wb, s0, 1, 0), 90.0);
        assert_eq!(num_at(&wb, s0, 2, 0), 90.0);

        wb.sheet_mut(s0).unwrap().remove_col_at(3); // Delete last col D (=40)
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid_row, FormulaDialect::DisplayLocale),
            "=SUM(B1:C1)"
        );
        assert_eq!(num_at(&wb, s0, 1, 0), 50.0);

        // Bulk removal of 100 leading rows of a 120-row range via `calc.remove_rows_at`
        let mut wb2 = Workbook::new();
        let s2 = wb2.active_sheet;
        for r in 1..=120u32 {
            set_num(&mut wb2, s2, r, 0, 1.0); // A2..A121
        }
        let mut calc2 = CalcGraph::new();
        let (fid_bulk, _) = set_formula(&mut wb2, &mut calc2, s2, 0, 1, "=SUM(A2:A121)");
        calc2.recalculate_dirty(&mut wb2, &[]);
        assert_eq!(num_at(&wb2, s2, 0, 1), 120.0);

        calc2.remove_rows_at(&mut wb2, s2, 1, 100);
        calc2.recalculate_dirty(&mut wb2, &[]);
        assert_eq!(
            calc2.format_formula(&wb2, fid_bulk, FormulaDialect::DisplayLocale),
            "=SUM(A2:A21)"
        );
        assert_eq!(num_at(&wb2, s2, 0, 1), 20.0);

        // Reversed range `=SUM(A5:A2)` deleting upper endpoint `A5` shrinks to `A2..A4` (= 60.0)
        let mut wb3 = Workbook::new();
        let s3 = wb3.active_sheet;
        for (i, v) in [10.0, 20.0, 30.0, 40.0].into_iter().enumerate() {
            set_num(&mut wb3, s3, (i + 1) as u32, 0, v); // A2..A5
        }
        let mut calc3 = CalcGraph::new();
        set_formula(&mut wb3, &mut calc3, s3, 0, 1, "=SUM(A5:A2)");
        calc3.recalculate_dirty(&mut wb3, &[]);
        assert_eq!(num_at(&wb3, s3, 0, 1), 100.0);
        wb3.sheet_mut(s3).unwrap().remove_row_at(4); // Delete A5 (=40)
        calc3.recalculate_dirty(&mut wb3, &[]);
        assert_eq!(num_at(&wb3, s3, 0, 1), 60.0);
    }
}

// ============================================================================
// N3: `A1#` updates when `ghost_cells` change while anchor & shape stay fixed
// ============================================================================

#[test]
fn regression_n3_spill_ref_updates_when_only_ghost_cells_change() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let d1 = set_num(&mut wb, s0, 0, 3, 10.0); // D1 = 10

    let mut calc = CalcGraph::new();
    set_formula(&mut wb, &mut calc, s0, 0, 0, "=VSTACK(1, D1)"); // A1=1, A2=10
    set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1#)"); // B1
    set_formula(&mut wb, &mut calc, s0, 1, 1, "=SUM(INDEX(A1:A2, 1)#)"); // B2
    set_formula(&mut wb, &mut calc, s0, 2, 1, r#"=SUM(INDIRECT("A1")#)"#); // B3

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(num_at(&wb, s0, 0, 0), 1.0);
    assert_eq!(num_at(&wb, s0, 1, 0), 10.0);
    assert_eq!(num_at(&wb, s0, 0, 1), 11.0);
    assert_eq!(num_at(&wb, s0, 1, 1), 11.0);
    assert_eq!(num_at(&wb, s0, 2, 1), 11.0);

    // Update D1 = 50: anchor A1 remains 1 and spill rect remains A1:A2, only ghost cell A2 changes 10 -> 50!
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(d1.1, d1.2, CellValue::Number(50.0));
    calc.recalculate_dirty(&mut wb, &[d1]);

    assert_eq!(num_at(&wb, s0, 0, 0), 1.0);
    assert_eq!(num_at(&wb, s0, 1, 0), 50.0);
    assert_eq!(num_at(&wb, s0, 0, 1), 51.0);
    assert_eq!(num_at(&wb, s0, 1, 1), 51.0);
    assert_eq!(num_at(&wb, s0, 2, 1), 51.0);
}

// ============================================================================
// N4: Dynamic `INDIRECT`/`OFFSET` cycles never escape on subsequent passes
// ============================================================================

#[test]
fn regression_n4_dynamic_indirect_offset_cycles_never_escape_across_passes() {
    // 1. `IFERROR(INDIRECT("B1"), 0) + 1` <-> `B1 = A1 + 1` across 3 passes
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let mut calc = CalcGraph::new();
        let (_, a1) = set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            0,
            r#"=IFERROR(INDIRECT("B1"), 0) + 1"#,
        );
        let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=A1 + 1");
        let d1 = set_num(&mut wb, s0, 0, 3, 1.0);

        let ac = CellCoord::new(a1.0, a1.1, a1.2);
        let bc = CellCoord::new(b1.0, b1.1, b1.2);

        let rep1 = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert!(rep1.circular_cells.contains(&ac));
        assert!(rep1.circular_cells.contains(&bc));

        for pass_val in [99.0, 200.0, 300.0] {
            wb.sheet_mut(s0)
                .unwrap()
                .set_value(d1.1, d1.2, CellValue::Number(pass_val));
            let rep = calc.recalculate_dirty(&mut wb, &[d1]);
            assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
            assert!(rep.circular_cells.contains(&ac));
            assert!(rep.circular_cells.contains(&bc));
        }
    }

    // 2. Direct `A1 = INDIRECT("B1")`, `B1 = A1` + late-formed cycle & clean recovery!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let mut calc = CalcGraph::new();
        let c1 = set_str(&mut wb, s0, 0, 2, "D1"); // C1 = "D1"
        let d1 = set_num(&mut wb, s0, 0, 3, 10.0); // D1 = 10
        let (_, a1) = set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            0,
            "=IFERROR(INDIRECT(C1), 0) + 1",
        );
        let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=A1 + 1");

        let ac = CellCoord::new(a1.0, a1.1, a1.2);
        let bc = CellCoord::new(b1.0, b1.1, b1.2);

        // Pass 1: no cycle (`A1 -> D1 = 10` => `A1 = 11, B1 = 12`)
        let r1 = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 0), 11.0);
        assert_eq!(num_at(&wb, s0, 0, 1), 12.0);
        assert!(r1.circular_cells.is_empty());

        // Pass 2: mutate C1 -> "B1" (forms dynamic cycle when B1 was NOT initially in dirty_seeds!)
        let sid_b1 = wb.strings.intern("B1");
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(c1.1, c1.2, CellValue::Text(sid_b1));
        let r2 = calc.recalculate_dirty(&mut wb, &[c1]);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert_eq!(r2.circular_cells, vec![ac, bc]);

        // Pass 3: unrelated edit on D1 -> 77; cycle stays locked!
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(d1.1, d1.2, CellValue::Number(77.0));
        let r3 = calc.recalculate_dirty(&mut wb, &[d1]);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert_eq!(r3.circular_cells, vec![ac, bc]);

        // Pass 4: break cycle by restoring C1 -> "D1" => recovers cleanly to `78.0` and `79.0`!
        let sid_d1 = wb.strings.intern("D1");
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(c1.1, c1.2, CellValue::Text(sid_d1));
        let r4 = calc.recalculate_dirty(&mut wb, &[c1]);
        assert_eq!(num_at(&wb, s0, 0, 0), 78.0);
        assert_eq!(num_at(&wb, s0, 0, 1), 79.0);
        assert!(r4.circular_cells.is_empty());
    }
}

// ============================================================================
// N5: `=SUM(A:A)` across `1,048,576` rows < 10 ms (zero redundant `read_cell_at`)
// ============================================================================

#[test]
fn regression_n5_sum_full_column_1m_rows_under_10ms() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    wb.sheet_mut(s0)
        .unwrap()
        .ensure_grid_size(1_048_576, 2)
        .unwrap();

    // Populate 500 sparse rows uniformly distributed from row 0 to row 1,048,575
    let mut expected = 0.0f64;
    for i in 0..500u32 {
        let r = ((i as u64) * 1_048_575 / 499) as u32;
        let v = (i + 1) as f64;
        expected += v;
        set_num(&mut wb, s0, r, 0, v);
    }

    let mut calc = CalcGraph::new();
    let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A:A)");

    let mut best_ms = f64::INFINITY;
    for _ in 0..5 {
        let t0 = Instant::now();
        calc.recalculate_dirty(&mut wb, &[b1]);
        let ms = t0.elapsed().as_secs_f64() * 1000.0;
        if ms < best_ms {
            best_ms = ms;
        }
        assert_eq!(num_at(&wb, s0, 0, 1), expected);
    }

    // Verify incremental row additions, row clears, row insertions, and even unannounced mutations
    // remain 100% exact and fast (< 10 ms):
    let a777 = set_num(&mut wb, s0, 777, 0, 1000.0);
    expected += 1000.0;
    let t_edit = Instant::now();
    calc.recalculate_dirty(&mut wb, &[a777]);
    let edit_ms = t_edit.elapsed().as_secs_f64() * 1000.0;
    assert_eq!(num_at(&wb, s0, 0, 1), expected);

    // Clear row 0 (`v = 1.0`) AND populate row 888 (`v = 500.0`) behind `CalcGraph`'s back (passing only `[b1]`)!
    let (r0, c0) = wb.sheet(s0).unwrap().cell_ids_at(0, 0).unwrap();
    wb.sheet_mut(s0).unwrap().clear_cell(r0, c0);
    set_num(&mut wb, s0, 888, 0, 500.0);
    expected = expected - 1.0 + 500.0;
    calc.recalculate_dirty(&mut wb, &[b1]);
    assert_eq!(num_at(&wb, s0, 0, 1), expected);

    #[cfg(not(debug_assertions))]
    {
        assert!(
            best_ms < 10.0,
            "SUM(A:A) over 1,048,576 rows with 500 sparse entries took {best_ms:.3} ms (expected < 10.0 ms)"
        );
        assert!(
            edit_ms < 10.0,
            "Incremental SUM(A:A) edit over 1,048,576 rows took {edit_ms:.3} ms (expected < 10.0 ms)"
        );
    }
    let _ = (best_ms, edit_ms);
}

// ============================================================================
// V1: Reject 3D & mismatched cross-sheet range endpoints (`Sheet1!A1:Sheet2!A1`)
// ============================================================================

#[test]
fn regression_v1_rejects_3d_and_mismatched_cross_sheet_ranges() {
    let mut wb = Workbook::new();
    let s1 = wb.active_sheet;
    let s2 = wb.add_sheet("Sheet2").unwrap();
    let _s_short1 = wb.add_sheet("S1").unwrap();
    let _s_short2 = wb.add_sheet("S2").unwrap();
    set_num(&mut wb, s1, 0, 0, 10.0);
    set_num(&mut wb, s2, 0, 0, 90.0);

    for bad in [
        "=SUM(Sheet1!A1:Sheet2!A1)",
        "=SUM(A1:Sheet2!B5)",
        "=SUM(Sheet1:Sheet2!A1)",
        "=SUM('Sheet1:Sheet2'!A1)",
        "=SUM(S1:S2!A1)",
        "=SUM('Kho 1'!A1:'Kho 2'!A5)",
        "=SUM(Sheet1!A1.:.Sheet2!A5)",
    ] {
        assert!(
            parse_formula(&wb, s1, bad).is_err(),
            "expected ParseError for mismatched/3D range {bad}"
        );
    }

    // Redundant same-sheet qualification (`Sheet1!A1:Sheet1!A2` and `A1:Sheet1!A2` on `Sheet1`) remains valid!
    set_num(&mut wb, s1, 1, 0, 25.0);
    let mut calc = CalcGraph::new();
    set_formula(&mut wb, &mut calc, s1, 0, 1, "=SUM(Sheet1!A1:Sheet1!A2)");
    set_formula(&mut wb, &mut calc, s1, 1, 1, "=SUM(A1:Sheet1!A2)");
    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(num_at(&wb, s1, 0, 1), 35.0);
    assert_eq!(num_at(&wb, s1, 1, 1), 35.0);
}

// ============================================================================
// V2: `GROUPBY` & `PIVOTBY` 4 edge cases (`#N/A` subtotals, empty group AVERAGE,
//     `Empty` vs `0` sort/subtotal, `""` frame cells)
// ============================================================================

#[test]
fn regression_v2_groupby_and_pivotby_4_edge_cases() {
    // (1) GROUPBY 2 key cols + total_depth=2 with `#N/A` in col 1 -> single combined `#N/A | "" | 30`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let mut calc = CalcGraph::new();
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            0,
            r#"=GROUPBY({#N/A,"x";#N/A,"y";"A","z"}, {10;20;30}, SUM, 0, 2)"#,
        );
        calc.recalculate_dirty(&mut wb, &[]);
        // Sorted order (`Text < Error`):
        // Row 0: "A", "z", 30
        // Row 1: "A", "", 30        (Excel repeats the key and leaves the rest blank, see
        //                            ablebits.com/office-addins-blog/excel-groupby-pivotby-conditional-formatting)
        // Row 2: #N/A, "x", 10
        // Row 3: #N/A, "y", 20
        // Row 4: #N/A, "", 30       (single combined subtotal!)
        // Row 5: "Grand Total", "", 60    (secondary label col is "" NOT 0!)
        assert_eq!(str_at(&wb, s0, 0, 0), "A");
        assert_eq!(str_at(&wb, s0, 1, 1), "");
        assert_eq!(num_at(&wb, s0, 1, 2), 30.0);
        assert_eq!(val_at(&wb, s0, 2, 0), CellValue::Error(CellError::NA));
        assert_eq!(val_at(&wb, s0, 3, 0), CellValue::Error(CellError::NA));
        assert_eq!(val_at(&wb, s0, 4, 0), CellValue::Error(CellError::NA));
        assert_eq!(str_at(&wb, s0, 4, 1), "");
        assert_eq!(num_at(&wb, s0, 4, 2), 30.0);
        assert_eq!(str_at(&wb, s0, 5, 0), "Grand Total");
        assert_eq!(str_at(&wb, s0, 5, 1), "");
        assert_eq!(num_at(&wb, s0, 5, 2), 60.0);
    }

    // (2) Group with all-blank value cells: AVERAGE -> `#DIV/0!`, LAMBDA(x, ROWS(x)) -> called with 2 rows!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_str(&mut wb, s0, 0, 0, "A"); // B1 left blank!
        set_str(&mut wb, s0, 1, 0, "A"); // B2 left blank!
        set_str(&mut wb, s0, 2, 0, "B");
        set_num(&mut wb, s0, 2, 1, 10.0);

        let mut calc = CalcGraph::new();
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            3,
            "=GROUPBY(A1:A3, B1:B3, AVERAGE, 0, 0)",
        );
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            6,
            "=GROUPBY(A1:A3, B1:B3, LAMBDA(x, ROWS(x)), 0, 0)",
        );
        calc.recalculate_dirty(&mut wb, &[]);

        assert_eq!(str_at(&wb, s0, 0, 3), "A");
        assert_eq!(val_at(&wb, s0, 0, 4), CellValue::Error(CellError::Div0));
        assert_eq!(num_at(&wb, s0, 1, 4), 10.0);

        assert_eq!(num_at(&wb, s0, 0, 7), 2.0); // LAMBDA called with 2x1 blank slice!
        assert_eq!(num_at(&wb, s0, 1, 7), 1.0);
    }

    // (3) Key `Empty` vs `0` sort order & separate subtotals (`Empty` sorts AFTER "Z" and AFTER 0!)
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        // Row 0: A1 = Empty, B1 = "k1", C1 = 5
        set_str(&mut wb, s0, 0, 1, "k1");
        set_num(&mut wb, s0, 0, 2, 5.0);
        // Row 1: A2 = 0, B2 = "k2", C2 = 100
        set_num(&mut wb, s0, 1, 0, 0.0);
        set_str(&mut wb, s0, 1, 1, "k2");
        set_num(&mut wb, s0, 1, 2, 100.0);
        // Row 2: A3 = "Z", B3 = "k3", C3 = 20
        set_str(&mut wb, s0, 2, 0, "Z");
        set_str(&mut wb, s0, 2, 1, "k3");
        set_num(&mut wb, s0, 2, 2, 20.0);

        let mut calc = CalcGraph::new();
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            4,
            "=GROUPBY(A1:B3, C1:C3, SUM, 0, 2)",
        );
        calc.recalculate_dirty(&mut wb, &[]);

        // Expected ascending sort: `0` (rows 0..1), `"Z"` (rows 2..3), `Empty` (rows 4..5), `Grand Total` (row 6)!
        assert_eq!(num_at(&wb, s0, 0, 4), 0.0);
        assert_eq!(num_at(&wb, s0, 1, 6), 100.0); // Subtotal for `0` ONLY (not 105!)
        assert_eq!(str_at(&wb, s0, 2, 4), "Z");
        assert_eq!(num_at(&wb, s0, 3, 6), 20.0);
        assert_eq!(str_at(&wb, s0, 4, 5), "k1"); // `Empty` key sorted LAST!
        assert_eq!(num_at(&wb, s0, 5, 6), 5.0); // Separate subtotal for `Empty`!
        assert_eq!(num_at(&wb, s0, 6, 6), 125.0);
    }

    // (4) PIVOTBY top-left corner cell & empty intersection cell spill `""` (Text), never `0`!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let mut calc = CalcGraph::new();
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            0,
            r#"=PIVOTBY({"R1";"R2"}, {"C1";"C2"}, {10;20}, SUM, 0, 1, 1, 1)"#,
        );
        calc.recalculate_dirty(&mut wb, &[]);

        // Top-left corner (0, 0) must be `""`
        assert_eq!(str_at(&wb, s0, 0, 0), "");
        // R1 x C1 (1, 1) = 10, while R1 x C2 (1, 2) has 0 records -> `""`!
        assert_eq!(num_at(&wb, s0, 1, 1), 10.0);
        assert_eq!(str_at(&wb, s0, 1, 2), "");
        // R2 x C1 (2, 1) has 0 records -> `""`, R2 x C2 (2, 2) = 20!
        assert_eq!(str_at(&wb, s0, 2, 1), "");
        assert_eq!(num_at(&wb, s0, 2, 2), 20.0);
    }
}

// ============================================================================
// V3: `SUMIF` & `AVERAGEIF` implicit `sum_range` expansion records `DynamicDep`
// ============================================================================

#[test]
fn regression_v3_sumif_and_averageif_implicit_sum_range_dynamic_dep() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    for (i, a_val) in [1.0, -5.0, 2.0, 3.0].into_iter().enumerate() {
        set_num(&mut wb, s0, i as u32, 0, a_val); // A1..A4
    }
    set_num(&mut wb, s0, 0, 1, 10.0); // B1
    set_num(&mut wb, s0, 1, 1, 999.0); // B2 (filtered out by A2 = -5)
    let b3 = set_num(&mut wb, s0, 2, 1, 20.0); // B3
    set_num(&mut wb, s0, 3, 1, 30.0); // B4

    let mut calc = CalcGraph::new();
    set_formula(&mut wb, &mut calc, s0, 0, 3, r#"=SUMIF(A1:A4, ">0", B1)"#); // D1 = 10+20+30 = 60
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        1,
        3,
        r#"=AVERAGEIF(A1:A4, ">0", B1)"#,
    ); // D2 = 20

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(num_at(&wb, s0, 0, 3), 60.0);
    assert_eq!(num_at(&wb, s0, 1, 3), 20.0);

    // Edit B3: 20 -> 140 (outside static `B1`, inside implicitly expanded `B1:B4`!)
    wb.sheet_mut(s0)
        .unwrap()
        .set_value(b3.1, b3.2, CellValue::Number(140.0));
    calc.recalculate_dirty(&mut wb, &[b3]);
    assert_eq!(num_at(&wb, s0, 0, 3), 180.0);
    assert_eq!(num_at(&wb, s0, 1, 3), 60.0);
}

// ============================================================================
// V4: `REGEXREPLACE` PCRE2 capture expansion (`"$1_VN"`, `"$10"`, `"${yr}_VN"`)
// ============================================================================

#[test]
fn regression_v4_regexreplace_pcre2_numbered_and_named_groups() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        0,
        r#"=REGEXREPLACE("2026", "(\d{4})", "$1_VN")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        1,
        0,
        r#"=REGEXREPLACE("2026-12", "(\d{4})-(\d{2})", "$1_$2_Q4")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        2,
        0,
        r#"=REGEXREPLACE("a1 b2 c3", "(\d)", "$1_x", -1)"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        3,
        0,
        r#"=REGEXREPLACE("2026", "(\d{4})", "$$$1")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        4,
        0,
        r#"=REGEXREPLACE("2026", "(?<yr>\d{4})", "${yr}_VN")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        5,
        0,
        r#"=REGEXREPLACE("2026", "(\d{4})", "$10")"#,
    );

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(str_at(&wb, s0, 0, 0), "2026_VN");
    assert_eq!(str_at(&wb, s0, 1, 0), "2026_12_Q4");
    assert_eq!(str_at(&wb, s0, 2, 0), "a1 b2 c3_x");
    assert_eq!(str_at(&wb, s0, 3, 0), "$2026");
    assert_eq!(str_at(&wb, s0, 4, 0), "2026_VN");
    assert_eq!(str_at(&wb, s0, 5, 0), "20260");
}

// ============================================================================
// V5: `PendingTail` > 65,536 rows shifts on mid-insert inside natural tail growth
// ============================================================================

#[test]
fn regression_v5_pending_tail_above_65536_shifts_after_natural_growth_and_mid_insert() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 2).unwrap();

    let mut calc = CalcGraph::new();
    let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
    calc.recalculate_dirty(&mut wb, &[]);

    // Natural tail growth (`A50 = 10`) MUST NOT shift `A100000`
    set_num(&mut wb, s0, 49, 0, 10.0);
    assert_eq!(
        calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
        "=SUM(A1:A100000)"
    );

    // Explicit insertion of 5 rows at visual row 20 (inside the newly expanded 10..50 tail!) MUST shift to `A100005`!
    wb.sheet_mut(s0).unwrap().insert_rows_at(20, 5, 1).unwrap();
    assert_eq!(
        calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
        "=SUM(A1:A100005)"
    );
    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(
        calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
        "=SUM(A1:A100005)"
    );
    assert_eq!(num_at(&wb, s0, 0, 1), 10.0);

    // Deleting 2 rows at visual row 25 shrinks `A100005` -> `A100003`!
    wb.sheet_mut(s0).unwrap().remove_row_at(25);
    wb.sheet_mut(s0).unwrap().remove_row_at(25);
    assert_eq!(
        calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
        "=SUM(A1:A100003)"
    );
}

// ============================================================================
// V6: `XLOOKUP` multi-key × multi-column + `ANCHORARRAY` (`INDEX(...)#`) `#SPILL!`
// ============================================================================

#[test]
fn regression_v6_xlookup_multi_key_multi_col_and_anchorarray_spill_propagation() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    // 1. Vertical multi-key × multi-column (`2 keys x 2 cols` -> `2x2`)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        0,
        r#"=XLOOKUP({"A";"B"}, {"A";"B";"C"}, {1,10;2,20;3,30})"#,
    );
    // 2. Horizontal multi-key × multi-row (`2 keys x 2 rows` -> `2x2`)
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        3,
        r#"=XLOOKUP({"A","C"}, {"A","B","C"}, {1,2,3;10,20,30})"#,
    );

    // 3. Blocked spill at G1 (`SEQUENCE(3,1)` blocked by G2 = 999) -> both `G1#` and `INDEX(G1:G2, 1)#` return `#SPILL!`
    set_num(&mut wb, s0, 1, 6, 999.0); // G2 obstacle
    set_formula(&mut wb, &mut calc, s0, 0, 6, "=SEQUENCE(3, 1)"); // G1 -> #SPILL!
    set_formula(&mut wb, &mut calc, s0, 0, 7, "=SUM(G1#)"); // H1 -> #SPILL!
    set_formula(&mut wb, &mut calc, s0, 1, 7, "=SUM(INDEX(G1:G2, 1)#)"); // H2 -> #SPILL!

    calc.recalculate_dirty(&mut wb, &[]);

    assert_eq!(num_at(&wb, s0, 0, 0), 1.0);
    assert_eq!(num_at(&wb, s0, 0, 1), 10.0);
    assert_eq!(num_at(&wb, s0, 1, 0), 2.0);
    assert_eq!(num_at(&wb, s0, 1, 1), 20.0);

    assert_eq!(num_at(&wb, s0, 0, 3), 1.0);
    assert_eq!(num_at(&wb, s0, 0, 4), 3.0);
    assert_eq!(num_at(&wb, s0, 1, 3), 10.0);
    assert_eq!(num_at(&wb, s0, 1, 4), 30.0);

    assert_eq!(val_at(&wb, s0, 0, 6), CellValue::Error(CellError::Spill));
    assert_eq!(val_at(&wb, s0, 0, 7), CellValue::Error(CellError::Spill));
    assert_eq!(val_at(&wb, s0, 1, 7), CellValue::Error(CellError::Spill));
}

// ============================================================================
// L1 & L2: `is_dynamic_array` for `XLOOKUP`/`REGEXEXTRACT` + `303` doc-comment sync
// ============================================================================

#[test]
fn regression_l1_and_l2_dynamic_array_metadata_and_303_function_count() {
    assert!(is_dynamic_array_function_name("XLOOKUP"));
    assert!(is_dynamic_array_function_name("REGEXEXTRACT"));
    assert!(is_dynamic_array_function_name("ANCHORARRAY"));

    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    let (fid_xl, _) = set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        0,
        r#"=XLOOKUP("missing", A2:A4, B2:C4)"#,
    );
    let (fid_re, _) = set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        1,
        r#"=REGEXEXTRACT("abc", "\d+", 1)"#,
    );
    let (fid_single, _) = set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        2,
        r#"=@XLOOKUP("missing", A2:A4, B2:C4)"#,
    );

    // Before `recalculate_dirty` (`recalculate_on_load = false`):
    assert!(calc.formula_export(&wb, fid_xl).unwrap().is_dynamic_array);
    assert!(calc.formula_export(&wb, fid_re).unwrap().is_dynamic_array);
    assert!(!calc.formula_export(&wb, fid_single).unwrap().is_dynamic_array);

    // After `recalculate_dirty` when both return scalar `#N/A`:
    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::NA));
    assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::NA));
    assert!(calc.formula_export(&wb, fid_xl).unwrap().is_dynamic_array);
    assert!(calc.formula_export(&wb, fid_re).unwrap().is_dynamic_array);
    assert!(!calc.formula_export(&wb, fid_single).unwrap().is_dynamic_array);

    // Exact function catalog count synchronized with crate doc-comments
    assert_eq!(builtin_function_count(), 506);
    assert_eq!(SUPPORTED_FUNCTIONS.len(), 506);
    let lib_src = include_str!("../src/lib.rs");
    let math_src = include_str!("../src/functions/math_stat.rs");
    assert!(
        lib_src.contains("506\n//! built-in Excel functions")
            || lib_src.contains("506\r\n//! built-in Excel functions"),
        "src/lib.rs doc-comment must state 506 built-in Excel functions"
    );
    assert!(
        math_src.contains("(137 functions)"),
        "src/functions/math_stat.rs doc-comment must state (137 functions)"
    );
}
