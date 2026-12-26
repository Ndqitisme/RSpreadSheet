//! Round-2 Heavy Regression Suite verifying all 6 defects (`N1`, `N2`, `N3`, `N4`, `V4`, `V5`)
//! reported in `#142`:
//! - `N1`: 64- and 200-level nested `LET` & `LAMBDA` + 1,000- and 2,000-row linear running-balance
//!   chains on a hard-locked `1 MiB` thread stack (`debug` & `--release`), zero stack overflow, zero false `#CALC!`.
//! - `N2`: Direct `SheetStore::remove_row_at` of 80+ rows on `=SUM(A2:A151)` (`-> =SUM(A2:A71)` = `70.0`)
//!   and head deletion on sparse 2-row `=SUM(A2:A100000)` (`-> =SUM(A2:A99999)` = `0.0`, never `#REF!`).
//! - `N3`: Multi-hop (`>= 2` hops) non-volatile chains feeding volatile `INDIRECT("A1")#`, `INDIRECT("A1")`,
//!   and `OFFSET(A1, 0, 0)` (plus interleaved volatile -> multi-hop static -> volatile chains).
//! - `N4`: `IFERROR`-wrapped circular references with external dirty inputs (`=IFERROR(B1, 0) + D1`)
//!   stay locked in `#CALC!` (`circular_cells = [A1, B1]`) across arbitrary edits and recover cleanly when broken.
//! - `V4`: `REGEXREPLACE` PCRE2 `$<name>` named capture group expansion and literal preservation on unclosed/invalid names.
//! - `V5`: `PendingTail` shrinks accurately when deleting newly naturally-expanded trailing rows (`A50 = 10` then delete row 50 -> `A1:A99999`).

use rspreadsheet_calc::{CalcGraph, FormulaDialect, parse_formula};
use rspreadsheet_model::{CellCoord, CellError, CellValue, ColId, FormulaId, RowId, SheetId, Workbook};

fn set_num(wb: &mut Workbook, sheet: SheetId, r: u32, c: u32, n: f64) -> (SheetId, RowId, ColId) {
    let st = wb.sheet_mut(sheet).unwrap();
    let (rid, cid) = st.set_value_at(r, c, CellValue::Number(n)).unwrap();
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

fn build_nested_let(levels: usize) -> String {
    let mut s = String::from("=");
    for i in 0..levels {
        if i == 0 {
            s.push_str("LET(v0, 1, ");
        } else {
            s.push_str(&format!("LET(v{i}, v{} + 1, ", i - 1));
        }
    }
    s.push_str(&format!("v{}", levels - 1));
    for _ in 0..levels {
        s.push(')');
    }
    s
}

fn build_curried_lambda(levels: usize) -> String {
    let mut s = String::from("=");
    for i in 0..levels {
        s.push_str(&format!("LAMBDA(p{i}, "));
    }
    s.push_str(&format!("p0 + p{}", levels - 1));
    for _ in 0..levels {
        s.push(')');
    }
    for _ in 0..levels {
        s.push_str("(1)");
    }
    s
}

fn build_inside_invoked_lambda(levels: usize) -> String {
    let mut s = String::from("=");
    for i in 0..levels {
        s.push_str(&format!("LAMBDA(p{i}, "));
    }
    s.push_str(&format!("p0 + p{}", levels - 1));
    for _ in 0..levels {
        s.push_str(")(1)");
    }
    s
}

// ============================================================================
// N1: 64 & 200 nested LET/LAMBDA + 1,000 & 2,000 linear chains on 1 MiB stack
// ============================================================================

#[test]
fn regression_n1_let_lambda_64_and_200_and_linear_chains_1000_2000_on_1mib_stack() {
    let handle = std::thread::Builder::new()
        .name("wasm-1mib-r2-n1".into())
        .stack_size(1024 * 1024)
        .spawn(|| {
            // Part 1a: 64 and 200 nested `LET` and `LAMBDA` parse, format, evaluate, and drop on 1 MiB stack!
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            let mut calc = CalcGraph::new();

            let let_64 = build_nested_let(64);
            let let_200 = build_nested_let(200);
            let lam_curried_64 = build_curried_lambda(64);
            let lam_inside_64 = build_inside_invoked_lambda(64);
            let lam_curried_200 = build_curried_lambda(200);
            let lam_inside_200 = build_inside_invoked_lambda(200);

            let (fid_l64, _) = set_formula(&mut wb, &mut calc, s0, 0, 0, &let_64);
            let (fid_l200, _) = set_formula(&mut wb, &mut calc, s0, 1, 0, &let_200);
            let (fid_lc64, _) = set_formula(&mut wb, &mut calc, s0, 2, 0, &lam_curried_64);
            let (fid_li64, _) = set_formula(&mut wb, &mut calc, s0, 3, 0, &lam_inside_64);
            let (fid_lc200, _) = set_formula(&mut wb, &mut calc, s0, 4, 0, &lam_curried_200);
            let (fid_li200, _) = set_formula(&mut wb, &mut calc, s0, 5, 0, &lam_inside_200);

            for fid in [fid_l64, fid_l200, fid_lc64, fid_li64, fid_lc200, fid_li200] {
                assert!(!calc
                    .format_formula(&wb, fid, FormulaDialect::DisplayLocale)
                    .is_empty());
                assert!(!calc
                    .format_formula(&wb, fid, FormulaDialect::OpenXmlXlfn)
                    .is_empty());
            }

            // Exceeding MAX_PARSE_DEPTH (1,100 nested LET / LAMBDA) returns clean ParseError without stack overflow!
            let let_1100 = build_nested_let(1100);
            let lam_1100 = build_curried_lambda(1100);
            assert!(parse_formula(&wb, s0, &let_1100).is_err());
            assert!(parse_formula(&wb, s0, &lam_1100).is_err());

            let rep_lex = calc.recalculate_dirty(&mut wb, &[]);
            assert!(rep_lex.circular_cells.is_empty());
            assert_eq!(num_at(&wb, s0, 0, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 1, 0), 200.0);
            assert_eq!(num_at(&wb, s0, 2, 0), 2.0);
            assert_eq!(num_at(&wb, s0, 3, 0), 2.0);
            assert_eq!(num_at(&wb, s0, 4, 0), 2.0);
            assert_eq!(num_at(&wb, s0, 5, 0), 2.0);

            // Part 1b: 1,000-row (`A1..A1000`) and 2,000-row (`B1..B2000`) running-balance linear chains!
            let mut wb_chain = Workbook::new();
            let sc = wb_chain.active_sheet;
            let mut calc_chain = CalcGraph::new();

            let a1 = set_num(&mut wb_chain, sc, 0, 0, 1.0);
            for r in 1..1_000u32 {
                let f = format!("=A{}+1", r);
                set_formula(&mut wb_chain, &mut calc_chain, sc, r, 0, &f);
            }

            set_num(&mut wb_chain, sc, 0, 1, 1.0);
            for r in 1..2_000u32 {
                let f = format!("=SUM(B{}, 1)", r);
                set_formula(&mut wb_chain, &mut calc_chain, sc, r, 1, &f);
            }

            let rep_chain = calc_chain.recalculate_all(&mut wb_chain);
            assert!(
                rep_chain.circular_cells.is_empty(),
                "expected 0 circular cells on acyclic chains, got {:?}",
                rep_chain.circular_cells
            );
            assert_eq!(num_at(&wb_chain, sc, 499, 0), 500.0);
            assert_eq!(num_at(&wb_chain, sc, 999, 0), 1000.0);
            assert_eq!(num_at(&wb_chain, sc, 1999, 1), 2000.0);

            // Incremental update at root `A1 = 101` propagates cleanly through all 1,000 rows!
            wb_chain
                .sheet_mut(sc)
                .unwrap()
                .set_value(a1.1, a1.2, CellValue::Number(101.0));
            let rep_inc = calc_chain.recalculate_dirty(&mut wb_chain, &[a1]);
            assert!(rep_inc.circular_cells.is_empty());
            assert_eq!(num_at(&wb_chain, sc, 999, 0), 1100.0);
        })
        .expect("spawn 1 MiB stack thread");

    handle
        .join()
        .expect("1 MiB stack thread overflowed or panicked");
}

// ============================================================================
// N2: Direct `SheetStore::remove_row_at` > 64 rows & sparse `PendingTail` head
// ============================================================================

#[test]
fn regression_n2_direct_remove_80_rows_and_sparse_pending_tail_head_removal() {
    // 2a-1: 150-row range `=SUM(A2:A151)`, delete 80 leading rows directly via `SheetStore::remove_row_at(1)`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        for r in 1..=150u32 {
            set_num(&mut wb, s0, r, 0, 1.0); // A2..A151 = 1.0
        }
        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A2:A151)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 150.0);

        for _ in 0..80 {
            wb.sheet_mut(s0).unwrap().remove_row_at(1);
        }
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A2:A71)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A2:A71)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 70.0);

        // Delete remaining 70 rows directly -> turns into `=SUM(#REF!)`
        for _ in 0..70 {
            wb.sheet_mut(s0).unwrap().remove_row_at(1);
        }
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(#REF!)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Ref));
    }

    // 2a-2: Huge > 4,096-row materialized range `=SUM(A2:A5001)` deleting 2,500 rows directly
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        for r in 1..=5_000u32 {
            set_num(&mut wb, s0, r, 0, 1.0); // A2..A5001
        }
        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A2:A5001)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 5000.0);

        for _ in 0..2_500 {
            wb.sheet_mut(s0).unwrap().remove_row_at(1);
        }
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A2:A2501)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 2500.0);
    }

    // 2b: Sparse sheet with ONLY 2 materialized rows (`A1, A2`) and `=SUM(A2:A100000)` + reversed `=SUM(A100000:A2)`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(2, 3).unwrap(); // Only 2 rows: A1, A2!
        set_num(&mut wb, s0, 1, 0, 42.0); // A2 = 42.0
        assert_eq!(wb.sheet(s0).unwrap().rows.len(), 2);

        let mut calc = CalcGraph::new();
        let (fid_fwd, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A2:A100000)");
        let (fid_rev, _) = set_formula(&mut wb, &mut calc, s0, 0, 2, "=SUM(A100000:A2)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(wb.sheet(s0).unwrap().rows.len(), 2);
        assert_eq!(num_at(&wb, s0, 0, 1), 42.0);
        assert_eq!(num_at(&wb, s0, 0, 2), 42.0);

        // Directly delete row 1 (`A2`), killing the sole materialized witness row while 99,998 virtual rows remain!
        wb.sheet_mut(s0).unwrap().remove_row_at(1);
        assert_eq!(
            calc.format_formula(&wb, fid_fwd, FormulaDialect::DisplayLocale),
            "=SUM(A2:A99999)"
        );
        assert_eq!(
            calc.format_formula(&wb, fid_rev, FormulaDialect::DisplayLocale),
            "=SUM(A2:A99999)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid_fwd, FormulaDialect::DisplayLocale),
            "=SUM(A2:A99999)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 0.0);
        assert_eq!(num_at(&wb, s0, 0, 2), 0.0);
    }
}

// ============================================================================
// N3: Multi-hop (`>= 2` hops) chains feeding volatile `INDIRECT`/`OFFSET`/`#`
// ============================================================================

#[test]
fn regression_n3_multi_hop_chains_update_volatile_indirect_offset_and_spill_immediately() {
    // 1. Exact 2-hop chain `D1 -> C1 (=D1) -> A1 (=VSTACK(C1, 1))`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let d1 = set_num(&mut wb, s0, 0, 3, 10.0); // D1 = 10

        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 2, "=D1"); // C1 = D1
        set_formula(&mut wb, &mut calc, s0, 0, 0, "=VSTACK(C1, 1)"); // A1=10, A2=1
        set_formula(&mut wb, &mut calc, s0, 0, 4, "=SUM(A1#)"); // E1
        set_formula(&mut wb, &mut calc, s0, 1, 4, r#"=SUM(INDIRECT("A1")#)"#); // E2
        set_formula(&mut wb, &mut calc, s0, 2, 4, r#"=INDIRECT("A1")"#); // E3
        set_formula(&mut wb, &mut calc, s0, 3, 4, "=OFFSET(A1, 0, 0)"); // E4

        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 4), 11.0);
        assert_eq!(num_at(&wb, s0, 1, 4), 11.0);
        assert_eq!(num_at(&wb, s0, 2, 4), 10.0);
        assert_eq!(num_at(&wb, s0, 3, 4), 10.0);

        // Edit D1: 10 -> 50 (only anchor A1 changes 10 -> 50; ghost A2=1 & spill shape stay unchanged!)
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(d1.1, d1.2, CellValue::Number(50.0));
        calc.recalculate_dirty(&mut wb, &[d1]);

        assert_eq!(num_at(&wb, s0, 0, 0), 50.0);
        assert_eq!(num_at(&wb, s0, 1, 0), 1.0);
        assert_eq!(num_at(&wb, s0, 0, 4), 51.0);
        assert_eq!(num_at(&wb, s0, 1, 4), 51.0);
        assert_eq!(num_at(&wb, s0, 2, 4), 50.0);
        assert_eq!(num_at(&wb, s0, 3, 4), 50.0);
    }

    // 2. Interleaved chain `D1 -> V1 (=INDIRECT("D1")) -> C1 (=V1+2) -> A1 (=VSTACK(C1, 1)) -> V2 (=SUM(INDIRECT("A1")#))`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let d1 = set_num(&mut wb, s0, 0, 3, 10.0);
        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 5, r#"=SUM(INDIRECT("A1")#)"#); // F1 (registered before V1!)
        set_formula(&mut wb, &mut calc, s0, 1, 5, r#"=INDIRECT("A1")"#); // F2
        set_formula(&mut wb, &mut calc, s0, 0, 1, r#"=INDIRECT("D1")"#); // B1 = V1
        set_formula(&mut wb, &mut calc, s0, 0, 2, "=B1+2"); // C1
        set_formula(&mut wb, &mut calc, s0, 0, 0, "=VSTACK(C1, 1)"); // A1..A2

        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 5), 13.0);
        assert_eq!(num_at(&wb, s0, 1, 5), 12.0);

        wb.sheet_mut(s0)
            .unwrap()
            .set_value(d1.1, d1.2, CellValue::Number(50.0));
        calc.recalculate_dirty(&mut wb, &[d1]);
        assert_eq!(num_at(&wb, s0, 0, 5), 53.0);
        assert_eq!(num_at(&wb, s0, 1, 5), 52.0);
    }
}

// ============================================================================
// N4: `IFERROR`-wrapped cycle + external dirty input `D1` never escapes `#CALC!`
// ============================================================================

#[test]
fn regression_n4_iferror_wrapped_cycle_with_external_dirty_input_never_escapes() {
    // 1. Exact `A1 = =IFERROR(B1, 0) + D1`, `B1 = =A1 + 1` across 3 turns + clean recovery on break
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let d1 = set_num(&mut wb, s0, 0, 3, 1.0); // D1 = 1
        let mut calc = CalcGraph::new();
        let (_, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=IFERROR(B1, 0) + D1");
        let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=A1 + 1");

        let mut expected_circ = vec![
            CellCoord::new(a1.0, a1.1, a1.2),
            CellCoord::new(b1.0, b1.1, b1.2),
        ];
        expected_circ.sort_unstable();

        // Turn 1: D1 = 1
        let r1 = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert_eq!(r1.circular_cells, expected_circ);

        // Turn 2: D1 = 10
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(d1.1, d1.2, CellValue::Number(10.0));
        let r2 = calc.recalculate_dirty(&mut wb, &[d1]);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert_eq!(r2.circular_cells, expected_circ);

        // Turn 3: D1 = 20
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(d1.1, d1.2, CellValue::Number(20.0));
        let r3 = calc.recalculate_dirty(&mut wb, &[d1]);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert_eq!(r3.circular_cells, expected_circ);

        // Turn 4: Break cycle by changing B1 to `=100` -> both recover cleanly!
        let (_, b1_new) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=100");
        let r4 = calc.recalculate_dirty(&mut wb, &[b1_new]);
        assert!(r4.circular_cells.is_empty());
        assert_eq!(num_at(&wb, s0, 0, 1), 100.0);
        assert_eq!(num_at(&wb, s0, 0, 0), 120.0);
    }

    // 2. 3-node conditional cycle `A1 = =IFERROR(IF(E1=1, SUM(C1:C2), 5), 0) + D1`, `B1 = =A1 + 1`, `C1 = =B1 + 1`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let d1 = set_num(&mut wb, s0, 0, 3, 1.0); // D1 = 1
        let e1 = set_num(&mut wb, s0, 0, 4, 1.0); // E1 = 1 (cycle active!)
        let mut calc = CalcGraph::new();
        let (_, a1) = set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            0,
            "=IFERROR(IF(E1=1, SUM(C1:C2), 5), 0) + D1",
        );
        let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=A1 + 1");
        let (_, c1) = set_formula(&mut wb, &mut calc, s0, 0, 2, "=B1 + 1");

        let mut expected_circ = vec![
            CellCoord::new(a1.0, a1.1, a1.2),
            CellCoord::new(b1.0, b1.1, b1.2),
            CellCoord::new(c1.0, c1.1, c1.2),
        ];
        expected_circ.sort_unstable();

        let r1 = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(r1.circular_cells, expected_circ);

        for v in [10.0, 25.0] {
            wb.sheet_mut(s0)
                .unwrap()
                .set_value(d1.1, d1.2, CellValue::Number(v));
            let rep = calc.recalculate_dirty(&mut wb, &[d1]);
            assert_eq!(rep.circular_cells, expected_circ);
            assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 0, 2), CellValue::Error(CellError::Calc));
        }

        // Flip E1 -> 0 to break the cycle via IF short-circuit -> all 3 cells recover cleanly!
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(e1.1, e1.2, CellValue::Number(0.0));
        let r_recover = calc.recalculate_dirty(&mut wb, &[e1]);
        assert!(r_recover.circular_cells.is_empty());
        assert_eq!(num_at(&wb, s0, 0, 0), 30.0); // 5 + 25
        assert_eq!(num_at(&wb, s0, 0, 1), 31.0);
        assert_eq!(num_at(&wb, s0, 0, 2), 32.0);
    }
}

// ============================================================================
// V4: `REGEXREPLACE` supports `$<name>` and preserves invalid/unclosed tokens
// ============================================================================

#[test]
fn regression_v4_regexreplace_angle_bracket_named_groups_and_invalid_fallbacks() {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::new();

    set_formula(
        &mut wb,
        &mut calc,
        s0,
        0,
        0,
        r#"=REGEXREPLACE("2026", "(?<yr>\d{4})", "$<yr>_VN")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        1,
        0,
        r#"=REGEXREPLACE("2026-12-25", "(?<yr>\d{4})-(?<mo>\d{2})-(?<dy>\d{2})", "$<dy>/$<mo>/$<yr>")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        2,
        0,
        r#"=REGEXREPLACE("2026", "(?<yr>\d{4})", "$<yr_VN")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        3,
        0,
        r#"=REGEXREPLACE("2026", "(?<yr>\d{4})", "$<>_VN")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        4,
        0,
        r#"=REGEXREPLACE("2026", "(?<yr>\d{4})", "$<unknown>_VN")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        5,
        0,
        r#"=REGEXREPLACE("2026", "(?<yr>\d{4})", "$<unclosed_$<yr>")"#,
    );
    set_formula(
        &mut wb,
        &mut calc,
        s0,
        6,
        0,
        r#"=REGEXREPLACE("2025 2026", "(?<yr>\d{4})", "$<yr>_VN", -1)"#,
    );

    calc.recalculate_dirty(&mut wb, &[]);
    assert_eq!(str_at(&wb, s0, 0, 0), "2026_VN");
    assert_eq!(str_at(&wb, s0, 1, 0), "25/12/2026");
    assert_eq!(str_at(&wb, s0, 2, 0), "$<yr_VN");
    assert_eq!(str_at(&wb, s0, 3, 0), "$<>_VN");
    assert_eq!(str_at(&wb, s0, 4, 0), "$<unknown>_VN");
    assert_eq!(str_at(&wb, s0, 5, 0), "$<unclosed_2026");
    assert_eq!(str_at(&wb, s0, 6, 0), "2025 2026_VN");
}

// ============================================================================
// V5: `PendingTail` shrinks when deleting newly naturally-expanded last row
// ============================================================================

#[test]
fn regression_v5_pending_tail_shrinks_on_deleting_newly_expanded_tail_row() {
    // 1. Delete via `calc.remove_rows_at(&mut wb, s0, 49, 1)` + subsequent natural growth `A60 = 25`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 2).unwrap();

        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 0.0);

        // Natural tail expansion (`A50 = 10`, idx = 49) MUST keep `=SUM(A1:A100000)`
        let a50 = set_num(&mut wb, s0, 49, 0, 10.0);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100000)"
        );
        calc.recalculate_dirty(&mut wb, &[a50]);
        assert_eq!(num_at(&wb, s0, 0, 1), 10.0);

        // Delete row 50 (`idx = 49`) via `calc.remove_rows_at` -> shrinks to `=SUM(A1:A99999)`!
        calc.remove_rows_at(&mut wb, s0, 49, 1);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A99999)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A99999)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 0.0);

        // Further natural expansion (`A60 = 25`, idx = 59) MUST keep `=SUM(A1:A99999)` (no double shrink!)
        let a60 = set_num(&mut wb, s0, 59, 0, 25.0);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A99999)"
        );
        calc.recalculate_dirty(&mut wb, &[a60]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A99999)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 25.0);
    }

    // 2. Delete directly via `SheetStore::remove_row_at(49)` AND single-row `A11` (`tail_start == slice.len()`)
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 2).unwrap();

        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
        calc.recalculate_dirty(&mut wb, &[]);

        set_num(&mut wb, s0, 49, 0, 10.0); // A50 = 10
        wb.sheet_mut(s0).unwrap().remove_row_at(49); // Direct SheetStore removal of row 50!
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A99999)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A99999)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 0.0);

        // Also test single-row tail expansion `A50` right at current `rows.len() == 49` then immediate delete!
        set_num(&mut wb, s0, 49, 0, 7.0);
        wb.sheet_mut(s0).unwrap().remove_row_at(49);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A99998)"
        );
    }

    // 3. Adversarial: 1-row sheet `=SUM(A2:A100000)` + `=SUM(A2:A50)` when `A50` itself is materialized and deleted!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(1, 3).unwrap(); // Only 1 row (`A1`)!

        let mut calc = CalcGraph::new();
        let (fid_big, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A2:A100000)");
        let (fid_50, _) = set_formula(&mut wb, &mut calc, s0, 0, 2, "=SUM(A2:A50)");

        // Materialize `A2..A50` and delete both `A2` (top) and `A50` (bottom) before first recalc!
        set_num(&mut wb, s0, 24, 0, 99.0); // A25 = 99
        set_num(&mut wb, s0, 49, 0, 10.0); // A50 = 10
        wb.sheet_mut(s0).unwrap().remove_row_at(49); // Delete A50!
        wb.sheet_mut(s0).unwrap().remove_row_at(1); // Delete A2!

        assert_eq!(
            calc.format_formula(&wb, fid_big, FormulaDialect::DisplayLocale),
            "=SUM(A2:A99998)"
        );
        assert_eq!(
            calc.format_formula(&wb, fid_50, FormulaDialect::DisplayLocale),
            "=SUM(A2:A48)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 99.0);
        assert_eq!(num_at(&wb, s0, 0, 2), 99.0);
    }
}

// ============================================================================
// Round-1 Audit Regressions (#31 #5, #6, #7, #16, #18)
// ============================================================================

fn set_text(wb: &mut Workbook, sheet: SheetId, r: u32, c: u32, s: &str) -> (SheetId, RowId, ColId) {
    let sid = wb.strings.intern(s);
    let st = wb.sheet_mut(sheet).unwrap();
    let (rid, cid) = st.set_value_at(r, c, CellValue::Text(sid)).unwrap();
    (sheet, rid, cid)
}

#[test]
fn regression_r1_groupby_hierarchy_subtotals_field_relationship_and_filter_header() {
    // (1) GROUPBY(A2:B4, C2:C4, SUM, 0, 2, -3): hierarchical sort by value col MUST NOT emit duplicate "East Total"
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_text(&mut wb, s0, 1, 0, "East");
        set_text(&mut wb, s0, 1, 1, "A");
        set_num(&mut wb, s0, 1, 2, 100.0);
        set_text(&mut wb, s0, 2, 0, "West");
        set_text(&mut wb, s0, 2, 1, "A");
        set_num(&mut wb, s0, 2, 2, 50.0);
        set_text(&mut wb, s0, 3, 0, "East");
        set_text(&mut wb, s0, 3, 1, "B");
        set_num(&mut wb, s0, 3, 2, 10.0);

        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 5, "=GROUPBY(A2:B4,C2:C4,SUM,0,2,-3)");
        calc.recalculate_dirty(&mut wb, &[]);

        // Expected hierarchy (East total 110 > West total 50; within East: A 100 > B 10):
        // F1: East, A, 100
        // F2: East, B, 10
        // F3: East, Total/Tổng, 110 (single subtotal!)
        // F4: West, A, 50
        // F5: West, Total/Tổng, 50
        // F6: Total/Tổng, "", 160
        let mut east_subtotal_rows = 0;
        for r in 0..10 {
            if val_at(&wb, s0, r, 5) != CellValue::Empty
                && str_at(&wb, s0, r, 5) == "East"
                && val_at(&wb, s0, r, 6) != CellValue::Empty
                && matches!(str_at(&wb, s0, r, 6).as_str(), "Total" | "Tổng")
            {
                east_subtotal_rows += 1;
                assert_eq!(num_at(&wb, s0, r, 7), 110.0);
            }
        }
        assert_eq!(east_subtotal_rows, 1, "East subtotal must appear exactly once");
        assert_eq!(str_at(&wb, s0, 0, 5), "East");
        assert_eq!(str_at(&wb, s0, 0, 6), "A");
        assert_eq!(num_at(&wb, s0, 0, 7), 100.0);
        assert_eq!(str_at(&wb, s0, 1, 5), "East");
        assert_eq!(str_at(&wb, s0, 1, 6), "B");
        assert_eq!(num_at(&wb, s0, 1, 7), 10.0);
        assert_eq!(num_at(&wb, s0, 2, 7), 110.0);
        assert_eq!(str_at(&wb, s0, 3, 5), "West");
        assert_eq!(num_at(&wb, s0, 5, 7), 160.0);
    }

    // (2) 3-key GROUPBY with total_depth = 2 emits BOTH level-1 and level-2 subtotals
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        for (r, &(k1, k2, k3, v)) in [
            ("E", "X", "p", 10.0),
            ("E", "X", "q", 20.0),
            ("E", "Y", "p", 30.0),
        ]
        .iter()
        .enumerate()
        {
            let r = (r + 1) as u32;
            set_text(&mut wb, s0, r, 0, k1);
            set_text(&mut wb, s0, r, 1, k2);
            set_text(&mut wb, s0, r, 2, k3);
            set_num(&mut wb, s0, r, 3, v);
        }

        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 5, "=GROUPBY(A2:C4,D2:D4,SUM,0,2)");
        calc.recalculate_dirty(&mut wb, &[]);

        // Level-2 subtotal for (E, X, Total) = 30, level-1 subtotal for (E, Total, "") = 60, Grand = 60
        let mut found_ex_sub = false;
        let mut found_e_sub = false;
        for r in 0..10 {
            let v0 = val_at(&wb, s0, r, 5);
            let v1 = val_at(&wb, s0, r, 6);
            let v2 = val_at(&wb, s0, r, 7);
            if v0 != CellValue::Empty && str_at(&wb, s0, r, 5) == "E" && v1 != CellValue::Empty {
                let s1 = str_at(&wb, s0, r, 6);
                let s2 = if v2 != CellValue::Empty {
                    str_at(&wb, s0, r, 7)
                } else {
                    String::new()
                };
                if s1 == "X" && matches!(s2.as_str(), "Total" | "Tổng") {
                    assert_eq!(num_at(&wb, s0, r, 8), 30.0);
                    found_ex_sub = true;
                } else if matches!(s1.as_str(), "Total" | "Tổng") && s2.is_empty() {
                    assert_eq!(num_at(&wb, s0, r, 8), 60.0);
                    found_e_sub = true;
                }
            }
        }
        assert!(found_ex_sub, "missing level-2 subtotal for (E, X)");
        assert!(found_e_sub, "missing level-1 subtotal for (E)");
    }

    // (3) 8th arg field_relationship = 1 (Table flat sort) & rejection with total_depth = 2
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_text(&mut wb, s0, 1, 0, "East");
        set_text(&mut wb, s0, 1, 1, "A");
        set_num(&mut wb, s0, 1, 2, 100.0);
        set_text(&mut wb, s0, 2, 0, "West");
        set_text(&mut wb, s0, 2, 1, "A");
        set_num(&mut wb, s0, 2, 2, 50.0);
        set_text(&mut wb, s0, 3, 0, "East");
        set_text(&mut wb, s0, 3, 1, "B");
        set_num(&mut wb, s0, 3, 2, 10.0);

        let mut calc = CalcGraph::new();
        // Flat sort by -3 with field_relationship=1 puts (East,A,100), (West,A,50), (East,B,10)!
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            5,
            "=GROUPBY(A2:B4,C2:C4,SUM,0,1,-3,,1)",
        );
        // Subtotals (total_depth=2) + Table relationship (1) -> #VALUE!
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            10,
            "=GROUPBY(A2:B4,C2:C4,SUM,0,2,-3,,1)",
        );
        calc.recalculate_dirty(&mut wb, &[]);

        assert_eq!(str_at(&wb, s0, 0, 5), "East");
        assert_eq!(num_at(&wb, s0, 0, 7), 100.0);
        assert_eq!(str_at(&wb, s0, 1, 5), "West");
        assert_eq!(num_at(&wb, s0, 1, 7), 50.0);
        assert_eq!(str_at(&wb, s0, 2, 5), "East");
        assert_eq!(num_at(&wb, s0, 2, 7), 10.0);
        assert_eq!(val_at(&wb, s0, 0, 10), CellValue::Error(CellError::Value));
    }

    // (4) #31 #18: filter_array with text header row when field_headers = 3
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_text(&mut wb, s0, 0, 0, "Cat");
        set_text(&mut wb, s0, 0, 1, "Val");
        set_text(&mut wb, s0, 0, 2, "Keep");
        set_text(&mut wb, s0, 1, 0, "A");
        set_num(&mut wb, s0, 1, 1, 10.0);
        wb.sheet_mut(s0)
            .unwrap()
            .set_value_at(1, 2, CellValue::Bool(true))
            .unwrap();
        set_text(&mut wb, s0, 2, 0, "B");
        set_num(&mut wb, s0, 2, 1, 25.0);
        wb.sheet_mut(s0)
            .unwrap()
            .set_value_at(2, 2, CellValue::Bool(false))
            .unwrap();

        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 5, "=GROUPBY(A1:A3,B1:B3,SUM,3,,,C1:C3)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(str_at(&wb, s0, 0, 5), "Cat");
        assert_eq!(str_at(&wb, s0, 1, 5), "A");
        assert_eq!(num_at(&wb, s0, 1, 6), 10.0);
        assert_eq!(num_at(&wb, s0, 2, 6), 10.0);
    }
}

#[test]
fn regression_r1_pivotby_subtotals_sort_by_value_out_of_range_and_percentof_relative_to() {
    // (a) Row & Col subtotals (±2)
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        for (idx, &(r1, r2, c1, c2, v)) in [
            ("R1", "a", "C1", "x", 10.0),
            ("R1", "b", "C1", "y", 20.0),
            ("R2", "a", "C2", "x", 30.0),
            ("R2", "b", "C1", "x", 40.0),
        ]
        .iter()
        .enumerate()
        {
            let r = (idx + 1) as u32;
            set_text(&mut wb, s0, r, 0, r1);
            set_text(&mut wb, s0, r, 1, r2);
            set_text(&mut wb, s0, r, 2, c1);
            set_text(&mut wb, s0, r, 3, c2);
            set_num(&mut wb, s0, r, 4, v);
        }

        let mut calc = CalcGraph::new();
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            6,
            "=PIVOTBY(A2:B5,C2:D5,E2:E5,SUM,0,2,,2)",
        );
        calc.recalculate_dirty(&mut wb, &[]);

        // Find R1 subtotal row (col 6 = "R1", col 7 = Total/Tổng) and C1 subtotal col (row 0 = "C1", row 1 = Total/Tổng)
        let mut found_r1_sub = false;
        for r in 2..12 {
            if val_at(&wb, s0, r, 6) != CellValue::Empty
                && str_at(&wb, s0, r, 6) == "R1"
                && val_at(&wb, s0, r, 7) != CellValue::Empty
                && matches!(str_at(&wb, s0, r, 7).as_str(), "Total" | "Tổng")
            {
                found_r1_sub = true;
            }
        }
        let mut found_c1_sub = false;
        for c in 8..16 {
            if val_at(&wb, s0, 0, c) != CellValue::Empty
                && str_at(&wb, s0, 0, c) == "C1"
                && val_at(&wb, s0, 1, c) != CellValue::Empty
                && matches!(str_at(&wb, s0, 1, c).as_str(), "Total" | "Tổng")
            {
                found_c1_sub = true;
            }
        }
        assert!(found_r1_sub, "PIVOTBY row subtotal missing");
        assert!(found_c1_sub, "PIVOTBY col subtotal missing");
    }

    // (b) Sort by value column (-2) & out-of-range sort (999 -> #VALUE!)
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_text(&mut wb, s0, 1, 0, "Alpha");
        set_text(&mut wb, s0, 1, 1, "Q1");
        set_num(&mut wb, s0, 1, 2, 10.0);
        set_text(&mut wb, s0, 2, 0, "Beta");
        set_text(&mut wb, s0, 2, 1, "Q1");
        set_num(&mut wb, s0, 2, 2, 50.0);
        set_text(&mut wb, s0, 3, 0, "Gamma");
        set_text(&mut wb, s0, 3, 1, "Q1");
        set_num(&mut wb, s0, 3, 2, 30.0);

        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 5, "=PIVOTBY(A2:A4,B2:B4,C2:C4,SUM,0,1,-2)");
        set_formula(&mut wb, &mut calc, s0, 0, 10, "=PIVOTBY(A2:A4,B2:B4,C2:C4,SUM,0,1,999)");
        calc.recalculate_dirty(&mut wb, &[]);

        assert_eq!(str_at(&wb, s0, 1, 5), "Beta");
        assert_eq!(num_at(&wb, s0, 1, 6), 50.0);
        assert_eq!(str_at(&wb, s0, 2, 5), "Gamma");
        assert_eq!(num_at(&wb, s0, 2, 6), 30.0);
        assert_eq!(str_at(&wb, s0, 3, 5), "Alpha");
        assert_eq!(num_at(&wb, s0, 3, 6), 10.0);
        assert_eq!(val_at(&wb, s0, 0, 10), CellValue::Error(CellError::Value));
    }

    // (c) PERCENTOF default relative_to = 0 (column totals) & explicit relative_to = 1 (row) / 2 (grand)
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_text(&mut wb, s0, 1, 0, "A");
        set_text(&mut wb, s0, 1, 1, "X");
        set_num(&mut wb, s0, 1, 2, 10.0);
        set_text(&mut wb, s0, 2, 0, "B");
        set_text(&mut wb, s0, 2, 1, "X");
        set_num(&mut wb, s0, 2, 2, 30.0);
        set_text(&mut wb, s0, 3, 0, "A");
        set_text(&mut wb, s0, 3, 1, "Y");
        set_num(&mut wb, s0, 3, 2, 60.0);

        let mut calc = CalcGraph::new();
        // Default relative_to = 0 (column totals): A,X = 10/40 = 0.25; B,X = 30/40 = 0.75; A,Y = 60/60 = 1.0
        set_formula(&mut wb, &mut calc, s0, 0, 5, "=PIVOTBY(A2:A4,B2:B4,C2:C4,PERCENTOF)");
        // Explicit relative_to = 2 (grand total = 100): A,X = 0.1, B,X = 0.3, A,Y = 0.6
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            6,
            5,
            "=PIVOTBY(A2:A4,B2:B4,C2:C4,PERCENTOF,0,1,,1,,,2)",
        );
        // Explicit relative_to = 1 (row total: A=70, B=30): A,X = 10/70, A,Y = 60/70, B,X = 1.0
        set_formula(
            &mut wb,
            &mut calc,
            s0,
            12,
            5,
            "=PIVOTBY(A2:A4,B2:B4,C2:C4,PERCENTOF,0,1,,1,,,1)",
        );
        calc.recalculate_dirty(&mut wb, &[]);

        assert!((num_at(&wb, s0, 1, 6) - 0.25).abs() < 1e-9);
        assert!((num_at(&wb, s0, 2, 6) - 0.75).abs() < 1e-9);
        assert!((num_at(&wb, s0, 1, 7) - 1.0).abs() < 1e-9);

        assert!((num_at(&wb, s0, 7, 6) - 0.1).abs() < 1e-9);
        assert!((num_at(&wb, s0, 8, 6) - 0.3).abs() < 1e-9);
        assert!((num_at(&wb, s0, 7, 7) - 0.6).abs() < 1e-9);

        assert!((num_at(&wb, s0, 13, 6) - (10.0 / 70.0)).abs() < 1e-9);
        assert!((num_at(&wb, s0, 13, 7) - (60.0 / 70.0)).abs() < 1e-9);
        assert!((num_at(&wb, s0, 14, 6) - 1.0).abs() < 1e-9);
    }
}

#[test]
fn regression_r1_subtotal_excludes_rows_hidden_both_by_hand_and_by_filter_and_overlay_dependents() {
    // #31 #7: SUBTOTAL(9, B2:B4) excludes a row hidden by BOTH hand AND filter
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_num(&mut wb, s0, 1, 1, 10.0);
        set_num(&mut wb, s0, 2, 1, 20.0);
        set_num(&mut wb, s0, 3, 1, 30.0);
        let af_range = wb
            .sheet(s0)
            .unwrap()
            .stable_range(rspreadsheet_model::VisualRect::normalized(0, 0, 3, 1))
            .unwrap();
        let col0 = wb.sheet(s0).unwrap().cols.id_at(0).unwrap();
        wb.sheet_mut(s0).unwrap().auto_filter = Some(rspreadsheet_model::AutoFilterState {
            range: af_range,
            column_filters: vec![rspreadsheet_model::ColumnFilter {
                col: col0,
                kind: rspreadsheet_model::ColumnFilterKind::Values {
                    allowed: std::collections::HashSet::from(["a".to_string()]),
                    include_blanks: false,
                    dates: Vec::new(),
                },
            }],
            sort_specs: Vec::new(),
        });
        let r2 = wb.sheet(s0).unwrap().rows.id_at(2).unwrap();
        let mut m = wb.sheet(s0).unwrap().rows.metric_of(r2);
        m.hidden = true;
        m.hidden_by_hand = true;
        m.hidden_by_filter = true;
        wb.sheet_mut(s0).unwrap().rows.set_metric(r2, m);

        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUBTOTAL(9,B2:B4)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 40.0);
    }

    // #31 #16: eval_overlay_dependents recomputes B1 (=A1*2) when A1 is overlaid with 30
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let (_, r0, c0) = set_num(&mut wb, s0, 0, 0, 10.0);
        let mut calc = CalcGraph::new();
        let (_, (_, r_b1, c_b1)) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=A1*2");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 20.0);

        let overlay = calc.eval_overlay_dependents(
            &wb,
            CellCoord::new(s0, r0, c0),
            rspreadsheet_calc::EvalScalar::Number(30.0),
        );
        assert_eq!(
            overlay.get(&CellCoord::new(s0, r_b1, c_b1)),
            Some(&rspreadsheet_calc::EvalScalar::Number(60.0))
        );
    }
}
