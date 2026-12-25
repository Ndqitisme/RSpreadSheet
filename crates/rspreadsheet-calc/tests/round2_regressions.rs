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
