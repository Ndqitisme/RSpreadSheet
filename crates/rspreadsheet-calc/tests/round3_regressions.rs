//! Round-3 Heavy Adversarial Regression Suite verifying all 4 defects (`N1`, `N2`, `N4`, `V5`)
//! reported in `#156`:
//! - `N1`: 64- and 100-level nested `IFS`, `SWITCH`, `CHOOSE` (scalar & array), `MAP`, `REDUCE`,
//!   `SCAN`, `BYROW`, `BYCOL`, and `MAKEARRAY` on a hard-locked `1 MiB` thread stack (`debug` & `--release`).
//! - `N2`: `AxisSpanWitness` on `> 4,096`-row ranges (`A101:A5100` & `A1:A5000`) never expands
//!   outward past the original range bounds when `2,200+` boundary rows are deleted directly.
//! - `N4`: Cycles passing through dynamic-array ghost spill cells (`B2` of `B1 = =VSTACK(...)`)
//!   both without and with `IFERROR` + external dirty inputs (`D1 = 1 -> 10 -> 20`) lock in `#CALC!`
//!   immediately without ping-pong garbage and recover cleanly when broken.
//! - `V5`: `insert_rows_at(2, k, 0)` (`peer_id = 0`) followed by deleting those inserted rows
//!   preserves `PendingTail` (`=SUM(A1:A100000)`), while deleting naturally-expanded tail rows
//!   (`A50 = 10` -> delete row 50) shrinks to `=SUM(A1:A99999)` and subsequent `A60 = 25` holds `=SUM(A1:A99999)`.

use rspreadsheet_calc::{CalcGraph, FormulaDialect};
use rspreadsheet_model::{
    CellCoord, CellError, CellValue, ColId, DefinedName, FormulaId, RowId, SheetId, Workbook,
};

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

fn build_nested_ifs(levels: usize) -> String {
    let mut inner = String::from("0");
    for _ in 0..levels {
        inner = format!("IFS(FALSE, -99, 1=2, -88, TRUE, 1 + ({inner}))");
    }
    format!("={inner}")
}

fn build_nested_switch(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        if i % 2 == 0 {
            inner = format!("SWITCH(2, 1, -10, 2, 1 + ({inner}), -20)");
        } else {
            inner = format!("SWITCH(9, 1, -10, 2, -20, 1 + ({inner}))");
        }
    }
    format!("={inner}")
}

fn build_nested_choose_scalar(levels: usize) -> String {
    let mut inner = String::from("0");
    for _ in 0..levels {
        inner = format!("CHOOSE(2, -10, 1 + ({inner}), -20)");
    }
    format!("={inner}")
}

fn build_nested_choose_array(levels: usize) -> String {
    let mut inner = String::from("{1,2}");
    for _ in 0..levels {
        inner = format!("CHOOSE({{1,2}}, 10, {inner})");
    }
    format!("=SUM({inner})")
}

fn build_nested_map(levels: usize) -> String {
    let mut inner = String::from("1");
    for i in 0..levels {
        inner = format!("MAP({{1}}, LAMBDA(x{i}, x{i} + {inner}))");
    }
    format!("={inner}")
}

fn build_nested_reduce(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!("REDUCE(0, {{1}}, LAMBDA(a{i}, x{i}, a{i} + x{i} + {inner}))");
    }
    format!("={inner}")
}

fn build_nested_scan(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!("INDEX(SCAN(0, {{1}}, LAMBDA(a{i}, x{i}, a{i} + x{i} + {inner})), 1, 1)");
    }
    format!("={inner}")
}

fn build_nested_byrow(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!("INDEX(BYROW({{1}}, LAMBDA(r{i}, SUM(r{i}) + {inner})), 1, 1)");
    }
    format!("={inner}")
}

fn build_nested_bycol(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!("INDEX(BYCOL({{1}}, LAMBDA(c{i}, SUM(c{i}) + {inner})), 1, 1)");
    }
    format!("={inner}")
}

fn build_nested_makearray(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!("INDEX(MAKEARRAY(1, 1, LAMBDA(r{i}, c{i}, r{i} + {inner})), 1, 1)");
    }
    format!("={inner}")
}

// ============================================================================
// N1: 64 & 100 nested IFS, SWITCH, CHOOSE, MAP/REDUCE/SCAN/BYROW/BYCOL/MAKEARRAY
//     on a hard-locked 1 MiB thread stack (debug & --release)
// ============================================================================

#[test]
fn regression_n1_ifs_switch_choose_map_higher_order_64_and_100_on_1mib_stack() {
    let handle = std::thread::Builder::new()
        .name("wasm-1mib-r3-n1".into())
        .stack_size(1024 * 1024)
        .spawn(|| {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            let mut calc = CalcGraph::new();

            // 64 & 100 nested IFS, SWITCH, CHOOSE (scalar + array), MAP
            let (fid_ifs64, _) = set_formula(&mut wb, &mut calc, s0, 0, 0, &build_nested_ifs(64));
            let (fid_ifs100, _) =
                set_formula(&mut wb, &mut calc, s0, 1, 0, &build_nested_ifs(100));
            let (_, _) = set_formula(&mut wb, &mut calc, s0, 2, 0, &build_nested_switch(64));
            let (fid_sw100, _) =
                set_formula(&mut wb, &mut calc, s0, 3, 0, &build_nested_switch(100));
            let (_, _) =
                set_formula(&mut wb, &mut calc, s0, 4, 0, &build_nested_choose_scalar(64));
            let (fid_ch100, _) =
                set_formula(&mut wb, &mut calc, s0, 5, 0, &build_nested_choose_scalar(100));
            let (_, _) =
                set_formula(&mut wb, &mut calc, s0, 6, 0, &build_nested_choose_array(64));
            let (_, _) = set_formula(&mut wb, &mut calc, s0, 7, 0, &build_nested_map(64));
            let (fid_map100, _) =
                set_formula(&mut wb, &mut calc, s0, 8, 0, &build_nested_map(100));

            for fid in [fid_ifs64, fid_ifs100, fid_sw100, fid_ch100, fid_map100] {
                assert!(
                    !calc
                        .format_formula(&wb, fid, FormulaDialect::DisplayLocale)
                        .is_empty()
                );
                assert!(
                    !calc
                        .format_formula(&wb, fid, FormulaDialect::OpenXmlXlfn)
                        .is_empty()
                );
            }

            // 64 nested REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY
            set_formula(&mut wb, &mut calc, s0, 9, 0, &build_nested_reduce(64));
            set_formula(&mut wb, &mut calc, s0, 10, 0, &build_nested_scan(64));
            set_formula(&mut wb, &mut calc, s0, 11, 0, &build_nested_byrow(64));
            set_formula(&mut wb, &mut calc, s0, 12, 0, &build_nested_bycol(64));
            set_formula(&mut wb, &mut calc, s0, 13, 0, &build_nested_makearray(64));

            // Exceeding MAX_EVAL_DEPTH (300 levels > 256) safely returns #CALC! without stack overflow!
            set_formula(&mut wb, &mut calc, s0, 14, 0, &build_nested_ifs(300));
            set_formula(&mut wb, &mut calc, s0, 15, 0, &build_nested_choose_scalar(300));
            set_formula(&mut wb, &mut calc, s0, 16, 0, &build_nested_map(300));

            // Recursive DefinedName LAMBDA at 80 levels + ISFORMULA/FORMULATEXT
            wb.set_defined_name(DefinedName::new(
                "REC_SUM",
                None,
                "LAMBDA(n, IF(n<=0, 0, 1 + REC_SUM(n - 1)))",
            ));
            set_formula(&mut wb, &mut calc, s0, 17, 0, "=REC_SUM(80)");
            set_formula(&mut wb, &mut calc, s0, 18, 0, "=IF(ISFORMULA(A1), LEN(FORMULATEXT(A1)) > 10, FALSE)");

            let rep = calc.recalculate_dirty(&mut wb, &[]);
            assert!(rep.circular_cells.is_empty());

            assert_eq!(num_at(&wb, s0, 0, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 1, 0), 100.0);
            assert_eq!(num_at(&wb, s0, 2, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 3, 0), 100.0);
            assert_eq!(num_at(&wb, s0, 4, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 5, 0), 100.0);
            assert_eq!(num_at(&wb, s0, 6, 0), 12.0); // {10, 2} -> SUM = 12
            assert_eq!(num_at(&wb, s0, 7, 0), 65.0);
            assert_eq!(num_at(&wb, s0, 8, 0), 101.0);
            assert_eq!(num_at(&wb, s0, 9, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 10, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 11, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 12, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 13, 0), 64.0);

            assert_eq!(val_at(&wb, s0, 14, 0), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 15, 0), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 16, 0), CellValue::Error(CellError::Calc));
            assert_eq!(num_at(&wb, s0, 17, 0), 80.0);
            assert_eq!(val_at(&wb, s0, 18, 0), CellValue::Bool(true));
        })
        .expect("spawn 1 MiB stack thread");

    handle
        .join()
        .expect("1 MiB stack thread overflowed or panicked");
}

// ============================================================================
// N2: Huge > 4,096-row materialized spans never expand past original bounds
// ============================================================================

#[test]
fn regression_n2_huge_span_witness_never_expands_outside_original_bounds() {
    // 1. Head boundary deletion across 64+ outer rows + 2,135+ inner rows:
    //    `=SUM(A101:A5100)` (`A1..A35 = 1000.0`, `A101..A5100 = 1.0`), delete 2,200 rows at idx=35 (`A36..A2235`)
    //    -> MUST shrink to `=SUM(A36:A2900)` (`2865.0`), NEVER expanding upward to `A1`!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(5_150, 2).unwrap();
        for r in 0..35u32 {
            set_num(&mut wb, s0, r, 0, 1000.0); // A1..A35 = 1000.0 (outside range!)
        }
        for r in 100..5_100u32 {
            set_num(&mut wb, s0, r, 0, 1.0); // A101..A5100 = 1.0 (5,000 rows)
        }

        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A101:A5100)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 5000.0);

        for _ in 0..2_200 {
            wb.sheet_mut(s0).unwrap().remove_row_at(35);
        }
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A36:A2900)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A36:A2900)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 2865.0);
    }

    // 2. Tail boundary deletion across 2,130 inner rows + 70 outer rows:
    //    `=SUM(A1:A5000)` (`A1..A5000 = 1.0`, `A5080..A5120 = 1000.0`), delete 2,200 rows at idx=2870 (`A2871..A5070`)
    //    -> MUST shrink to `=SUM(A1:A2870)` (`2870.0`), NEVER expanding downward to end of sheet!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(5_120, 2).unwrap();
        for r in 0..5_000u32 {
            set_num(&mut wb, s0, r, 0, 1.0); // A1..A5000 = 1.0
        }
        for r in 5_079..5_120u32 {
            set_num(&mut wb, s0, r, 0, 1000.0); // A5080..A5120 = 1000.0 (outside range!)
        }

        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A5000)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 5000.0);

        for _ in 0..2_200 {
            wb.sheet_mut(s0).unwrap().remove_row_at(2_870);
        }
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A2870)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A2870)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 2870.0);
    }

    // 3. Simultaneous top + bottom 2,200-row deletions on `A101:A5100` (and reversed `A5100:A101`),
    //    plus complete 5,080-row deletion turning into `#REF!` without touching outer rows!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(5_200, 3).unwrap();
        for r in 0..35u32 {
            set_num(&mut wb, s0, r, 0, 1000.0);
        }
        for r in 100..5_100u32 {
            set_num(&mut wb, s0, r, 0, 1.0);
        }
        for r in 5_175..5_200u32 {
            set_num(&mut wb, s0, r, 0, 1000.0);
        }

        let mut calc = CalcGraph::new();
        let (fid_fwd, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A101:A5100)");
        let (fid_rev, _) = set_formula(&mut wb, &mut calc, s0, 0, 2, "=SUM(A5100:A101)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 5000.0);
        assert_eq!(num_at(&wb, s0, 0, 2), 5000.0);

        // Delete bottom 2,200 rows (`idx = 2970`, removing `A2971..A5170`) AND top 2,200 rows (`idx = 35`, removing `A36..A2235`)
        for _ in 0..2_200 {
            wb.sheet_mut(s0).unwrap().remove_row_at(2_970);
        }
        for _ in 0..2_200 {
            wb.sheet_mut(s0).unwrap().remove_row_at(35);
        }
        assert_eq!(
            calc.format_formula(&wb, fid_fwd, FormulaDialect::DisplayLocale),
            "=SUM(A36:A770)"
        );
        assert_eq!(
            calc.format_formula(&wb, fid_rev, FormulaDialect::DisplayLocale),
            "=SUM(A36:A770)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 735.0);
        assert_eq!(num_at(&wb, s0, 0, 2), 735.0);

        // Now delete all remaining 735 rows (`idx = 35`) while outer rows (`0..35` and tail) remain alive -> `#REF!`
        for _ in 0..735 {
            wb.sheet_mut(s0).unwrap().remove_row_at(35);
        }
        assert_eq!(
            calc.format_formula(&wb, fid_fwd, FormulaDialect::DisplayLocale),
            "=SUM(#REF!)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Ref));
        assert_eq!(val_at(&wb, s0, 0, 2), CellValue::Error(CellError::Ref));
    }
}

// ============================================================================
// N4: Cycles through dynamic-array ghost spill cells (with & without IFERROR)
// ============================================================================

#[test]
fn regression_n4_cycles_through_ghost_spill_cells_with_and_without_iferror() {
    // 1. Direct ghost-spill cycle WITHOUT `IFERROR` in BOTH registration orders:
    //    `A1 = =B2 + 1`, `B1 = =VSTACK(0, A1 + 1)` -> `circular_cells == [A1, B1]` & `#CALC!`
    for reverse_order in [false, true] {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let mut calc = CalcGraph::new();

        let (a1, b1) = if !reverse_order {
            let (_, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=B2 + 1");
            let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=VSTACK(0, A1 + 1)");
            (a1, b1)
        } else {
            let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=VSTACK(0, A1 + 1)");
            let (_, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=B2 + 1");
            (a1, b1)
        };

        let mut expected_circ = vec![
            CellCoord::new(a1.0, a1.1, a1.2),
            CellCoord::new(b1.0, b1.1, b1.2),
        ];
        expected_circ.sort_unstable();

        let rep = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(rep.circular_cells, expected_circ);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 1, 1), CellValue::Empty);

        // Break cycle by editing `B1 = =VSTACK(0, 40)` -> recovers cleanly!
        let (_, b1_fixed) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=VSTACK(0, 40)");
        let rep_ok = calc.recalculate_dirty(&mut wb, &[b1_fixed]);
        assert!(rep_ok.circular_cells.is_empty());
        assert_eq!(num_at(&wb, s0, 0, 1), 0.0);
        assert_eq!(num_at(&wb, s0, 1, 1), 40.0);
        assert_eq!(num_at(&wb, s0, 0, 0), 41.0);
    }

    // 2. `IFERROR`-wrapped ghost-spill cycle across 3 turns `D1 = 1 -> 10 -> 20` + clean recovery:
    //    `A1 = =IFERROR(B2, 0) + D1`, `B1 = =VSTACK(1, A1 + 1)`
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let d1 = set_num(&mut wb, s0, 0, 3, 1.0); // D1 = 1
        let mut calc = CalcGraph::new();
        let (_, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=IFERROR(B2, 0) + D1");
        let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=VSTACK(1, A1 + 1)");

        let mut expected_circ = vec![
            CellCoord::new(a1.0, a1.1, a1.2),
            CellCoord::new(b1.0, b1.1, b1.2),
        ];
        expected_circ.sort_unstable();

        // Turn 1: D1 = 1
        let r1 = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(r1.circular_cells, expected_circ);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 1, 1), CellValue::Empty);

        // Turn 2: D1 = 10
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(d1.1, d1.2, CellValue::Number(10.0));
        let r2 = calc.recalculate_dirty(&mut wb, &[d1]);
        assert_eq!(r2.circular_cells, expected_circ);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));

        // Turn 3: D1 = 20
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(d1.1, d1.2, CellValue::Number(20.0));
        let r3 = calc.recalculate_dirty(&mut wb, &[d1]);
        assert_eq!(r3.circular_cells, expected_circ);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));

        // Turn 4: Break cycle by setting `B1 = =100` (scalar, so `B2` stays empty!) -> BOTH recover cleanly!
        let (_, b1_scalar) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=100");
        let r4 = calc.recalculate_dirty(&mut wb, &[b1_scalar]);
        assert!(r4.circular_cells.is_empty());
        assert_eq!(num_at(&wb, s0, 0, 1), 100.0);
        assert_eq!(num_at(&wb, s0, 0, 0), 20.0); // B2 is empty (0) + D1 (20) = 20.0
    }

    // 3. Range-scan ghost-spill cycle `A1 = =IFERROR(SUM(B2:B3), 0) + D1`,
    //    `B1 = =IF(E1=1, VSTACK(1, A1 + 1), 99)` across `D1 = 1 -> 10 -> 20`, then break via `E1 = 0`!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let d1 = set_num(&mut wb, s0, 0, 3, 1.0);
        let e1 = set_num(&mut wb, s0, 0, 4, 1.0);
        let mut calc = CalcGraph::new();
        let (_, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=IFERROR(SUM(B2:B3), 0) + D1");
        let (_, b1) = set_formula(
            &mut wb,
            &mut calc,
            s0,
            0,
            1,
            "=IF(E1=1, VSTACK(1, A1 + 1), 99)",
        );

        let mut expected_circ = vec![
            CellCoord::new(a1.0, a1.1, a1.2),
            CellCoord::new(b1.0, b1.1, b1.2),
        ];
        expected_circ.sort_unstable();

        let r1 = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(r1.circular_cells, expected_circ);

        for dv in [10.0, 20.0] {
            wb.sheet_mut(s0)
                .unwrap()
                .set_value(d1.1, d1.2, CellValue::Number(dv));
            let rep = calc.recalculate_dirty(&mut wb, &[d1]);
            assert_eq!(rep.circular_cells, expected_circ);
            assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        }

        // Break cycle dynamically by flipping `E1 = 0` (without re-parsing `B1`!) -> both recover cleanly!
        wb.sheet_mut(s0)
            .unwrap()
            .set_value(e1.1, e1.2, CellValue::Number(0.0));
        let r_recover = calc.recalculate_dirty(&mut wb, &[e1]);
        assert!(r_recover.circular_cells.is_empty());
        assert_eq!(num_at(&wb, s0, 0, 1), 99.0);
        assert_eq!(num_at(&wb, s0, 0, 0), 20.0);
    }

    // 4. Mutual 2-array ghost-spill cycle (`A1 = =VSTACK(0, B2 + 1)`, `B1 = =VSTACK(0, A2 + 1)`)
    //    AND self-ghost-spill cycle (`B1 = =VSTACK(1, IFERROR(B2, 0) + D1)` across `D1 = 1 -> 10 -> 20`)!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let mut calc = CalcGraph::new();
        let (_, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=VSTACK(0, B2 + 1)");
        let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=VSTACK(0, A2 + 1)");
        let mut expected_circ = vec![
            CellCoord::new(a1.0, a1.1, a1.2),
            CellCoord::new(b1.0, b1.1, b1.2),
        ];
        expected_circ.sort_unstable();

        let rep = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(rep.circular_cells, expected_circ);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 1, 0), CellValue::Empty);
        assert_eq!(val_at(&wb, s0, 1, 1), CellValue::Empty);

        // Self-ghost-spill cycle on single cell `C1 = =VSTACK(1, IFERROR(C2, 0) + D1)`
        let mut wb_self = Workbook::new();
        let ss = wb_self.active_sheet;
        let d1 = set_num(&mut wb_self, ss, 0, 3, 1.0);
        let mut calc_self = CalcGraph::new();
        let (_, c1) = set_formula(
            &mut wb_self,
            &mut calc_self,
            ss,
            0,
            2,
            "=VSTACK(1, IFERROR(C2, 0) + D1)",
        );
        let expected_self = vec![CellCoord::new(c1.0, c1.1, c1.2)];
        let rs1 = calc_self.recalculate_dirty(&mut wb_self, &[]);
        assert_eq!(rs1.circular_cells, expected_self);
        assert_eq!(val_at(&wb_self, ss, 0, 2), CellValue::Error(CellError::Calc));

        for dv in [10.0, 20.0] {
            wb_self
                .sheet_mut(ss)
                .unwrap()
                .set_value(d1.1, d1.2, CellValue::Number(dv));
            let rsn = calc_self.recalculate_dirty(&mut wb_self, &[d1]);
            assert_eq!(rsn.circular_cells, expected_self);
            assert_eq!(val_at(&wb_self, ss, 0, 2), CellValue::Error(CellError::Calc));
        }

        // Break self-cycle by changing `C1 = =VSTACK(1, D1)` -> recovers cleanly!
        let (_, c1_ok) = set_formula(&mut wb_self, &mut calc_self, ss, 0, 2, "=VSTACK(1, D1)");
        let rs_ok = calc_self.recalculate_dirty(&mut wb_self, &[c1_ok]);
        assert!(rs_ok.circular_cells.is_empty());
        assert_eq!(num_at(&wb_self, ss, 0, 2), 1.0);
        assert_eq!(num_at(&wb_self, ss, 1, 2), 20.0);
    }
}

// ============================================================================
// V5: Insert Row (peer_id = 0) + Delete Row preserves PendingTail without -1
// ============================================================================

#[test]
fn regression_v5_insert_peer0_then_delete_preserves_pending_tail_and_natural_delete_shrinks() {
    // Test both removal paths: direct `SheetStore::remove_row_at` AND `calc.remove_rows_at`
    for use_calc_hook in [false, true] {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 2).unwrap();

        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100000)"
        );

        // (a) Insert 1 row at idx=2 with `peer_id = 0`, then delete that exact row!
        wb.sheet_mut(s0).unwrap().insert_rows_at(2, 1, 0).unwrap();
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100001)"
        );
        if use_calc_hook {
            calc.remove_rows_at(&mut wb, s0, 2, 1);
        } else {
            wb.sheet_mut(s0).unwrap().remove_row_at(2);
        }
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100000)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100000)"
        );

        // Also verify batch `insert_rows_at(2, 3, 0)` + deleting all 3 inserted rows preserves `=SUM(A1:A100000)`!
        wb.sheet_mut(s0).unwrap().insert_rows_at(2, 3, 0).unwrap();
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100003)"
        );
        if use_calc_hook {
            calc.remove_rows_at(&mut wb, s0, 2, 3);
        } else {
            for _ in 0..3 {
                wb.sheet_mut(s0).unwrap().remove_row_at(2);
            }
        }
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100000)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100000)"
        );

        // (b) Natural tail growth `A50 = 10` (`idx = 49`) keeps `=SUM(A1:A100000)`,
        //     and deleting row 50 shrinks to `=SUM(A1:A99999)`!
        let a50 = set_num(&mut wb, s0, 49, 0, 10.0);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100000)"
        );
        calc.recalculate_dirty(&mut wb, &[a50]);
        assert_eq!(num_at(&wb, s0, 0, 1), 10.0);

        if use_calc_hook {
            calc.remove_rows_at(&mut wb, s0, 49, 1);
        } else {
            wb.sheet_mut(s0).unwrap().remove_row_at(49);
        }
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

        // (c) Subsequent `A60 = 25` (`idx = 59`) keeps `=SUM(A1:A99999)` (`25.0`)!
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

    // (d) Mid-insert `peer_id = 0` (`insert_rows_at(2, 1, 0)`) WITHOUT deleting, followed by `A50 = 10`
    //     MUST preserve the `+1` shift (`=SUM(A1:A100001)` = `10.0`)!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 2).unwrap();

        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
        calc.recalculate_dirty(&mut wb, &[]);

        wb.sheet_mut(s0).unwrap().insert_rows_at(2, 1, 0).unwrap();
        let a50 = set_num(&mut wb, s0, 49, 0, 10.0);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100001)"
        );
        calc.recalculate_dirty(&mut wb, &[a50]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100001)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 10.0);
    }

    // (e) Insert `peer_id = 0` -> `recalculate_dirty` in between -> Delete that row -> preserves `=SUM(A1:A100000)`,
    //     PLUS column `PendingTail` (`=SUM(A1:ZZ1)` with `insert_cols_at(2, 1, 0)` + `remove_col_at(2)`)!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 10).unwrap();

        let mut calc = CalcGraph::new();
        let (fid_r, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
        let (fid_c, _) = set_formula(&mut wb, &mut calc, s0, 1, 0, "=SUM(A1:ZZ1)");
        calc.recalculate_dirty(&mut wb, &[]);

        wb.sheet_mut(s0).unwrap().insert_rows_at(2, 1, 0).unwrap();
        wb.sheet_mut(s0).unwrap().insert_cols_at(2, 1, 0).unwrap();
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid_r, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100001)"
        );
        assert_eq!(
            calc.format_formula(&wb, fid_c, FormulaDialect::DisplayLocale),
            "=SUM(A1:AAA1)"
        );

        wb.sheet_mut(s0).unwrap().remove_row_at(2);
        wb.sheet_mut(s0).unwrap().remove_col_at(2);
        assert_eq!(
            calc.format_formula(&wb, fid_r, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100000)"
        );
        assert_eq!(
            calc.format_formula(&wb, fid_c, FormulaDialect::DisplayLocale),
            "=SUM(A1:ZZ1)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid_r, FormulaDialect::DisplayLocale),
            "=SUM(A1:A100000)"
        );
        assert_eq!(
            calc.format_formula(&wb, fid_c, FormulaDialect::DisplayLocale),
            "=SUM(A1:ZZ1)"
        );
    }
}
