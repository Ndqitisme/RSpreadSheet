//! Round-4 Surgical Adversarial Regression Suite closing all 4 defects from `#171`:
//! - `N1`: `64`- and `100`-level nested higher-order & short-circuit functions invoked via
//!   `EtaBuiltin` (`LET(m, MAP, m(...))`, `DefinedName` `MY_MAP = MAP`, inline `(IF(TRUE, MAP, REDUCE))(...)`,
//!   `REDUCE`/`SCAN`/`BYROW`/`BYCOL`/`MAKEARRAY`, `IFS`/`SWITCH`/`CHOOSE`/`IF`/`IFERROR`/`IFNA`, and
//!   value-level `EtaBuiltin` callbacks) on a hard-locked `1 MiB` thread stack (`debug` & `--release`).
//! - `N2`: `upgrade_ast_axes` marks `*changed = true` whenever `AxisSpanWitness` is refreshed on
//!   mid-range insertions, preserving newly inserted interior rows/columns across subsequent boundary deletions
//!   on both small (`A2:A5`) and `> 4,096`-entry (`A101:A5100`, `CW1:GMB1`, `101:5100`) spans.
//! - `N4`: `circular_spill_ghosts` / `circular_spill_owners` track relative visual `(dr, dc)` offsets
//!   from `anchor` and reconcile across `insert_rows_at` / `insert_cols_at` / `remove_row_at`, breaking
//!   ghost-spill cycles cleanly when former ghost cells shift outside the spill footprint (including cross-sheet)
//!   while keeping true cycles locked in `#CALC!`.
//! - `V5`: Exact `PendingTail` delta resolution across all 5 combinations of partially-deleted mid-insert batches,
//!   repeated 1-row mid-insert+delete runs merged ahead of natural tail deletions, pure natural tail expansion/deletion,
//!   and multi-peer (`peer = 0, 1, 2`) row & column (`=SUM(A1:ZZ1)`) edits.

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

fn build_let_eta_map(levels: usize) -> String {
    let mut inner = String::from("1");
    for i in 0..levels {
        inner = format!("LET(m{i}, MAP, m{i}({{1}}, LAMBDA(x{i}, x{i} + {inner})))");
    }
    format!("={inner}")
}

fn build_def_eta_map(levels: usize) -> String {
    let mut inner = String::from("1");
    for i in 0..levels {
        inner = format!("MY_MAP({{1}}, LAMBDA(x{i}, x{i} + {inner}))");
    }
    format!("={inner}")
}

fn build_inline_callee_eta_map(levels: usize) -> String {
    let mut inner = String::from("1");
    for i in 0..levels {
        inner = format!("IF(TRUE, MAP, REDUCE)({{1}}, LAMBDA(x{i}, x{i} + {inner}))");
    }
    format!("={inner}")
}

fn build_let_eta_reduce(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!(
            "LET(r{i}, REDUCE, r{i}(0, {{1}}, LAMBDA(a{i}, x{i}, a{i} + x{i} + {inner})))"
        );
    }
    format!("={inner}")
}

fn build_def_eta_reduce(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!("MY_REDUCE(0, {{1}}, LAMBDA(a{i}, x{i}, a{i} + x{i} + {inner}))");
    }
    format!("={inner}")
}

fn build_let_eta_scan(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!(
            "LET(s{i}, SCAN, @s{i}(0, {{1}}, LAMBDA(a{i}, x{i}, a{i} + x{i} + {inner})))"
        );
    }
    format!("={inner}")
}

fn build_def_eta_byrow(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!("@MY_BYROW({{1}}, LAMBDA(r{i}, SUM(r{i}) + {inner}))");
    }
    format!("={inner}")
}

fn build_def_eta_bycol(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!("@MY_BYCOL({{1}}, LAMBDA(c{i}, SUM(c{i}) + {inner}))");
    }
    format!("={inner}")
}

fn build_def_eta_makearray(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        inner = format!("@MY_MAKEARRAY(1, 1, LAMBDA(r{i}, c{i}, r{i} + {inner}))");
    }
    format!("={inner}")
}

fn build_let_eta_ifs(levels: usize) -> String {
    let mut inner = String::from("0");
    for i in 0..levels {
        // Note: `1/0` in untaken branch also verifies lazy short-circuiting through EtaBuiltin!
        inner = format!("LET(f{i}, IFS, f{i}(FALSE, 1/0, TRUE, 1 + ({inner})))");
    }
    format!("={inner}")
}

fn build_def_eta_switch(levels: usize) -> String {
    let mut inner = String::from("0");
    for _ in 0..levels {
        inner = format!("MY_SWITCH(2, 1, 1/0, 2, 1 + ({inner}), 1/0)");
    }
    format!("={inner}")
}

fn build_def_eta_choose(levels: usize) -> String {
    let mut inner = String::from("0");
    for _ in 0..levels {
        inner = format!("MY_CHOOSE(2, 1/0, 1 + ({inner}), 1/0)");
    }
    format!("={inner}")
}

// ============================================================================
// N1: EtaBuiltin higher-order & control-flow calls at 64 & 100 levels on 1 MiB stack
// ============================================================================

#[test]
fn regression_r4_n1_eta_builtin_let_and_defined_name_64_and_100_on_1mib_stack() {
    let handle = std::thread::Builder::new()
        .name("wasm-1mib-r4-n1".into())
        .stack_size(1024 * 1024)
        .spawn(|| {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            let mut calc = CalcGraph::new();

            for (alias, target) in [
                ("MY_MAP", "MAP"),
                ("MY_REDUCE", "REDUCE"),
                ("MY_SCAN", "SCAN"),
                ("MY_BYROW", "BYROW"),
                ("MY_BYCOL", "BYCOL"),
                ("MY_MAKEARRAY", "MAKEARRAY"),
                ("MY_IFS", "IFS"),
                ("MY_SWITCH", "SWITCH"),
                ("MY_CHOOSE", "CHOOSE"),
            ] {
                wb.set_defined_name(DefinedName::new(alias, None, target));
            }

            // 1. Exact #171 reproducers at 64 AND 100 levels:
            //    `LET(m, MAP, m({1}, LAMBDA(...)))` & `MY_MAP({1}, LAMBDA(...))`
            set_formula(&mut wb, &mut calc, s0, 0, 0, &build_let_eta_map(64));
            set_formula(&mut wb, &mut calc, s0, 1, 0, &build_let_eta_map(100));
            set_formula(&mut wb, &mut calc, s0, 2, 0, &build_def_eta_map(64));
            set_formula(&mut wb, &mut calc, s0, 3, 0, &build_def_eta_map(100));
            set_formula(
                &mut wb,
                &mut calc,
                s0,
                4,
                0,
                &build_inline_callee_eta_map(100),
            );

            // 2. All sibling higher-order builtins via LET & DefinedName EtaBuiltin at 64 & 100 levels
            set_formula(&mut wb, &mut calc, s0, 5, 0, &build_let_eta_reduce(64));
            set_formula(&mut wb, &mut calc, s0, 6, 0, &build_def_eta_reduce(100));
            set_formula(&mut wb, &mut calc, s0, 7, 0, &build_let_eta_scan(64));
            set_formula(&mut wb, &mut calc, s0, 8, 0, &build_def_eta_byrow(100));
            set_formula(&mut wb, &mut calc, s0, 9, 0, &build_def_eta_bycol(100));
            set_formula(&mut wb, &mut calc, s0, 10, 0, &build_def_eta_makearray(100));

            // 3. Control-flow short-circuit builtins via LET & DefinedName EtaBuiltin at 64 & 100 levels
            set_formula(&mut wb, &mut calc, s0, 11, 0, &build_let_eta_ifs(64));
            set_formula(&mut wb, &mut calc, s0, 12, 0, &build_let_eta_ifs(100));
            set_formula(&mut wb, &mut calc, s0, 13, 0, &build_def_eta_switch(100));
            set_formula(&mut wb, &mut calc, s0, 14, 0, &build_def_eta_choose(100));

            // 4. Value-level EtaBuiltin callbacks passed into MAP / MAKEARRAY / REDUCE
            set_formula(
                &mut wb,
                &mut calc,
                s0,
                15,
                0,
                "=SUM(MAP({TRUE;FALSE}, {10;20}, {30;40}, IF))",
            );
            set_formula(
                &mut wb,
                &mut calc,
                s0,
                16,
                0,
                "=SUM(MAP({1;2}, {100;200}, {300;400}, CHOOSE))",
            );
            set_formula(
                &mut wb,
                &mut calc,
                s0,
                17,
                0,
                "=SUM(MAP({#DIV/0!;5}, {99;88}, IFERROR))",
            );
            set_formula(
                &mut wb,
                &mut calc,
                s0,
                18,
                0,
                "=SUM(MAP({FALSE;TRUE}, {10;15}, {TRUE;TRUE}, {25;35}, IFS))",
            );
            set_formula(
                &mut wb,
                &mut calc,
                s0,
                19,
                0,
                "=SUM(MAP({2;9}, {1;1}, {10;10}, {2;2}, {20;20}, {70;70}, SWITCH))",
            );

            // 5. Exceeding MAX_EVAL_DEPTH (200 levels * 2 FuncCalls = 400 > 256, within MAX_PARSE_DEPTH 1024)
            //    via LET/DefinedName EtaBuiltin + circular DefinedName alias returns #CALC! cleanly!
            wb.set_defined_name(DefinedName::new("LOOP_A", None, "LOOP_B"));
            wb.set_defined_name(DefinedName::new("LOOP_B", None, "LOOP_A"));
            set_formula(&mut wb, &mut calc, s0, 20, 0, &build_let_eta_map(200));
            set_formula(&mut wb, &mut calc, s0, 21, 0, &build_def_eta_map(300));
            set_formula(&mut wb, &mut calc, s0, 22, 0, "=LOOP_A(1)");

            let rep = calc.recalculate_dirty(&mut wb, &[]);
            assert!(rep.circular_cells.is_empty());

            assert_eq!(num_at(&wb, s0, 0, 0), 65.0);
            assert_eq!(num_at(&wb, s0, 1, 0), 101.0);
            assert_eq!(num_at(&wb, s0, 2, 0), 65.0);
            assert_eq!(num_at(&wb, s0, 3, 0), 101.0);
            assert_eq!(num_at(&wb, s0, 4, 0), 101.0);

            assert_eq!(num_at(&wb, s0, 5, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 6, 0), 100.0);
            assert_eq!(num_at(&wb, s0, 7, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 8, 0), 100.0);
            assert_eq!(num_at(&wb, s0, 9, 0), 100.0);
            assert_eq!(num_at(&wb, s0, 10, 0), 100.0);

            assert_eq!(num_at(&wb, s0, 11, 0), 64.0);
            assert_eq!(num_at(&wb, s0, 12, 0), 100.0);
            assert_eq!(num_at(&wb, s0, 13, 0), 100.0);
            assert_eq!(num_at(&wb, s0, 14, 0), 100.0);

            assert_eq!(num_at(&wb, s0, 15, 0), 50.0); // 10 + 40
            assert_eq!(num_at(&wb, s0, 16, 0), 500.0); // 100 + 400
            assert_eq!(num_at(&wb, s0, 17, 0), 104.0); // 99 + 5
            assert_eq!(num_at(&wb, s0, 18, 0), 40.0); // 25 + 15
            assert_eq!(num_at(&wb, s0, 19, 0), 90.0); // 20 + 70

            assert_eq!(val_at(&wb, s0, 20, 0), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 21, 0), CellValue::Error(CellError::Calc));
            assert_eq!(val_at(&wb, s0, 22, 0), CellValue::Error(CellError::Calc));
        })
        .expect("spawn 1 MiB stack thread");

    handle
        .join()
        .expect("1 MiB stack thread overflowed or panicked");
}

// ============================================================================
// N2: Witness refresh persists `*changed = true` across mid-insert + boundary delete
// ============================================================================

#[test]
fn regression_r4_n2_witness_refresh_persists_inserted_interior_rows_and_cols() {
    // 1. Exact #171 Case 1:
    //    `A1..A5 = 1`, `=SUM(A2:A5)` -> `insert_rows_at(2, 1, 0)` + `A3 = 100` + `recalculate_dirty`
    //    (`=SUM(A2:A6)` = `104.0`) -> `remove_row_at(1)` (delete `A2`) -> `=SUM(A2:A5)` (`103.0`)!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 3).unwrap();
        for r in 0..5u32 {
            set_num(&mut wb, s0, r, 0, 1.0);
        }
        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A2:A5)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 4.0);

        wb.sheet_mut(s0).unwrap().insert_rows_at(2, 1, 0).unwrap();
        let a3 = set_num(&mut wb, s0, 2, 0, 100.0);
        calc.recalculate_dirty(&mut wb, &[a3]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A2:A6)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 104.0);

        wb.sheet_mut(s0).unwrap().remove_row_at(1);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A2:A5)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(A2:A5)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 103.0);
    }

    // 2. Exact #171 Case 2 (> 4,096 rows):
    //    `=SUM(A101:A5100)` (`1.0` each, `A1..A100 = 1000.0`) -> `insert_rows_at(101, 500, 0)` (`= 1.0`)
    //    + `recalculate_dirty` (`5500.0`) -> `remove_row_at(100)` (delete `A101`)
    //    -> `=SUM(A101:A5599)` (`5499.0`), plus reversed `A5100:A101` & whole-row `101:5100`!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(5_150, 4).unwrap();
        for r in 0..100u32 {
            set_num(&mut wb, s0, r, 0, 1000.0); // Outer rows above A101
        }
        for r in 100..5_100u32 {
            set_num(&mut wb, s0, r, 0, 1.0);
        }

        let mut calc = CalcGraph::new();
        let (fid_fwd, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A101:A5100)");
        let (fid_rev, _) = set_formula(&mut wb, &mut calc, s0, 0, 2, "=SUM(A5100:A101)");
        let (fid_row, _) = set_formula(&mut wb, &mut calc, s0, 0, 3, "=SUM(101:5100)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 0, 1), 5000.0);
        assert_eq!(num_at(&wb, s0, 0, 2), 5000.0);
        assert_eq!(num_at(&wb, s0, 0, 3), 5000.0);

        wb.sheet_mut(s0)
            .unwrap()
            .insert_rows_at(101, 500, 0)
            .unwrap();
        for r in 101..601u32 {
            set_num(&mut wb, s0, r, 0, 1.0);
        }
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid_fwd, FormulaDialect::DisplayLocale),
            "=SUM(A101:A5600)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 5500.0);
        assert_eq!(num_at(&wb, s0, 0, 2), 5500.0);
        assert_eq!(num_at(&wb, s0, 0, 3), 5500.0);

        // Delete top boundary row A101 (`idx = 100`) -> MUST preserve all 500 newly inserted rows!
        wb.sheet_mut(s0).unwrap().remove_row_at(100);
        assert_eq!(
            calc.format_formula(&wb, fid_fwd, FormulaDialect::DisplayLocale),
            "=SUM(A101:A5599)"
        );
        assert_eq!(
            calc.format_formula(&wb, fid_rev, FormulaDialect::DisplayLocale),
            "=SUM(A101:A5599)"
        );
        assert_eq!(
            calc.format_formula(&wb, fid_row, FormulaDialect::DisplayLocale),
            "=SUM(101:5599)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid_fwd, FormulaDialect::DisplayLocale),
            "=SUM(A101:A5599)"
        );
        assert_eq!(num_at(&wb, s0, 0, 1), 5499.0);
        assert_eq!(num_at(&wb, s0, 0, 2), 5499.0);
        assert_eq!(num_at(&wb, s0, 0, 3), 5499.0);
    }

    // 3. Column axis counterpart (`=SUM(B1:E1)` + `insert_cols_at(2, 1, 0)` + `remove_col_at(1)`)
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(3, 10).unwrap();
        for c in 0..5u32 {
            set_num(&mut wb, s0, 0, c, 1.0);
        }
        let mut calc = CalcGraph::new();
        let (fid, _) = set_formula(&mut wb, &mut calc, s0, 1, 0, "=SUM(B1:E1)");
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(num_at(&wb, s0, 1, 0), 4.0);

        wb.sheet_mut(s0).unwrap().insert_cols_at(2, 1, 0).unwrap();
        let c1 = set_num(&mut wb, s0, 0, 2, 100.0);
        calc.recalculate_dirty(&mut wb, &[c1]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(B1:F1)"
        );
        assert_eq!(num_at(&wb, s0, 1, 0), 104.0);

        wb.sheet_mut(s0).unwrap().remove_col_at(1);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(B1:E1)"
        );
        calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(
            calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
            "=SUM(B1:E1)"
        );
        assert_eq!(num_at(&wb, s0, 1, 0), 103.0);

        // Bottom-boundary deletion counterpart: `=SUM(A2:A5)` + `insert_rows_at(4, 1, 0)` + `A5=100`
        // + `recalculate_dirty` (`=SUM(A2:A6)` = `104.0`) -> `remove_row_at(5)` (delete `A6`) -> `=SUM(A2:A5)` (`103.0`)!
        let mut wb_bot = Workbook::new();
        let sb = wb_bot.active_sheet;
        wb_bot.sheet_mut(sb).unwrap().ensure_grid_size(10, 3).unwrap();
        for r in 0..5u32 {
            set_num(&mut wb_bot, sb, r, 0, 1.0);
        }
        let mut calc_bot = CalcGraph::new();
        let (fid_bot, _) = set_formula(&mut wb_bot, &mut calc_bot, sb, 0, 1, "=SUM(A2:A5)");
        calc_bot.recalculate_dirty(&mut wb_bot, &[]);
        wb_bot.sheet_mut(sb).unwrap().insert_rows_at(4, 1, 0).unwrap();
        let a5 = set_num(&mut wb_bot, sb, 4, 0, 100.0);
        calc_bot.recalculate_dirty(&mut wb_bot, &[a5]);
        assert_eq!(num_at(&wb_bot, sb, 0, 1), 104.0);
        wb_bot.sheet_mut(sb).unwrap().remove_row_at(5);
        assert_eq!(
            calc_bot.format_formula(&wb_bot, fid_bot, FormulaDialect::DisplayLocale),
            "=SUM(A2:A5)"
        );
        calc_bot.recalculate_dirty(&mut wb_bot, &[]);
        assert_eq!(num_at(&wb_bot, sb, 0, 1), 103.0);
    }
}

// ============================================================================
// N4: Ghost-spill cycles break cleanly when row/col insertion shifts cell out of footprint
// ============================================================================

#[test]
fn regression_r4_n4_insert_row_or_col_breaks_ghost_spill_cycle_while_true_cycles_hold() {
    // 1. Exact #171 reproducer (in BOTH registration orders):
    //    `A1 = =IFERROR(B2, 0) + D1` (`D1=1`), `B1 = =VSTACK(1, A1 + 1)` -> `#CALC!`
    //    -> `insert_rows_at(1, 1, 0)` pushes `A1`'s ref to `B3` while `B1` (`2x1`) only spills `B1:B2`!
    //    -> Recovers `circular_cells == []`, `A1 = 1.0`, `B1 = 1.0`, `B2 = 2.0`, `B3 = Empty`!
    //    -> Subsequent `remove_row_at(1)` pulls `B3` back to `B2` and re-locks `[A1, B1]` in `#CALC!`!
    for reverse_order in [false, true] {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_num(&mut wb, s0, 0, 3, 1.0); // D1 = 1.0
        let mut calc = CalcGraph::new();

        let (fid_a1, a1, b1) = if !reverse_order {
            let (fa, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=IFERROR(B2, 0) + D1");
            let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=VSTACK(1, A1 + 1)");
            (fa, a1, b1)
        } else {
            let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=VSTACK(1, A1 + 1)");
            let (fa, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=IFERROR(B2, 0) + D1");
            (fa, a1, b1)
        };

        let mut expected_circ = vec![
            CellCoord::new(a1.0, a1.1, a1.2),
            CellCoord::new(b1.0, b1.1, b1.2),
        ];
        expected_circ.sort_unstable();

        let r1 = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(r1.circular_cells, expected_circ);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));

        // Insert 1 row between B1 (`row 0`) and B2 (`row 1`) -> breaks cycle!
        wb.sheet_mut(s0).unwrap().insert_rows_at(1, 1, 0).unwrap();
        assert_eq!(
            calc.format_formula(&wb, fid_a1, FormulaDialect::DisplayLocale),
            "=IFERROR(B3,0)+D1"
        );
        let r2 = calc.recalculate_dirty(&mut wb, &[]);
        assert!(r2.circular_cells.is_empty());
        assert_eq!(num_at(&wb, s0, 0, 0), 1.0); // A1 = 1.0
        assert_eq!(num_at(&wb, s0, 0, 1), 1.0); // B1 = 1.0
        assert_eq!(num_at(&wb, s0, 1, 1), 2.0); // B2 = 2.0
        assert_eq!(val_at(&wb, s0, 2, 1), CellValue::Empty); // B3 = Empty

        // Delete inserted row (`remove_row_at(1)`) -> pulls B3 back to B2, restoring cycle `#CALC!`!
        wb.sheet_mut(s0).unwrap().remove_row_at(1);
        let r3 = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(r3.circular_cells, expected_circ);
        assert_eq!(val_at(&wb, s0, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 0, 1), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 1, 1), CellValue::Empty);
    }

    // 2. Horizontal `HSTACK` + `insert_cols_at(2, 1, 0)` breaks cycle cleanly!
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_num(&mut wb, s0, 0, 3, 1.0); // D1 = 1.0
        let mut calc = CalcGraph::new();
        let (_, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=IFERROR(C1, 0) + D1");
        let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=HSTACK(1, A1 + 1)");
        let mut expected_circ = vec![
            CellCoord::new(a1.0, a1.1, a1.2),
            CellCoord::new(b1.0, b1.1, b1.2),
        ];
        expected_circ.sort_unstable();

        let r1 = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(r1.circular_cells, expected_circ);

        wb.sheet_mut(s0).unwrap().insert_cols_at(2, 1, 0).unwrap();
        let r2 = calc.recalculate_dirty(&mut wb, &[]);
        assert!(r2.circular_cells.is_empty());
        assert_eq!(num_at(&wb, s0, 0, 0), 1.0); // A1 = 1.0
        assert_eq!(num_at(&wb, s0, 0, 1), 1.0); // B1 = 1.0
        assert_eq!(num_at(&wb, s0, 0, 2), 2.0); // C1 = 2.0
        assert_eq!(val_at(&wb, s0, 0, 3), CellValue::Empty); // old C1 (now D1) = Empty
    }

    // 3. Adversarial checks where cycle is NOT broken by `insert_rows_at`:
    //    (a) `insert_rows_at(0, 1, 0)` shifts BOTH `B1 -> B2` AND `B2 -> B3` together -> stays `#CALC!`!
    //    (b) `A1 = =IFERROR(INDIRECT("B2"), 0) + D1` + `insert_rows_at(1, 1, 0)` -> still reads `"B2"` -> stays `#CALC!`!
    //    (c) Cross-sheet `Sheet2!A1 = =IFERROR(Sheet1!B2, 0) + 1`, `Sheet1!B1 = =VSTACK(1, Sheet2!A1 + 1)`
    //        -> `Sheet1.insert_rows_at(1, 1, 0)` wakes `Sheet2!A1` and recovers cleanly!
    {
        // (a) Insert above B1 (`idx = 0`)
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        set_num(&mut wb, s0, 0, 3, 1.0);
        let mut calc = CalcGraph::new();
        let (_, a1) = set_formula(&mut wb, &mut calc, s0, 0, 0, "=IFERROR(B2, 0) + D1");
        let (_, b1) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=VSTACK(1, A1 + 1)");
        let mut expected_circ = vec![
            CellCoord::new(a1.0, a1.1, a1.2),
            CellCoord::new(b1.0, b1.1, b1.2),
        ];
        expected_circ.sort_unstable();
        assert_eq!(calc.recalculate_dirty(&mut wb, &[]).circular_cells, expected_circ);

        wb.sheet_mut(s0).unwrap().insert_rows_at(0, 1, 0).unwrap();
        let rep_above = calc.recalculate_dirty(&mut wb, &[]);
        assert_eq!(rep_above.circular_cells, expected_circ);
        assert_eq!(val_at(&wb, s0, 1, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb, s0, 1, 1), CellValue::Error(CellError::Calc));

        // (b) `INDIRECT("B2")` + `insert_rows_at(1, 1, 0)`
        let mut wb_ind = Workbook::new();
        let si = wb_ind.active_sheet;
        set_num(&mut wb_ind, si, 0, 3, 1.0);
        let mut calc_ind = CalcGraph::new();
        let (_, ia1) =
            set_formula(&mut wb_ind, &mut calc_ind, si, 0, 0, "=IFERROR(INDIRECT(\"B2\"), 0) + D1");
        let (_, ib1) = set_formula(&mut wb_ind, &mut calc_ind, si, 0, 1, "=VSTACK(1, A1 + 1)");
        let mut exp_ind = vec![
            CellCoord::new(ia1.0, ia1.1, ia1.2),
            CellCoord::new(ib1.0, ib1.1, ib1.2),
        ];
        exp_ind.sort_unstable();
        assert_eq!(
            calc_ind.recalculate_dirty(&mut wb_ind, &[]).circular_cells,
            exp_ind
        );
        wb_ind.sheet_mut(si).unwrap().insert_rows_at(1, 1, 0).unwrap();
        let rep_ind = calc_ind.recalculate_dirty(&mut wb_ind, &[]);
        assert_eq!(rep_ind.circular_cells, exp_ind);
        assert_eq!(val_at(&wb_ind, si, 0, 0), CellValue::Error(CellError::Calc));
        assert_eq!(val_at(&wb_ind, si, 0, 1), CellValue::Error(CellError::Calc));

        // (c) Cross-sheet ghost-spill cycle broken by `Sheet1.insert_rows_at(1, 1, 0)`
        let mut wb_xs = Workbook::new();
        let s1 = wb_xs.active_sheet;
        let s2 = wb_xs.add_sheet("Sheet2").unwrap();
        let mut calc_xs = CalcGraph::new();
        let (_, s2_a1) =
            set_formula(&mut wb_xs, &mut calc_xs, s2, 0, 0, "=IFERROR(Sheet1!B2, 0) + 1");
        let (_, s1_b1) =
            set_formula(&mut wb_xs, &mut calc_xs, s1, 0, 1, "=VSTACK(1, Sheet2!A1 + 1)");
        let mut exp_xs = vec![
            CellCoord::new(s2_a1.0, s2_a1.1, s2_a1.2),
            CellCoord::new(s1_b1.0, s1_b1.1, s1_b1.2),
        ];
        exp_xs.sort_unstable();
        assert_eq!(
            calc_xs.recalculate_dirty(&mut wb_xs, &[]).circular_cells,
            exp_xs
        );

        wb_xs.sheet_mut(s1).unwrap().insert_rows_at(1, 1, 0).unwrap();
        let rep_xs = calc_xs.recalculate_dirty(&mut wb_xs, &[]);
        assert!(rep_xs.circular_cells.is_empty());
        assert_eq!(num_at(&wb_xs, s2, 0, 0), 1.0);
        assert_eq!(num_at(&wb_xs, s1, 0, 1), 1.0);
        assert_eq!(num_at(&wb_xs, s1, 1, 1), 2.0);

        // (d) 3x1 spill `B1 = =VSTACK(1, 2, A1 + 1)`, `A1 = =IFERROR(B2, 0) + D1`:
        //     1st `insert_rows_at(1, 1, 0)` shifts ref `B2 -> B3` (STILL inside `B1:B3` -> `#CALC!`),
        //     `remove_row_at(1)` shifts ref `B3 -> B2` (STILL inside `B1:B3` without aliasing bug -> `#CALC!`),
        //     then 2x `insert_rows_at(1, 1, 0)` shifts ref `B2 -> B4` (OUTSIDE `B1:B3` -> recovers!)!
        let mut wb_3 = Workbook::new();
        let s3 = wb_3.active_sheet;
        set_num(&mut wb_3, s3, 0, 3, 1.0);
        let mut calc_3 = CalcGraph::new();
        let (_, a3) = set_formula(&mut wb_3, &mut calc_3, s3, 0, 0, "=IFERROR(B2, 0) + D1");
        let (_, b3) = set_formula(&mut wb_3, &mut calc_3, s3, 0, 1, "=VSTACK(1, 2, A1 + 1)");
        let mut exp_3 = vec![
            CellCoord::new(a3.0, a3.1, a3.2),
            CellCoord::new(b3.0, b3.1, b3.2),
        ];
        exp_3.sort_unstable();
        assert_eq!(calc_3.recalculate_dirty(&mut wb_3, &[]).circular_cells, exp_3);

        wb_3.sheet_mut(s3).unwrap().insert_rows_at(1, 1, 0).unwrap(); // ref at B3 (dr=2) -> still circular!
        assert_eq!(calc_3.recalculate_dirty(&mut wb_3, &[]).circular_cells, exp_3);
        wb_3.sheet_mut(s3).unwrap().remove_row_at(1); // ref back at B2 (dr=1) -> still circular!
        assert_eq!(calc_3.recalculate_dirty(&mut wb_3, &[]).circular_cells, exp_3);

        wb_3.sheet_mut(s3).unwrap().insert_rows_at(1, 2, 0).unwrap(); // ref at B4 -> breaks cycle!
        let rep_3_ok = calc_3.recalculate_dirty(&mut wb_3, &[]);
        assert!(rep_3_ok.circular_cells.is_empty());
        assert_eq!(num_at(&wb_3, s3, 0, 0), 1.0);
        assert_eq!(num_at(&wb_3, s3, 0, 1), 1.0);
        assert_eq!(num_at(&wb_3, s3, 1, 1), 2.0);
        assert_eq!(num_at(&wb_3, s3, 2, 1), 2.0);
        assert_eq!(val_at(&wb_3, s3, 3, 1), CellValue::Empty);
    }
}

// ============================================================================
// V5: All 5 PendingTail combinations from #171 & #172
// ============================================================================

#[test]
fn regression_r4_v5_all_five_pending_tail_insert_delete_natural_and_multipeer_combinations() {
    for use_calc_hook in [false, true] {
        // (1) Sheet 10 rows `=SUM(A1:A100000)` -> `insert_rows_at(2, 2, 0)` + `remove_row_at(2)` (+1 net row)
        //     -> MUST be `=SUM(A1:A100001)`! (Also check removing the 2nd inserted row `idx = 3`!)
        for del_idx in [2u32, 3u32] {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 2).unwrap();
            let mut calc = CalcGraph::new();
            let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
            calc.recalculate_dirty(&mut wb, &[]);

            wb.sheet_mut(s0).unwrap().insert_rows_at(2, 2, 0).unwrap();
            assert_eq!(
                calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100002)"
            );
            if use_calc_hook {
                calc.remove_rows_at(&mut wb, s0, del_idx, 1);
            } else {
                wb.sheet_mut(s0).unwrap().remove_row_at(del_idx);
            }
            assert_eq!(
                calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100001)"
            );
            calc.recalculate_dirty(&mut wb, &[]);
            assert_eq!(
                calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100001)"
            );
        }

        // (2) Sheet 10 rows `=SUM(A1:A100000)` -> `2 x [insert_rows_at(2, 1, 0) + remove_row_at(2)]`
        //     + `A50 = 10` + `remove_row_at(49)` -> MUST shrink to `=SUM(A1:A99999)`!
        {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 2).unwrap();
            let mut calc = CalcGraph::new();
            let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
            calc.recalculate_dirty(&mut wb, &[]);

            for _ in 0..2 {
                wb.sheet_mut(s0).unwrap().insert_rows_at(2, 1, 0).unwrap();
                if use_calc_hook {
                    calc.remove_rows_at(&mut wb, s0, 2, 1);
                } else {
                    wb.sheet_mut(s0).unwrap().remove_row_at(2);
                }
            }
            assert_eq!(
                calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100000)"
            );

            set_num(&mut wb, s0, 49, 0, 10.0); // A50 = 10
            assert_eq!(
                calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100000)"
            );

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
        }

        // Also check batch `insert_rows_at(2, 3, 0)` + delete all 3 + `A50 = 10` + `remove_row_at(49)` -> `=SUM(A1:A99999)`!
        {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 2).unwrap();
            let mut calc = CalcGraph::new();
            let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
            calc.recalculate_dirty(&mut wb, &[]);

            wb.sheet_mut(s0).unwrap().insert_rows_at(2, 3, 0).unwrap();
            if use_calc_hook {
                calc.remove_rows_at(&mut wb, s0, 2, 3);
            } else {
                for _ in 0..3 {
                    wb.sheet_mut(s0).unwrap().remove_row_at(2);
                }
            }
            set_num(&mut wb, s0, 49, 0, 10.0);
            if use_calc_hook {
                calc.remove_rows_at(&mut wb, s0, 49, 1);
            } else {
                wb.sheet_mut(s0).unwrap().remove_row_at(49);
            }
            assert_eq!(
                calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
                "=SUM(A1:A99999)"
            );
        }

        // (3) & (4) Sheet 10 rows -> `insert_rows_at(2, 1, 0)` + `remove_row_at(2)` -> `=SUM(A1:A100000)`,
        //     then `A50 = 10` -> `=SUM(A1:A100000)` -> `remove_row_at(49)` -> `=SUM(A1:A99999)`
        //     -> `A60 = 25` -> `=SUM(A1:A99999)` (`25.0`)!
        {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 2).unwrap();
            let mut calc = CalcGraph::new();
            let (fid, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
            calc.recalculate_dirty(&mut wb, &[]);

            wb.sheet_mut(s0).unwrap().insert_rows_at(2, 1, 0).unwrap();
            if use_calc_hook {
                calc.remove_rows_at(&mut wb, s0, 2, 1);
            } else {
                wb.sheet_mut(s0).unwrap().remove_row_at(2);
            }
            assert_eq!(
                calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100000)"
            );

            set_num(&mut wb, s0, 49, 0, 10.0);
            assert_eq!(
                calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100000)"
            );

            if use_calc_hook {
                calc.remove_rows_at(&mut wb, s0, 49, 1);
            } else {
                wb.sheet_mut(s0).unwrap().remove_row_at(49);
            }
            assert_eq!(
                calc.format_formula(&wb, fid, FormulaDialect::DisplayLocale),
                "=SUM(A1:A99999)"
            );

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

        // (5) Multi-peer (`peer = 1`, `peer = 2`, `peer = 0`) + mixed deletions + natural tail deletions
        //     on BOTH rows (`=SUM(A1:A100000)`) AND columns (`=SUM(A1:ZZ1)`)!
        {
            let mut wb = Workbook::new();
            let s0 = wb.active_sheet;
            wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 10).unwrap();
            let mut calc = CalcGraph::new();
            let (fid_r, _) = set_formula(&mut wb, &mut calc, s0, 0, 1, "=SUM(A1:A100000)");
            let (fid_c, _) = set_formula(&mut wb, &mut calc, s0, 1, 0, "=SUM(A1:ZZ1)");
            calc.recalculate_dirty(&mut wb, &[]);

            // Row axis:
            // +2 rows (peer=1) - 1 row (peer=1) = +1
            // +1 row  (peer=2) - 1 row (peer=2) = +0
            // +2 rows (peer=0) - 1 row (peer=0) = +1  (cumulative +2: A100002)
            // + natural A50=10 - remove_row_at(49) = -1 (cumulative +1: A100001)
            wb.sheet_mut(s0).unwrap().insert_rows_at(2, 2, 1).unwrap();
            wb.sheet_mut(s0).unwrap().remove_row_at(2);
            wb.sheet_mut(s0).unwrap().insert_rows_at(4, 1, 2).unwrap();
            wb.sheet_mut(s0).unwrap().remove_row_at(4);
            wb.sheet_mut(s0).unwrap().insert_rows_at(1, 2, 0).unwrap();
            wb.sheet_mut(s0).unwrap().remove_row_at(1);
            assert_eq!(
                calc.format_formula(&wb, fid_r, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100002)"
            );
            let a50 = set_num(&mut wb, s0, 49, 0, 10.0);
            if use_calc_hook {
                calc.remove_rows_at(&mut wb, s0, 49, 1);
            } else {
                wb.sheet_mut(s0).unwrap().remove_row_at(49);
            }
            assert_eq!(
                calc.format_formula(&wb, fid_r, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100001)"
            );

            // Column axis (`ZZ` = col 701 -> +2 cols `AAA`, `AAB`; -1 natural tail col -> `AAA`!):
            // +1 col (peer=1) - 1 col (peer=1) = +0
            // +2 cols (peer=0) - 1 col (peer=0) = +1 (`AAA1`)
            // + natural col 40 (`AO1 = 7`) - remove_col_at(40) = -1 (`ZZ1`)!
            wb.sheet_mut(s0).unwrap().insert_cols_at(3, 1, 1).unwrap();
            wb.sheet_mut(s0).unwrap().remove_col_at(3);
            wb.sheet_mut(s0).unwrap().insert_cols_at(2, 2, 0).unwrap();
            wb.sheet_mut(s0).unwrap().remove_col_at(2);
            assert_eq!(
                calc.format_formula(&wb, fid_c, FormulaDialect::DisplayLocale),
                "=SUM(A1:AAA1)"
            );
            set_num(&mut wb, s0, 0, 40, 7.0);
            if use_calc_hook {
                calc.remove_cols_at(&mut wb, s0, 40, 1);
            } else {
                wb.sheet_mut(s0).unwrap().remove_col_at(40);
            }
            assert_eq!(
                calc.format_formula(&wb, fid_c, FormulaDialect::DisplayLocale),
                "=SUM(A1:ZZ1)"
            );

            let _ = a50;
            calc.recalculate_dirty(&mut wb, &[]);
            assert_eq!(
                calc.format_formula(&wb, fid_r, FormulaDialect::DisplayLocale),
                "=SUM(A1:A100001)"
            );
            assert_eq!(
                calc.format_formula(&wb, fid_c, FormulaDialect::DisplayLocale),
                "=SUM(A1:ZZ1)"
            );
        }
    }
}

#[test]
fn regression_r2_overlay_dynamic_array_spill_and_groupby_pivotby_single_key_depth2() {
    use rspreadsheet_calc::EvalScalar;
    use rspreadsheet_model::{CellCoord, CellError};

    // 1. #49 #10: eval_overlay_dependents propagates dynamic-array spill cells (B5:B6) into C5=SUM(B5:B6) & D5=SUM(B5#).
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 5).unwrap();
        let (_, r_a5, c_a5) = set_num(&mut wb, s0, 4, 0, 10.0); // A5 = 10
        let (_, r_a6, c_a6) = set_num(&mut wb, s0, 5, 0, 20.0); // A6 = 20
        let _ = (r_a5, c_a5);

        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 4, 1, "=A5:A6*2"); // B5 -> B5=20, B6=40
        set_formula(&mut wb, &mut calc, s0, 4, 2, "=SUM(B5:B6)"); // C5 -> 60
        set_formula(&mut wb, &mut calc, s0, 4, 3, "=SUM(B5#)"); // D5 -> 60
        calc.recalculate_all(&mut wb);

        assert_eq!(num_at(&wb, s0, 4, 1), 20.0);
        assert_eq!(num_at(&wb, s0, 5, 1), 40.0);
        assert_eq!(num_at(&wb, s0, 4, 2), 60.0);
        assert_eq!(num_at(&wb, s0, 4, 3), 60.0);

        let seed_a6 = CellCoord::new(s0, r_a6, c_a6);
        let overlay = calc.eval_overlay_dependents(&wb, seed_a6, EvalScalar::Number(50.0));
        let sh = wb.sheet(s0).unwrap();
        let (r_b5, c_b5) = sh.cell_ids_at(4, 1).unwrap();
        let (r_b6, c_b6) = sh.cell_ids_at(5, 1).unwrap();
        let (r_c5, c_c5) = sh.cell_ids_at(4, 2).unwrap();
        let (r_d5, c_d5) = sh.cell_ids_at(4, 3).unwrap();

        assert_eq!(overlay.get(&CellCoord::new(s0, r_b5, c_b5)), Some(&EvalScalar::Number(20.0)));
        assert_eq!(overlay.get(&CellCoord::new(s0, r_b6, c_b6)), Some(&EvalScalar::Number(100.0)));
        assert_eq!(overlay.get(&CellCoord::new(s0, r_c5, c_c5)), Some(&EvalScalar::Number(120.0)));
        assert_eq!(overlay.get(&CellCoord::new(s0, r_d5, c_d5)), Some(&EvalScalar::Number(120.0)));

        // Workbook remains unmutated.
        assert_eq!(num_at(&wb, s0, 5, 1), 40.0);
        assert_eq!(num_at(&wb, s0, 4, 2), 60.0);
    }

    // 2. #49 #14: GROUPBY / PIVOTBY with 1 key column and total_depth = ±2 returns #VALUE!.
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        let t_a = wb.strings.intern("A");
        let t_b = wb.strings.intern("B");
        let t_x = wb.strings.intern("X");
        let t_y = wb.strings.intern("Y");
        {
            let sh = wb.sheet_mut(s0).unwrap();
            sh.ensure_grid_size(10, 10).unwrap();
            for (r, (k1, k2, v)) in [(t_a, t_x, 10.0), (t_a, t_y, 20.0), (t_b, t_x, 30.0)]
                .into_iter()
                .enumerate()
            {
                let (rid, c0) = sh.ensure_cell_ids(r as u32, 0).unwrap();
                let (_, c1) = sh.ensure_cell_ids(r as u32, 1).unwrap();
                let (_, c2) = sh.ensure_cell_ids(r as u32, 2).unwrap();
                sh.set_value(rid, c0, CellValue::Text(k1));
                sh.set_value(rid, c1, CellValue::Text(k2));
                sh.set_value(rid, c2, CellValue::Number(v));
            }
        }

        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 4, "=GROUPBY(A1:A3,C1:C3,SUM,0,2)");
        set_formula(&mut wb, &mut calc, s0, 1, 4, "=GROUPBY(A1:A3,C1:C3,SUM,0,-2)");
        set_formula(&mut wb, &mut calc, s0, 2, 4, "=PIVOTBY(A1:A3,B1:B3,C1:C3,SUM,0,2,,1)");
        set_formula(&mut wb, &mut calc, s0, 3, 4, "=PIVOTBY(A1:A3,B1:B3,C1:C3,SUM,0,1,,2)");
        set_formula(&mut wb, &mut calc, s0, 4, 4, "=PIVOTBY(A1:A3,B1:B3,C1:C3,SUM,0,-2,,-2)");
        // 2 key columns + total_depth = 2 still works!
        set_formula(&mut wb, &mut calc, s0, 0, 6, "=GROUPBY(A1:B3,C1:C3,SUM,0,2)");
        calc.recalculate_all(&mut wb);

        let sh = wb.sheet(s0).unwrap();
        for r in 0..5u32 {
            assert_eq!(
                sh.get_value_at(r, 4),
                CellValue::Error(CellError::Value),
                "row {r} single-key total_depth=±2 must evaluate to #VALUE!"
            );
        }
        assert!(
            !matches!(sh.get_value_at(0, 6), CellValue::Error(_)),
            "2-key GROUPBY with total_depth=2 must succeed"
        );
    }
}

/// #62 #3: `CalcGraph::eval_overlay_dependents` covers all three spill overlay edge cases:
/// (a) newly expanded spill pushes downstream dependents into `order` and runs additional passes,
/// (b) `seed` on an active spill ghost pulls `spill_owners[seed]` into BFS, blocks its spill, and
///     preserves `seed` in `overlay` while clearing sibling ghosts,
/// (c) `SpillRef` (`B1#`) resolves against hypothetical overlay spill bounds (expand, shrink, block).
#[test]
fn regression_62_3_eval_overlay_dependents_all_three_cases() {
    use rspreadsheet_calc::EvalScalar;
    use rspreadsheet_model::VisualRect;

    // (a) Newly expanded spill pushes new dependent `D1 = B2*10` (and chained `E1 = D2*10`) into `order`.
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 6).unwrap();
        let (_, r_a1, c_a1) = set_num(&mut wb, s0, 0, 0, 1.0); // A1 = 1
        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 1, "=SEQUENCE(A1)"); // B1 = 1 (1x1, no ghosts)
        set_formula(&mut wb, &mut calc, s0, 0, 3, "=B2*10"); // D1 = B2*10 (initially 0)
        set_formula(&mut wb, &mut calc, s0, 1, 3, "=SEQUENCE(B2)"); // D2 = 0 -> expands when B2=2
        set_formula(&mut wb, &mut calc, s0, 0, 4, "=D3*100"); // E1 depends on D2's new spill D3!
        calc.recalculate_all(&mut wb);

        let seed_a1 = CellCoord::new(s0, r_a1, c_a1);
        let overlay = calc.eval_overlay_dependents(&wb, seed_a1, EvalScalar::Number(3.0));
        let sh = wb.sheet(s0).unwrap();
        let coord = |r, c| {
            let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
            CellCoord::new(s0, rid, cid)
        };
        assert_eq!(overlay.get(&coord(1, 1)), Some(&EvalScalar::Number(2.0))); // B2
        assert_eq!(overlay.get(&coord(2, 1)), Some(&EvalScalar::Number(3.0))); // B3
        assert_eq!(overlay.get(&coord(0, 3)), Some(&EvalScalar::Number(20.0))); // D1 = B2*10
        assert_eq!(overlay.get(&coord(2, 3)), Some(&EvalScalar::Number(2.0))); // D3 from SEQUENCE(2)
        assert_eq!(overlay.get(&coord(0, 4)), Some(&EvalScalar::Number(200.0))); // E1 = D3*100
    }

    // (b) `seed` on active spill ghost `B6` pulls owner `B5` into BFS, blocks `B5` with `#SPILL!`,
    //     preserves `overlay[B6] = 99`, and clears sibling ghost `B7` to `Empty`.
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 5).unwrap();
        set_num(&mut wb, s0, 4, 0, 10.0); // A5 = 10
        set_num(&mut wb, s0, 5, 0, 20.0); // A6 = 20
        set_num(&mut wb, s0, 6, 0, 30.0); // A7 = 30
        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 4, 1, "=A5:A7*2"); // B5 spills B5:B7 (20, 40, 60)
        set_formula(&mut wb, &mut calc, s0, 4, 2, "=ISERROR(B5)"); // C5 = FALSE
        set_formula(&mut wb, &mut calc, s0, 6, 2, "=B7"); // C7 = 60
        calc.recalculate_all(&mut wb);
        assert_eq!(num_at(&wb, s0, 5, 1), 40.0);
        assert_eq!(num_at(&wb, s0, 6, 1), 60.0);

        let sh = wb.sheet(s0).unwrap();
        let coord = |r, c| {
            let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
            CellCoord::new(s0, rid, cid)
        };
        let seed_b6 = coord(5, 1);
        let (overlay, spills) =
            calc.eval_overlay_dependents_with_spills(&wb, seed_b6, EvalScalar::Number(99.0));

        assert_eq!(overlay.get(&seed_b6), Some(&EvalScalar::Number(99.0)));
        assert_eq!(overlay.get(&coord(4, 1)), Some(&EvalScalar::Error(CellError::Spill))); // B5
        assert_eq!(overlay.get(&coord(6, 1)), Some(&EvalScalar::Empty)); // B7 sibling ghost cleared
        assert_eq!(overlay.get(&coord(4, 2)), Some(&EvalScalar::Bool(true))); // C5 = ISERROR(B5)
        assert_eq!(overlay.get(&coord(6, 2)), Some(&EvalScalar::Number(0.0))); // C7 = B7 (Empty -> 0)
        assert_eq!(spills.get(&coord(4, 1)), Some(&None));
    }

    // (c) `SpillRef` (`B1#`) resolves overlay spill bounds when expanding, shrinking, and blocking.
    {
        let mut wb = Workbook::new();
        let s0 = wb.active_sheet;
        wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 5).unwrap();
        let (_, r_a1, c_a1) = set_num(&mut wb, s0, 0, 0, 2.0); // A1 = 2
        let mut calc = CalcGraph::new();
        set_formula(&mut wb, &mut calc, s0, 0, 1, "=SEQUENCE(A1)"); // B1 spills B1:B2
        set_formula(&mut wb, &mut calc, s0, 0, 2, "=SUM(B1#)"); // C1 = 3
        calc.recalculate_all(&mut wb);
        assert_eq!(num_at(&wb, s0, 0, 2), 3.0);

        let sh = wb.sheet(s0).unwrap();
        let coord = |r, c| {
            let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
            CellCoord::new(s0, rid, cid)
        };
        let seed_a1 = CellCoord::new(s0, r_a1, c_a1);

        // Expand: A1 = 4 -> B1# = B1:B4 -> SUM(B1#) = 10
        let (ov_exp, sp_exp) =
            calc.eval_overlay_dependents_with_spills(&wb, seed_a1, EvalScalar::Number(4.0));
        assert_eq!(ov_exp.get(&coord(0, 2)), Some(&EvalScalar::Number(10.0)));
        assert_eq!(
            sp_exp.get(&coord(0, 1)),
            Some(&Some(VisualRect {
                top_row: 0,
                left_col: 1,
                bottom_row: 3,
                right_col: 1,
            }))
        );

        // Shrink: A1 = 1 -> B1# = B1:B1 -> SUM(B1#) = 1
        let (ov_shr, sp_shr) =
            calc.eval_overlay_dependents_with_spills(&wb, seed_a1, EvalScalar::Number(1.0));
        assert_eq!(ov_shr.get(&coord(0, 2)), Some(&EvalScalar::Number(1.0)));
        assert_eq!(
            sp_shr.get(&coord(0, 1)),
            Some(&Some(VisualRect {
                top_row: 0,
                left_col: 1,
                bottom_row: 0,
                right_col: 1,
            }))
        );

        // Block ghost B2 = 99 -> B1 = #SPILL! -> C1 = SUM(B1#) = #SPILL!
        let (ov_blk, sp_blk) =
            calc.eval_overlay_dependents_with_spills(&wb, coord(1, 1), EvalScalar::Number(99.0));
        assert_eq!(
            ov_blk.get(&coord(0, 1)),
            Some(&EvalScalar::Error(CellError::Spill))
        );
        assert_eq!(
            ov_blk.get(&coord(0, 2)),
            Some(&EvalScalar::Error(CellError::Spill))
        );
        assert_eq!(sp_blk.get(&coord(0, 1)), Some(&None));
    }
}

#[test]
fn text_is_ordered_by_letters_before_marks() {
    use rspreadsheet_calc::value::{unicode_cmp_ignore_case, unicode_eq_ignore_case};
    let sorted = [
        "", "1", "a", "à", "Áo", "áo dài", "ăn", "âm", "Bắc", "bằng", "co", "cô", "cơ", "d", "Dũng", "đá", "Đinh", "e", "ê", "Nam",
        "ông", "Quần", "Trung", "ưa", "Vít", "Ý", "图",
    ];
    for (i, a) in sorted.iter().enumerate() {
        for (j, b) in sorted.iter().enumerate() {
            assert_eq!(unicode_cmp_ignore_case(a, b), i.cmp(&j), "{a} against {b}");
            assert_eq!(unicode_eq_ignore_case(a, b), i == j);
        }
    }
    assert!(unicode_cmp_ignore_case("Hoà An", "Hoa Bình").is_lt());
    assert!(unicode_cmp_ignore_case("HOA", "hoa").is_eq());
}
