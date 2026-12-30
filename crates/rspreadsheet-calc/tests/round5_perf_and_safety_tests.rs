//! Targeted regression tests for Round 1 calc-engine safety, bounds, lookup/criteria caching,
//! cycle detection, financial closed-form accuracy, and `wasm32`-equivalent `i64` cast guards.

use std::time::Instant;

use rspreadsheet_calc::CalcGraph;
use rspreadsheet_model::{CellError, CellValue, SheetId, Workbook};

fn eval_cell(wb: &mut Workbook, graph: &mut CalcGraph, r: u32, c: u32, formula: &str) -> CellValue {
    let sid = SheetId(0);
    let (rid, cid) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(r, c).unwrap();
    let fid = graph.parse_and_bind(wb, (sid, rid, cid), formula).unwrap();
    wb.sheet_mut(sid).unwrap().set_formula(rid, cid, Some(fid));
    let _ = graph.recalculate_dirty(wb, &[(sid, rid, cid)]);
    wb.sheet(sid).unwrap().get_value(rid, cid)
}

fn eval_single(formula: &str) -> CellValue {
    let mut wb = Workbook::new();
    let mut graph = CalcGraph::new();
    eval_cell(&mut wb, &mut graph, 0, 0, formula)
}

#[test]
fn wasm32_large_i64_arguments_never_wrap_around() {
    // 2^32 + 1 = 4294967297 would silently truncate to `1` via `as usize` / `as u32` on wasm32!
    assert_eq!(
        eval_single("=SEQUENCE(4294967297, 1)"),
        CellValue::Error(CellError::Value)
    );
    assert_eq!(
        eval_single("=CHOOSE(4294967297, \"a\", \"b\")"),
        CellValue::Error(CellError::Value)
    );
    assert_eq!(
        eval_single("=MAKEARRAY(4294967297, 1, LAMBDA(r, c, r))"),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=MUNIT(4294967297)"),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=INDEX({10;20;30}, 4294967297)"),
        CellValue::Error(CellError::Ref)
    );
    assert_eq!(
        eval_single("=INDEX(A2:A5, 4294967297)"),
        CellValue::Error(CellError::Ref)
    );
    assert_eq!(
        eval_single("=VLOOKUP(1, A2:B5, 4294967297, FALSE)"),
        CellValue::Error(CellError::Ref)
    );
    assert_eq!(
        eval_single("=EXPAND({1;2}, 4294967297, 1, 0)"),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=SORT({3;1;2}, 4294967297)"),
        CellValue::Error(CellError::Value)
    );
    assert_eq!(
        eval_single("=REPT(\"a\", 4294967297)"),
        CellValue::Error(CellError::Value)
    );
    assert_eq!(
        eval_single("=DROP({1;2;3}, 4294967297)"),
        CellValue::Error(CellError::Calc)
    );
    assert_eq!(
        eval_single("=SUM(TAKE({1;2;3}, 4294967297))"),
        CellValue::Number(6.0)
    );
    // A `wrap_count` past the number of values returns the vector as one row (support.microsoft.com,
    // WRAPROWS, Remarks), so `4294967297` must not wrap to `1` either.
    assert_eq!(
        eval_single("=SUM(WRAPROWS({1,2,3}, 4294967297))"),
        CellValue::Number(6.0)
    );
    assert_eq!(
        eval_single("=COLUMNS(WRAPROWS({1,2,3}, 4294967297))"),
        CellValue::Number(3.0)
    );

    // Text functions with > u32::MAX indices/counts must not wrap to 1!
    let mut wb = Workbook::new();
    let mut graph = CalcGraph::new();
    let v_left = eval_cell(&mut wb, &mut graph, 0, 0, "=LEFT(\"hello\", 4294967297)");
    match v_left {
        CellValue::Text(sid) => assert_eq!(wb.strings.get(sid), "hello"),
        other => panic!("expected \"hello\", got {other:?}"),
    }
    let v_mid = eval_cell(&mut wb, &mut graph, 1, 0, "=MID(\"hello\", 4294967297, 2)");
    match v_mid {
        CellValue::Text(sid) => assert_eq!(wb.strings.get(sid), ""),
        other => panic!("expected empty string, got {other:?}"),
    }
}

#[test]
fn financial_functions_closed_form_avoid_dos_and_match_iterative_reference() {
    // Huge 1e9 period inputs must finish in milliseconds (O(1) closed-form, zero freeze!).
    let t0 = Instant::now();
    let db_big = eval_single("=DB(1000, 100, 1000000000, 1000000000)");
    let ddb_big = eval_single("=DDB(100, 10, 1000000000, 1000000000)");
    let ipmt_big = eval_single("=CUMIPMT(0.0000000001, 1000000000, 1000, 1, 1000000000, 0)");
    let princ_big = eval_single("=CUMPRINC(0.0000000001, 1000000000, 1000, 1, 1000000000, 0)");
    assert!(
        t0.elapsed().as_millis() < 250,
        "1e9-period financial calls took {:?}",
        t0.elapsed()
    );
    assert!(matches!(db_big, CellValue::Number(n) if n.is_finite()));
    assert!(matches!(ddb_big, CellValue::Number(n) if n.is_finite()));
    assert!(matches!(ipmt_big, CellValue::Number(n) if n.is_finite() && n < 0.0));
    match princ_big {
        CellValue::Number(n) => assert!((n + 1000.0).abs() < 1e-4, "expected ~-1000, got {n}"),
        other => panic!("expected finite number for CUMPRINC, got {other:?}"),
    }

    // Verify CUMIPMT & CUMPRINC closed-form matches period-by-period sum of IPMT/PPMT
    // across both pay_type = 0 and pay_type = 1, full and partial period ranges!
    for &(rate, nper, pv, start, end, pay_type) in &[
        (0.0075, 60, 125_000.0, 1, 60, 0),
        (0.0075, 60, 125_000.0, 13, 24, 0),
        (0.0075, 60, 125_000.0, 1, 1, 0),
        (0.0075, 60, 125_000.0, 60, 60, 0),
        (0.0075, 60, 125_000.0, 1, 60, 1),
        (0.0075, 60, 125_000.0, 1, 1, 1),
        (0.0075, 60, 125_000.0, 1, 12, 1),
        (0.0075, 60, 125_000.0, 5, 30, 1),
    ] {
        let mut expected_ipmt = 0.0;
        let mut expected_ppmt = 0.0;
        for p in start..=end {
            let CellValue::Number(ip) =
                eval_single(&format!("=IPMT({rate}, {p}, {nper}, {pv}, 0, {pay_type})"))
            else {
                panic!("IPMT failed");
            };
            let CellValue::Number(pp) =
                eval_single(&format!("=PPMT({rate}, {p}, {nper}, {pv}, 0, {pay_type})"))
            else {
                panic!("PPMT failed");
            };
            expected_ipmt += ip;
            expected_ppmt += pp;
        }
        let CellValue::Number(got_ipmt) = eval_single(&format!(
            "=CUMIPMT({rate}, {nper}, {pv}, {start}, {end}, {pay_type})"
        )) else {
            panic!("CUMIPMT failed");
        };
        let CellValue::Number(got_ppmt) = eval_single(&format!(
            "=CUMPRINC({rate}, {nper}, {pv}, {start}, {end}, {pay_type})"
        )) else {
            panic!("CUMPRINC failed");
        };
        assert!(
            (got_ipmt - expected_ipmt).abs() < 1e-6,
            "CUMIPMT mismatch (start={start}, end={end}, type={pay_type}): got {got_ipmt}, expected {expected_ipmt}"
        );
        assert!(
            (got_ppmt - expected_ppmt).abs() < 1e-6,
            "CUMPRINC mismatch (start={start}, end={end}, type={pay_type}): got {got_ppmt}, expected {expected_ppmt}"
        );
    }

    // ISFORMULA on an absurdly wide/tall range (`16384 * 1000 = 16.38M > MAX_ARRAY_CELLS`) must return `#NUM!` safely!
    assert_eq!(
        eval_single("=ISFORMULA(A1:XFD1000)"),
        CellValue::Error(CellError::Num)
    );
}

#[test]
fn large_small_fractional_k_mode_and_mmult_regressions() {
    // Excel rounds a fractional k up for LARGE and down for SMALL (IronCalc's
    // SMALL_LARGE_issue_1815.xlsx, computed by Excel: LARGE({8,1,5,3},1.5) is 5).
    assert_eq!(eval_single("=LARGE({10,20}, 1.5)"), CellValue::Number(10.0));
    assert_eq!(eval_single("=SMALL({10,20}, 1.5)"), CellValue::Number(10.0));
    assert_eq!(
        eval_single("=LARGE({10,20}, 2.5)"),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=SMALL({10,20}, 2.5)"),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=LARGE({10,20}, 0.9)"),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=LARGE({10,20}, 4294967297)"),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=SUM(LARGE({10,40,20,30,50}, {1,2,3}))"),
        CellValue::Number(120.0)
    );
    assert_eq!(
        eval_single("=SUM(SMALL({10,40,20,30,50}, {1,2,3}))"),
        CellValue::Number(60.0)
    );
    // MODE.SNGL O(N) hash map must preserve Excel tie-break (earliest occurring modal value wins!)
    assert_eq!(
        eval_single("=MODE.SNGL({5, 3, 2, 3, 5, 1})"),
        CellValue::Number(5.0)
    );
    assert_eq!(
        eval_single("=MODE.SNGL({1, 2, 3})"),
        CellValue::Error(CellError::NA)
    );
    // Cache-friendly i-p-j MMULT exactness
    assert_eq!(
        eval_single("=SUM(MMULT({1,2,3;4,5,6}, {7,8;9,10;11,12}))"),
        CellValue::Number(58.0 + 64.0 + 139.0 + 154.0)
    );
}

#[test]
fn wide_range_a_to_xfd_with_spills_never_freezes_or_overflows() {
    let mut wb = Workbook::new();
    let sid = SheetId(0);
    let mut graph = CalcGraph::new();

    // Put a spill in A1:A5 (`=SEQUENCE(5, 1, 1, 1)`) and a whole-sheet range formula `=SUM(A:XFD)` in C1.
    // Wait: C1 inside A:XFD would self-cycle; put `=SUM(Sheet1!A:XFD)` on Sheet2!A1!
    let sid2 = wb.add_sheet("Summary").unwrap();
    let (r0, c0) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 0).unwrap();
    let (r0_b, c1) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 1).unwrap();
    wb.sheet_mut(sid)
        .unwrap()
        .set_value(r0_b, c1, CellValue::Number(10.0));
    let fid_seq = graph
        .parse_and_bind(&wb, (sid, r0, c0), "=SEQUENCE(5, 1, B1, 1)")
        .unwrap();
    wb.sheet_mut(sid).unwrap().set_formula(r0, c0, Some(fid_seq));

    let (s2_r0, s2_c0) = wb.sheet_mut(sid2).unwrap().ensure_cell_ids(0, 0).unwrap();
    let fid_wide = graph
        .parse_and_bind(&wb, (sid2, s2_r0, s2_c0), "=SUM(Sheet1!A:XFD)")
        .unwrap();
    wb.sheet_mut(sid2)
        .unwrap()
        .set_formula(s2_r0, s2_c0, Some(fid_wide));

    let t0 = Instant::now();
    let _ = graph.recalculate_all(&mut wb);
    // Edit B1 from 10 -> 20 so spill A1:A5 changes AND queued_precedents_of processes A:XFD!
    wb.sheet_mut(sid)
        .unwrap()
        .set_value(r0_b, c1, CellValue::Number(20.0));
    let _ = graph.recalculate_dirty(&mut wb, &[(sid, r0_b, c1)]);
    assert!(
        t0.elapsed().as_millis() < 500,
        "A:XFD + spill recalc took {:?}",
        t0.elapsed()
    );
    // B1 = 20, A1:A5 = 20+21+22+23+24 = 110 -> total = 130.0
    assert_eq!(
        wb.sheet(sid2).unwrap().get_value(s2_r0, s2_c0),
        CellValue::Number(130.0)
    );
}

#[test]
fn lookup_and_criteria_caches_stay_exact_under_edits_spills_overlays_and_cycles() {
    let mut wb = Workbook::new();
    let sid = SheetId(0);
    let mut graph = CalcGraph::new();

    // Populate a 40-row sorted table: col A = numeric keys 10, 20, ..., 400; col B = category; col C = value.
    for r in 0..40u32 {
        let (rid, c0) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(r, 0).unwrap();
        let (_, c1) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(r, 1).unwrap();
        let (_, c2) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(r, 2).unwrap();
        let cat = wb.strings.intern(if r % 2 == 0 { "Alpha" } else { "Beta" });
        let sh = wb.sheet_mut(sid).unwrap();
        sh.set_value(rid, c0, CellValue::Number(((r + 1) * 10) as f64));
        sh.set_value(rid, c1, CellValue::Text(cat));
        sh.set_value(rid, c2, CellValue::Number((r + 1) as f64));
    }

    // Multiple exact VLOOKUP / XLOOKUP / MATCH / SUMIFS / COUNTIFS + approx binary search MATCH!
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 0, 4, "=VLOOKUP(150, $A$1:$C$40, 3, FALSE)"),
        CellValue::Number(15.0)
    );
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 1, 4, "=VLOOKUP(155, $A$1:$C$40, 3, TRUE)"),
        CellValue::Number(15.0)
    );
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 2, 4, "=XLOOKUP(200, $A$1:$A$40, $C$1:$C$40)"),
        CellValue::Number(20.0)
    );
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 3, 4, "=XMATCH(\"alpha\", $B$1:$B$40, 0, -1)"),
        CellValue::Number(39.0)
    );
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 4, 4, "=MATCH(155, $A$1:$A$40, 1)"),
        CellValue::Number(15.0)
    );
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 5, 4, "=SUMIFS($C$1:$C$40, $B$1:$B$40, \"ALPHA\", $A$1:$A$40, \">100\")"),
        CellValue::Number((10..40).filter(|r| r % 2 == 0).map(|r| (r + 1) as f64).sum())
    );
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 6, 4, "=COUNTIFS($B$1:$B$40, \"beta\")"),
        CellValue::Number(20.0)
    );
    // Error propagation in SUMIFS: unmatched rows with errors are ignored (0.0), matched rows propagate error!
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 7, 4, "=SUMIFS($C$1:$C$40, $B$1:$B$40, \"NONEXISTENT\")"),
        CellValue::Number(0.0)
    );
    let (r39, c2_39) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(39, 2).unwrap();
    let (_, c1_39) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(39, 1).unwrap();
    let gamma_id = wb.strings.intern("Gamma");
    wb.sheet_mut(sid).unwrap().set_value(r39, c1_39, CellValue::Text(gamma_id));
    wb.sheet_mut(sid).unwrap().set_value(r39, c2_39, CellValue::Error(CellError::Div0));
    let _ = graph.recalculate_dirty(&mut wb, &[(sid, r39, c1_39), (sid, r39, c2_39)]);
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 8, 4, "=SUMIFS($C$1:$C$40, $B$1:$B$40, \"Gamma\")"),
        CellValue::Error(CellError::Div0)
    );
    // Restore row 39 to Beta / 40.0 before subsequent assertions
    let beta_restore = wb.strings.intern("Beta");
    wb.sheet_mut(sid).unwrap().set_value(r39, c1_39, CellValue::Text(beta_restore));
    wb.sheet_mut(sid).unwrap().set_value(r39, c2_39, CellValue::Number(40.0));
    let _ = graph.recalculate_dirty(&mut wb, &[(sid, r39, c1_39), (sid, r39, c2_39)]);

    // Now edit row 14 (key 150 -> 999, cat Alpha -> Beta) AND verify caches invalidate cleanly!
    let (r14, c0) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(14, 0).unwrap();
    let (_, c1) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(14, 1).unwrap();
    let beta_id = wb.strings.intern("Beta");
    wb.sheet_mut(sid)
        .unwrap()
        .set_value(r14, c0, CellValue::Number(999.0));
    wb.sheet_mut(sid)
        .unwrap()
        .set_value(r14, c1, CellValue::Text(beta_id));
    let _ = graph.recalculate_dirty(&mut wb, &[(sid, r14, c0), (sid, r14, c1)]);

    let (e0r, e0c) = wb.sheet(sid).unwrap().cell_ids_at(0, 4).unwrap();
    assert_eq!(
        wb.sheet(sid).unwrap().get_value(e0r, e0c),
        CellValue::Error(CellError::NA)
    );
    let (e6r, e6c) = wb.sheet(sid).unwrap().cell_ids_at(6, 4).unwrap();
    assert_eq!(
        wb.sheet(sid).unwrap().get_value(e6r, e6c),
        CellValue::Number(21.0)
    );

    // Same-pass overlay write invalidation: col F has a formula producing key in A41 (`=500`),
    // and G1/G2 run VLOOKUP over A1:C41 in the SAME pass!
    let (r40, c0_40) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(40, 0).unwrap();
    let (_, c2_40) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(40, 2).unwrap();
    let fid_k = graph.parse_and_bind(&wb, (sid, r40, c0_40), "=500").unwrap();
    wb.sheet_mut(sid).unwrap().set_formula(r40, c0_40, Some(fid_k));
    wb.sheet_mut(sid)
        .unwrap()
        .set_value(r40, c2_40, CellValue::Number(777.0));
    assert_eq!(
        eval_cell(&mut wb, &mut graph, 0, 6, "=VLOOKUP(500, $A$1:$C$41, 3, FALSE)"),
        CellValue::Number(777.0)
    );

    // Clean-formula branch-flip dynamic cycle safety:
    // H1 (`=0`), H2 (`=IF(H1>0, INDIRECT("H3"), 1)`), H3 (`=H2+1`). Initially clean (H2=1, H3=2).
    // Editing H1 to `1` flips IF branch to read clean formula H3 dynamically -> MUST detect `#CALC!` cycle!
    let (rh0, ch) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 7).unwrap();
    let (rh1, _) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(1, 7).unwrap();
    let (rh2, _) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(2, 7).unwrap();
    wb.sheet_mut(sid)
        .unwrap()
        .set_value(rh0, ch, CellValue::Number(0.0));
    let f_h2 = graph
        .parse_and_bind(&wb, (sid, rh1, ch), "=IF(H1>0, INDIRECT(\"H3\"), 1)")
        .unwrap();
    let f_h3 = graph
        .parse_and_bind(&wb, (sid, rh2, ch), "=H2+1")
        .unwrap();
    wb.sheet_mut(sid).unwrap().set_formula(rh1, ch, Some(f_h2));
    wb.sheet_mut(sid).unwrap().set_formula(rh2, ch, Some(f_h3));
    let _ = graph.recalculate_all(&mut wb);
    assert_eq!(wb.sheet(sid).unwrap().get_value(rh1, ch), CellValue::Number(1.0));
    assert_eq!(wb.sheet(sid).unwrap().get_value(rh2, ch), CellValue::Number(2.0));

    wb.sheet_mut(sid)
        .unwrap()
        .set_value(rh0, ch, CellValue::Number(1.0));
    let _ = graph.recalculate_dirty(&mut wb, &[(sid, rh0, ch)]);
    assert_eq!(
        wb.sheet(sid).unwrap().get_value(rh1, ch),
        CellValue::Error(CellError::Calc)
    );
    assert_eq!(
        wb.sheet(sid).unwrap().get_value(rh2, ch),
        CellValue::Error(CellError::Calc)
    );
}

#[test]
fn round2_circular_reference_bypass_in_ifs_and_lookup_fast_paths() {
    // 1. Self-cycle bypass with 0 matches (or matching only another row) in SUMIF, COUNTIFS,
    //    SUMIFS, AVERAGEIF, XLOOKUP, and VLOOKUP must ALL return `#CALC!`.
    {
        let mut wb = Workbook::new();
        let sid = wb.sheets[0].id;
        wb.sheets[0].ensure_grid_size(12, 10).unwrap();
        let foo_id = wb.strings.intern("foo");
        let bar_id = wb.strings.intern("bar");
        for r in 0..10u32 {
            let (rid, c0) = wb.sheets[0].cell_ids_at(r, 0).unwrap();
            let val = if r == 9 { bar_id } else { foo_id };
            wb.sheets[0].set_value(rid, c0, CellValue::Text(val));
        }

        let cases = [
            (0u32, 1u32, r#"=SUMIF(A1:A10, "nope", B1:B10)"#),
            (1u32, 2u32, r#"=COUNTIFS(A1:A10, "nope", C1:C10, ">0")"#),
            (2u32, 3u32, r#"=SUMIFS(D1:D10, A1:A10, "nope")"#),
            (3u32, 4u32, r#"=AVERAGEIF(A1:A10, "nope", E1:E10)"#),
            (4u32, 5u32, r#"=XLOOKUP("nope", A1:A10, F1:F10, 0)"#),
            (5u32, 6u32, r#"=VLOOKUP("nope", A1:G10, 7, FALSE)"#),
            // Self-cycle where criterion matches ONLY row 10 (`bar`), skipping row 1!
            (0u32, 7u32, r#"=SUMIF(A1:A10, "bar", H1:H10)"#),
        ];

        for &(row, col, formula) in &cases {
            let mut graph = CalcGraph::new();
            let (rid, cid) = wb.sheets[0].cell_ids_at(row, col).unwrap();
            let fid = graph.parse_and_bind(&wb, (sid, rid, cid), formula).unwrap();
            wb.sheets[0].set_formula(rid, cid, Some(fid));
            let _ = graph.recalculate_all(&mut wb);
            assert_eq!(
                wb.sheets[0].get_value(rid, cid),
                CellValue::Error(CellError::Calc),
                "self-cycle formula {formula} bypassed #CALC!"
            );
            graph.remove_formula(&mut wb, (sid, rid, cid));
            wb.sheets[0].set_value(rid, cid, CellValue::Empty);
        }
    }

    // 2. Non-deterministic 2-cell cycles with SUMIF / VLOOKUP / XLOOKUP + IFERROR,
    //    tested when worklist pops C5 FIRST (seeding C5 directly) AND when popping B5 first!
    for &(b5_formula, c5_formula) in &[
        (r#"=SUMIF(A1:A10, "bar", C1:C10)"#, "=B5+1"),
        (r#"=VLOOKUP("nope", A1:C10, 2, FALSE)"#, "=IFERROR(B5, 0)+1"),
        (r#"=XLOOKUP("nope", A1:A10, C1:C10, 0)"#, "=IFERROR(B5, 0)+1"),
    ] {
        for seed_c5_first in [true, false] {
            let mut wb = Workbook::new();
            let sid = wb.sheets[0].id;
            wb.sheets[0].ensure_grid_size(12, 5).unwrap();
            let foo_id = wb.strings.intern("foo");
            for r in 0..10u32 {
                let (rid, c0) = wb.sheets[0].cell_ids_at(r, 0).unwrap();
                wb.sheets[0].set_value(rid, c0, CellValue::Text(foo_id));
            }
            let mut graph = CalcGraph::new();
            let (r4, c1) = wb.sheets[0].cell_ids_at(4, 1).unwrap();
            let (_, c2) = wb.sheets[0].cell_ids_at(4, 2).unwrap();
            let fb = graph.parse_and_bind(&wb, (sid, r4, c1), b5_formula).unwrap();
            let fc = graph.parse_and_bind(&wb, (sid, r4, c2), c5_formula).unwrap();
            wb.sheets[0].set_formula(r4, c1, Some(fb));
            wb.sheets[0].set_formula(r4, c2, Some(fc));

            let seed = if seed_c5_first {
                (sid, r4, c2)
            } else {
                (sid, r4, c1)
            };
            let _ = graph.recalculate_dirty(&mut wb, &[seed]);
            assert_eq!(
                wb.sheets[0].get_value(r4, c1),
                CellValue::Error(CellError::Calc),
                "2-cell cycle B5 ({b5_formula} / {c5_formula}, seed_c5_first={seed_c5_first}) escaped #CALC!"
            );
            assert_eq!(
                wb.sheets[0].get_value(r4, c2),
                CellValue::Error(CellError::Calc),
                "2-cell cycle C5 ({b5_formula} / {c5_formula}, seed_c5_first={seed_c5_first}) escaped #CALC!"
            );
        }
    }

    // 3. Circular spill owner inside lookup/criteria rect with empty underlying cell when an
    //    earlier formula warms the pass cache before a later `track_uneval_reads == true` formula runs.
    {
        let mut wb = Workbook::new();
        let sid = wb.sheets[0].id;
        wb.sheets[0].ensure_grid_size(10, 6).unwrap();
        let mut graph = CalcGraph::new();

        // A1 spills into A1:A2 (`=VSTACK(1, B2)`), B2 reads A2 (`=A2+1`) -> circular spill!
        // `A2` underlying cell is empty after `clear_spill_of_anchor`, recorded in `circular_spill_owners`.
        let (r0, c0) = wb.sheets[0].cell_ids_at(0, 0).unwrap();
        let (r1, c1) = wb.sheets[0].cell_ids_at(1, 1).unwrap();
        let (r0_d, c3) = wb.sheets[0].cell_ids_at(0, 3).unwrap();
        let (r1_c, c2) = wb.sheets[0].cell_ids_at(1, 2).unwrap();
        let (r2_c, _) = wb.sheets[0].cell_ids_at(2, 2).unwrap();

        let fa1 = graph
            .parse_and_bind(&wb, (sid, r0, c0), "=VSTACK(1, B2)")
            .unwrap();
        let fb2 = graph.parse_and_bind(&wb, (sid, r1, c1), "=A2+1").unwrap();
        wb.sheets[0].set_formula(r0, c0, Some(fa1));
        wb.sheets[0].set_formula(r1, c1, Some(fb2));
        let _ = graph.recalculate_all(&mut wb);
        assert_eq!(
            wb.sheets[0].get_value(r0, c0),
            CellValue::Error(CellError::Calc)
        );

        // Now change B2 to `=IFERROR(VLOOKUP("nope", A2:A5, 1, FALSE), 0)+1` (reads empty-underlying
        // circular spill ghost A2 via indexed VLOOKUP) while D1 warms `A2:A5` lookup cache first!
        let fd1 = graph
            .parse_and_bind(&wb, (sid, r0_d, c3), r#"=VLOOKUP("nope", A2:A5, 1, FALSE)"#)
            .unwrap();
        let fb2_new = graph
            .parse_and_bind(
                &wb,
                (sid, r1, c1),
                r#"=IFERROR(VLOOKUP("nope", A2:A5, 1, FALSE), 0)+1"#,
            )
            .unwrap();
        let fc2 = graph.parse_and_bind(&wb, (sid, r1_c, c2), "=B2+10").unwrap();
        let fc3 = graph.parse_and_bind(&wb, (sid, r2_c, c2), "=C2+1").unwrap();
        wb.sheets[0].set_formula(r0_d, c3, Some(fd1));
        wb.sheets[0].set_formula(r1, c1, Some(fb2_new));
        wb.sheets[0].set_formula(r1_c, c2, Some(fc2));
        wb.sheets[0].set_formula(r2_c, c2, Some(fc3));

        let _ = graph.recalculate_dirty(&mut wb, &[(sid, r0_d, c3), (sid, r1, c1)]);
        assert_eq!(
            wb.sheets[0].get_value(r0, c0),
            CellValue::Error(CellError::Calc)
        );
        assert_eq!(
            wb.sheets[0].get_value(r1, c1),
            CellValue::Error(CellError::Calc)
        );
    }
}

#[test]
fn round2_cumipmt_cumprinc_cancellation_and_perpetuity_overflow() {
    let check_close = |formula: &str, expected: f64, tol: f64| match eval_single(formula) {
        CellValue::Number(got) => assert!(
            (got - expected).abs() <= tol,
            "{formula}: got {got:.16e}, expected {expected:.16e}, diff={:.3e} > tol={tol:.1e}",
            (got - expected).abs()
        ),
        other => panic!("{formula}: expected number {expected}, got {other:?}"),
    };

    // Counterexamples from Round 2 audit (#24-2):
    check_close("=CUMIPMT(1e-8, 1, 100000, 1, 1, 0)", -0.001, 1e-12);
    check_close("=CUMPRINC(1e-8, 1, 100000, 1, 1, 0)", -100000.0, 1e-9);
    check_close("=CUMIPMT(1e-7, 1, 100000, 1, 1, 0)", -0.01, 1e-12);
    check_close("=CUMIPMT(1e-5, 12, 100000, 1, 1, 0)", -1.0, 1e-12);
    // Perpetuity overflow limit (`nper * ln(1 + rate) = 731.85 > 709.78`):
    check_close("=CUMIPMT(0.05, 15000, 100000, 1, 12, 0)", -60000.0, 1e-9);
    check_close("=CUMPRINC(0.05, 15000, 100000, 1, 12, 0)", 0.0, 1e-9);
    // Payment-at-beginning (`type = 1`) full principal sum & perpetuity limit:
    check_close("=CUMPRINC(0.0075, 60, 125000, 1, 60, 1)", -125000.0, 1e-6);
    check_close(
        "=CUMIPMT(0.05, 15000, 100000, 1, 12, 1)",
        -11.0 * 100000.0 * 0.05 / 1.05,
        1e-6,
    );
    check_close(
        "=CUMPRINC(0.05, 15000, 100000, 1, 12, 1)",
        -100000.0 * 0.05 / 1.05,
        1e-6,
    );
}

#[test]
fn round2_defined_name_persistent_ast_cache_invalidation() {
    use rspreadsheet_model::DefinedName;

    let mut wb = Workbook::new();
    let sid = wb.sheets[0].id;
    wb.sheets[0].ensure_grid_size(10, 4).unwrap();
    let (r0, c0) = wb.sheets[0].cell_ids_at(0, 0).unwrap();
    let (r1, _) = wb.sheets[0].cell_ids_at(1, 0).unwrap();
    let (_, c1) = wb.sheets[0].cell_ids_at(0, 1).unwrap();
    wb.sheets[0].set_value(r0, c0, CellValue::Number(10.0));
    wb.sheets[0].set_value(r1, c0, CellValue::Number(25.0));
    wb.set_defined_name(DefinedName::new("MyRate", None, "$A$1"));

    let mut graph = CalcGraph::new();
    let fid = graph
        .parse_and_bind(&wb, (sid, r0, c1), "=MyRate*2")
        .unwrap();
    wb.sheets[0].set_formula(r0, c1, Some(fid));
    let _ = graph.recalculate_all(&mut wb);
    assert_eq!(wb.sheets[0].get_value(r0, c1), CellValue::Number(20.0));

    // Edit DefinedName formula directly on `wb.defined_names` -> cache MUST invalidate cleanly!
    wb.set_defined_name(DefinedName::new("MyRate", None, "$A$2"));
    let _ = graph.recalculate_all(&mut wb);
    assert_eq!(wb.sheets[0].get_value(r0, c1), CellValue::Number(50.0));

    // Insert a row above row 0 -> `$A$2` now points to the former row 0 (`10.0`), cache MUST re-parse!
    wb.sheets[0].rows.insert_at(0, 1, 0);
    let _ = graph.recalculate_all(&mut wb);
    assert_eq!(wb.sheets[0].get_value(r0, c1), CellValue::Number(20.0));
}

#[test]
fn round3_cumipmt_cumprinc_fractional_periods() {
    let check_close = |formula: &str, expected: f64, tol: f64| match eval_single(formula) {
        CellValue::Number(got) => assert!(
            (got - expected).abs() <= tol,
            "{formula}: got {got:.16e}, expected {expected:.16e}, diff={:.3e} > tol={tol:.1e}",
            (got - expected).abs()
        ),
        other => panic!("{formula}: expected number {expected}, got {other:?}"),
    };

    // Excel counts only the whole periods between a fractional start and end: 1.9..2.9 is period 2
    // and 1.5..1.9 is none (IronCalc's Excel workbook CUMPRINC_CUMIPMT.xlsx, rows 6, 7, 10, 12, 18).
    let second_period = |name: &str| match eval_single(&format!("={name}(0.09/12, 2, 360, 125000)")) {
        CellValue::Number(v) => v,
        other => panic!("expected number for {name}, got {other:?}"),
    };
    check_close(
        "=CUMIPMT(0.09/12, 360, 125000, 1.9, 2.9, 0)",
        second_period("IPMT"),
        1e-9,
    );
    check_close(
        "=CUMPRINC(0.09/12, 360, 125000, 1.9, 2.9, 0)",
        second_period("PPMT"),
        1e-9,
    );
    for formula in [
        "=CUMIPMT(0.09/12, 360, 125000, 1.5, 1.9, 0)",
        "=CUMPRINC(0.09/12, 360, 125000, 1.5, 1.9, 1)",
    ] {
        assert_eq!(eval_single(formula), CellValue::Error(CellError::Num));
    }

    // A start below 1 is out of range, not rounded up to 1.
    assert_eq!(
        eval_single("=CUMIPMT(0.09/12, 360, 125000, 0.9, 1.9, 0)"),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=CUMPRINC(0.09/12, 360, 125000, 0.9, 1.9, 0)"),
        CellValue::Error(CellError::Num)
    );
}
