//! Repeatable release micro-benchmark suite covering:
//! (a) 1-cell edit on a 10k-formula sheet (`CalcGraph` + `WorkbookEngine`)
//! (b) 2k `VLOOKUP` and 2k `SUMIFS` over 10k rows
//! (c) 60 FPS `render_viewport` with 200 merges + 5k formulas
//! (d) `excel_snap_add` / `excel_float_cmp` throughput
//! (e) 10k-row `.xlsx` write throughput
//!
//! Run in release mode:
//!   cargo test --release -p rspreadsheet-wasm --test perf_benchmarks -- --ignored --nocapture

use std::hint::black_box;
use std::time::Instant;

use rspreadsheet_calc::CalcGraph;
use rspreadsheet_locale::{excel_float_cmp, excel_snap_add};
use rspreadsheet_model::{CellCoord, CellValue, FormulaId, MergedRegion, Workbook};
use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{FormulaExport, FormulaExportSource, write_xlsx_bytes};

struct EmptyFormulaSource;
impl FormulaExportSource for EmptyFormulaSource {
    fn formula_for_cell(&self, _coord: CellCoord, _fid: FormulaId) -> Option<FormulaExport> {
        None
    }
}

#[test]
#[ignore = "Release micro-benchmark suite; run with --release -- --ignored --nocapture"]
fn bench_all_hotspots() {
    bench_d_excel_snap_add();
    bench_a_single_edit_10k_formulas();
    bench_b_2k_vlookup_and_sumifs_10k_rows();
    bench_c_render_viewport_200_merges_5k_formulas();
    bench_e_xlsx_write_10k_rows();
}

fn bench_d_excel_snap_add() {
    const N: usize = 2_000_000;
    let t0 = Instant::now();
    let mut acc = 0.0f64;
    for i in 1..=N {
        acc = excel_snap_add(acc, black_box((i as f64) * 0.25));
    }
    let dt_add = t0.elapsed();

    let t1 = Instant::now();
    let mut lt_cnt = 0u64;
    for i in 0..N {
        let a = black_box((i as f64) * 1.125);
        let b = black_box(((i + 7) as f64) * 1.125);
        if excel_float_cmp(a, b) == std::cmp::Ordering::Less {
            lt_cnt += 1;
        }
    }
    let dt_cmp = t1.elapsed();
    assert!(acc > 0.0 && lt_cnt == N as u64);

    let add_mops = (N as f64) / dt_add.as_secs_f64() / 1e6;
    let cmp_mops = (N as f64) / dt_cmp.as_secs_f64() / 1e6;
    println!(
        "[bench-d] excel_snap_add ({N} ops): {:.2} ms ({:.2} M ops/s) | excel_float_cmp ({N} ops): {:.2} ms ({:.2} M ops/s)",
        dt_add.as_secs_f64() * 1000.0,
        add_mops,
        dt_cmp.as_secs_f64() * 1000.0,
        cmp_mops
    );
}

fn bench_a_single_edit_10k_formulas() {
    let mut wb = Workbook::new();
    let sid = wb.sheets[0].id;
    wb.sheets[0].ensure_grid_size(10_010, 10).unwrap();
    let mut calc = CalcGraph::new();

    // Seed 10,000 formulas across col B (=A{r}*2+1) plus 100 range sums in col C, plus Z-like cell D1 -> D2.
    for r in 0..10_000u32 {
        let (rid, cid_a) = wb.sheets[0].cell_ids_at(r, 0).unwrap();
        wb.sheets[0].set_value(rid, cid_a, CellValue::Number((r + 1) as f64));
        let (_, cid_b) = wb.sheets[0].cell_ids_at(r, 1).unwrap();
        let formula = format!("=A{}*2+1", r + 1);
        calc.set_cell_formula(&mut wb, (sid, rid, cid_b), &formula)
            .unwrap();
    }
    for g in 0..100u32 {
        let start = g * 100 + 1;
        let end = start + 99;
        let (rid, cid_c) = wb.sheets[0].cell_ids_at(g, 2).unwrap();
        let formula = format!("=SUM(B{start}:B{end})");
        calc.set_cell_formula(&mut wb, (sid, rid, cid_c), &formula)
            .unwrap();
    }
    let (r0, c_in) = wb.sheets[0].cell_ids_at(0, 4).unwrap();
    let (r0_out, c_out) = wb.sheets[0].cell_ids_at(0, 5).unwrap();
    wb.sheets[0].set_value(r0, c_in, CellValue::Number(10.0));
    calc.set_cell_formula(&mut wb, (sid, r0_out, c_out), "=E1*3+7")
        .unwrap();

    let init_report = calc.recalculate_all(&mut wb);
    assert!(init_report.evaluated_count >= 10_100);

    // Measure 50 single-cell edits on E1 (only 1 dependent formula F1 should evaluate!)
    const ITERS: usize = 50;
    let t0 = Instant::now();
    for i in 1..=ITERS {
        let v = (i as f64) * 5.0;
        wb.sheets[0].set_value(r0, c_in, CellValue::Number(v));
        let rep = calc.recalculate_dirty(&mut wb, &[(sid, r0, c_in)]);
        assert_eq!(rep.evaluated_count, 1);
        assert_eq!(
            wb.sheets[0].get_value(r0_out, c_out),
            CellValue::Number(v * 3.0 + 7.0)
        );
    }
    let dt_graph = t0.elapsed();

    // Also measure 50 edits on A1 (1 point dep B1 + 1 range dep C1)
    let (r_a0, c_a0) = wb.sheets[0].cell_ids_at(0, 0).unwrap();
    let t1 = Instant::now();
    for i in 1..=ITERS {
        let v = (i as f64) + 100.0;
        wb.sheets[0].set_value(r_a0, c_a0, CellValue::Number(v));
        let rep = calc.recalculate_dirty(&mut wb, &[(sid, r_a0, c_a0)]);
        assert_eq!(rep.evaluated_count, 2);
    }
    let dt_range_edit = t1.elapsed();

    println!(
        "[bench-a] 1-cell edit on 10,101-formula CalcGraph: point-only avg {:.3} ms/edit | range-watcher avg {:.3} ms/edit",
        dt_graph.as_secs_f64() * 1000.0 / (ITERS as f64),
        dt_range_edit.as_secs_f64() * 1000.0 / (ITERS as f64)
    );
}

fn bench_b_2k_vlookup_and_sumifs_10k_rows() {
    const DATA_ROWS: u32 = 10_000;
    const QUERIES: u32 = 2_000;

    // Part 1: 2,000 exact VLOOKUPs over 10,000 rows x 4 cols
    {
        let mut wb = Workbook::new();
        let sid = wb.sheets[0].id;
        wb.sheets[0].ensure_grid_size(DATA_ROWS + 5, 8).unwrap();
        let mut calc = CalcGraph::new();

        for r in 0..DATA_ROWS {
            let key_id = wb.strings.intern(&format!("SKU-{r:05}"));
            let cat_id = wb.strings.intern(&format!("CAT-{}", r % 50));
            let (rid, c0) = wb.sheets[0].cell_ids_at(r, 0).unwrap();
            let (_, c1) = wb.sheets[0].cell_ids_at(r, 1).unwrap();
            let (_, c2) = wb.sheets[0].cell_ids_at(r, 2).unwrap();
            let (_, c3) = wb.sheets[0].cell_ids_at(r, 3).unwrap();
            wb.sheets[0].set_value(rid, c0, CellValue::Text(key_id));
            wb.sheets[0].set_value(rid, c1, CellValue::Text(cat_id));
            wb.sheets[0].set_value(rid, c2, CellValue::Number((r + 1) as f64));
            wb.sheets[0].set_value(rid, c3, CellValue::Number(((r + 1) * 10) as f64));
        }

        let mut expected_sum = 0.0f64;
        for q in 0..QUERIES {
            let target_row = (q * 5) % DATA_ROWS;
            expected_sum += ((target_row + 1) * 10) as f64;
            let q_key = wb.strings.intern(&format!("SKU-{target_row:05}"));
            let (rid, c4) = wb.sheets[0].cell_ids_at(q, 4).unwrap();
            let (_, c5) = wb.sheets[0].cell_ids_at(q, 5).unwrap();
            wb.sheets[0].set_value(rid, c4, CellValue::Text(q_key));
            let formula = format!("=VLOOKUP(E{},$A$1:$D${DATA_ROWS},4,FALSE)", q + 1);
            calc.set_cell_formula(&mut wb, (sid, rid, c5), &formula)
                .unwrap();
        }

        let t0 = Instant::now();
        let rep = calc.recalculate_all(&mut wb);
        let dt_vlookup = t0.elapsed();
        assert_eq!(rep.evaluated_count, QUERIES as usize);

        let mut got_sum = 0.0f64;
        for q in 0..QUERIES {
            if let CellValue::Number(n) = wb.sheets[0].get_value_at(q, 5) {
                got_sum += n;
            }
        }
        assert_eq!(got_sum, expected_sum);
        println!(
            "[bench-b1] {QUERIES} VLOOKUP exact on {DATA_ROWS} rows x 4 cols: {:.2} ms",
            dt_vlookup.as_secs_f64() * 1000.0
        );
    }

    // Part 2: 2,000 SUMIFS over 10,000 rows (2 criteria columns)
    {
        let mut wb = Workbook::new();
        let sid = wb.sheets[0].id;
        wb.sheets[0].ensure_grid_size(DATA_ROWS + 5, 8).unwrap();
        let mut calc = CalcGraph::new();

        let regions = ["NORTH", "SOUTH", "EAST", "WEST"];
        let reg_ids: Vec<_> = regions.iter().map(|s| wb.strings.intern(s)).collect();
        let cat_ids: Vec<_> = (0..50)
            .map(|c| wb.strings.intern(&format!("CAT-{c:02}")))
            .collect();

        for r in 0..DATA_ROWS {
            let (rid, c0) = wb.sheets[0].cell_ids_at(r, 0).unwrap();
            let (_, c1) = wb.sheets[0].cell_ids_at(r, 1).unwrap();
            let (_, c2) = wb.sheets[0].cell_ids_at(r, 2).unwrap();
            wb.sheets[0].set_value(rid, c0, CellValue::Text(cat_ids[(r % 50) as usize]));
            wb.sheets[0].set_value(rid, c1, CellValue::Text(reg_ids[(r % 4) as usize]));
            wb.sheets[0].set_value(rid, c2, CellValue::Number(((r % 100) + 1) as f64));
        }

        for q in 0..QUERIES {
            let (rid, c4) = wb.sheets[0].cell_ids_at(q, 4).unwrap();
            let (_, c5) = wb.sheets[0].cell_ids_at(q, 5).unwrap();
            let (_, c6) = wb.sheets[0].cell_ids_at(q, 6).unwrap();
            wb.sheets[0].set_value(rid, c4, CellValue::Text(cat_ids[(q % 50) as usize]));
            wb.sheets[0].set_value(rid, c5, CellValue::Text(reg_ids[(q % 4) as usize]));
            let formula = format!(
                "=SUMIFS($C$1:$C${DATA_ROWS},$A$1:$A${DATA_ROWS},E{},$B$1:$B${DATA_ROWS},F{})",
                q + 1,
                q + 1
            );
            calc.set_cell_formula(&mut wb, (sid, rid, c6), &formula)
                .unwrap();
        }

        let t0 = Instant::now();
        let rep = calc.recalculate_all(&mut wb);
        let dt_sumifs = t0.elapsed();
        assert_eq!(rep.evaluated_count, QUERIES as usize);

        // Verify sample value: CAT-00 & NORTH => rows r where r%50==0 && r%4==0 => r%100==0 => 100 rows, each value 1 => sum = 100.
        assert_eq!(wb.sheets[0].get_value_at(0, 6), CellValue::Number(100.0));
        println!(
            "[bench-b2] {QUERIES} SUMIFS (2 criteria) on {DATA_ROWS} rows: {:.2} ms",
            dt_sumifs.as_secs_f64() * 1000.0
        );
    }
}

fn bench_c_render_viewport_200_merges_5k_formulas() {
    let mut eng = WorkbookEngine::new("en-US");
    // Build 5,000 formulas via TSV paste so WorkbookEngine binds them cleanly, then add 200 merges.
    let mut tsv = String::with_capacity(5_000 * 16);
    for r in 0..5_000u32 {
        if r > 0 {
            tsv.push('\n');
        }
        tsv.push_str(&format!("{}\t=A{}*2", r + 1, r + 1));
    }
    eng.apply_batch_tsv_native(0, 0, 0, &tsv, 1_700_000_000_000.0)
        .unwrap();

    // Add 200 non-overlapping 2x2 merges in cols D:E (cols 3..=4) across rows 0..400.
    for m in 0..200u32 {
        let top = m * 2;
        let _ = eng.merge_native(0, &[top, 3, top + 1, 4], 1_700_000_000_100.0 + m as f64);
    }

    // Measure 1-cell edit latency through full WorkbookEngine path
    const EDIT_ITERS: usize = 20;
    let t_edit = Instant::now();
    for i in 0..EDIT_ITERS {
        eng.set_cell_input_native(
            0,
            0,
            6,
            &format!("{}", i + 1),
            1_700_000_001_000.0 + i as f64,
        )
        .unwrap();
    }
    let dt_engine_edit = t_edit.elapsed();

    // Warm up 1 frame then measure 60 frames of render_viewport at 1440x900
    let _ = eng.render_viewport(0, 0.0, 0.0, 1440.0, 900.0, 2.0);
    const FRAMES: usize = 60;
    let t_render = Instant::now();
    let mut total_bytes = 0usize;
    for f in 0..FRAMES {
        let scroll_y = (f as f64) * 15.0;
        total_bytes += eng.render_viewport(0, 0.0, scroll_y, 1440.0, 900.0, 2.0);
    }
    let dt_render = t_render.elapsed();
    assert!(total_bytes > 0);

    let ms_per_frame = dt_render.as_secs_f64() * 1000.0 / (FRAMES as f64);
    let fps = 1000.0 / ms_per_frame;
    println!(
        "[bench-c] WorkbookEngine (200 merges + 5k formulas): render_viewport avg {:.3} ms/frame ({:.0} FPS) | 1-cell edit avg {:.3} ms/edit",
        ms_per_frame,
        fps,
        dt_engine_edit.as_secs_f64() * 1000.0 / (EDIT_ITERS as f64)
    );
}

fn bench_e_xlsx_write_10k_rows() {
    let mut wb = Workbook::new();
    let sh = &mut wb.sheets[0];
    sh.ensure_grid_size(10_000, 6).unwrap();
    // Ensure a couple merges exist to exercise active_merges too.
    let (r0, c0) = sh.cell_ids_at(0, 0).unwrap();
    let (r1, c1) = sh.cell_ids_at(0, 1).unwrap();
    let _ = sh.add_merge(MergedRegion::new(r0, c0, r1, c1));

    let labels: Vec<_> = (0..100)
        .map(|i| wb.strings.intern(&format!("Item-Category-{i:03}")))
        .collect();
    let sh = &mut wb.sheets[0];
    for r in 1..10_000u32 {
        let rid = sh.rows.id_at(r).unwrap();
        let c0 = sh.cols.id_at(0).unwrap();
        let c1 = sh.cols.id_at(1).unwrap();
        let c2 = sh.cols.id_at(2).unwrap();
        let c3 = sh.cols.id_at(3).unwrap();
        let c4 = sh.cols.id_at(4).unwrap();
        let c5 = sh.cols.id_at(5).unwrap();
        sh.set_value(rid, c0, CellValue::Text(labels[(r % 100) as usize]));
        sh.set_value(rid, c1, CellValue::Number((r as f64) * 1.25));
        sh.set_value(rid, c2, CellValue::Number(((r % 500) as f64) * 3.5));
        sh.set_value(rid, c3, CellValue::Number((r as f64) * 0.1 + 0.2));
        sh.set_value(rid, c4, CellValue::Bool(r % 2 == 0));
        sh.set_value(rid, c5, CellValue::Number(r as f64));
    }

    let t0 = Instant::now();
    let bytes = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let dt = t0.elapsed();
    assert!(!bytes.is_empty());
    println!(
        "[bench-e] write_xlsx_bytes (10k rows x 6 cols): {:.2} ms ({} bytes)",
        dt.as_secs_f64() * 1000.0,
        bytes.len()
    );
}
