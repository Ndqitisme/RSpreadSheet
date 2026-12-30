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

#[test]
#[ignore = "Release macro-benchmark suite; run with --release -- --ignored --nocapture"]
fn bench_large_sheet_hotpaths() {
    bench_dataset_b_autofilter_200k();
    if let Ok(path) = std::env::var("RS_BENCH_XLSX_PATH") {
        let trimmed = path.trim();
        if !trimmed.is_empty() {
            bench_external_xlsx_readonly(trimmed);
        }
    }
}

fn measure_engine_hotpaths(label: &str, eng: &mut WorkbookEngine) {
    let t_ub_cold = Instant::now();
    let ub0 = eng.used_bounds(0);
    let dt_ub_cold = t_ub_cold.elapsed().as_secs_f64() * 1000.0;

    let t_ub_hot = Instant::now();
    for _ in 0..100 {
        black_box(eng.used_bounds(0));
    }
    let dt_ub_hot = t_ub_hot.elapsed().as_secs_f64() * 1000.0 / 100.0;

    let ep0 = eng.layout_geometry_epoch(0);
    let t_plan = Instant::now();
    let plan_json = eng.compute_print_plan_json(0, "");
    let dt_plan = t_plan.elapsed().as_secs_f64() * 1000.0;
    assert!(!plan_json.is_empty());

    // Move 12 cells (`B3:D6` -> `F3:H6` on visible rows; when AutoFilter hides rows inside `2..=5`,
    // `ub0[2]` is `bottom_row`, so measure pure 12-cell move right below the AutoFilter range)
    let src_rect = if (2..=5).any(|r| eng.is_row_hidden(0, r)) {
        let bottom_r = ub0.get(2).copied().unwrap_or(200_005);
        let base_r = bottom_r.saturating_add(2);
        [base_r, 1, base_r + 3, 3]
    } else {
        [2, 1, 5, 3]
    };
    let dst_rect = [src_rect[0], 5, src_rect[0], 5];

    let t_copy = Instant::now();
    eng.copy_range(0, &src_rect, true);
    let dt_copy = t_copy.elapsed().as_secs_f64() * 1000.0;

    let t_paste = Instant::now();
    eng.paste_native(0, &dst_rect, "all", "none", false, false, 1_700_000_010_000.0)
        .unwrap();
    let dt_paste = t_paste.elapsed().as_secs_f64() * 1000.0;
    let ep_after_inner_edit = if src_rect[0] == 2 {
        eng.layout_geometry_epoch(0)
    } else {
        ep0
    };

    let t_undo = Instant::now();
    assert!(eng.undo(1_700_000_010_001.0));
    let dt_undo = t_undo.elapsed().as_secs_f64() * 1000.0;

    let t_redo = Instant::now();
    assert!(eng.redo(1_700_000_010_002.0));
    let dt_redo = t_redo.elapsed().as_secs_f64() * 1000.0;
    let _ = eng.undo(1_700_000_010_003.0);

    let t_agg_12 = Instant::now();
    let a12 = eng.aggregates(0, &[2, 1, 5, 3]);
    let dt_agg_12 = t_agg_12.elapsed().as_secs_f64() * 1000.0;

    let t_agg_1c = Instant::now();
    let a1c = eng.aggregates(0, &[0, 2, 1_048_575, 2]);
    let dt_agg_1c = t_agg_1c.elapsed().as_secs_f64() * 1000.0;

    let t_agg_5c = Instant::now();
    let a5c = eng.aggregates(0, &[0, 2, 1_048_575, 6]);
    let dt_agg_5c = t_agg_5c.elapsed().as_secs_f64() * 1000.0;

    let t_agg_all = Instant::now();
    let aall = eng.aggregates(0, &[0, 0, 1_048_575, 16_383]);
    let dt_agg_all = t_agg_all.elapsed().as_secs_f64() * 1000.0;
    black_box((&a12, &a1c, &a5c, &aall));

    println!(
        "[{label}] bounds={ub0:?} | used_bounds cold={dt_ub_cold:.3}ms hot={dt_ub_hot:.4}ms | print_plan={dt_plan:.2}ms (ep {ep0}->{ep_after_inner_edit})"
    );
    println!(
        "[{label}] move_12_cells={:.3}ms (copy={dt_copy:.3}ms + paste={dt_paste:.3}ms) | undo={dt_undo:.3}ms | redo={dt_redo:.3}ms",
        dt_copy + dt_paste
    );
    println!(
        "[{label}] aggregates: 12_cells={dt_agg_12:.3}ms | 1_col={dt_agg_1c:.2}ms | 5_cols={dt_agg_5c:.2}ms | ctrl_a={dt_agg_all:.2}ms"
    );
}

fn bench_dataset_b_autofilter_200k() {
    const ROWS: u32 = 200_001;
    const COLS: u32 = 20;
    let mut wb = Workbook::new();
    wb.sheets[0].ensure_grid_size(ROWS, COLS).unwrap();

    for c in 0..COLS {
        let hid = wb.strings.intern(&format!("Col_{c}"));
        wb.sheets[0].set_value_at(0, c, CellValue::Text(hid)).unwrap();
    }
    let st_a = wb.strings.intern("ACTIVE");
    let st_b = wb.strings.intern("CLOSED");
    let codes: Vec<_> = (0..50_000u32)
        .map(|i| wb.strings.intern(&format!("ORD-{i:06}")))
        .collect();

    {
        let sh = &mut wb.sheets[0];
        for r in 1..ROWS {
            let rid = sh.rows.id_at(r).unwrap();
            let c0 = sh.cols.id_at(0).unwrap();
            let c1 = sh.cols.id_at(1).unwrap();
            sh.set_value(rid, c0, CellValue::Text(if r % 2 == 0 { st_a } else { st_b }));
            sh.set_value(rid, c1, CellValue::Text(codes[((r - 1) % 50_000) as usize]));
            for c in 2..COLS {
                let cid = sh.cols.id_at(c).unwrap();
                sh.set_value(rid, cid, CellValue::Number((r as f64) + (c as f64) * 0.25));
            }
        }
    }

    let t_write_b = Instant::now();
    let xlsx_b = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let dt_write_b = t_write_b.elapsed().as_secs_f64() * 1000.0;
    drop(wb);

    let t_read_b = Instant::now();
    let mut eng = WorkbookEngine::load_bytes_native(&xlsx_b, false).unwrap();
    let dt_read_b = t_read_b.elapsed().as_secs_f64() * 1000.0;

    eng.set_auto_filter_native(0, &[0, 0, ROWS - 1, COLS - 1], 1_700_000_000_000.0)
        .unwrap();

    let t_cv_2 = Instant::now();
    let cv2 = eng.column_values(0, 0);
    let dt_cv_2 = t_cv_2.elapsed().as_secs_f64() * 1000.0;

    let t_cv_50k = Instant::now();
    let cv50k = eng.column_values(0, 1);
    let dt_cv_50k = t_cv_50k.elapsed().as_secs_f64() * 1000.0;
    assert!(!cv2.is_empty() && !cv50k.is_empty());

    let t_filt = Instant::now();
    eng.filter_column_native(0, 0, Some(vec!["ACTIVE".to_string()]), 1_700_000_000_100.0)
        .unwrap();
    let dt_filt = t_filt.elapsed().as_secs_f64() * 1000.0;

    let t_filt_undo = Instant::now();
    assert!(eng.undo(1_700_000_000_101.0));
    let dt_filt_undo = t_filt_undo.elapsed().as_secs_f64() * 1000.0;

    let t_filt_redo = Instant::now();
    assert!(eng.redo(1_700_000_000_102.0));
    let dt_filt_redo = t_filt_redo.elapsed().as_secs_f64() * 1000.0;

    println!(
        "[dataset-B 200k x 20] read_xlsx={dt_read_b:.2}ms | write_xlsx={dt_write_b:.2}ms ({:.2} MiB) | column_values(2)={dt_cv_2:.2}ms | column_values(50k)={dt_cv_50k:.2}ms | filter_column={dt_filt:.2}ms (undo={dt_filt_undo:.2}ms, redo={dt_filt_redo:.2}ms) | bootstrapped={}",
        xlsx_b.len() as f64 / (1024.0 * 1024.0),
        eng.is_collab_bootstrapped()
    );
    measure_engine_hotpaths("dataset-B 200k x 20 (100k hidden)", &mut eng);
}

fn bench_external_xlsx_readonly(path: &str) {
    let raw_bytes = std::fs::read(path).expect("failed to read RS_BENCH_XLSX_PATH into RAM");
    let t_read = Instant::now();
    let mut eng = WorkbookEngine::load_bytes_native(&raw_bytes, false)
        .expect("failed to load RS_BENCH_XLSX_PATH");
    let dt_read = t_read.elapsed().as_secs_f64() * 1000.0;

    let t_rswb = Instant::now();
    let rswb = eng.export_rswb_native();
    let dt_rswb = t_rswb.elapsed().as_secs_f64() * 1000.0;

    let t_write = Instant::now();
    let saved_xlsx = eng.save_xlsx_native().expect("failed to encode .xlsx in RAM");
    let dt_write = t_write.elapsed().as_secs_f64() * 1000.0;

    println!(
        "[dataset-A 25M cells] in_zip={:.2} MiB | read_xlsx={dt_read:.2}ms | export_rswb={dt_rswb:.2}ms ({:.2} MiB) | write_xlsx={dt_write:.2}ms ({:.2} MiB) | bootstrapped={}",
        raw_bytes.len() as f64 / (1024.0 * 1024.0),
        rswb.len() as f64 / (1024.0 * 1024.0),
        saved_xlsx.len() as f64 / (1024.0 * 1024.0),
        eng.is_collab_bootstrapped()
    );
    drop(saved_xlsx);
    drop(rswb);
    measure_engine_hotpaths("dataset-A 25M cells", &mut eng);
}
