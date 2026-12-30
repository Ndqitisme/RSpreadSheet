//! Repeatable release timings of bulk edits on a 30,000-row ledger with 120,000 formulas: paste,
//! copy, clear, style, sort, row and column insertion or removal, and the undo of each.
//!
//! Run in release mode, optionally at another size or on one group:
//!   EDIT_ROWS=5000 EDIT_ONLY=structure cargo test --release -p rspreadsheet-wasm \
//!       --test perf_edits -- --ignored --nocapture

use std::fmt::Write as _;
use std::time::Instant;

use rspreadsheet_wasm::WorkbookEngine;

const NOW: f64 = 1_780_272_000_000.0;

fn ledger(rows: u32) -> String {
    let names = ["Nguyễn Văn An", "Công ty Minh Phát", "Acme Ltd"];
    let mut out = String::new();
    for r in 0..rows {
        let k = r + 1;
        let _ = writeln!(
            out,
            "DH-{r:06}\t2026-0{}-1{}\t{} {}\tSP-{}\t{}\t{}\t=E{k}*F{k}\t=ROUND(G{k}*0.08,0)\t=G{k}+H{k}\t=IF(I{k}>1000000,\"Lớn\",\"Nhỏ\")\tGhi chú {}",
            r % 9 + 1,
            r % 9,
            names[(r % 3) as usize],
            r % 700,
            r % 300,
            r % 40 + 1,
            (r % 90) * 1500 + 12000,
            r % 50
        );
    }
    out
}

fn timed(name: &str, run: impl FnOnce()) {
    let start = Instant::now();
    run();
    println!("[edits] {name:<44} {:>9.1} ms", start.elapsed().as_secs_f64() * 1000.0);
}

fn engine_with(tsv: &str) -> WorkbookEngine {
    let mut engine = WorkbookEngine::new("en-US");
    engine.apply_batch_tsv_native(0, 0, 0, tsv, NOW).unwrap();
    engine
}

#[test]
#[ignore = "Release timings of bulk edits; run with --release -- --ignored --nocapture"]
fn bench_bulk_edits() {
    let rows: u32 = std::env::var("EDIT_ROWS")
        .ok()
        .and_then(|v| v.parse().ok())
        .unwrap_or(30_000);
    let only = std::env::var("EDIT_ONLY").unwrap_or_default();
    let wanted = |group: &str| only.is_empty() || only.split(',').any(|w| w == group);
    let text = ledger(rows);

    if wanted("paste") {
        let mut engine = WorkbookEngine::new("en-US");
        timed("paste as text", || {
            engine.apply_batch_tsv_native(0, 0, 0, &text, NOW).unwrap();
        });
        timed("undo paste as text", || assert!(engine.undo(NOW)));
        timed("redo paste as text", || assert!(engine.redo(NOW)));
    }
    if wanted("copy") {
        let mut engine = engine_with(&text);
        engine.copy_range(0, &[0, 0, rows - 1, 10], false);
        timed("copy and paste", || {
            let at = [rows + 5, 0, rows + 5, 0];
            engine
                .paste_native(0, &at, "all", "none", false, false, NOW)
                .unwrap();
        });
        timed("undo copy and paste", || assert!(engine.undo(NOW)));
        timed("clear", || {
            engine.clear_range_native(0, &[0, 0, rows - 1, 3], NOW).unwrap();
        });
        timed("undo clear", || assert!(engine.undo(NOW)));
        timed("bold", || {
            let patch = format!("0 0 {} 10\tb=1", rows - 1);
            engine.apply_styles_native(0, &patch, NOW).unwrap();
        });
        timed("undo bold", || assert!(engine.undo(NOW)));
    }
    if wanted("structure") {
        let mut engine = engine_with(&text);
        let total = format!("=SUM(I1:I{rows})");
        engine.set_cell_input_native(0, 0, 13, &total, NOW).unwrap();
        engine.set_cell_input_native(0, 1, 13, "=SUM(I:I)", NOW).unwrap();
        timed("insert row", || engine.insert_rows(0, 10, 1, NOW));
        timed("undo insert row", || assert!(engine.undo(NOW)));
        timed("delete row", || engine.delete_rows(0, 10, 1, NOW));
        timed("undo delete row", || assert!(engine.undo(NOW)));
        timed("insert column", || engine.insert_cols(0, 3, 1, NOW));
        timed("undo insert column", || assert!(engine.undo(NOW)));
    }
    if wanted("ranges") {
        let mut sums = String::new();
        for r in 0..rows / 3 {
            let k = r + 1;
            let _ = writeln!(sums, "{r}\t{}\t=SUM(A{k}:B{k})\t=SUM($A$1:A{k})", r % 7);
        }
        let mut engine = engine_with(&sums);
        timed("insert row under range sums", || engine.insert_rows(0, 10, 1, NOW));
        timed("undo insert row under range sums", || assert!(engine.undo(NOW)));
        timed("delete row under range sums", || engine.delete_rows(0, 10, 1, NOW));
        timed("undo delete row under range sums", || assert!(engine.undo(NOW)));
    }
    // The same edits on a file just opened, whose undo does not go through the shared state.
    if wanted("opened") {
        let bytes = engine_with(&text).save_xlsx_native().unwrap();
        let mut engine = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
        engine.set_locale("en-US");
        timed("opened: first edit", || {
            engine.set_cell_input_native(0, 0, 13, "=SUM(I:I)", NOW).unwrap();
        });
        timed("opened: insert row", || engine.insert_rows(0, 10, 1, NOW));
        timed("opened: undo insert row", || assert!(engine.undo(NOW)));
        timed("opened: delete row", || engine.delete_rows(0, 10, 1, NOW));
        timed("opened: undo delete row", || assert!(engine.undo(NOW)));
        timed("opened: delete column", || engine.delete_cols(0, 3, 1, NOW));
        timed("opened: undo delete column", || assert!(engine.undo(NOW)));
        timed("opened: paste as text", || {
            engine.apply_batch_tsv_native(0, 0, 0, &text, NOW).unwrap();
        });
        timed("opened: undo paste as text", || assert!(engine.undo(NOW)));
        timed("opened: clear", || {
            engine.clear_range_native(0, &[0, 0, rows - 1, 9], NOW).unwrap();
        });
        timed("opened: undo clear", || assert!(engine.undo(NOW)));
        timed("opened: sort", || {
            let range = [0, 0, rows - 1, 10];
            engine
                .sort_range_native(0, &range, &[2, 0, 0, 0], &ranks(&engine.sort_texts(0, &range, &[2])), NOW)
                .unwrap();
        });
        timed("opened: undo sort", || assert!(engine.undo(NOW)));
    }
    if wanted("sort") {
        let mut engine = engine_with(&text);
        timed("sort", || {
            let range = [0, 0, rows - 1, 10];
            engine
                .sort_range_native(0, &range, &[2, 0, 0, 0], &ranks(&engine.sort_texts(0, &range, &[2])), NOW)
                .unwrap();
        });
        timed("undo sort", || assert!(engine.undo(NOW)));
    }
}

fn ranks(texts: &[String]) -> Vec<u32> {
    let mut order: Vec<usize> = (0..texts.len()).collect();
    order.sort_by(|&a, &b| texts[a].cmp(&texts[b]));
    let mut out = vec![0; texts.len()];
    for (rank, id) in order.into_iter().enumerate() {
        out[id] = rank as u32;
    }
    out
}
