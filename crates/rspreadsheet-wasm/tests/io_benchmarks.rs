//! Release timing of opening and saving `.xlsx` files and of loading CSV, on several sheet shapes.
//!
//!   cargo test --release -p rspreadsheet-wasm --test io_benchmarks -- --ignored --nocapture
//!
//! `IO_ONLY=ledger` keeps the shapes whose name contains the word, `IO_REPEAT=50` repeats each step
//! so that a profiler can be attached.

use std::fmt::Write as _;
use std::time::Instant;

use rspreadsheet_wasm::WorkbookEngine;

const NOW: f64 = 1_780_000_000_000.0;

fn engine(tsv: &str) -> WorkbookEngine {
    let mut e = WorkbookEngine::new("en-US");
    e.apply_batch_tsv_native(0, 0, 0, tsv, NOW).unwrap();
    e
}

fn ledger(n: usize) -> String {
    let mut out = String::new();
    for r in 0..n {
        let k = r + 1;
        let _ = writeln!(
            out,
            "DH-{r:06}\t2026-0{}-1{}\tCông ty {}\tSP-{}\t{}\t{}\t=E{k}*F{k}\t=ROUND(G{k}*0.08,0)\t=G{k}+H{k}\t=IF(I{k}>1000000,\"Lớn\",\"Nhỏ\")\tGhi chú {}",
            r % 9 + 1,
            r % 9,
            r % 4200,
            r % 300,
            r % 40 + 1,
            (r % 90) * 1500 + 12000,
            r % 50
        );
    }
    out
}

fn numbers(n: usize) -> String {
    let mut out = String::new();
    for r in 0..n {
        for c in 0..10 {
            let _ = write!(out, "{}{}", (r * 7919 + c * 104_729) as f64 / 8.0, if c == 9 { '\n' } else { '\t' });
        }
    }
    out
}

fn unique_strings(n: usize) -> String {
    let mut out = String::new();
    for r in 0..n {
        let _ = writeln!(out, "Khách {r} Nguyễn\tĐịa chỉ số {} đường {r}\tmã-{r:07}\tGhi chú riêng <{r}> & thêm", r * 3);
    }
    out
}

fn styled(n: usize) -> WorkbookEngine {
    let mut e = engine(&numbers(n));
    let mut patch = String::new();
    for r in 0..n {
        let _ = writeln!(patch, "{r} 0 {r} 9\tb={}\tfs={}", r % 2, 8 + r % 40);
    }
    e.apply_styles_native(0, &patch, NOW).unwrap();
    e
}

fn many_sheets(n: usize) -> WorkbookEngine {
    let mut e = WorkbookEngine::new("en-US");
    for s in 0..20u16 {
        if s > 0 {
            e.add_sheet(Some(format!("Trang {s}")));
        }
        e.apply_batch_tsv_native(s, 0, 0, &ledger(n / 20), NOW).unwrap();
    }
    e
}

fn timed<T>(name: &str, step: &str, repeat: usize, mut f: impl FnMut() -> T) -> T {
    let mut best = f64::INFINITY;
    let mut last = None;
    for _ in 0..repeat {
        let t = Instant::now();
        let v = f();
        best = best.min(t.elapsed().as_secs_f64() * 1000.0);
        last = Some(v);
    }
    println!("{name:<18} {step:<16} {best:>9.1} ms");
    last.unwrap()
}

#[test]
#[ignore = "timing; run with --release -- --ignored --nocapture"]
fn bench_open_and_save() {
    let only = std::env::var("IO_ONLY").unwrap_or_default();
    let repeat = std::env::var("IO_REPEAT").ok().and_then(|v| v.parse().ok()).unwrap_or(3);
    type Make = fn() -> WorkbookEngine;
    let shapes: [(&str, Make); 5] = [
        ("ledger 30k", || engine(&ledger(30_000))),
        ("numbers 200k", || engine(&numbers(20_000))),
        ("strings 50k", || engine(&unique_strings(50_000))),
        ("styles 20k", || styled(20_000)),
        ("sheets 20", || many_sheets(30_000)),
    ];
    for (name, make) in shapes {
        if !name.contains(only.as_str()) {
            continue;
        }
        let made = make();
        let bytes = timed(name, "save", repeat, || made.save_xlsx_native().unwrap());
        let opened = timed(name, "open", repeat, || WorkbookEngine::load_bytes_native(&bytes, false).unwrap());
        let again = timed(name, "save opened", repeat, || opened.save_xlsx_native().unwrap());
        println!("{name:<18} {} bytes, {} after reopening", bytes.len(), again.len());
    }
    if "csv".contains(only.as_str()) {
        for (name, text) in [("csv numbers 200k", numbers(20_000)), ("csv strings 50k", unique_strings(50_000))] {
            let csv = text.replace('\t', ",");
            timed(name, "load", repeat, || WorkbookEngine::load_bytes_native(csv.as_bytes(), false).unwrap());
        }
    }
}
