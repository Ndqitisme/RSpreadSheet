//! `ironcalc-bench <ours|ironcalc> <workbook.xlsx>` prints one line per operation: workbook, operation,
//! engine and milliseconds (or megabytes), separated by tabs. A time is the fastest of up to 5 runs.

use std::hint::black_box;
use std::time::Instant;

/// Memory of this process in megabytes, on Linux.
fn memory() -> f64 {
    let status = std::fs::read_to_string("/proc/self/status").unwrap_or_default();
    let line = status.lines().find(|line| line.starts_with("VmRSS"));
    let kilobytes = line.and_then(|line| line.split_whitespace().nth(1)?.parse::<f64>().ok());
    kilobytes.unwrap_or(0.0) / 1024.0
}

fn fastest(mut run: impl FnMut(usize)) -> f64 {
    let begin = Instant::now();
    let mut best = f64::MAX;
    for i in 0..5 {
        let start = Instant::now();
        run(i);
        best = best.min(start.elapsed().as_secs_f64() * 1e3);
        if begin.elapsed().as_secs() > 20 {
            break;
        }
    }
    best
}

fn main() {
    let args: Vec<String> = std::env::args().collect();
    let (engine, path) = (args[1].as_str(), args[2].as_str());
    let name = path.rsplit('/').next().unwrap().trim_end_matches(".xlsx");
    let print = |operation: &str, value: f64| println!("{name}\t{operation}\t{engine}\t{value:.3}");
    // An input that formulas read, by workbook of make_books.py.
    let (row, col) = match name {
        "ledger" => (5, 4),
        "numbers" => (5, 3),
        "sumifs" | "countif" => (5, 2),
        "chain" | "running_sum" | "functions" | "arrays" => (0, 0),
        _ => (5, 1),
    };
    let base = memory();
    if engine == "ours" {
        use rspreadsheet::Spreadsheet;
        let open = || Spreadsheet::from_xlsx_file(path).unwrap();
        print("open", fastest(|_| drop(black_box(open()))));
        let mut book = open();
        print("memory", memory() - base);
        print("recalculate", fastest(|_| drop(book.recalculate())));
        print("edit an input", fastest(|i| book.set_value(0, row, col, 100.0 + i as f64).unwrap()));
        print("edit elsewhere", fastest(|i| book.set_value(0, 7, 30, i as f64).unwrap()));
        print("insert a row", fastest(|_| book.insert_rows(0, 2, 1).unwrap()));
        print("delete a row", fastest(|_| book.delete_rows(0, 2, 1).unwrap()));
        print("save", fastest(|_| drop(black_box(book.to_xlsx_bytes().unwrap()))));
    } else {
        let open = || ironcalc::import::load_from_xlsx(path, "en", "UTC", "en").unwrap();
        print("open", fastest(|_| drop(black_box(open()))));
        let mut book = open();
        print("memory", memory() - base);
        print("recalculate", fastest(|_| book.evaluate()));
        let mut edit = |row: i32, col: i32, value: f64| {
            book.update_cell_with_number(0, row, col, value).unwrap();
            book.evaluate();
        };
        print("edit an input", fastest(|i| edit(row as i32 + 1, col as i32 + 1, 100.0 + i as f64)));
        print("edit elsewhere", fastest(|i| edit(8, 31, i as f64)));
        print("insert a row", fastest(|_| {
            book.insert_rows(0, 3, 1).unwrap();
            book.evaluate();
        }));
        print("delete a row", fastest(|_| {
            book.delete_rows(0, 3, 1).unwrap();
            book.evaluate();
        }));
        print("save", fastest(|_| {
            let file = std::io::Cursor::new(Vec::new());
            drop(black_box(ironcalc::export::save_xlsx_to_writer(&book, file).unwrap()));
        }));
    }
}
