//! After any run of row, column, paste and clear edits the sheets read as if they had just been
//! typed in, and Undo and Redo bring back exactly what was there.

use rspreadsheet_wasm::WorkbookEngine;

const NOW: f64 = 1_780_272_000_000.0;
const ROWS: u32 = 110;
const COLS: u32 = 16;

type Sheet = Vec<(String, Option<String>)>;

/// Text and formula of every cell of both sheets.
fn read(engine: &WorkbookEngine) -> Vec<Sheet> {
    (0..2)
        .map(|sheet| {
            (0..ROWS * COLS)
                .map(|i| (i / COLS, i % COLS))
                .map(|(r, c)| {
                    (
                        engine.get_cell_display(sheet, r, c),
                        engine.get_cell_formula(sheet, r, c),
                    )
                })
                .collect()
        })
        .collect()
}

/// Point references, short, long and whole-column ranges, runtime ranges, a spill, a cycle and
/// references to another sheet that has formulas back into this one.
fn build() -> WorkbookEngine {
    let mut engine = WorkbookEngine::new("en-US");
    engine.add_sheet(Some("Other".into()));
    let mut main = String::new();
    let mut other = String::new();
    for k in 1..=80u32 {
        main.push_str(&format!(
            "{k}\t{}\t=A{k}*2+B{k}\t=SUM(A{k}:B{k})\t=SUM($A$1:A{k})\t=C{k}+Other!B{k}\t=SUM(A1:A{k})/SUM(A:A)\n",
            k % 7
        ));
        other.push_str(&format!("{}\t=Sheet1!C{k}+A{k}\n", k * 3));
    }
    engine.apply_batch_tsv_native(0, 0, 0, &main, NOW).unwrap();
    engine.apply_batch_tsv_native(1, 0, 0, &other, NOW).unwrap();
    for (row, col, text) in [
        (0, 8, "=SEQUENCE(6)"),
        (0, 9, "=SUM(I1#)"),
        (1, 9, "=SUMIF(A1:A60,\">20\",B1:B60)"),
        (2, 9, "=SUM(OFFSET(A1,2,0,5,2))"),
        (3, 9, "=J4+1"),
        (4, 9, "=SUM(Other!A10:B40)"),
        (5, 9, "=IF(A6>3,\"tail\",A95)"),
        (6, 9, "=SUM(A70:A105)"),
        (7, 9, "=SUBTOTAL(9,C1:C80)"),
        (8, 9, "=LET(x,A9,x*2)&\"a\"\"b\""),
        (9, 9, "=VLOOKUP(12,A1:C80,3,FALSE)"),
        (10, 9, "=ROW(A11)+COLUMN(C1)"),
    ] {
        engine.set_cell_input_native(0, row, col, text, NOW).unwrap();
    }
    engine
}

/// The same sheets typed into a new workbook.
fn retyped(sheets: &[Sheet]) -> Vec<Sheet> {
    let mut engine = WorkbookEngine::new("en-US");
    engine.add_sheet(Some("Other".into()));
    for (sheet, cells) in sheets.iter().enumerate() {
        for (i, (shown, formula)) in cells.iter().enumerate() {
            let (r, c) = (i as u32 / COLS, i as u32 % COLS);
            let spilled = formula.is_none() && c == spill_column(&sheets[0]) && sheet == 0;
            let text = formula.as_ref().unwrap_or(shown);
            if !text.is_empty() && !spilled {
                engine
                    .set_cell_input_native(sheet as u16, r, c, text, NOW)
                    .unwrap();
            }
        }
    }
    read(&engine)
}

/// Column of `=SEQUENCE(6)`: only its first cell is typed.
fn spill_column(cells: &Sheet) -> u32 {
    cells
        .iter()
        .position(|(_, f)| f.as_deref() == Some("=SEQUENCE(6)"))
        .map_or(COLS, |i| i as u32 % COLS)
}

fn first_difference(a: &[Sheet], b: &[Sheet]) -> Option<String> {
    a.iter().zip(b).enumerate().find_map(|(sheet, (a, b))| {
        let i = a.iter().zip(b).position(|(x, y)| x != y)?;
        let at = (i as u32 / COLS, i as u32 % COLS);
        Some(format!("sheet {sheet} {at:?}: {:?} against {:?}", a[i], b[i]))
    })
}

fn run(mut engine: WorkbookEngine, seed: u64, name: &str) {
    let mut seed = seed;
    let mut next = |n: u32| {
        seed = seed.wrapping_mul(6_364_136_223_846_793_005).wrapping_add(1_442_695_040_888_963_407);
        ((seed >> 33) % u64::from(n)) as u32
    };
    let mut states = vec![read(&engine)];
    for step in 0..9 {
        let sheet = u16::from(next(5) == 0);
        let what = next(7);
        let (at, count) = (next(70), 1 + next(4));
        let edit = match what {
            0 | 1 => {
                engine.insert_rows(sheet, at, count, NOW);
                format!("insert {count} rows at {at}")
            }
            2 | 3 => {
                engine.delete_rows(sheet, at, count, NOW);
                format!("delete {count} rows at {at}")
            }
            4 => {
                engine.insert_cols(sheet, at % 8, 1, NOW);
                format!("insert a column at {}", at % 8)
            }
            5 => {
                engine.delete_row_spans(sheet, &[at, at + 1, at + 5, at + 8], NOW);
                format!("delete rows {at}.. and {}..", at + 5)
            }
            _ => {
                let text = format!("5\t=SUM(A{0}:A{1})\n7\t=A{1}*2\n", at + 1, at + 12);
                engine.apply_batch_tsv_native(sheet, at, 0, &text, NOW).unwrap();
                format!("paste at {at}")
            }
        };
        let got = read(&engine);
        if let Some(diff) = first_difference(&got, &retyped(&got)) {
            panic!("{name}, step {step}, {edit} on sheet {sheet}: {diff}");
        }
        states.push(got);
    }
    for (step, before) in states.iter().enumerate().rev().skip(1) {
        assert!(engine.undo(NOW));
        if let Some(diff) = first_difference(&read(&engine), before) {
            panic!("{name}, undo of step {step}: {diff}");
        }
    }
    for (step, after) in states.iter().enumerate().skip(1) {
        assert!(engine.redo(NOW));
        if let Some(diff) = first_difference(&read(&engine), after) {
            panic!("{name}, redo of step {}: {diff}", step - 1);
        }
    }
}

#[test]
fn edits_read_as_if_typed_in() {
    for seed in 1..=3 {
        run(build(), seed, &format!("new workbook, seed {seed}"));
    }
}

#[test]
fn edits_of_an_opened_file_read_as_if_typed_in() {
    let bytes = build().save_xlsx_native().unwrap();
    for seed in 1..=3 {
        let mut engine = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
        engine.set_locale("en-US");
        run(engine, seed, &format!("opened file, seed {seed}"));
    }
}

#[test]
fn undoing_a_bulk_format_recalculates_what_reads_formats() {
    let mut engine = WorkbookEngine::new("en-US");
    let numbers: String = (1..=400).map(|k| format!("{k}\t=A{k}*2\n")).collect();
    engine.apply_batch_tsv_native(0, 0, 0, &numbers, NOW).unwrap();
    let plain = read_sheet(&engine);
    engine.apply_styles_native(0, "0 0 399 1\tfmt=percent", NOW).unwrap();
    assert!(engine.undo(NOW));
    assert!(read_sheet(&engine) == plain);

    engine.apply_styles_native(0, "0 0 399 1\tfmt=percent", NOW).unwrap();
    engine.set_cell_input_native(0, 0, 3, "=CELL(\"format\",A1)", NOW).unwrap();
    assert_eq!(engine.get_cell_display(0, 0, 3), "P2");
    assert!(engine.undo(NOW));
    assert!(engine.undo(NOW));
    engine.set_cell_input_native(0, 0, 3, "=CELL(\"format\",A1)", NOW).unwrap();
    assert_eq!(engine.get_cell_display(0, 0, 3), "G");
    engine.apply_styles_native(0, "0 0 399 1\tfmt=percent", NOW).unwrap();
    engine.recalculate();
    assert_eq!(engine.get_cell_display(0, 0, 3), "P2");
    assert!(engine.undo(NOW));
    assert_eq!(engine.get_cell_display(0, 0, 3), "G");
}

fn read_sheet(engine: &WorkbookEngine) -> Sheet {
    (0..800)
        .map(|i| (i / 2, i % 2))
        .map(|(r, c)| (engine.get_cell_display(0, r, c), engine.get_cell_formula(0, r, c)))
        .collect()
}
