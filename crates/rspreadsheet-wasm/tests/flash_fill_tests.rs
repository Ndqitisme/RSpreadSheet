//! Flash Fill (`Ctrl+E`): the cases of `flash_fill_cases.txt`, and how a fill behaves on the sheet.

use rspreadsheet_wasm::WorkbookEngine;

const NOW: f64 = 1_800_000_000_000.0;
const NOT_YET: &str = "not yet";

struct Row {
    sources: Vec<String>,
    result: String,
    is_example: bool,
}

struct Case {
    group: String,
    name: String,
    rows: Vec<Row>,
}

fn cases() -> Vec<Case> {
    let value = |s: &str| s.trim().replace('·', " ");
    let mut cases: Vec<Case> = Vec::new();
    let mut group = String::new();
    let file = include_str!("flash_fill_cases.txt");
    let start = file.find("\n## ").unwrap() + 1;
    for line in file[start..].lines() {
        if let Some(title) = line.strip_prefix("## ") {
            group = title.to_string();
        } else if let Some(name) = line.strip_prefix("# ") {
            cases.push(Case {
                group: group.clone(),
                name: name.to_string(),
                rows: Vec::new(),
            });
        } else if !line.trim().is_empty() {
            let (at, is_example) = line
                .find(" =>")
                .map(|at| (at, true))
                .or_else(|| line.find(" ->").map(|at| (at, false)))
                .unwrap_or_else(|| panic!("no arrow in {line:?}"));
            cases.last_mut().unwrap().rows.push(Row {
                sources: line[..at].split('|').map(value).collect(),
                result: value(&line[at + 3..]),
                is_example,
            });
        }
    }
    cases
}

fn type_in(e: &mut WorkbookEngine, row: usize, col: usize, text: &str) {
    if !text.is_empty() {
        e.set_cell_input_native(0, row as u32, col as u32, text, NOW)
            .unwrap();
    }
}

fn sheet(rows: &[&[&str]]) -> WorkbookEngine {
    let mut e = WorkbookEngine::new("vi-VN");
    for (r, row) in rows.iter().enumerate() {
        for (c, text) in row.iter().enumerate() {
            type_in(&mut e, r, c, text);
        }
    }
    e
}

fn column(e: &WorkbookEngine, col: u32, rows: std::ops::Range<u32>) -> Vec<String> {
    rows.map(|r| e.get_cell_display(0, r, col)).collect()
}

/// Rows that did not get the expected value, with what they got.
fn failures(case: &Case) -> Vec<String> {
    let target = case.rows[0].sources.len();
    let mut filled = WorkbookEngine::new("vi-VN");
    let mut expected = WorkbookEngine::new("vi-VN");
    for (r, row) in case.rows.iter().enumerate() {
        for (c, text) in row.sources.iter().enumerate() {
            type_in(&mut filled, r, c, text);
        }
        if row.is_example {
            type_in(&mut filled, r, target, &row.result);
        }
        type_in(&mut expected, r, target, &row.result);
    }
    let first = case.rows.iter().position(|row| !row.is_example).unwrap() as u32;
    filled.flash_fill(0, first, target as u32, first, target as u32);
    (0..case.rows.len() as u32)
        .filter_map(|r| {
            let got = filled.get_cell_display(0, r, target as u32);
            let want = expected.get_cell_display(0, r, target as u32);
            (got != want).then(|| format!("  row {}: want {want:?}, got {got:?}", r + 1))
        })
        .collect()
}

#[test]
fn every_case_fills_as_written() {
    let cases = cases();
    assert!(cases.len() > 150, "only {} cases were read", cases.len());
    let mut wrong = Vec::new();
    for case in &cases {
        let failed = failures(case);
        match (case.group == NOT_YET, failed.is_empty()) {
            (false, false) => wrong.push(format!(
                "{} / {}\n{}",
                case.group,
                case.name,
                failed.join("\n")
            )),
            (true, true) => wrong.push(format!(
                "{} works now: move it out of {NOT_YET:?}",
                case.name
            )),
            _ => {}
        }
    }
    assert!(
        wrong.is_empty(),
        "{} cases:\n{}",
        wrong.len(),
        wrong.join("\n")
    );
}

#[test]
fn a_corrected_row_is_an_example_for_the_next_fill() {
    let names = [
        "Nguyễn Văn An",
        "Trần Thị Minh Bình",
        "Lê Hoàng Gia Huy",
        "Đỗ Quyên",
    ];
    let rows: Vec<[&str; 2]> = names.iter().map(|n| [*n, ""]).collect();
    let rows: Vec<&[&str]> = rows.iter().map(|r| &r[..]).collect();
    let mut e = sheet(&rows);
    type_in(&mut e, 0, 1, "Văn");

    // "Văn" may be the second word or everything in the middle.
    let first = e.flash_fill(0, 1, 1, 1, 1);
    assert_eq!(column(&e, 1, 0..4), ["Văn", "Thị Minh", "Hoàng Gia", ""]);
    assert!(first.contains("\"filled\":2,"), "{first}");
    assert!(
        first.contains("\"skipped\":1,\"uncertain\":2,\"checkRow\":1}"),
        "{first}"
    );

    // The word before the last one was meant.
    type_in(&mut e, 1, 1, "Minh");
    let second = e.flash_fill(0, 1, 1, 1, 1);
    assert_eq!(
        column(&e, 1, 0..4),
        ["Văn", "Minh", "Gia", "Đỗ"],
        "{second}"
    );

    // The second fill is one step to undo, and the correction stays.
    assert!(e.undo(NOW));
    assert_eq!(column(&e, 1, 0..4), ["Văn", "Minh", "Hoàng Gia", ""]);
    assert!(e.redo(NOW));
    assert_eq!(column(&e, 1, 0..4), ["Văn", "Minh", "Gia", "Đỗ"]);
}

#[test]
fn values_typed_or_pasted_over_a_fill_are_kept_as_examples() {
    let mut e = sheet(&[&["A-1", "A"], &["B-2", ""], &["C-3", ""], &["D-4", ""]]);
    e.flash_fill(0, 1, 1, 1, 1);
    assert_eq!(column(&e, 1, 0..4), ["A", "B", "C", "D"]);
    // Two corrections that ask for the number: the first row is the odd one, and it is kept.
    type_in(&mut e, 1, 1, "2");
    type_in(&mut e, 2, 1, "3");
    e.flash_fill(0, 3, 1, 3, 1);
    assert_eq!(column(&e, 1, 0..4), ["A", "2", "3", "4"]);
}

#[test]
fn typed_values_are_never_written_over() {
    // No pattern explains these: neither the examples nor the rows below may change.
    let mut e = sheet(&[
        &["Nguyễn Văn An", "NV001"],
        &["Trần Thị Bình", "NV002"],
        &["Lê Huy", ""],
    ]);
    let none = "{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}";
    for (top, bottom) in [(0, 0), (2, 2), (0, 2), (0, 1)] {
        assert_eq!(e.flash_fill(0, top, 1, bottom, 1), none, "{top}..={bottom}");
    }
    assert_eq!(column(&e, 1, 0..3), ["NV001", "NV002", ""]);
}

#[test]
fn dates_and_numbers_are_filled_as_values() {
    let mut e = sheet(&[
        &["'2026-11-30", "30/11/2026", "2026"],
        &["'2026-01-05", "", ""],
        &["'2025-12-25", "", ""],
    ]);
    e.flash_fill(0, 1, 1, 1, 1);
    e.flash_fill(0, 1, 2, 1, 2);
    assert_eq!(
        column(&e, 1, 0..3),
        ["30/11/2026", "05/01/2026", "25/12/2025"]
    );
    assert_eq!(column(&e, 2, 0..3), ["2026", "2026", "2025"]);
    type_in(&mut e, 4, 0, "=B2+1");
    type_in(&mut e, 4, 1, "=SUM(C1:C3)");
    assert_eq!(e.get_cell_display(0, 4, 1), "6077");
    assert!(e
        .cell_snapshot(0, 1, 1)
        .contains("\"valueKind\":\"number\""));
}

#[test]
fn a_locale_reads_ambiguous_dates_its_own_way() {
    for (locale, want) in [("vi-VN", "2026-04-03"), ("en-US", "2026-03-04")] {
        let mut e = WorkbookEngine::new(locale);
        for (r, date) in ["'05/05/2026", "'03/04/2026"].iter().enumerate() {
            type_in(&mut e, r, 0, date);
        }
        type_in(&mut e, 0, 1, "'2026-05-05");
        e.flash_fill(0, 1, 1, 1, 1);
        assert_eq!(e.get_cell_display(0, 1, 1), want, "{locale}");
    }
}

#[test]
fn long_columns_and_long_cells_are_filled() {
    let csv: String = (0..20_000)
        .map(|i| {
            format!(
                "Nguyễn Thị {i} Bình,{}\n",
                if i == 0 { "binh.nguyen@fpt.com" } else { "" }
            )
        })
        .collect();
    let mut e = WorkbookEngine::load_bytes_native(csv.as_bytes(), false).unwrap();
    let result = e.flash_fill(0, 1, 1, 1, 1);
    assert!(result.contains("\"filled\":19999,"), "{result}");
    assert_eq!(e.get_cell_display(0, 19_999, 1), "binh.nguyen@fpt.com");

    // Cells near the size limit must not make learning slow or fail.
    let long = "từ khoá, ".repeat(3_000);
    let mut e = sheet(&[&[&long, "từ"], &[&long, ""]]);
    e.flash_fill(0, 1, 1, 1, 1);
    assert_eq!(e.get_cell_display(0, 1, 1), "từ");
}

#[test]
fn a_corrected_placeholder_leads_the_fill_over_the_other_placeholders() {
    let mut e = sheet(&[
        &["Mã đơn", "", "STT"],
        &["SO-2026-0001", "", "0001"],
        &["SO-2026-0002", "", "0001"],
        &["SO-2026-0003", "", "0001"],
        &["SO-2026-0004", "", "0001"],
    ]);
    type_in(&mut e, 2, 2, "0002");
    let result = e.flash_fill(0, 2, 2, 2, 2);
    let shown: Vec<String> = (1..5).map(|r| e.get_cell_display(0, r, 2)).collect();
    assert_eq!(shown, ["0001", "0002", "0003", "0004"], "{result}");
}

#[test]
fn a_second_column_can_take_another_part_of_the_same_source() {
    let mut e = sheet(&[&["Nguyen Van An"], &["Tran Thi Binh"], &["Le Hoang Chi"]]);
    type_in(&mut e, 0, 1, "An");
    e.flash_fill(0, 0, 1, 0, 1);
    type_in(&mut e, 0, 2, "Nguyen");
    e.flash_fill(0, 0, 2, 0, 2);
    let column = |e: &WorkbookEngine, c: u32| -> Vec<String> {
        (0..3).map(|r| e.get_cell_display(0, r, c)).collect()
    };
    assert_eq!(column(&e, 1), ["An", "Binh", "Chi"]);
    assert_eq!(column(&e, 2), ["Nguyen", "Tran", "Le"]);
}

#[test]
fn one_example_leaves_unlike_results_uncertain() {
    // A date that stays as it is, and rows written in another way.
    let mut e = sheet(&[&["6/28/2137"], &["7/14/2140"], &["15.3.1902"]]);
    type_in(&mut e, 0, 1, "6/28/2137");
    let result = e.flash_fill(0, 0, 1, 0, 1);
    assert!(
        result.contains("\"uncertain\":1,\"checkRow\":2"),
        "{result}"
    );

    // The month in the example is fixed text for all that is known.
    let mut e = sheet(&[&["Kho 10 kệ 6 mã 2143"], &["Kho 3 kệ 30 mã 2002"]]);
    type_in(&mut e, 0, 1, "October 6, 2143");
    let result = e.flash_fill(0, 0, 1, 0, 1);
    assert!(result.contains("\"uncertain\":1"), "{result}");

    // Longer and shorter names are written alike.
    let mut e = sheet(&[
        &["Nguyễn Văn An (2)"],
        &["Lê Bình (15)"],
        &["Trần Thị Thu Hà (7)"],
    ]);
    type_in(&mut e, 0, 1, "Nguyễn Văn An");
    let result = e.flash_fill(0, 0, 1, 0, 1);
    assert_eq!(column(&e, 1, 1..3), ["Lê Bình", "Trần Thị Thu Hà"]);
    assert!(result.contains("\"uncertain\":0"), "{result}");
}

#[test]
fn rows_that_need_another_look_are_listed() {
    // One company and one person show that there is a condition, but not which one.
    let mut e = sheet(&[
        &["Công ty TNHH An Phát"],
        &["Nguyễn Văn Bình"],
        &["Công ty TNHH Hòa Bình"],
        &["Trần Thị Cúc"],
    ]);
    type_in(&mut e, 0, 1, "An Phát");
    type_in(&mut e, 1, 1, "Bình");
    let result = e.flash_fill(0, 1, 1, 1, 1);
    assert_eq!(column(&e, 1, 2..4), ["Hòa Bình", "Cúc"]);
    assert!(result.contains("\"uncertainRows\":[2,3]"), "{result}");

    let mut e = sheet(&[&["Nguyễn Văn An"], &["Lê Bình"], &["Trần Thu Hà"]]);
    type_in(&mut e, 0, 1, "An");
    let result = e.flash_fill(0, 0, 1, 0, 1);
    assert!(result.contains("\"uncertainRows\":[]"), "{result}");
}

#[test]
fn a_part_of_a_longer_number_is_uncertain() {
    // `12` is all of the number in the examples; `45` out of `45/7` is not.
    let mut e = sheet(&[
        &["Nhà 12 Lê Lợi"],
        &["Nhà 8 Trần Phú"],
        &["Nhà 45/7 Nguyễn Huệ"],
        &["Nhà 30 Hai Bà Trưng"],
    ]);
    type_in(&mut e, 0, 1, "Số 12");
    type_in(&mut e, 1, 1, "Số 8");
    let result = e.flash_fill(0, 1, 1, 1, 1);
    let third = e.get_cell_display(0, 2, 1);
    assert!(
        third == "Số 45/7" || result.contains("\"uncertainRows\":[2"),
        "{third}: {result}"
    );
    assert_eq!(e.get_cell_display(0, 3, 1), "Số 30");
}

#[test]
fn a_calculation_needs_two_examples() {
    let rows: &[&[&str]] = &[&["200000"], &["350000"], &["90000"]];
    let mut e = sheet(rows);
    type_in(&mut e, 0, 1, "220000");
    e.flash_fill(0, 0, 1, 0, 1);
    assert_ne!(e.get_cell_display(0, 2, 1), "99000");

    let mut e = sheet(rows);
    type_in(&mut e, 0, 1, "220000");
    type_in(&mut e, 1, 1, "385000");
    e.flash_fill(0, 1, 1, 1, 1);
    assert_eq!(e.get_cell_display(0, 2, 1), "99000");
}

#[test]
fn numbers_with_many_digits_do_not_stop_the_engine() {
    let long = "999999999999999999999999999999";
    let tiny = "0,00000000000000000000000000001";
    let mut e = sheet(&[
        &[&format!("'{long}")],
        &[&format!("'{tiny}")],
        &[&format!("'{long},5")],
    ]);
    type_in(&mut e, 0, 1, "'1000000000000000000000000000000");
    type_in(&mut e, 1, 1, "'0");
    e.flash_fill(0, 1, 1, 1, 1);
    assert_eq!(e.get_cell_display(0, 0, 0), long);
}
