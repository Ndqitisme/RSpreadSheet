//! Row and column groups: commands, Undo in both modes, two users, files, and what other edits do to them.

use rspreadsheet_model::OUTLINE_SUMMARY_ABOVE;
use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{LoadOptions, OpcArchive, OpcWriter, read_xlsx_bytes};

const NOW: f64 = 1_800_000_000_000.0;
const GROUP: u8 = 0;
const UNGROUP: u8 = 1;
const CLEAR: u8 = 2;
const SHOW: u8 = 3;
const HIDE: u8 = 4;
const OPEN: u8 = 5;
const SHUT: u8 = 6;
const LEVELS: u8 = 7;
const NONE: u32 = u32::MAX;

type Group = (u32, u32, u32, u32, bool);

fn groups(e: &WorkbookEngine, cols: bool) -> Vec<Group> {
    e.outline(0, cols)[1..]
        .as_chunks::<5>()
        .0
        .iter()
        .map(|g| (g[0], g[1], g[2], g[3], g[4] == 1))
        .collect()
}

fn shut(e: &WorkbookEngine) -> Vec<(u32, u32)> {
    let shut = groups(e, false).into_iter().filter(|g| g.4);
    shut.map(|g| (g.0, g.1)).collect()
}

fn hidden(e: &WorkbookEngine, count: u32) -> Vec<u32> {
    (0..count).filter(|&row| e.is_row_hidden(0, row)).collect()
}

fn level(e: &mut WorkbookEngine, rows: [u32; 2], times: u32) {
    for _ in 0..times {
        assert!(e.edit_outline_native(0, &rows, &[], GROUP, 0, NOW).unwrap());
    }
}

/// Rows 2-3 and 5-6 are details, 4 and 7 their totals, 8 the grand total.
fn nested(mut e: WorkbookEngine) -> WorkbookEngine {
    level(&mut e, [1, 6], 1);
    level(&mut e, [1, 2], 1);
    level(&mut e, [4, 5], 1);
    assert_eq!(
        groups(&e, false),
        [(2, 1, 2, 3, false), (2, 4, 5, 6, false), (1, 1, 6, 7, false)]
    );
    e
}

/// Known only to builds that can share a workbook.
fn depth(e: &WorkbookEngine) -> Option<u32> {
    #[cfg(feature = "collab")]
    return Some(e.undo_depth());
    #[cfg(not(feature = "collab"))]
    {
        let _ = e;
        None
    }
}

fn toggle(e: &mut WorkbookEngine, level: u8, first: u32, shut: bool) {
    assert!(e.edit_outline_native(0, &[first, first], &[], if shut { SHUT } else { OPEN }, level, NOW).unwrap());
}

#[cfg(feature = "collab")]
fn shared() -> WorkbookEngine {
    let seed = WorkbookEngine::new("en-US");
    let all = seed
        .collab_export_delta_native(&rspreadsheet_collab::StateVector::new().encode())
        .unwrap();
    WorkbookEngine::join_room_native("en-US", 11, &all, NOW).unwrap()
}

/// An engine of a single user and one in a shared room.
fn both() -> Vec<WorkbookEngine> {
    vec![
        WorkbookEngine::new("en-US"),
        #[cfg(feature = "collab")]
        shared(),
    ]
}

#[test]
fn an_inner_group_stays_shut_when_the_outer_one_opens() {
    for e in both() {
        let mut e = nested(e);
        toggle(&mut e, 2, 1, true);
        assert_eq!(hidden(&e, 9), [1, 2]);
        toggle(&mut e, 1, 1, true);
        assert_eq!(hidden(&e, 9), [1, 2, 3, 4, 5, 6]);
        assert_eq!(shut(&e), [(2, 1), (1, 1)]);
        toggle(&mut e, 1, 1, false);
        assert_eq!(hidden(&e, 9), [1, 2]);
        assert_eq!(shut(&e), [(2, 1)]);

        // Opening the inner one while the outer one is shut only takes effect later.
        toggle(&mut e, 1, 1, true);
        toggle(&mut e, 2, 1, false);
        assert_eq!(hidden(&e, 9), [1, 2, 3, 4, 5, 6]);
        toggle(&mut e, 1, 1, false);
        assert_eq!(hidden(&e, 9), [] as [u32; 0]);
    }
}

#[test]
fn every_command_is_one_undo_step() {
    for e in both() {
        let mut e = nested(e);
        let before = depth(&e);
        toggle(&mut e, 2, 4, true);
        assert!(e.edit_outline_native(0, &[0, 0], &[], LEVELS, 1, NOW).unwrap());
        assert!(e.edit_outline_native(0, &[0, 0], &[], LEVELS, 2, NOW).unwrap());
        assert_eq!((hidden(&e, 9), shut(&e)), (vec![1, 2, 4, 5], vec![(2, 1), (2, 4)]));
        assert!(e.edit_outline_native(0, &[0, 20], &[0, 5], CLEAR, 0, NOW).unwrap());
        assert_eq!((hidden(&e, 9), groups(&e, false)), (vec![], vec![]));
        assert_eq!(depth(&e), before.map(|d| d + 4));

        let states = [(vec![1, 2, 4, 5], 2), (vec![1, 2, 3, 4, 5, 6], 3), (vec![4, 5], 1), (vec![], 0)];
        for (rows, count) in &states {
            assert!(e.undo(NOW));
            assert_eq!((&hidden(&e, 9), shut(&e).len()), (rows, *count));
        }
        for (rows, count) in states.iter().rev().skip(1) {
            assert!(e.redo(NOW));
            assert_eq!((&hidden(&e, 9), shut(&e).len()), (rows, *count));
        }
        assert!(e.redo(NOW));
        assert!(groups(&e, false).is_empty() && hidden(&e, 9).is_empty());
    }
}

#[test]
fn rows_hidden_by_hand_or_by_a_filter_are_not_taken_for_shut_groups() {
    for e in both() {
        let mut e = nested(e);
        e.set_hidden_native(0, false, &[1, 1], true, NOW).unwrap();
        assert_eq!(shut(&e), []);
        // Every group open: the row hidden by hand stays so.
        assert!(!e.edit_outline_native(0, &[0, 0], &[], LEVELS, 8, NOW).unwrap());
        toggle(&mut e, 2, 4, true);
        toggle(&mut e, 2, 4, false);
        assert_eq!(hidden(&e, 9), [1]);
        e.set_hidden_native(0, false, &[0, 8], false, NOW).unwrap();

        for (row, text) in ["h", "a", "a", "b", "b", "b", "b", "b"].iter().enumerate() {
            e.set_cell_input_native(0, row as u32, 0, text, NOW).unwrap();
        }
        e.set_auto_filter_native(0, &[0, 0, 7, 0], NOW).unwrap();
        e.filter_column_native(0, 0, Some(vec!["b".into()]), NOW).unwrap();
        assert_eq!((hidden(&e, 9), shut(&e)), (vec![1, 2], vec![]));
        toggle(&mut e, 1, 1, true);
        assert_eq!(hidden(&e, 9), [1, 2, 3, 4, 5, 6]);
        toggle(&mut e, 1, 1, false);
        assert_eq!(hidden(&e, 9), [1, 2], "the filter still hides them");
        toggle(&mut e, 2, 1, true);
        e.filter_column_native(0, 0, None, NOW).unwrap();
        assert_eq!((hidden(&e, 9), shut(&e)), (vec![1, 2], vec![(2, 1)]));
        toggle(&mut e, 2, 1, false);
        assert_eq!(hidden(&e, 9), [] as [u32; 0]);
    }
}

#[test]
fn unhiding_opens_and_ungrouping_shows() {
    for e in both() {
        let mut e = nested(e);
        toggle(&mut e, 2, 1, true);
        e.set_hidden_native(0, false, &[0, 3], false, NOW).unwrap();
        assert_eq!((hidden(&e, 9), shut(&e)), (vec![], vec![]));
        toggle(&mut e, 1, 1, true);
        assert!(e.edit_outline_native(0, &[1, 6], &[], UNGROUP, 0, NOW).unwrap());
        assert_eq!(groups(&e, false), [(1, 1, 2, 3, false), (1, 4, 5, 6, false)]);
        assert_eq!(hidden(&e, 9), [] as [u32; 0]);
        let before = depth(&e);
        assert!(!e.edit_outline_native(0, &[10, 12], &[], UNGROUP, 0, NOW).unwrap());
        assert_eq!(depth(&e), before, "nothing done, nothing to undo");
    }
}

#[test]
fn detail_commands_go_from_the_inside_out() {
    let mut e = nested(WorkbookEngine::new("en-US"));
    assert!(e.edit_outline_native(0, &[3, 3], &[], HIDE, 0, NOW).unwrap());
    assert_eq!(shut(&e), [(2, 1)]);
    assert!(e.edit_outline_native(0, &[3, 3], &[], HIDE, 0, NOW).unwrap());
    assert_eq!(shut(&e), [(2, 1), (1, 1)]);
    assert!(!e.edit_outline_native(0, &[3, 3], &[], HIDE, 0, NOW).unwrap());
    assert!(e.edit_outline_native(0, &[7, 7], &[], SHOW, 0, NOW).unwrap());
    assert_eq!(shut(&e), [(2, 1)]);
    // A selection over several groups handles each.
    assert!(e.edit_outline_native(0, &[0, 7], &[], SHOW, 0, NOW).unwrap());
    assert_eq!(shut(&e), []);
    assert!(e.edit_outline_native(0, &[1, 6], &[], HIDE, 0, NOW).unwrap());
    assert_eq!(shut(&e), [(2, 1), (2, 4)]);
    assert!(!e.edit_outline_native(0, &[10, 10], &[], HIDE, 0, NOW).unwrap());
}

#[test]
fn seven_levels_and_groups_that_share_a_button() {
    let mut e = WorkbookEngine::new("en-US");
    level(&mut e, [2, 4], 7);
    assert!(!e.edit_outline_native(0, &[2, 4], &[], GROUP, 0, NOW).unwrap());
    assert_eq!(groups(&e, false).len(), 7);
    toggle(&mut e, 7, 2, true);
    assert_eq!(shut(&e).len(), 7);
    toggle(&mut e, 7, 2, false);
    assert_eq!(hidden(&e, 9), [] as [u32; 0]);
}

#[test]
fn columns_group_like_rows() {
    for mut e in both() {
        assert!(e.edit_outline_native(0, &[], &[1, 3], GROUP, 0, NOW).unwrap());
        assert_eq!(groups(&e, true), [(1, 1, 3, 4, false)]);
        assert!(e.edit_outline_native(0, &[], &[1, 1], SHUT, 1, NOW).unwrap());
        assert_eq!((0..6).filter(|&c| e.is_col_hidden(0, c)).collect::<Vec<_>>(), [1, 2, 3]);
        assert_eq!(groups(&e, true), [(1, 1, 3, 4, true)]);
        e.undo(NOW);
        assert_eq!(groups(&e, true), [(1, 1, 3, 4, false)]);
        e.insert_cols(0, 2, 2, NOW);
        assert_eq!(groups(&e, true), [(1, 1, 5, 6, false)]);
        e.undo(NOW);
        e.redo(NOW);
        assert_eq!(groups(&e, true), [(1, 1, 5, 6, false)]);
    }
}

#[test]
fn inserted_and_deleted_rows_keep_groups_whole() {
    for e in both() {
        let mut e = nested(e);
        e.set_cell_input_native(0, 7, 0, "total", NOW).unwrap();
        let before = depth(&e);
        e.insert_rows(0, 2, 3, NOW);
        assert_eq!(depth(&e), before.map(|d| d + 1));
        let grown = [(2, 1, 5, 6, false), (2, 7, 8, 9, false), (1, 1, 9, 10, false)];
        assert_eq!(groups(&e, false), grown);
        e.undo(NOW);
        assert_eq!(groups(&e, false).len(), 3);
        assert_eq!(e.get_cell_display(0, 7, 0), "total");
        e.redo(NOW);
        assert_eq!(groups(&e, false), grown);
        e.undo(NOW);
        // Above the first and below the last row of a group: outside it.
        e.insert_rows(0, 1, 1, NOW);
        e.insert_rows(0, 8, 1, NOW);
        assert_eq!(groups(&e, false)[2], (1, 2, 7, 8, false));
        toggle(&mut e, 2, 2, true);
        e.delete_rows(0, 4, 1, NOW);
        assert_eq!(groups(&e, false)[0], (2, 2, 5, 6, false), "neighbours join");
        e.undo(NOW);
        assert_eq!(shut(&e), [(2, 2)]);
    }
}

#[test]
fn sorting_leaves_levels_in_place_and_a_copy_has_them_too() {
    for e in both() {
        let mut e = nested(e);
        for (row, text) in ["9", "8", "7", "6"].iter().enumerate() {
            e.set_cell_input_native(0, row as u32, 0, text, NOW).unwrap();
        }
        toggle(&mut e, 2, 4, true);
        let before = groups(&e, false);
        e.sort_range_native(0, &[0, 0, 3, 0], &[0, 0, 0, 0], &[], NOW).unwrap();
        assert_eq!(e.get_cell_display(0, 0, 0), "6");
        assert_eq!(groups(&e, false), before);
        let copy = e.duplicate_sheet_native(0, NOW).unwrap();
        assert_eq!(e.outline(copy, false), e.outline(0, false));
    }
}

#[test]
fn subtotals_have_buttons_at_once_and_nest() {
    let mut e = WorkbookEngine::new("en-US");
    let rows = [("r", "p", "v"), ("n", "x", "1"), ("n", "y", "2"), ("s", "x", "3"), ("s", "x", "4")];
    for (r, (a, b, c)) in rows.iter().enumerate() {
        for (col, text) in [a, b, c].into_iter().enumerate() {
            e.set_cell_input_native(0, r as u32, col as u32, text, NOW).unwrap();
        }
    }
    let labels = ["{} Total".to_string(), "Grand".to_string()];
    e.add_subtotals_native(0, &[1, 0, 4, 2], 0, 9, &[2], true, &labels, NOW).unwrap();
    assert_eq!(
        groups(&e, false),
        [(2, 1, 2, 3, false), (2, 4, 5, 6, false), (1, 1, 6, 7, false)]
    );
    // A second set within the first, added while a group is shut.
    toggle(&mut e, 2, 1, true);
    e.add_subtotals_native(0, &[1, 0, 7, 2], 1, 9, &[2], false, &labels, NOW).unwrap();
    assert_eq!(hidden(&e, 20), [] as [u32; 0]);
    // 1 n x | 2 x Total | 3 n y | 4 y Total | 5 n Total | 6-7 s x | 8 x Total | 9 s Total
    let levels: Vec<_> = groups(&e, false).iter().map(|g| (g.0, g.1, g.2)).collect();
    assert_eq!(levels, [(3, 1, 1), (3, 3, 3), (2, 1, 4), (3, 6, 7), (2, 6, 8), (1, 1, 9)]);
    e.undo(NOW);
    assert_eq!(shut(&e), [(2, 1)]);
    // Removing them leaves neither groups nor hidden rows.
    e.add_subtotals_native(0, &[1, 0, 7, 2], 0, 9, &[], true, &labels, NOW).unwrap();
    assert_eq!((groups(&e, false), hidden(&e, 20)), (vec![], vec![]));
    assert_eq!(e.get_cell_display(0, 4, 2), "4");
}

fn sheet_xml(xlsx: &[u8]) -> String {
    let archive = OpcArchive::read(xlsx).unwrap();
    String::from_utf8(archive.get("xl/worksheets/sheet1.xml").unwrap().to_vec()).unwrap()
}

fn file(head: &str, rows: &str, tail: &str) -> Vec<u8> {
    let sheet = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{head}<sheetData>{rows}</sheetData>{tail}</worksheet>"#
    );
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, body) in [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>"#),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#),
        ("xl/workbook.xml", r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets></workbook>"#),
        ("xl/_rels/workbook.xml.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#),
        ("xl/worksheets/sheet1.xml", sheet.as_str()),
    ] {
        opc.add_auto(path, body.as_bytes()).unwrap();
    }
    opc.finish()
}

#[test]
fn a_file_keeps_its_groups() {
    let mut e = nested(WorkbookEngine::new("en-US"));
    e.edit_outline_native(0, &[], &[1, 2], GROUP, 0, NOW).unwrap();
    e.edit_outline_native(0, &[], &[1, 1], SHUT, 1, NOW).unwrap();
    toggle(&mut e, 2, 1, true);
    toggle(&mut e, 1, 1, true);
    let saved = e.save_xlsx_native().unwrap();
    let xml = sheet_xml(&saved);
    for part in [
        r#"outlineLevelRow="2" outlineLevelCol="1""#,
        r#"<row r="4" hidden="1" outlineLevel="1" collapsed="1"/>"#,
        r#"<row r="7" hidden="1" outlineLevel="1"/>"#,
        r#"<row r="8" collapsed="1"/>"#,
        r#"<col min="4" max="4" width="16.428571" collapsed="1"/>"#,
    ] {
        assert!(xml.contains(part), "{part} in {xml}");
    }
    let mut read = WorkbookEngine::load_bytes_native(&saved, true).unwrap();
    assert_eq!(groups(&read, false), groups(&e, false));
    assert_eq!(groups(&read, true), groups(&e, true));
    toggle(&mut read, 1, 1, false);
    assert_eq!(hidden(&read, 9), [1, 2]);
    assert_eq!(sheet_xml(&e.save_xlsx_native().unwrap()), xml, "saving changes nothing");
}

#[test]
fn the_side_of_the_summary_comes_from_the_file() {
    let rows = r#"<row r="1" collapsed="1"/><row r="2" hidden="1" outlineLevel="1"/><row r="3" hidden="1" outlineLevel="1"/><row r="4"/>"#;
    let head = r#"<sheetPr><outlinePr applyStyles="1" summaryBelow="0"/></sheetPr>"#;
    let mut e = WorkbookEngine::load_bytes_native(&file(head, rows, ""), true).unwrap();
    assert_eq!(e.outline(0, false), [1, 1, 1, 2, 0, 1]);
    assert_eq!(e.outline(0, true), [0]);
    let copy = e.duplicate_sheet_native(0, NOW).unwrap();
    assert_eq!(e.outline(copy, false), e.outline(0, false));
    let saved = e.save_xlsx_native().unwrap();
    assert!(sheet_xml(&saved).contains(head), "{}", sheet_xml(&saved));
    assert!(!OpcArchive::read(&saved).unwrap().entries().keys().any(|p| p.contains("__rspreadsheet_internal__")));
    let (wb, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
    let flags = wb.sheets.iter().map(|s| wb.unknown_parts.outline_flags(s.id) & OUTLINE_SUMMARY_ABOVE);
    assert_eq!(flags.collect::<Vec<_>>(), [1, 1]);
}

#[test]
fn files_without_marks_and_files_with_a_filter() {
    // Many programs hide the rows and leave `collapsed` out.
    let rows = r#"<row r="1" hidden="1" outlineLevel="1"/><row r="2" hidden="1" outlineLevel="1"/><row r="3"><c r="A3"><v>1</v></c></row>"#;
    let e = WorkbookEngine::load_bytes_native(&file("", rows, ""), true).unwrap();
    assert_eq!(shut(&e), [(1, 0)]);

    // The filter hides both rows. Only the mark tells whether the group is shut as well.
    let filter = r#"<autoFilter ref="A1:A4"><filterColumn colId="0"><filters><filter val="1"/></filters></filterColumn></autoFilter>"#;
    for marked in [false, true] {
        let mark = if marked { r#" collapsed="1""# } else { "" };
        let rows = format!(
            r#"<row r="1"><c r="A1"><v>9</v></c></row><row r="2" hidden="1" outlineLevel="1"><c r="A2"><v>2</v></c></row><row r="3" hidden="1" outlineLevel="1"><c r="A3"><v>2</v></c></row><row r="4"{mark}><c r="A4"><v>1</v></c></row>"#
        );
        let mut e = WorkbookEngine::load_bytes_native(&file("", &rows, filter), true).unwrap();
        assert_eq!(shut(&e).len(), usize::from(marked));
        e.filter_column_native(0, 0, None, NOW).unwrap();
        assert_eq!(hidden(&e, 9), if marked { vec![1, 2] } else { vec![] });
        assert_eq!(shut(&e).len(), usize::from(marked));
    }
}

#[test]
fn a_group_at_the_edge_has_no_summary_line() {
    let head = r#"<sheetPr><outlinePr summaryBelow="0"/></sheetPr>"#;
    let rows = r#"<row r="1" outlineLevel="9"/><row r="2" outlineLevel="1"/>"#;
    let mut e = WorkbookEngine::load_bytes_native(&file(head, rows, ""), true).unwrap();
    assert_eq!(groups(&e, false).len(), 7);
    assert_eq!(groups(&e, false)[6], (1, 0, 1, NONE, false));
    assert!(e.edit_outline_native(0, &[0, 0], &[], LEVELS, 1, NOW).unwrap());
    assert_eq!(hidden(&e, 4), [0, 1]);
    assert!(e.edit_outline_native(0, &[0, 0], &[], LEVELS, 8, NOW).unwrap());
    assert_eq!(hidden(&e, 4), [] as [u32; 0]);
}

#[cfg(feature = "collab")]
#[test]
fn a_colleague_sees_the_same_groups() {
    let send = |from: &WorkbookEngine, to: &mut WorkbookEngine| {
        let delta = from.collab_export_delta_native(&to.collab_state_vector()).unwrap();
        to.collab_import_delta_native(&delta, NOW).unwrap();
    };
    let head = r#"<sheetPr><outlinePr summaryBelow="0"/></sheetPr>"#;
    let rows = r#"<row r="1"/><row r="2" outlineLevel="1"/><row r="3" outlineLevel="2"/><row r="4" outlineLevel="2"/><row r="5"/>"#;
    let mut a = WorkbookEngine::load_bytes_native(&file(head, rows, ""), true).unwrap();
    let all = a
        .collab_export_delta_native(&rspreadsheet_collab::StateVector::new().encode())
        .unwrap();
    let mut b = WorkbookEngine::join_room_native("en-US", 12, &all, NOW).unwrap();
    assert_eq!(b.outline(0, false), [1, 2, 2, 3, 1, 0, 1, 1, 3, 0, 0]);

    toggle(&mut a, 2, 2, true);
    toggle(&mut a, 1, 1, true);
    send(&a, &mut b);
    assert_eq!(b.outline(0, false), a.outline(0, false));
    toggle(&mut b, 1, 1, false);
    send(&b, &mut a);
    for e in [&a, &b] {
        assert_eq!((hidden(e, 6), shut(e)), (vec![2, 3], vec![(2, 2)]));
    }
    assert!(b.undo(NOW));
    send(&b, &mut a);
    assert_eq!(a.outline(0, false), b.outline(0, false));
    assert_eq!(shut(&a), [(2, 2), (1, 1)]);
}

/// 100,000 rows in 20,000 groups. Generous limits: they catch work that grows with the square.
#[test]
fn many_groups_stay_quick() {
    let rows: String = (1..=100_000)
        .map(|r| format!(r#"<row r="{r}" outlineLevel="{}"/>"#, if r % 5 == 0 { 1 } else { 2 }))
        .collect();
    let mut e = WorkbookEngine::load_bytes_native(&file("", &rows, ""), true).unwrap();
    let start = std::time::Instant::now();
    assert_eq!(groups(&e, false).len(), 20_001);
    println!("list: {:?}", start.elapsed());
    for (action, shut_count) in [(HIDE, 20_000), (SHOW, 0)] {
        assert!(e.edit_outline_native(0, &[0, 99_999], &[], action, 0, NOW).unwrap());
        assert_eq!(shut(&e).len(), shut_count);
        println!("detail: {:?}", start.elapsed());
    }
    assert!(e.edit_outline_native(0, &[0, 0], &[], LEVELS, 1, NOW).unwrap());
    assert!(e.undo(NOW));
    assert_eq!(shut(&e).len(), 0);
    println!("level and undo: {:?}", start.elapsed());
    assert!(start.elapsed().as_secs() < 30);
}
