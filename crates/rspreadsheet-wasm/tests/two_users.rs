//! Two people in one room: what each of them must not lose. Licensed under MIT OR Apache-2.0.

#![cfg(feature = "collab")]

use rspreadsheet_collab::StateVector;
use rspreadsheet_wasm::WorkbookEngine;

const T: f64 = 1_798_000_000_000.0;

fn room() -> (WorkbookEngine, WorkbookEngine) {
    let seed = WorkbookEngine::new("en-US");
    let all = seed.collab_export_delta_native(&StateVector::new().encode()).unwrap();
    let join = |id| WorkbookEngine::join_room_native("en-US", id, &all, T).unwrap();
    (join(11), join(12))
}

fn sync(a: &mut WorkbookEngine, b: &mut WorkbookEngine, t: f64) {
    let from_a = a.collab_export_delta_native(&b.collab_state_vector()).unwrap();
    let from_b = b.collab_export_delta_native(&a.collab_state_vector()).unwrap();
    b.collab_import_delta_native(&from_a, t).unwrap();
    a.collab_import_delta_native(&from_b, t).unwrap();
}

fn put(e: &mut WorkbookEngine, row: u32, col: u32, text: &str, t: f64) {
    e.set_cell_input_native(0, row, col, text, t).unwrap();
}

#[test]
fn an_undo_that_a_colleague_overtook_keeps_the_formulas() {
    let (mut a, mut b) = room();
    put(&mut a, 0, 0, "5", T + 1.0);
    put(&mut a, 0, 1, "=A1*2", T + 2.0);
    put(&mut a, 2, 2, "mine", T + 3.0);
    sync(&mut a, &mut b, T + 4.0);
    put(&mut b, 2, 2, "theirs", T + 5.0);
    sync(&mut a, &mut b, T + 6.0);
    assert!(!a.undo(T + 7.0));
    let saved = WorkbookEngine::load_bytes_native(&a.save_xlsx_native().unwrap(), true).unwrap();
    assert_eq!(saved.get_cell_formula(0, 0, 1).as_deref(), Some("=A1*2"));
    assert_eq!(saved.get_cell_display(0, 0, 1), "10");
}

#[test]
fn rows_added_far_apart_stay_where_they_were_typed() {
    let (mut a, mut b) = room();
    put(&mut a, 199, 0, "a200", T + 1.0);
    put(&mut b, 149, 1, "b150", T + 2.0);
    put(&mut a, 149, 0, "a150", T + 3.0);
    put(&mut b, 120, 1, "b121", T + 4.0);
    sync(&mut a, &mut b, T + 5.0);
    for e in [&a, &b] {
        let shown = [(199, 0), (149, 1), (149, 0), (120, 1)].map(|(r, c)| e.get_cell_display(0, r, c));
        assert_eq!(shown, ["a200", "b150", "a150", "b121"]);
    }
}

#[test]
fn undoing_an_inserted_row_keeps_a_colleagues_note() {
    let (mut a, mut b) = room();
    a.insert_rows(0, 0, 1, T + 1.0);
    sync(&mut a, &mut b, T + 2.0);
    b.set_comment_native(0, 0, 3, Some("note".into()), None, T + 3.0).unwrap();
    sync(&mut a, &mut b, T + 4.0);
    a.undo(T + 5.0);
    sync(&mut a, &mut b, T + 6.0);
    assert!(b.cell_snapshot(0, 0, 3).contains("note"));
}

#[test]
fn edits_and_structure_changes_mix_within_one_undo_step() {
    let mut e = WorkbookEngine::new("en-US");
    put(&mut e, 0, 0, "row1", T);
    put(&mut e, 1, 0, "row2", T);
    e.begin_edit_group();
    e.delete_rows(0, 0, 1, T + 1.0);
    put(&mut e, 0, 1, "new", T + 1.0);
    let added = e.add_sheet(Some("New".into()));
    e.set_cell_input_native(added, 0, 0, "other sheet", T + 1.0).unwrap();
    e.end_edit_group();
    assert_eq!(added, 1);
    assert_eq!([e.get_cell_display(0, 0, 0), e.get_cell_display(0, 0, 1)], ["row2", "new"]);
    assert_eq!(e.get_cell_display(1, 0, 0), "other sheet");
}

#[test]
fn redo_deletes_a_row_that_was_edited_before() {
    let mut e = WorkbookEngine::new("en-US");
    put(&mut e, 4, 0, "old", T);
    put(&mut e, 5, 0, "below", T);
    put(&mut e, 4, 0, "new", T + 1.0);
    e.delete_rows(0, 4, 1, T + 2.0);
    assert!(e.undo(T + 3.0) && e.undo(T + 4.0) && e.redo(T + 5.0) && e.redo(T + 6.0));
    assert_eq!(e.get_cell_display(0, 4, 0), "below");
}

#[test]
fn lazy_crdt_bootstrap_after_xlsx_load_preserves_sync_undo_redo_and_peer_id() {
    let mut seed = WorkbookEngine::new("en-US");
    put(&mut seed, 0, 0, "10", T);
    put(&mut seed, 1, 0, "20", T + 1.0);
    put(&mut seed, 0, 1, "=SUM(A1:A2)", T + 2.0);
    let xlsx = seed.save_xlsx_native().unwrap();

    // 1. Read-only collab export BEFORE any local edit must include loaded workbook state.
    let loaded_ro = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
    let sv = loaded_ro.collab_state_vector();
    assert!(!sv.is_empty());
    let delta = loaded_ro
        .collab_export_delta_native(&StateVector::new().encode())
        .unwrap();
    let joined = WorkbookEngine::join_room_native("en-US", 77, &delta, T + 3.0).unwrap();
    assert_eq!(joined.get_cell_display(0, 0, 0), "10");
    assert_eq!(joined.get_cell_display(0, 1, 0), "20");
    assert_eq!(joined.get_cell_display(0, 0, 1), "30");
    assert_eq!(
        joined.get_cell_formula(0, 0, 1).as_deref(),
        Some("=SUM(A1:A2)")
    );

    // 2. First edit -> undo -> redo on lazily-bootstrapped workbook preserves loaded baseline.
    let mut loaded_edit = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
    put(&mut loaded_edit, 0, 0, "100", T + 4.0);
    assert_eq!(loaded_edit.get_cell_display(0, 0, 1), "120");
    assert!(loaded_edit.undo(T + 5.0));
    assert_eq!(loaded_edit.get_cell_display(0, 0, 0), "10");
    assert_eq!(loaded_edit.get_cell_display(0, 0, 1), "30");
    assert!(loaded_edit.redo(T + 6.0));
    assert_eq!(loaded_edit.get_cell_display(0, 0, 0), "100");
    assert_eq!(loaded_edit.get_cell_display(0, 0, 1), "120");

    // 3. Explicit peer id + collab delta exchange after lazy load converges cleanly.
    let mut p1 = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
    p1.set_collab_peer_id(101);
    let mut p2 = WorkbookEngine::load_bytes_native(&xlsx, false).unwrap();
    p2.set_collab_peer_id(202);
    put(&mut p1, 0, 0, "55", T + 7.0);
    put(&mut p2, 1, 0, "45", T + 8.0);
    sync(&mut p1, &mut p2, T + 9.0);
    assert_eq!(p1.get_cell_display(0, 0, 1), "100");
    assert_eq!(p2.get_cell_display(0, 0, 1), "100");
}
