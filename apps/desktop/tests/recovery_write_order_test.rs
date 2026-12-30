//! Crash-recovery files on disk stay a matching set, and the only copy of unsaved work is never
//! deleted before another one is in place.

use std::fs;
use std::path::{Path, PathBuf};

use rspreadsheet_desktop::document_manager::{TabId, execute_recovery_restore};
use rspreadsheet_desktop::ipc_router::{IpcRequest, IpcRouter};
use rspreadsheet_model::{CellValue, StyleId, Workbook};
use rspreadsheet_xlsx::encode_hydrated_xlsx_bundle;
use serde_json::json;

fn app_dir(name: &str) -> PathBuf {
    let dir = Path::new(env!("CARGO_TARGET_TMPDIR")).join(format!("{name}-{}", std::process::id()));
    let _ = fs::remove_dir_all(&dir);
    fs::create_dir_all(&dir).unwrap();
    dir
}

fn snapshot(value: f64) -> Vec<u8> {
    snapshot_of(value, 1)
}

fn snapshot_of(value: f64, rows: u32) -> Vec<u8> {
    let mut wb = Workbook::empty();
    let id = wb.add_sheet("S").unwrap();
    let sheet = wb.sheet_mut(id).unwrap();
    sheet.ensure_grid_size(rows.max(10), 10).unwrap();
    for at in 0..rows {
        let (row, col) = (sheet.rows.id_at(at).unwrap(), sheet.cols.id_at(0).unwrap());
        sheet.set_cell(row, col, CellValue::Number(value), None, StyleId::DEFAULT);
    }
    encode_hydrated_xlsx_bundle(&wb, &[], None)
}

fn request(method: &str, params: serde_json::Value) -> IpcRequest {
    IpcRequest {
        request_id: "r".into(),
        method: method.into(),
        params,
    }
}

#[test]
fn a_journal_over_a_new_base_of_the_same_length_replaces_the_old_base() {
    let app = app_dir("same-length");
    let (old, new) = (snapshot(100.0), snapshot(999.0));
    assert_eq!(old.len(), new.len());
    let mut router = IpcRouter::new(&app, None, true).unwrap();
    let tab = TabId(router.docs.create_blank_tab(None).unwrap().info.tab_id);
    router
        .handle_binary_recovery_save_owned_fast(tab, old, Some(1))
        .unwrap();
    router.drain_pending_recovery_writes();

    // The journal write overtakes the snapshot's own while both are queued.
    router
        .handle_binary_recovery_save_owned_fast(tab, new, Some(2))
        .unwrap();
    let ops = json!([{ "m": "set_cell_input", "a": [0, 5, 0, "5", 1] }]);
    let appended = router.dispatch(request(
        "recovery.appendJournal",
        json!({ "tabId": tab.0, "snapshotSeq": 3, "activeSheetIndex": 0, "ops": ops }),
    ));
    assert!(appended.immediate_response.unwrap().ok);
    router.drain_pending_recovery_writes();
    drop(router);

    let mut router = IpcRouter::new(&app, None, true).unwrap();
    let restored = router.dispatch(request("recovery.restore", json!({ "tabId": tab.0 })));
    let response = restored.immediate_response.unwrap();
    assert!(response.ok, "{:?}", response.error);
}

fn files_of(dir: &Path, tab: TabId) -> usize {
    let prefix = format!("tab-{}.recovery.", tab.0);
    fs::read_dir(dir)
        .unwrap()
        .flatten()
        .filter(|entry| entry.file_name().to_string_lossy().starts_with(&prefix))
        .filter(|entry| entry.path().is_file())
        .count()
}

#[test]
fn a_restored_session_is_kept_until_its_replacement_is_written() {
    let app = app_dir("restore");
    let mut router = IpcRouter::new(&app, None, true).unwrap();
    let old = TabId(router.docs.create_blank_tab(None).unwrap().info.tab_id);
    router
        .handle_binary_recovery_save_owned_fast(old, snapshot(7.0), Some(1))
        .unwrap();
    router.drain_pending_recovery_writes();
    drop(router);

    let mut router = IpcRouter::new(&app, None, true).unwrap();
    let dir = router.docs.recovery_dir().to_path_buf();
    let plan = router.docs.prepare_recovery_restore_plan(old, false, true);
    let done = execute_recovery_restore(plan).unwrap();
    // Keeps the writer busy while the next lines make its following write fail.
    let busy = TabId(router.docs.create_blank_tab(None).unwrap().info.tab_id);
    router
        .handle_binary_recovery_save_owned_fast(busy, snapshot_of(1.0, 200_000), Some(1))
        .unwrap();
    router.commit_completed_recovery_restore_for_host("x".into(), done);
    let new = router.docs.active_tab_id().unwrap();
    for ext in ["rswb", "xlsx"] {
        fs::create_dir_all(dir.join(format!("tab-{}.recovery.{ext}", new.0)).join("x")).unwrap();
    }
    assert!(router.drain_and_check_recovery_writes().is_err());
    assert!(files_of(&dir, old) > 0, "the only copy was deleted");

    // Closing the restored tab without saving gives it up for good.
    router.docs.discard_owned_tab_recovery(new);
    assert_eq!(files_of(&dir, old), 0);
}
