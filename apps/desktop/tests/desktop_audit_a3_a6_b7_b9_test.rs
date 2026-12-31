//! RED-FIRST regression test suite covering all mandatory Desktop architectural fixes:
//! - A3 & A5: Strict separation of `selectedTabId` vs `mountedTabId` + hydration lock & owner-bound dirty tracking.
//! - A4: Monotonic `editSeq` / `savingSeq` generation tracking across concurrent edits during disk save (both Rust WAL/journal & JS bridge).
//! - A6(a): Immediate base snapshot recovery seeding when creating a workbook from a template.
//! - A6(b): Full recovery snapshot persistence & `editSeq` advancement on `undo`/`redo` across a prior save boundary.
//! - B7: Windows UNC (`\\server\share\...`, `\\?\UNC\server\share\...`, `//server/share/...`) & mapped-drive Recent path normalization.
//! - B8: Preserving text container format & original delimiter when saving `.txt` / `.csv` / `.tsv` files via `Ctrl+S` (and across crash recovery).
//! - B9: Non-destructive crash-recovery conflict surfacing (3 locales `vi-VN` / `en-US` / `zh-CN`) when the original file changed on disk after crash.
//! - Desktop UX Polish (#9 & #11): Commit active cell edit on `Ctrl+S`/close, block global shortcuts behind `<dialog open>`, grid focus restoration, pointer cancel on window blur, and industrial copy.

mod common;

use std::fs;
use std::path::Path;
use std::process::Command;

use common::PersistentTestDir;
use rspreadsheet_desktop::document_manager::{
    DocumentFormat, DocumentManager, TabId, execute_disk_save,
};
use rspreadsheet_desktop::ipc_router::{IpcRequest, IpcRouter, encode_base64};
use rspreadsheet_desktop::webview_host::UiAssetRoots;
use rspreadsheet_model::{CellValue, StyleId, Workbook};
use rspreadsheet_xlsx::{EmptyFormulaSource, LoadOptions, read_xlsx_bytes, write_xlsx_bytes};
use serde_json::json;

fn make_sample_xlsx(sheet_name: &str, a1_text: &str, b1_num: f64) -> Vec<u8> {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet(sheet_name).expect("add sheet");
    let tid = wb.strings.intern(a1_text);
    {
        let sh = wb.sheet_mut(sid).unwrap();
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        let (_, c1) = sh.ensure_cell_ids(0, 1).unwrap();
        sh.set_cell(r0, c0, CellValue::Text(tid), None, StyleId::DEFAULT);
        sh.set_cell(r0, c1, CellValue::Number(b1_num), None, StyleId::DEFAULT);
    }
    write_xlsx_bytes(&wb, &EmptyFormulaSource).expect("encode sample xlsx")
}

// ============================================================================
// B7: UNC & Verbatim UNC Path Normalization in Recent Files
// ============================================================================
#[test]
fn b7_unc_and_verbatim_unc_recent_paths_preserve_double_backslash_and_deduplicate() {
    let workspace = PersistentTestDir::new("b7-unc-recent");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let mut mgr = DocumentManager::new(&app_data).expect("init DocumentManager");

    // 1. Verbatim UNC `\\?\UNC\server\share\...` MUST normalize to `\\server\share\...` (never `server\share\...` or `\server\share\...`)!
    mgr.record_recent_file(Path::new(
        r"\\?\UNC\nas-ketoan\SoCai\Nam 2026\BaoCao_Q4.xlsx",
    ));
    assert_eq!(mgr.list_recent_files().len(), 1);
    assert_eq!(
        mgr.list_recent_files()[0].path,
        r"\\nas-ketoan\SoCai\Nam 2026\BaoCao_Q4.xlsx",
        "B7: \\\\?\\UNC\\ prefix must convert cleanly to \\\\server\\share\\..."
    );
    assert_eq!(mgr.list_recent_files()[0].title, "BaoCao_Q4.xlsx");
    assert_eq!(
        mgr.list_recent_files()[0].folder_display,
        r"\\nas-ketoan\SoCai › Nam 2026",
        "B7: folder_display must preserve \\\\server\\share root"
    );

    // 2. Standard UNC with different casing & forward/duplicate slashes must deduplicate against the verbatim UNC entry!
    mgr.record_recent_file(Path::new(
        r"\\NAS-KETOAN\socai\\Nam 2026\BaoCao_Q4.xlsx",
    ));
    assert_eq!(
        mgr.list_recent_files().len(),
        1,
        "B7: standard UNC and verbatim \\\\?\\UNC\\ targeting the same share file must deduplicate"
    );
    assert_eq!(
        mgr.list_recent_files()[0].path,
        r"\\NAS-KETOAN\socai\Nam 2026\BaoCao_Q4.xlsx"
    );

    mgr.record_recent_file(Path::new(
        "//nas-ketoan/SoCai//Nam 2026///BaoCao_Q4.xlsx",
    ));
    assert_eq!(
        mgr.list_recent_files().len(),
        1,
        "B7: forward-slash UNC //server/share/... must deduplicate and preserve UNC prefix"
    );
    assert!(
        mgr.list_recent_files()[0]
            .path
            .starts_with(r"\\nas-ketoan\SoCai\"),
        "expected canonical \\\\server\\share\\..., got {}",
        mgr.list_recent_files()[0].path
    );

    // 3. Mapped network drive verbatim path `\\?\Z:\Folder\File.xlsx` -> `Z:\Folder\File.xlsx`
    mgr.record_recent_file(Path::new(r"\\?\Z:\PhongTaiChinh\BangLuong.xlsx"));
    assert_eq!(mgr.list_recent_files().len(), 2);
    assert_eq!(
        mgr.list_recent_files()[0].path,
        r"Z:\PhongTaiChinh\BangLuong.xlsx"
    );
    mgr.record_recent_file(Path::new(r"z:\phongtaichinh\bangluong.xlsx"));
    assert_eq!(mgr.list_recent_files().len(), 2);

    // 4. Removing by standard UNC or verbatim UNC removes the entry cleanly
    let after_rm = mgr.remove_recent_file(r"\\?\unc\nas-ketoan\socai\nam 2026\baocao_q4.xlsx");
    assert_eq!(after_rm.len(), 1);
    assert_eq!(after_rm[0].title, "bangluong.xlsx");

    // 5. Legacy `recent-files.json` on disk containing raw `\\?\UNC\...` or single-backslash `\server\share`
    //    is healed upon `DocumentManager::new` reload!
    drop(mgr);
    let legacy_json = json!([
        {
            "path": r"\\?\UNC\filesrv\erp\TonKho.xlsx",
            "title": "TonKho.xlsx",
            "folderDisplay": "filesrv › erp",
            "formatBadge": "XLSX",
            "lastOpenedUnixMs": 1798500000000u64
        }
    ]);
    fs::write(
        app_data.join("recent-files.json"),
        serde_json::to_vec_pretty(&legacy_json).unwrap(),
    )
    .unwrap();

    let reloaded = DocumentManager::new(&app_data).expect("reload DocumentManager");
    assert_eq!(reloaded.list_recent_files().len(), 1);
    assert_eq!(
        reloaded.list_recent_files()[0].path,
        r"\\filesrv\erp\TonKho.xlsx"
    );
    assert_eq!(
        reloaded.list_recent_files()[0].folder_display,
        r"\\filesrv\erp"
    );
}

// ============================================================================
// B8: Opening `.txt` / `.csv` / `.tsv` CSV-like files & saving in place (`Ctrl+S`)
// ============================================================================
#[test]
fn b8_txt_tsv_csv_ctrl_s_preserves_plain_text_format_and_original_delimiter() {
    let workspace = PersistentTestDir::new("b8-txt-csv-save");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let files_dir = workspace.path().join("TextExports");
    fs::create_dir_all(&files_dir).unwrap();

    // 1. Semicolon-delimited `.txt` file with Vietnamese diacritics & leading-zero code
    let txt_semi_path = files_dir.join("xuat-kho.txt");
    let initial_txt = "Mã kho;Đơn vị;Mã số thuế;Số lượng\r\nK01;Công ty Đại Việt — ệộữẳ;0518431563;120\r\n";
    fs::write(&txt_semi_path, initial_txt.as_bytes()).unwrap();

    // 2. Tab-delimited `.txt` file
    let txt_tab_path = files_dir.join("cham-cong.txt");
    let initial_tab_txt = "Mã NV\tHọ tên\tNgày công\nNV001\tNguyễn Văn A\t26\n";
    fs::write(&txt_tab_path, initial_tab_txt.as_bytes()).unwrap();

    let mut router = IpcRouter::new(&app_data, None, false).expect("init router");

    // Open `xuat-kho.txt`
    let opened_semi = router.docs.open_file(&txt_semi_path).expect("open .txt as CSV");
    let semi_tid = opened_semi.info.tab_id;
    assert_eq!(opened_semi.info.format, DocumentFormat::Csv);
    assert_eq!(opened_semi.info.format_badge, "CSV");
    assert!(!opened_semi.info.requires_save_as);
    assert_eq!(router.docs.list_recent_files()[0].format_badge, "CSV");

    // Edit cell D2 from 120 -> 450 in `.xlsx` payload sent by UI on `Ctrl+S` (`file.save`)
    let (mut wb, _) =
        read_xlsx_bytes(&opened_semi.transfer_xlsx_bytes, &LoadOptions::default()).unwrap();
    {
        let sh = &mut wb.sheets[0];
        let (r1, c3) = sh.ensure_cell_ids(1, 3).unwrap();
        sh.set_cell(r1, c3, CellValue::Number(450.0), None, StyleId::DEFAULT);
    }
    let edited_xlsx = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();

    let save_resp = router
        .dispatch(IpcRequest {
            request_id: "save-txt-1".to_string(),
            method: "file.save".to_string(),
            params: json!({
                "tabId": semi_tid,
                "xlsxBase64": encode_base64(&edited_xlsx),
                "snapshotSeq": 1,
            }),
        })
        .immediate_response
        .unwrap();
    assert!(save_resp.ok, "saving .txt must succeed: {:?}", save_resp.error);

    let disk_txt_bytes = fs::read(&txt_semi_path).unwrap();
    assert!(
        !disk_txt_bytes.starts_with(b"PK\x03\x04"),
        "B8: Ctrl+S on a .txt file MUST NEVER overwrite it with binary ZIP/XLSX!"
    );
    let disk_txt_str = String::from_utf8_lossy(&disk_txt_bytes);
    assert!(
        disk_txt_str.contains("K01;Công ty Đại Việt — ệộữẳ;0518431563;450"),
        "B8: saved .txt must preserve original ';' delimiter, Vietnamese text, and leading zero; got:\n{disk_txt_str}"
    );
    assert_eq!(
        router.docs.tab_info(TabId(semi_tid)).unwrap().format,
        DocumentFormat::Csv,
        "B8: tab format must remain Csv after saving .txt"
    );

    // Open `cham-cong.txt` (tab-delimited), trigger crash recovery, restore in a fresh session, then `Ctrl+S`!
    let opened_tab_txt = router.docs.open_file(&txt_tab_path).expect("open tab-delimited .txt");
    let tab_txt_tid = opened_tab_txt.info.tab_id;
    let (mut wb2, _) =
        read_xlsx_bytes(&opened_tab_txt.transfer_xlsx_bytes, &LoadOptions::default()).unwrap();
    {
        let sh = &mut wb2.sheets[0];
        let (r1, c2) = sh.ensure_cell_ids(1, 2).unwrap();
        sh.set_cell(r1, c2, CellValue::Number(28.0), None, StyleId::DEFAULT);
    }
    let edited_xlsx2 = write_xlsx_bytes(&wb2, &EmptyFormulaSource).unwrap();
    router
        .docs
        .sync_tab_snapshot_and_autosave(TabId(tab_txt_tid), &edited_xlsx2)
        .unwrap();
    drop(router);

    // Restore after crash and press `Ctrl+S` (`save_tab`) -> must still preserve `\t` delimiter and plain text!
    let mut router_after_crash = IpcRouter::new(&app_data, None, false).unwrap();
    let rec_list = router_after_crash.docs.list_recoverable_sessions().unwrap();
    assert_eq!(rec_list.len(), 1);
    let restored = router_after_crash
        .docs
        .restore_recovery_session(TabId(rec_list[0].tab_id))
        .unwrap();
    router_after_crash
        .docs
        .save_tab(TabId(restored.info.tab_id), None)
        .expect("Ctrl+S after restoring .txt recovery");

    let saved_tab_bytes = fs::read(&txt_tab_path).unwrap();
    assert!(!saved_tab_bytes.starts_with(b"PK\x03\x04"));
    let saved_tab_str = String::from_utf8_lossy(&saved_tab_bytes);
    assert!(
        saved_tab_str.contains("NV001\tNguyễn Văn A\t28"),
        "B8: restored .txt save must preserve original TAB delimiter, got:\n{saved_tab_str}"
    );

    // 3. `.tsv` round-trip + Save As `.txt` from an `.xlsx` tab also writes plain text (never ZIP/XLSX)!
    let tsv_path = files_dir.join("bang-gia.tsv");
    fs::write(&tsv_path, "SP01\tBàn phím cơ\t1500000\n").unwrap();
    let opened_tsv = router_after_crash.docs.open_file(&tsv_path).unwrap();
    assert_eq!(opened_tsv.info.format, DocumentFormat::Csv);
    router_after_crash
        .docs
        .save_tab(TabId(opened_tsv.info.tab_id), None)
        .unwrap();
    let saved_tsv = fs::read(&tsv_path).unwrap();
    assert!(!saved_tsv.starts_with(b"PK\x03\x04"));
    assert!(String::from_utf8_lossy(&saved_tsv).contains("SP01\tBàn phím cơ\t1500000"));

    let blank_xlsx_tid = router_after_crash.docs.create_blank_tab(None).unwrap().info.tab_id;
    let save_as_txt_path = files_dir.join("exported-from-xlsx.txt");
    router_after_crash
        .docs
        .save_tab_as(
            TabId(blank_xlsx_tid),
            &save_as_txt_path,
            Some(&make_sample_xlsx("Sheet1", "TXT_EXPORT_OK", 42.0)),
        )
        .unwrap();
    let exported_txt = fs::read(&save_as_txt_path).unwrap();
    assert!(!exported_txt.starts_with(b"PK\x03\x04"));
    assert!(String::from_utf8_lossy(&exported_txt).contains("TXT_EXPORT_OK,42"));
}

// ============================================================================
// A4 (Rust side): Concurrent edits / WAL journal entries arriving during disk save
// ============================================================================
#[test]
fn a4_rust_concurrent_journal_append_during_disk_save_keeps_tab_dirty_and_preserves_wal() {
    let workspace = PersistentTestDir::new("a4-rust-concurrent-save");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let files_dir = workspace.path().join("Docs");
    fs::create_dir_all(&files_dir).unwrap();

    let path = files_dir.join("Ledger.xlsx");
    fs::write(&path, make_sample_xlsx("Sheet1", "Initial", 10.0)).unwrap();

    let mut router = IpcRouter::new(&app_data, None, false).unwrap();
    router.async_file_open = true;

    let opened = router.docs.open_file(&path).unwrap();
    let tid = TabId(opened.info.tab_id);

    // 1. User types Edit #1 (`seq = 1`)
    let j1 = router.dispatch(IpcRequest {
        request_id: "j-1".to_string(),
        method: "recovery.appendJournal".to_string(),
        params: json!({
            "tabId": tid.0,
            "snapshotSeq": 1,
            "activeSheetIndex": 0,
            "ops": [{ "m": "set_cell_input", "a": [0, 0, 0, "Edit-1-Saved", 1700000001u64] }]
        }),
    });
    assert!(j1.immediate_response.unwrap().ok);

    // 2. User presses `Ctrl+S` at `snapshotSeq = 1` -> `prepare_save_tab` produces off-thread `FileSaveAsync` plan
    let bytes_at_seq1 = make_sample_xlsx("Sheet1", "Edit-1-Saved", 10.0);
    let save_out = router.dispatch(IpcRequest {
        request_id: "save-seq-1".to_string(),
        method: "file.save".to_string(),
        params: json!({
            "tabId": tid.0,
            "xlsxBase64": encode_base64(&bytes_at_seq1),
            "snapshotSeq": 1,
        }),
    });
    let plan = match save_out.side_effect {
        Some(rspreadsheet_desktop::ipc_router::HostSideEffect::FileSaveAsync { plan, .. }) => plan,
        other => panic!("expected FileSaveAsync, got {other:?}"),
    };

    // 3. WHILE `execute_disk_save(plan)` is running on background thread, user types Edit #2 (`snapshotSeq = 2`)!
    let completed = execute_disk_save(plan).expect("background disk write");
    let j2 = router.dispatch(IpcRequest {
        request_id: "j-2".to_string(),
        method: "recovery.appendJournal".to_string(),
        params: json!({
            "tabId": tid.0,
            "snapshotSeq": 2,
            "activeSheetIndex": 0,
            "ops": [{ "m": "set_cell_input", "a": [0, 1, 0, "Edit-2-Typed-During-Save", 1700000002u64] }]
        }),
    });
    assert!(j2.immediate_response.unwrap().ok);
    router.drain_pending_recovery_writes();

    // 4. Now `commit_completed_disk_save` runs on UI thread for the completed `seq = 1` save!
    let info_after_save = router
        .docs
        .commit_completed_disk_save(completed)
        .expect("commit save seq 1");

    assert!(
        info_after_save.dirty,
        "A4: Tab MUST remain dirty=true when edits (seq=2) arrived after saved_seq=1!"
    );

    // 5. Simulate sudden crash right after `commit_completed_disk_save` -> relaunch and verify recovery!
    drop(router);
    let mut router_relaunch = IpcRouter::new(&app_data, None, false).unwrap();
    let recoverable = router_relaunch.docs.list_recoverable_sessions().unwrap();
    assert_eq!(
        recoverable.len(),
        1,
        "A4: recovery checkpoint for Edit #2 typed during save MUST survive commit_completed_disk_save!"
    );
    let restored = router_relaunch
        .docs
        .restore_recovery_session(TabId(recoverable[0].tab_id))
        .expect("restore Edit #2 after crash");
    assert_eq!(
        restored.journal_ops.len(),
        1,
        "A4: only seq <= 1 ops should be pruned; seq = 2 op must be retained!"
    );
    assert_eq!(restored.journal_ops[0]["a"][3], "Edit-2-Typed-During-Save");
}

#[test]
fn a4_multicycle_50_edits_and_repeated_saves_clear_dirty_and_ignore_stale_mark_dirty() {
    let workspace = PersistentTestDir::new("a4-multicycle-seq-domain");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let files_dir = workspace.path().join("Docs");
    fs::create_dir_all(&files_dir).unwrap();

    let path = files_dir.join("MultiCycle.xlsx");
    fs::write(&path, make_sample_xlsx("Sheet1", "Cycle0", 0.0)).unwrap();

    let mut router = IpcRouter::new(&app_data, None, false).unwrap();
    let tid = TabId(router.docs.open_file(&path).unwrap().info.tab_id);

    // Cycle 1: 50 cell edits in UI -> 1 initial `tab.markDirty(snapshotSeq: 1)` + 1 `Ctrl+S` (`snapshotSeq: 2`)
    let md1 = router
        .dispatch(IpcRequest {
            request_id: "md-1".to_string(),
            method: "tab.markDirty".to_string(),
            params: json!({ "tabId": tid.0, "dirty": true, "snapshotSeq": 1, "activeSheetIndex": 0 }),
        })
        .immediate_response
        .unwrap();
    assert!(md1.ok && md1.result.unwrap()["tab"]["dirty"] == json!(true));

    let save1 = router
        .dispatch(IpcRequest {
            request_id: "save-1".to_string(),
            method: "file.save".to_string(),
            params: json!({
                "tabId": tid.0,
                "xlsxBase64": encode_base64(&make_sample_xlsx("Sheet1", "After50Edits", 50.0)),
                "snapshotSeq": 2,
            }),
        })
        .immediate_response
        .unwrap();
    assert!(save1.ok);
    assert_eq!(save1.result.unwrap()["tab"]["dirty"], json!(false));
    assert!(!router.docs.tab_info(tid).unwrap().dirty);
    assert!(router.docs.list_recoverable_sessions().unwrap().is_empty());

    // Cycle 2: Edit 1 more cell (`snapshotSeq: 3` — NOT `editSeq: 51`!) -> `Ctrl+S` #2 (`snapshotSeq: 4`)
    let md2 = router
        .dispatch(IpcRequest {
            request_id: "md-2".to_string(),
            method: "tab.markDirty".to_string(),
            params: json!({ "tabId": tid.0, "dirty": true, "snapshotSeq": 3, "activeSheetIndex": 0 }),
        })
        .immediate_response
        .unwrap();
    assert!(md2.ok && md2.result.unwrap()["tab"]["dirty"] == json!(true));

    let save2 = router
        .dispatch(IpcRequest {
            request_id: "save-2".to_string(),
            method: "file.save".to_string(),
            params: json!({
                "tabId": tid.0,
                "xlsxBase64": encode_base64(&make_sample_xlsx("Sheet1", "After51stEdit", 51.0)),
                "snapshotSeq": 4,
            }),
        })
        .immediate_response
        .unwrap();
    assert!(save2.ok);
    assert_eq!(
        save2.result.unwrap()["tab"]["dirty"],
        json!(false),
        "#13-1: 2nd Ctrl+S MUST clear dirty = false cleanly!"
    );
    assert!(!router.docs.tab_info(tid).unwrap().dirty);
    assert!(router.docs.list_recoverable_sessions().unwrap().is_empty());

    // Delayed out-of-order `tab.markDirty` (`snapshotSeq: 3 <= 4`) MUST NOT re-dirty the saved tab!
    let stale_md = router
        .dispatch(IpcRequest {
            request_id: "md-stale".to_string(),
            method: "tab.markDirty".to_string(),
            params: json!({ "tabId": tid.0, "dirty": true, "snapshotSeq": 3, "activeSheetIndex": 0 }),
        })
        .immediate_response
        .unwrap();
    assert!(stale_md.ok);
    assert_eq!(stale_md.result.unwrap()["tab"]["dirty"], json!(false));
    assert!(!router.docs.tab_info(tid).unwrap().dirty);
}

// ============================================================================
// B9 (Rust side): Externally modified disk file after crash keeps recovery session
//                 and flags `source_changed_on_disk` (including same-size CRC32 change!)
// ============================================================================
#[test]
fn b9_externally_modified_source_file_never_vanishes_and_supports_safe_draft_restore() {
    let workspace = PersistentTestDir::new("b9-recovery-conflict");
    let app_data = workspace.path().join("AppData").join("RSpreadsheet");
    let files_dir = workspace.path().join("Workbooks");
    fs::create_dir_all(&files_dir).unwrap();

    let orig_path = files_dir.join("KeHoach2026.xlsx");
    let v1_bytes = make_sample_xlsx("Sheet1", "AAAA_ORIGINAL_V1", 100.0);
    fs::write(&orig_path, &v1_bytes).unwrap();

    let crashed_tid: u64;
    {
        let mut router = IpcRouter::new(&app_data, None, false).unwrap();
        let opened = router.docs.open_file(&orig_path).unwrap();
        crashed_tid = opened.info.tab_id;

        let j = router.dispatch(IpcRequest {
            request_id: "j-b9".to_string(),
            method: "recovery.appendJournal".to_string(),
            params: json!({
                "tabId": crashed_tid,
                "snapshotSeq": 1,
                "activeSheetIndex": 0,
                "ops": [{ "m": "set_cell_input", "a": [0, 2, 0, "Bản nháp chưa lưu trước crash", 1700000055u64] }]
            }),
        });
        assert!(j.immediate_response.unwrap().ok);
        router.drain_pending_recovery_writes();
    }

    // Modify `orig_path` externally on disk AFTER crash!
    let v2_bytes = make_sample_xlsx("Sheet1", "BBBB_MODIFIED_ON_DISK_WITH_EXTRA_TEXT", 999.0);
    fs::write(&orig_path, &v2_bytes).unwrap();

    let mut router2 = IpcRouter::new(&app_data, None, false).unwrap();
    let sessions = router2.docs.list_recoverable_sessions().unwrap();
    assert_eq!(
        sessions.len(),
        1,
        "B9: Recovery session MUST NOT vanish silently when original file changed on disk!"
    );
    assert!(
        sessions[0].source_changed_on_disk,
        "B9: RecoveryManifest must flag source_changed_on_disk = true"
    );

    // Restoring conflicted session via `recovery.restore` opens it safely as an untitled draft (`requiresSaveAs = true`, `filePath = null`)
    // so `Ctrl+S` will prompt Save As instead of overwriting the newer disk file!
    let rest_resp = router2
        .dispatch(IpcRequest {
            request_id: "rest-conflict".to_string(),
            method: "recovery.restore".to_string(),
            params: json!({ "tabId": crashed_tid, "restoreAsNew": true }),
        })
        .immediate_response
        .unwrap();
    assert!(rest_resp.ok, "B9 draft restore failed: {:?}", rest_resp.error);
    let body = rest_resp.result.unwrap();
    assert!(body["tab"]["filePath"].is_null());
    assert_eq!(body["tab"]["requiresSaveAs"], json!(true));
    assert_eq!(body["tab"]["dirty"], json!(true));
    assert_eq!(body["journalOps"].as_array().unwrap().len(), 1);
    assert_eq!(
        body["journalOps"][0]["a"][3],
        "Bản nháp chưa lưu trước crash"
    );
    // Original updated file on disk remains 100% untouched!
    assert_eq!(fs::read(&orig_path).unwrap(), v2_bytes);

    // Subcase B9(b): Same-size + preserved-mtime modification detected via `source_crc32`,
    // AND Subcase B9(c): Deleted disk file (`source_missing_on_disk == true`) still preserves journal draft!
    let same_size_path = files_dir.join("CrcOnlyChange.csv");
    fs::write(&same_size_path, b"CODE,QTY\nAAAA,100\n").unwrap();
    let orig_mtime = fs::metadata(&same_size_path).unwrap().modified().unwrap();
    let deleted_path = files_dir.join("DeletedAfterCrash.xlsx");
    fs::write(&deleted_path, make_sample_xlsx("Sheet1", "BEFORE_DELETE", 1.0)).unwrap();

    let crc_tid: u64;
    let del_tid: u64;
    {
        let app_data_edge = workspace.path().join("AppDataEdge").join("RSpreadsheet");
        let mut r_edge = IpcRouter::new(&app_data_edge, None, false).unwrap();
        crc_tid = r_edge.docs.open_file(&same_size_path).unwrap().info.tab_id;
        r_edge.dispatch(IpcRequest {
            request_id: "j-crc".to_string(),
            method: "recovery.appendJournal".to_string(),
            params: json!({
                "tabId": crc_tid,
                "snapshotSeq": 1,
                "activeSheetIndex": 0,
                "ops": [{ "m": "set_cell_input", "a": [0, 1, 1, "250", 1700000088u64] }]
            }),
        });
        del_tid = r_edge.docs.open_file(&deleted_path).unwrap().info.tab_id;
        r_edge.dispatch(IpcRequest {
            request_id: "j-del".to_string(),
            method: "recovery.appendJournal".to_string(),
            params: json!({
                "tabId": del_tid,
                "snapshotSeq": 1,
                "activeSheetIndex": 0,
                "ops": [{ "m": "set_cell_input", "a": [0, 0, 0, "SURVIVED_DELETED_BASE", 1700000089u64] }]
            }),
        });
        r_edge.drain_pending_recovery_writes();
    }

    // Overwrite `same_size_path` with EXACT same byte length (18 B) AND restore exact mtime!
    fs::write(&same_size_path, b"CODE,QTY\nZZZZ,999\n").unwrap();
    let _ = fs::File::options()
        .write(true)
        .open(&same_size_path)
        .and_then(|f| f.set_modified(orig_mtime));
    // Delete `deleted_path` completely!
    fs::remove_file(&deleted_path).unwrap();

    let app_data_edge = workspace.path().join("AppDataEdge").join("RSpreadsheet");
    let mut r_edge_after = IpcRouter::new(&app_data_edge, None, false).unwrap();
    let edge_sessions = r_edge_after.docs.list_recoverable_sessions().unwrap();
    assert_eq!(edge_sessions.len(), 2);
    let s_crc = edge_sessions.iter().find(|s| s.tab_id == crc_tid).unwrap();
    assert!(
        s_crc.source_changed_on_disk && !s_crc.source_missing_on_disk,
        "B9(b): same-size + same-mtime edit MUST be detected via source_crc32!"
    );
    let s_del = edge_sessions.iter().find(|s| s.tab_id == del_tid).unwrap();
    assert!(
        s_del.source_changed_on_disk && s_del.source_missing_on_disk,
        "B9(c): deleted original file MUST set source_missing_on_disk = true without dropping session!"
    );
    let restored_del = r_edge_after
        .docs
        .restore_recovery_session(TabId(del_tid))
        .expect("deleted base file still restores journal ops onto fallback Sheet1");
    assert!(restored_del.info.file_path.is_none() && restored_del.info.requires_save_as);
    assert_eq!(restored_del.journal_ops[0]["a"][3], "SURVIVED_DELETED_BASE");
}

// ============================================================================
// JS Bridge Harness: A3, A4, A5, A6a, A6b, B9 (3 locales) & UX (#9 + #11)
// ============================================================================
#[test]
fn desktop_bridge_a3_a4_a5_a6_b9_and_ux_focus_regressions() {
    let roots = UiAssetRoots::discover().expect("discover UI assets");
    let bundle_dir = common::PersistentTestDir::new("bridge");
    let js_path = common::bundle_bridge(&roots.ui_dir, bundle_dir.path());

    let harness = r#"
import fs from 'node:fs';
import vm from 'node:vm';

const bridgePath = process.argv[2];
let src = fs.readFileSync(bridgePath, 'utf8');

// Verify N-3 industrial copy: no colloquial "rồi thử lại" in desktop-bridge.js
if (/rồi thử lại/i.test(src)) {
  throw new Error('N-3: desktop-bridge.js still contains colloquial phrase "rồi thử lại"');
}

src = src
  .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/core['"];?/, `
    let nextEngineId = 1;
    const allAdapters = [];
    const EmptyPlaceholderBackend = class {
      constructor() { this.kind = 'standalone-light'; }
      getActiveSheetIndex() { return 0; }
      listSheets() { return [{ id: 0, index: 0, name: 'Sheet1', hidden: false }]; }
      getContentVersion() { return 0; }
    };
    const WORKBOOK_TEMPLATES = [
      {
        id: 'blank',
        name: { vi: 'Bảng tính trống', en: 'Blank workbook', zh: '空白工作簿' },
        subtitle: { vi: '', en: '', zh: '' },
        suggestedFileName: { vi: 'Bảng tính 1.xlsx', en: 'Workbook 1.xlsx', zh: '工作簿 1.xlsx' },
        preview: { columns: ['A', 'B'], rows: [] },
      },
      {
        id: 'loan-amortization',
        name: { vi: 'Lịch trả nợ vay', en: 'Loan amortization', zh: '贷款摊销表' },
        subtitle: { vi: '', en: '', zh: '' },
        suggestedFileName: { vi: 'Lịch trả nợ vay.xlsx', en: 'Loan.xlsx', zh: '贷款摊销表.xlsx' },
        preview: { columns: ['A', 'B'], rows: [] },
      },
    ];
    const applyWorkbookTemplate = (backend, tplId) => {
      if (tplId === 'loan-amortization') {
        for (let i = 0; i < 46; i++) {
          backend.setCellInput(0, i, 0, i === 0 ? '=PMT(0.08/12,12,-100000)' : 'CELL_' + i);
        }
      }
    };
    const pickLocalizedTemplateText = (copy, loc) => (loc === 'en-US' ? copy.en : loc === 'zh-CN' ? copy.zh : copy.vi);
    const WasmBackendAdapter = class {
      constructor(opts = {}) {
        this.kind = 'wasm';
        this.id = nextEngineId++;
        this.locale = opts.localeId || 'vi-VN';
        this.isDisposed = false;
        this.contentVer = 1;
        this.cells = new Map();
        this.undoStack = [];
        this.redoStack = [];
        this.journal = [];
        this.listeners = new Set();
        allAdapters.push(this);
      }
      async init() {}
      setLocale(loc) { this.locale = loc; }
      getContentVersion() { return this.contentVer; }
      getActiveSheetIndex() { return 0; }
      listSheets() { return [{ id: 0, index: 0, name: 'Sheet1', hidden: false }]; }
      getSheetViewFlags() { return { showGridlines: true, showFormulas: false }; }
      subscribeEdits(fn) {
        this.listeners.add(fn);
        return () => this.listeners.delete(fn);
      }
      _emit(edit) {
        for (const fn of [...this.listeners]) fn(edit);
      }
      setCellInput(sheet, row, col, val) {
        const key = sheet + ':' + row + ':' + col;
        const prev = this.cells.get(key) ?? '';
        this.undoStack.push({ key, prev, next: val });
        this.redoStack.length = 0;
        this.cells.set(key, val);
        this.contentVer += 1;
        this.journal.push({ m: 'set_cell_input', a: [sheet, row, col, val] });
        this._emit({ kind: 'cell-input', sheetIndex: sheet, row, col, input: val });
      }
      undo() {
        const tx = this.undoStack.pop();
        if (!tx) return false;
        this.redoStack.push(tx);
        if (tx.prev === '') this.cells.delete(tx.key);
        else this.cells.set(tx.key, tx.prev);
        this.contentVer += 1;
        this.journal.push({ m: 'undo', a: [Date.now()] });
        this._emit({ kind: 'undo', sheetIndex: 0 });
        return true;
      }
      redo() {
        const tx = this.redoStack.pop();
        if (!tx) return false;
        this.undoStack.push(tx);
        this.cells.set(tx.key, tx.next);
        this.contentVer += 1;
        this.journal.push({ m: 'redo', a: [Date.now()] });
        this._emit({ kind: 'redo', sheetIndex: 0 });
        return true;
      }
      drainRecoveryJournal() {
        return { complete: true, ops: this.journal.splice(0) };
      }
      resetRecoveryJournal() {
        this.journal.length = 0;
      }
      replayRecoveryJournal(ops) {
        for (const op of (ops || [])) {
          if (op.m === 'set_cell_input') {
            const [s, r, c, v] = op.a;
            this.cells.set(s + ':' + r + ':' + c, v);
            this.contentVer += 1;
          } else if (op.m === 'undo') {
            this.undo();
          } else if (op.m === 'redo') {
            this.redo();
          }
        }
        this.journal.length = 0;
      }
      async loadBytes(bytes) {
        if (globalThis.__loadGate) {
          await globalThis.__loadGate;
        }
        const decoded = JSON.parse(Buffer.from(bytes).toString('utf8'));
        this.cells = new Map(Object.entries(decoded.cells || {}));
        this.undoStack = [];
        this.redoStack = [];
        this.journal = [];
        this.contentVer += 1;
      }
      async loadSharedBufferChunks(buf, byteLength, releaseOnce) {
        const view = new Uint8Array(buf, 0, byteLength);
        releaseOnce();
        await this.loadBytes(view);
      }
      async exportRswb() {
        const obj = { marker: 'RSWB', adapterId: this.id, cells: Object.fromEntries(this.cells) };
        return new Uint8Array(Buffer.from(JSON.stringify(obj), 'utf8'));
      }
      async saveXlsx() {
        return this.exportRswb();
      }
      dispose() {
        this.isDisposed = true;
      }
    };
    const defineSpreadsheetElement = () => {};
    const formatCollabProtocolMismatchError = () => null;
    const getChromeMessages = () => ({});
  `)
  .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/collab['"];?/,
    `const LanCollabClient = class { async connect() {} async disconnect() {} };`)
  .replace(/await\s+import\(['"]@rspreadsheet\/wasm['"]\)/, `({
    default: async () => ({ memory: new WebAssembly.Memory({ initial: 1 }) }),
    WorkbookEngine: class {},
  })`);

const elements = new Map();
const winListeners = new Map();
const allDialogs = [];

function makeEl(id, tag = 'div') {
  const elListeners = new Map();
  const attrs = new Map();
  const children = [];
  let rawHtml = '';
  const node = {
    id,
    tagName: tag.toUpperCase(),
    hidden: false,
    disabled: false,
    open: false,
    value: 'vi-VN',
    checked: false,
    dataset: {},
    get innerHTML() { return rawHtml; },
    set innerHTML(v) {
      rawHtml = String(v ?? '');
      if (rawHtml === '') children.length = 0;
    },
    textContent: '',
    className: '',
    children,
    focusCount: 0,
    blurCount: 0,
    classList: { add() {}, remove() {}, contains() { return false; } },
    setAttribute: (k, v) => attrs.set(k, String(v)),
    getAttribute: (k) => attrs.get(k) ?? null,
    hasAttribute: (k) => attrs.has(k),
    removeAttribute: (k) => attrs.delete(k),
    appendChild: (ch) => { children.push(ch); return ch; },
    append: (...chs) => { children.push(...chs); },
    querySelector: (sel) => {
      if (sel === 'strong') return elements.get(id + '__strong') ?? null;
      return null;
    },
    querySelectorAll: () => [],
    scrollIntoView: () => {},
    focus: () => { node.focusCount += 1; },
    blur: () => { node.blurCount += 1; },
    showModal: () => { node.open = true; },
    close: () => {
      const wasOpen = node.open;
      node.open = false;
      if (wasOpen) {
        for (const fn of (elListeners.get('close') || [])) fn({ target: node });
      }
    },
    addEventListener: (ev, fn) => {
      if (!elListeners.has(ev)) elListeners.set(ev, []);
      elListeners.get(ev).push(fn);
    },
    dispatchEvent: (evObj) => {
      for (const fn of (elListeners.get(evObj.type) || [])) fn(evObj);
    },
    click: () => {
      for (const fn of (elListeners.get('click') || [])) fn({ preventDefault(){}, stopPropagation(){}, target: node });
    },
  };
  if (tag.toLowerCase() === 'dialog') allDialogs.push(node);
  if (id) elements.set(id, node);
  return node;
}

for (const id of [
  'rs-desktop-topbar', 'rs-host', 'rs-print-host', 'rs-doc-tabs', 'rs-toast',
  'rs-recovery-banner', 'rs-recovery-banner__strong', 'rs-recovery-summary',
  'rs-lan-recovery-banner', 'rs-lan-recovery-title', 'rs-lan-recovery-summary',
  'btn-lan-recovery-restore', 'btn-lan-recovery-discard',
  'btn-new-tab',
  'btn-toggle-theme', 'btn-lan-start', 'btn-lan-stop',
  'btn-export-pdf', 'btn-system-print', 'btn-recovery-restore', 'btn-recovery-discard',
  'lan-inactive-panel', 'lan-active-panel', 'lan-qr-box', 'lan-url-input', 'lan-pin-display', 'lan-peer-summary',
  'rs-print-preview-frame', 'save-warning-list',
  'confirm-dialog-title', 'confirm-dialog-lead', 'confirm-dialog-list', 'confirm-dialog-hint',
  'btn-confirm-close', 'btn-confirm-cancel', 'btn-confirm-accept',
  'rs-locale-select', 'rs-start-screen', 'rs-recent-list', 'rs-recent-empty',
  'rs-template-grid', 'btn-template-gallery', 'btn-start-back', 'btn-start-donate',
  'donate-vietqr-box', 'icon-theme-sun', 'icon-theme-moon', 'print-gridlines', 'print-headings'
]) makeEl(id);

/** Presses Ctrl+W and discards the unsaved changes if the app asks about them. */
function closeCurrentTab() {
  win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'w', preventDefault() {} });
  if (elements.get('rs-confirm-dialog').open) elements.get('btn-confirm-accept').click();
}

for (const dlgId of [
  'rs-lan-dialog', 'rs-print-dialog', 'rs-join-lan-dialog', 'rs-save-warning-dialog', 'rs-donate-dialog', 'rs-confirm-dialog'
]) makeEl(dlgId, 'dialog');

const rsHost = elements.get('rs-host');
const mirrorEl = makeEl('rs-mirror', 'textarea');
rsHost.cellMirrorElement = mirrorEl;
rsHost.setAttribute('locale', 'vi-VN');
rsHost.setAnimationsPaused = () => {};
rsHost.beginLoadingIndicator = () => {};
rsHost.updateLoadingProgress = () => {};
rsHost.endLoadingIndicator = () => {};
rsHost.loadSharedBufferChunks = async (buf, len, releaseOnce) => {
  releaseOnce();
};
rsHost.captureViewState = () => null;
let pointerCancelCalls = 0;
let activeDraftText = null;
let rejectCommitEdit = false;
rsHost.inputController = {
  get isEditing() { return activeDraftText !== null; },
  selectCell: () => {},
  commitEdit: () => {
    if (activeDraftText === null) return false;
    if (rejectCommitEdit) return false; // Simulates Data Validation Stop rule keeping editor open
    const text = activeDraftText;
    activeDraftText = null;
    rsHost.backend.setCellInput(0, 0, 0, text);
    return true;
  },
  cancelEdit: () => { activeDraftText = null; },
  cancelActivePointerInteraction: () => { pointerCancelCalls += 1; },
};
rsHost.attachBackend = (nextBackend) => {
  if (rsHost.backend && rsHost.backend._unsubHost) {
    rsHost.backend._unsubHost();
  }
  rsHost.backend = nextBackend;
  if (typeof nextBackend?.subscribeEdits === 'function') {
    nextBackend._unsubHost = nextBackend.subscribeEdits((edit) => {
      rsHost.dispatchEvent({ type: 'rs-cell-change', detail: edit });
    });
  }
};

function encodeWorkbookCells(cellsObj) {
  return Buffer.from(JSON.stringify({ cells: cellsObj }), 'utf8').toString('base64');
}

// Host simulation state (mirrors real Rust `DocumentManager` `latest_mutation_seq` / `saved_mutation_seq`!)
let hostTabs = [];
let hostActiveTabId = null;
let nextTabId = 1;
const diskFiles = new Map([
  ['C:\\Docs\\FileB.xlsx', { cells: { '0:0:0': 'DATA_OF_B' } }],
  ['C:\\Docs\\FileC.xlsx', { cells: { '0:0:0': 'DATA_OF_C' } }],
  ['C:\\Docs\\Conflict.xlsx', { cells: { '0:0:0': 'NEW_DISK_VERSION_V2' } }],
  ['C:\\Docs\\OpenDialogInline.xlsx', { cells: { '0:0:0': 'OPENED_VIA_DIALOG_INLINE' } }],
]);
const stagedPayloads = new Map();
const hostRecoveryStore = new Map();
const hostLatestSeq = new Map();
const hostSavedSeq = new Map();
const discardedRecoveryIds = [];
const ackedTransferIds = [];
let releasedSharedBuffers = 0;
let pendingSaveResolver = null;
let pendingSwitchResolver = null;
let forceSharedBufferSwitchForTab = null;
let delayCloseDelivery = false;
let delayedCloseBytesDispatch = null;
const webviewListeners = new Map();

function bumpHostMutationSeq(tid, explicitSeq) {
  const cur = hostLatestSeq.get(tid) || 0;
  const next = typeof explicitSeq === 'number' && explicitSeq > 0
    ? Math.max(cur, explicitSeq)
    : cur + 1;
  hostLatestSeq.set(tid, next);
  return next;
}

const webview = {
  addEventListener: (ev, fn) => {
    if (!webviewListeners.has(ev)) webviewListeners.set(ev, []);
    webviewListeners.get(ev).push(fn);
  },
  releaseBuffer: () => { releasedSharedBuffers += 1; },
};

const win = {
  location: { pathname: '/index.html', protocol: 'http:', host: 'rspreadsheet.localhost' },
  chrome: { webview },
  ipc: {
    postMessage: (raw) => {
      const req = JSON.parse(raw);
      const reply = (ok, result, error) => {
        win.__RS_DESKTOP_ON_HOST_MESSAGE__({
          type: 'response',
          requestId: req.requestId,
          ok,
          result,
          error,
        });
      };
      queueMicrotask(() => {
        if (req.method === 'app.getEnv') {
          reply(true, {
            version: '0.1.0',
            theme: 'light',
            locale: 'vi-VN',
            ipcToken: 'audit-tok',
            tabs: structuredClone(hostTabs),
            activeTabId: hostActiveTabId,
            recentFiles: [],
            recoverableSessions: [
              {
                tabId: 98,
                title: 'NormalDraft.xlsx',
                originalPath: 'C:\\Docs\\NormalDraft.xlsx',
                originalFormat: 'xlsx',
                savedUnixMs: 1798499999000,
                sourceChangedOnDisk: false,
              },
              {
                tabId: 99,
                title: 'Conflict.xlsx',
                originalPath: 'C:\\Docs\\Conflict.xlsx',
                originalFormat: 'xlsx',
                savedUnixMs: 1798500000000,
                sourceChangedOnDisk: true,
              },
            ],
            recoverableLanSessions: [],
            lanStatus: { active: false },
          });
        } else if (req.method === 'tab.new') {
          const id = nextTabId++;
          const tab = {
            tabId: id,
            title: req.params.title || `Bảng tính ${id}.xlsx`,
            filePath: null,
            format: 'xlsx',
            formatBadge: 'XLSX',
            dirty: false,
            requiresSaveAs: true,
          };
          hostTabs.push(tab);
          hostActiveTabId = id;
          reply(true, {
            tab,
            tabs: structuredClone(hostTabs),
            activeTabId: id,
            delivery: req.params.clientCreatesBlankSession ? 'client-blank' : 'inline-base64',
          });
        } else if (req.method === 'tab.switch') {
          const finishSwitch = () => {
            hostActiveTabId = req.params.tabId;
            const targetTab = hostTabs.find((t) => t.tabId === hostActiveTabId);
            if (req.params.clientHasLiveSession) {
              reply(true, {
                tab: targetTab,
                tabs: structuredClone(hostTabs),
                activeTabId: hostActiveTabId,
                delivery: 'already-loaded',
              });
            } else if (forceSharedBufferSwitchForTab === hostActiveTabId) {
              reply(true, {
                tab: targetTab,
                tabs: structuredClone(hostTabs),
                activeTabId: hostActiveTabId,
                delivery: 'shared-buffer',
              });
            } else {
              reply(true, {
                tab: targetTab,
                tabs: structuredClone(hostTabs),
                activeTabId: hostActiveTabId,
                delivery: 'inline-base64',
                xlsxBase64: encodeWorkbookCells(diskFiles.get(targetTab.filePath).cells),
              });
            }
          };
          if (pendingSwitchResolver === 'intercept') {
            pendingSwitchResolver = finishSwitch;
          } else {
            finishSwitch();
          }
        } else if (req.method === 'file.openDialog') {
          const p = 'C:\\Docs\\OpenDialogInline.xlsx';
          const id = nextTabId++;
          const tab = {
            tabId: id,
            title: 'OpenDialogInline.xlsx',
            filePath: p,
            format: 'xlsx',
            formatBadge: 'XLSX',
            dirty: false,
            requiresSaveAs: false,
          };
          hostTabs.push(tab);
          hostActiveTabId = id;
          reply(true, {
            cancelled: false,
            tab,
            tabs: structuredClone(hostTabs),
            activeTabId: id,
            delivery: 'inline-base64',
            xlsxBase64: encodeWorkbookCells(diskFiles.get(p).cells),
          });
        } else if (req.method === 'file.ackSharedBuffer') {
          ackedTransferIds.push(req.params.transferId);
          reply(true, { closed: true, transferId: req.params.transferId });
        } else if (req.method === 'file.openRecent') {
          const p = req.params.path;
          const id = nextTabId++;
          const title = p.split('\\').pop();
          const tab = {
            tabId: id,
            title,
            filePath: p,
            format: 'xlsx',
            formatBadge: 'XLSX',
            dirty: false,
            requiresSaveAs: false,
          };
          hostTabs.push(tab);
          hostActiveTabId = id;
          reply(true, {
            tab,
            tabs: structuredClone(hostTabs),
            activeTabId: id,
            delivery: 'inline-base64',
            xlsxBase64: encodeWorkbookCells(diskFiles.get(p).cells),
          });
        } else if (req.method === 'tab.close') {
          const cid = req.params.tabId;
          const idx = hostTabs.findIndex((t) => t.tabId === cid);
          if (idx >= 0) hostTabs.splice(idx, 1);
          hostRecoveryStore.delete(cid);
          if (hostTabs.length === 0) {
            hostActiveTabId = null;
            reply(true, { closedTabId: cid, tab: null, tabs: [], activeTabId: null, delivery: 'no-tabs' });
          } else {
            hostActiveTabId = hostTabs[Math.max(0, idx - 1)].tabId;
            const targetTab = hostTabs.find((t) => t.tabId === hostActiveTabId);
            const loaded = req.params.loadedTabIds || [];
            if (loaded.includes(hostActiveTabId)) {
              reply(true, {
                closedTabId: cid,
                tab: targetTab,
                tabs: structuredClone(hostTabs),
                activeTabId: hostActiveTabId,
                delivery: 'already-loaded',
              });
            } else if (delayCloseDelivery) {
              // Simulate SharedBuffer mode where tab.close updates tabs/activeTabId FIRST, and bytes arrive 40ms later!
              reply(true, {
                closedTabId: cid,
                tab: targetTab,
                tabs: structuredClone(hostTabs),
                activeTabId: hostActiveTabId,
                delivery: 'shared-buffer',
              });
              delayedCloseBytesDispatch = () => {
                win.__RS_DESKTOP_ON_HOST_MESSAGE__({
                  type: 'event',
                  event: 'desktop-tab-bytes',
                  payload: {
                    tabId: hostActiveTabId,
                    xlsxBase64: encodeWorkbookCells(diskFiles.get(targetTab.filePath).cells),
                  },
                });
              };
            } else {
              reply(true, {
                closedTabId: cid,
                tab: targetTab,
                tabs: structuredClone(hostTabs),
                activeTabId: hostActiveTabId,
                delivery: 'inline-base64',
                xlsxBase64: encodeWorkbookCells(diskFiles.get(targetTab.filePath).cells),
              });
            }
          }
        } else if (req.method === 'file.save' || req.method === 'file.saveAs') {
          const tid = req.params.tabId;
          const tab = hostTabs.find((t) => t.tabId === tid);
          if (req.params.path) {
            tab.filePath = req.params.path;
            tab.title = req.params.path.split('\\').pop();
            tab.requiresSaveAs = false;
          }
          const rawBytes = req.params.useStagedPayload
            ? stagedPayloads.get(tid)
            : Buffer.from(req.params.xlsxBase64, 'base64');
          stagedPayloads.delete(tid);
          const parsed = JSON.parse(Buffer.from(rawBytes).toString('utf8'));
          const finishSave = () => {
            diskFiles.set(tab.filePath, { cells: parsed.cells });
            const savedSeq = typeof req.params.snapshotSeq === 'number' && req.params.snapshotSeq > 0
              ? req.params.snapshotSeq
              : (hostLatestSeq.get(tid) || 0);
            hostSavedSeq.set(tid, Math.max(hostSavedSeq.get(tid) || 0, savedSeq));
            hostLatestSeq.set(tid, Math.max(hostLatestSeq.get(tid) || 0, savedSeq));
            const stillDirty = (hostLatestSeq.get(tid) || 0) > (hostSavedSeq.get(tid) || 0);
            tab.dirty = stillDirty;
            if (!stillDirty) {
              hostRecoveryStore.delete(tid);
            }
            reply(true, {
              saved: true,
              tab: structuredClone(tab),
              tabs: structuredClone(hostTabs),
            });
          };
          if (pendingSaveResolver === 'intercept') {
            pendingSaveResolver = finishSave;
          } else {
            finishSave();
          }
        } else if (req.method === 'tab.markDirty') {
          if ('editSeq' in (req.params || {})) {
            throw new Error('#13-1 FAILURE: tab.markDirty MUST NOT send JS tabEditSeq into Rust snapshotSeq domain!');
          }
          const tid = req.params.tabId;
          const tab = hostTabs.find((t) => t.tabId === tid);
          if (tab) {
            if (req.params.dirty) {
              const seq = req.params.snapshotSeq;
              if (typeof seq !== 'number' || seq > (hostSavedSeq.get(tid) || 0)) {
                bumpHostMutationSeq(tid, seq);
                tab.dirty = true;
              }
            } else {
              tab.dirty = false;
            }
          }
          reply(true, { tab, tabs: structuredClone(hostTabs) });
        } else if (req.method === 'recovery.appendJournal') {
          const tid = req.params.tabId;
          bumpHostMutationSeq(tid, req.params.snapshotSeq);
          const cur = hostRecoveryStore.get(tid) || { baseCells: {}, journalOps: [] };
          cur.journalOps.push(...(req.params.ops || []));
          hostRecoveryStore.set(tid, cur);
          reply(true, { staleIgnored: false });
        } else if (req.method === 'recovery.save') {
          const tid = req.params.tabId;
          bumpHostMutationSeq(tid, req.params.snapshotSeq);
          const parsed = JSON.parse(Buffer.from(req.params.xlsxBase64, 'base64').toString('utf8'));
          hostRecoveryStore.set(tid, { baseCells: parsed.cells, journalOps: [] });
          const tab = hostTabs.find((t) => t.tabId === tid);
          if (tab) tab.dirty = true;
          reply(true, { staleIgnored: false });
        } else if (req.method === 'recovery.discard') {
          discardedRecoveryIds.push(req.params.tabId);
          reply(true, { discarded: true, tabId: req.params.tabId });
        } else if (req.method === 'recovery.restore') {
          const id = nextTabId++;
          const tab = {
            tabId: id,
            title: 'Khôi phục - Conflict.xlsx',
            filePath: null,
            format: 'xlsx',
            formatBadge: 'XLSX',
            dirty: true,
            requiresSaveAs: true,
          };
          hostTabs.push(tab);
          hostActiveTabId = id;
          reply(true, {
            tab,
            tabs: structuredClone(hostTabs),
            activeTabId: id,
            delivery: 'inline-base64',
            xlsxBase64: encodeWorkbookCells({ '0:0:0': 'DRAFT_FROM_RECOVERY' }),
          });
        } else {
          reply(true, { ok: true });
        }
      });
    },
  },
  addEventListener: (ev, fn) => {
    if (!winListeners.has(ev)) winListeners.set(ev, []);
    winListeners.get(ev).push(fn);
  },
  dispatchWindowEvent: (evObj) => {
    for (const fn of (winListeners.get(evObj.type) || [])) fn(evObj);
  },
  requestAnimationFrame: (cb) => { setTimeout(cb, 0); return 1; },
  setTimeout,
  clearTimeout,
  setInterval: () => 1,
  clearInterval: () => {},
  btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
  atob: (s) => Buffer.from(s, 'base64').toString('binary'),
};

const fetchMock = async (url, opts) => {
  const u = new URL('http://localhost' + url);
  const tid = Number(u.searchParams.get('tabId'));
  if (u.pathname === '/__ipc/stage-payload') {
    stagedPayloads.set(tid, opts.body);
    return { ok: true, status: 200, json: async () => ({ ok: true }) };
  }
  if (u.pathname === '/__ipc/recovery-save') {
    const seq = Number(u.searchParams.get('seq') || '0');
    bumpHostMutationSeq(tid, seq);
    const parsed = JSON.parse(Buffer.from(opts.body).toString('utf8'));
    hostRecoveryStore.set(tid, { baseCells: parsed.cells, journalOps: [] });
    const tab = hostTabs.find((t) => t.tabId === tid);
    if (tab) tab.dirty = true;
    return { ok: true, status: 200, json: async () => ({ ok: true, staleIgnored: false }) };
  }
  return { ok: false, status: 404, json: async () => ({}) };
};

const docEl = makeEl('html-root', 'html');
const ctx = vm.createContext({
  window: win,
  document: {
    documentElement: docEl,
    activeElement: null,
    getElementById: (id) => elements.get(id) ?? null,
    querySelector: (sel) => {
      if (sel === 'dialog[open]') return allDialogs.find((d) => d.open) ?? null;
      return null;
    },
    querySelectorAll: (sel) => {
      if (sel === '[data-close-dialog]') return [];
      if (sel === 'dialog[open]') return allDialogs.filter((d) => d.open);
      return [];
    },
    createElement: (tag) => makeEl('', tag),
  },
  WebAssembly,
  URL,
  Buffer,
  structuredClone,
  fetch: fetchMock,
  performance: { now: () => 5 },
  navigator: { clipboard: { writeText: async () => {} } },
  requestAnimationFrame: win.requestAnimationFrame,
  setTimeout,
  clearTimeout,
  setInterval: win.setInterval,
  clearInterval: win.clearInterval,
  btoa: win.btoa,
  atob: win.atob,
  encodeURIComponent,
  Uint8Array,
  ArrayBuffer,
  Map,
  Set,
  Promise,
  Error,
  Number,
  Boolean,
  String,
  Array,
  Object,
  JSON,
  Math,
  Date,
  console,
  queueMicrotask,
});

vm.runInContext(src, ctx);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
await sleep(30);

// --- CHECK #13-3 & B9 (Queue-head discard preserves subsequent conflicted session + 3-locale conflict message) ---
const recBanner = elements.get('rs-recovery-banner');
const recSummary = elements.get('rs-recovery-summary');
if (recBanner.hidden || recBanner.dataset.conflict !== 'false' || !recSummary.textContent.includes('NormalDraft.xlsx')) {
  throw new Error(`Expected normal session #98 at head of recovery banner first, got hidden=${recBanner.hidden} conflict=${recBanner.dataset.conflict} text=${recSummary.textContent}`);
}
// Discard normal session #98 -> MUST NOT wipe conflicted session #99!
elements.get('btn-recovery-discard').click();
await sleep(25);
if (discardedRecoveryIds.length !== 1 || discardedRecoveryIds[0] !== 98) {
  throw new Error(`#13-3 FAILURE: Expected btn-recovery-discard to discard ONLY head session #98, got ${JSON.stringify(discardedRecoveryIds)}`);
}
if (recBanner.hidden || recBanner.dataset.conflict !== 'true') {
  throw new Error(`#13-3 FAILURE: Conflicted session #99 was wiped or did not surface B9 conflict banner! hidden=${recBanner.hidden} conflict=${recBanner.dataset.conflict}`);
}
for (const [loc, expectedSubstr] of [
  ['vi-VN', 'Conflict.xlsx'],
  ['en-US', 'Conflict.xlsx'],
  ['zh-CN', 'Conflict.xlsx'],
]) {
  const sel = elements.get('rs-locale-select');
  sel.value = loc;
  sel.dispatchEvent({ type: 'change', target: sel });
  if (!recSummary.textContent.includes(expectedSubstr) || /!/.test(recSummary.textContent)) {
    throw new Error(`B9 (${loc}): invalid conflict banner copy: ${recSummary.textContent}`);
  }
}
elements.get('rs-locale-select').value = 'vi-VN';
elements.get('rs-locale-select').dispatchEvent({ type: 'change', target: elements.get('rs-locale-select') });

// Click discard on sourceChangedOnDisk session #99 -> discards draft #99 AND opens updated `Conflict.xlsx` from disk!
elements.get('btn-recovery-discard').click();
await sleep(35);
if (discardedRecoveryIds.length !== 2 || discardedRecoveryIds[1] !== 99 || !recBanner.hidden) {
  throw new Error(`Expected second discard to clear #99 and hide banner, got ${JSON.stringify(discardedRecoveryIds)}`);
}
if (rsHost.backend.cells.get('0:0:0') !== 'NEW_DISK_VERSION_V2') {
  throw new Error(`B9: discarding conflicted draft should open updated disk file, got ${rsHost.backend.cells?.get?.('0:0:0')}`);
}
// Close `Conflict.xlsx` tab to start clean for A6a
closeCurrentTab();
await sleep(25);

// --- CHECK A6(a): Creating workbook from template immediately seeds full base snapshot into recovery! ---
const loanCard = elements.get('rs-template-grid').children.find((c) => c.dataset.templateId === 'loan-amortization');
if (!loanCard) throw new Error('Expected loan-amortization card in template grid');
loanCard.click();
await sleep(45);
const tplTabId = hostActiveTabId;
const tplRecovery = hostRecoveryStore.get(tplTabId);
if (!tplRecovery || Object.keys(tplRecovery.baseCells || {}).length !== 46) {
  throw new Error(`A6a: Template creation MUST immediately seed all 46 template cells into crash recovery! Got ${JSON.stringify(tplRecovery)}`);
}
// Close template tab
closeCurrentTab();
await sleep(25);

// --- CHECK A3 & A5: Cold tab B + Mounted tab C -> Close C -> Press Ctrl+S BEFORE B hydrates! ---
// Seed cold Tab B in host (never hydrated into JS `tabSessions` yet) + open & hydrate Tab C!
const coldBId = nextTabId++;
hostTabs.push({
  tabId: coldBId,
  title: 'FileB.xlsx',
  filePath: 'C:\\Docs\\FileB.xlsx',
  format: 'xlsx',
  formatBadge: 'XLSX',
  dirty: false,
  requiresSaveAs: false,
});
// Open FileC via openRecent so C is mounted on the grid (`mountedTabId === cTabId`)
const cTabId = nextTabId;
elements.get('rs-recent-list');
// Trigger openRecent via direct FileC open
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tabs-changed',
  payload: {
    tabs: [
      ...structuredClone(hostTabs),
      {
        tabId: cTabId,
        title: 'FileC.xlsx',
        filePath: 'C:\\Docs\\FileC.xlsx',
        format: 'xlsx',
        formatBadge: 'XLSX',
        dirty: false,
        requiresSaveAs: false,
      },
    ],
    activeTabId: cTabId,
  },
});
hostTabs.push({
  tabId: cTabId,
  title: 'FileC.xlsx',
  filePath: 'C:\\Docs\\FileC.xlsx',
  format: 'xlsx',
  formatBadge: 'XLSX',
  dirty: false,
  requiresSaveAs: false,
});
nextTabId++;
hostActiveTabId = cTabId;
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tab-bytes',
  payload: {
    tabId: cTabId,
    xlsxBase64: encodeWorkbookCells(diskFiles.get('C:\\Docs\\FileC.xlsx').cells),
  },
});
await sleep(30);
if (rsHost.backend.cells.get('0:0:0') !== 'DATA_OF_C') {
  throw new Error('Expected FileC mounted');
}

// Now close Tab C with delayed delivery for Tab B, and IMMEDIATELY press `Ctrl+S` while B has NOT hydrated!
delayCloseDelivery = true;
closeCurrentTab();
await sleep(25);
// At this exact moment: Tab C is closed, `selectedTabId === coldBId`, and Tab B's bytes have NOT arrived yet!
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 's', preventDefault() {} });
await sleep(25);

if (diskFiles.get('C:\\Docs\\FileB.xlsx').cells['0:0:0'] !== 'DATA_OF_B') {
  throw new Error(`A3 CRITICAL FAILURE: Ctrl+S during tab B hydration overwrote FileB.xlsx with ${JSON.stringify(diskFiles.get('C:\\Docs\\FileB.xlsx'))}!`);
}
// Verify grid is locked against accidental typing while hydrating (`readonly` attribute on rsHost)
if (!rsHost.hasAttribute('readonly')) {
  throw new Error('A5: <r-spreadsheet> must be locked readonly while selectedTabId !== mountedTabId (hydrating)!');
}

// Now deliver Tab B's bytes and verify hydration unlocks grid cleanly
delayCloseDelivery = false;
delayedCloseBytesDispatch();
await sleep(30);
if (rsHost.hasAttribute('readonly') || rsHost.backend.cells.get('0:0:0') !== 'DATA_OF_B') {
  throw new Error('Expected Tab B hydrated and unlocked cleanly');
}

// --- CHECK A5 (Owner-bound dirty tracking): Simulate Tab B mounted while Host announces new Tab D (`selectedTabId = D`) still loading ---
const tabBAdapter = rsHost.backend;
const dTabId = nextTabId++;
const tabDInfo = {
  tabId: dTabId,
  title: 'SlowLoadingD.xlsx',
  filePath: 'C:\\Docs\\SlowLoadingD.xlsx',
  format: 'xlsx',
  formatBadge: 'XLSX',
  dirty: false,
  requiresSaveAs: false,
};
hostTabs.push(tabDInfo);
hostActiveTabId = dTabId;
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tabs-changed',
  payload: { tabs: structuredClone(hostTabs), activeTabId: dTabId },
});
// Suppose an edit commits on Tab B's adapter right as D is selected-but-unmounted:
tabBAdapter.setCellInput(0, 1, 0, 'EDIT_BELONGS_TO_B');
await sleep(15);
const hostB = hostTabs.find((t) => t.tabId === coldBId);
const hostD = hostTabs.find((t) => t.tabId === dTabId);
if (!hostB.dirty || hostD.dirty) {
  throw new Error(`A5 FAILURE: Edit on Tab B adapter must mark Tab B dirty (${hostB.dirty}) and NEVER mark unmounted Tab D dirty (${hostD.dirty})!`);
}
// Deliver Tab D bytes, then save Tab B after switching back
diskFiles.set('C:\\Docs\\SlowLoadingD.xlsx', { cells: { '0:0:0': 'DATA_OF_D' } });
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tab-bytes',
  payload: { tabId: dTabId, xlsxBase64: encodeWorkbookCells({ '0:0:0': 'DATA_OF_D' }) },
});
await sleep(25);
// Close Tab D, back on Tab B (which is dirty!)
closeCurrentTab();
await sleep(25);

// --- CHECK C-1 & A4 (JS side): Uncommitted draft auto-committed on Ctrl+S + Typing DURING in-flight save! ---
activeDraftText = 'COMMITTED_ON_CTRL_S';
pendingSaveResolver = 'intercept';
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 's', preventDefault() {} });
await sleep(25);
if (typeof pendingSaveResolver !== 'function') {
  throw new Error('Expected file.save to be in-flight');
}

// User types ANOTHER cell WHILE `file.save` RPC is still in-flight!
rsHost.backend.setCellInput(0, 2, 0, 'TYPED_WHILE_SAVING');
await sleep(15);

// Now complete the in-flight `file.save` (which only had `COMMITTED_ON_CTRL_S`)!
const finishInFlightSave = pendingSaveResolver;
pendingSaveResolver = null;
finishInFlightSave();
await sleep(35);

// 1) Disk has `COMMITTED_ON_CTRL_S` (proving C-1 committed active cell edit before exporting!)
if (diskFiles.get('C:\\Docs\\FileB.xlsx').cells['0:0:0'] !== 'COMMITTED_ON_CTRL_S') {
  throw new Error(`C-1 FAILURE: Uncommitted cell edit was not committed before Ctrl+S! Disk=${JSON.stringify(diskFiles.get('C:\\Docs\\FileB.xlsx'))}`);
}
// 2) Tab B MUST STILL BE DIRTY because `TYPED_WHILE_SAVING` happened after `savingSeq`!
const bTabDom = elements.get('rs-doc-tabs').children.find((b) => b.dataset.tabId === String(coldBId));
const hasDirtyDot = bTabDom?.children?.some((c) => c.className === 'rs-tab-dirty');
if (!hasDirtyDot || !hostTabs.find((t) => t.tabId === coldBId).dirty) {
  throw new Error('A4 JS FAILURE: Tab dirty flag was wrongly cleared even though user typed during save!');
}
// 3) Wait for recovery autosave timer (700ms) -> `TYPED_WHILE_SAVING` MUST be persisted to recovery (NOT wiped by resetRecoveryJournal)!
await sleep(750);
const recAfterConcurrentSave = hostRecoveryStore.get(coldBId);
const savedInJournal = (recAfterConcurrentSave?.journalOps || []).some((op) => op.a?.[3] === 'TYPED_WHILE_SAVING');
const savedInSnap = recAfterConcurrentSave?.baseCells?.['0:2:0'] === 'TYPED_WHILE_SAVING';
if (!savedInJournal && !savedInSnap) {
  throw new Error(`A4 JS RECOVERY FAILURE: Edit typed during save was lost from crash recovery! Store=${JSON.stringify(recAfterConcurrentSave)}`);
}

// Now save Tab B cleanly so `TYPED_WHILE_SAVING` is on disk (`dirty === false`)
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 's', preventDefault() {} });
await sleep(30);
if (hostTabs.find((t) => t.tabId === coldBId).dirty) {
  throw new Error('Expected Tab B clean after second save');
}

// --- CHECK A6(b): Save file -> press Undo (`Ctrl+Z`, reverting before save point!) -> crash -> restore! ---
rsHost.backend.undo(); // Reverts `0:2:0` ('TYPED_WHILE_SAVING' -> '')
await sleep(750);
if (!hostTabs.find((t) => t.tabId === coldBId).dirty) {
  throw new Error('A6b: Undo past save point MUST mark tab dirty and bump editSeq!');
}
const recAfterUndo = hostRecoveryStore.get(coldBId);
// Simulate fresh WorkbookEngine after crash: load `baseCells` (with empty undoStack!) + replay `journalOps`
const simulatedCrashRestoreCells = { ...(recAfterUndo?.baseCells || diskFiles.get('C:\\Docs\\FileB.xlsx').cells) };
for (const op of (recAfterUndo?.journalOps || [])) {
  if (op.m === 'set_cell_input') {
    simulatedCrashRestoreCells[op.a[0] + ':' + op.a[1] + ':' + op.a[2]] = op.a[3];
  }
  // Note: `op.m === 'undo'` on a fresh engine after crash is a NO-OP because fresh engine has 0 undoStack!
}
if ('0:2:0' in simulatedCrashRestoreCells) {
  throw new Error(`A6b CRITICAL FAILURE: Undo after save was NOT preserved across crash recovery! Restored cells still had 0:2:0=${simulatedCrashRestoreCells['0:2:0']}`);
}

// Also verify Redo (`Ctrl+Y`) persists full recovery snapshot across crash!
rsHost.backend.redo();
await sleep(750);
const recAfterRedo = hostRecoveryStore.get(coldBId);
if (recAfterRedo?.baseCells?.['0:2:0'] !== 'TYPED_WHILE_SAVING') {
  throw new Error(`A6b Redo FAILURE: Redo must persist full snapshot with restored cell, got ${JSON.stringify(recAfterRedo)}`);
}
// Clean save Tab B before testing validation block + A3b active-hydration save wait
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 's', preventDefault() {} });
await sleep(25);

// Verify C-1 validation failure: if Data Validation rejects `commitEdit()` (keeping `isEditing === true`),
// `Ctrl+S` MUST abort instead of saving stale pre-edit data or discarding the draft!
const beforeInvalidDisk = structuredClone(diskFiles.get('C:\\Docs\\FileB.xlsx'));
activeDraftText = 'INVALID_BY_VALIDATION_RULE';
rejectCommitEdit = true;
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 's', preventDefault() {} });
await sleep(25);
if (activeDraftText !== 'INVALID_BY_VALIDATION_RULE') {
  throw new Error('C-1 validation: rejected commitEdit must keep user draft open for correction');
}
rejectCommitEdit = false;
activeDraftText = null;
if (JSON.stringify(diskFiles.get('C:\\Docs\\FileB.xlsx')) !== JSON.stringify(beforeInvalidDisk)) {
  throw new Error('C-1 validation: rejected commitEdit must block Ctrl+S from writing');
}

// Verify A3b: Pressing `Ctrl+S` WHILE Tab E's `loadBytes` is actively running async hydration
// awaits Tab E's hydration and saves Tab E (NEVER saving mounted Tab B's bytes into FileE.xlsx)!
diskFiles.set('C:\\Docs\\FileE.xlsx', { cells: { '0:0:0': 'GENUINE_DATA_OF_E' } });
let releaseLoadGate;
globalThis.__loadGate = new Promise((resolve) => { releaseLoadGate = resolve; });
const eTabId = nextTabId++;
hostTabs.push({
  tabId: eTabId,
  title: 'FileE.xlsx',
  filePath: 'C:\\Docs\\FileE.xlsx',
  format: 'xlsx',
  formatBadge: 'XLSX',
  dirty: false,
  requiresSaveAs: false,
});
hostActiveTabId = eTabId;
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tabs-changed',
  payload: { tabs: structuredClone(hostTabs), activeTabId: eTabId },
});
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tab-bytes',
  payload: { tabId: eTabId, xlsxBase64: encodeWorkbookCells({ '0:0:0': 'GENUINE_DATA_OF_E' }) },
});
await sleep(15);
// Tab E is now mid-`loadBytes` while Tab B is still mounted! Press `Ctrl+S` right now!
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 's', preventDefault() {} });
await sleep(15);
// Release `loadBytes` gate for Tab E:
globalThis.__loadGate = null;
releaseLoadGate();
await sleep(40);
if (diskFiles.get('C:\\Docs\\FileE.xlsx').cells['0:0:0'] !== 'GENUINE_DATA_OF_E') {
  throw new Error(`A3b FAILURE: Ctrl+S during active loadBytes corrupted FileE.xlsx with ${JSON.stringify(diskFiles.get('C:\\Docs\\FileE.xlsx'))}`);
}

// --- CHECK #13-1 (JS Multi-Cycle Ctrl+S with >= 6 cell edits followed by 2nd edit + 2nd Ctrl+S) ---
for (let k = 1; k <= 6; k++) {
  rsHost.backend.setCellInput(0, k, 0, 'MULTI_EDIT_' + k);
}
await sleep(20);
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 's', preventDefault() {} });
await sleep(30);
if (hostTabs.find((t) => t.tabId === eTabId).dirty) {
  throw new Error('#13-1 FAILURE: Tab E remained dirty after 1st Ctrl+S following 6 edits!');
}
// Edit 1 more cell (7th edit: `tabEditSeq = 7`, while `snapshotSeq` is only ~3!) -> 2nd `Ctrl+S` MUST clear dirty!
rsHost.backend.setCellInput(0, 7, 0, 'SEVENTH_EDIT_AFTER_SAVE_1');
await sleep(20);
if (!hostTabs.find((t) => t.tabId === eTabId).dirty) {
  throw new Error('Expected Tab E dirty after 7th edit');
}
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 's', preventDefault() {} });
await sleep(30);
const eTabDomAfter2ndSave = elements.get('rs-doc-tabs').children.find((b) => b.dataset.tabId === String(eTabId));
const eHasDirtyDot = eTabDomAfter2ndSave?.children?.some((c) => c.className === 'rs-tab-dirty');
if (eHasDirtyDot || hostTabs.find((t) => t.tabId === eTabId).dirty) {
  throw new Error(`#13-1 CRITICAL FAILURE: 2nd Ctrl+S left Tab E stuck dirty (dot=${eHasDirtyDot}, hostDirty=${hostTabs.find((t) => t.tabId === eTabId).dirty})!`);
}

// --- CHECK #13-2 (Late `sharedbufferreceived` / `desktop-tab-bytes` MUST NOT bump `tabLoadGeneration` or hijack `selectedTabId`/`mountedTabId`) ---
diskFiles.set('C:\\Docs\\ColdTabF.xlsx', { cells: { '0:0:0': 'STALE_SHARED_BUF_OF_F' } });
const fTabId = nextTabId++;
hostTabs.push({
  tabId: fTabId,
  title: 'ColdTabF.xlsx',
  filePath: 'C:\\Docs\\ColdTabF.xlsx',
  format: 'xlsx',
  formatBadge: 'XLSX',
  dirty: false,
  requiresSaveAs: false,
});
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tabs-changed',
  payload: { tabs: structuredClone(hostTabs), activeTabId: eTabId },
});
await sleep(10);

// 1. User clicks ColdTabF -> Rust replies `{ activeTabId: fTabId, delivery: 'shared-buffer' }` (SharedBuffer event not delivered yet!)
forceSharedBufferSwitchForTab = fTabId;
const fTabBtn = elements.get('rs-doc-tabs').children.find((b) => b.dataset.tabId === String(fTabId));
fTabBtn.click();
await sleep(25);

// 2. BEFORE ColdTabF's `sharedbufferreceived` arrives, user clicks already-loaded `Tab E` (intercepting `tab.switch(eTabId)` in flight!)
pendingSwitchResolver = 'intercept';
const eTabBtn = elements.get('rs-doc-tabs').children.find((b) => b.dataset.tabId === String(eTabId));
eTabBtn.click();
await sleep(15);
if (typeof pendingSwitchResolver !== 'function') {
  throw new Error('Expected tab.switch(eTabId) in flight');
}

// 3. NOW ColdTabF's late `sharedbufferreceived` fires while `switchToTab(eTabId)` is awaiting IPC!
const lateBufBytes = Buffer.from(JSON.stringify({ cells: { '0:0:0': 'STALE_SHARED_BUF_OF_F' } }), 'utf8');
const lateArrayBuf = lateBufBytes.buffer.slice(lateBufBytes.byteOffset, lateBufBytes.byteOffset + lateBufBytes.byteLength);
for (const fn of (webviewListeners.get('sharedbufferreceived') || [])) {
  await fn({
    additionalData: JSON.stringify({ transferId: 'tr-stale-f', tabId: fTabId, byteLength: lateArrayBuf.byteLength }),
    getBuffer: () => lateArrayBuf,
  });
}
// Now complete `tab.switch(eTabId)`:
const completeSwitchToE = pendingSwitchResolver;
pendingSwitchResolver = null;
completeSwitchToE();
await sleep(30);

const diagAfterRace = win.__rsGetMultiTabDiagnostics();
if (releasedSharedBuffers < 1 || !ackedTransferIds.includes('tr-stale-f')) {
  throw new Error('#13-2 FAILURE: Stale SharedBuffer must still be released and ACKed immediately');
}
if (
  diagAfterRace.selectedTabId !== eTabId ||
  diagAfterRace.mountedTabId !== eTabId ||
  rsHost.backend.cells.get('0:0:0') === 'STALE_SHARED_BUF_OF_F'
) {
  throw new Error(`#13-2 CRITICAL SPLIT-BRAIN: Late sharedbufferreceived(F) hijacked switchToTab(E)! diag=${JSON.stringify(diagAfterRace)}`);
}

// Close ColdTabF and fire a late `desktop-tab-bytes(fTabId)` -> must NOT resurrect closed tab!
const fCloseBtn = elements.get('rs-doc-tabs').children.find((b) => b.dataset.tabId === String(fTabId))
  .children.find((c) => c.className === 'rs-tab-close');
fCloseBtn.click();
elements.get('btn-confirm-accept').click();
await sleep(25);
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tab-bytes',
  payload: { tabId: fTabId, xlsxBase64: encodeWorkbookCells({ '0:0:0': 'GHOST_CLOSED_F' }) },
});
await sleep(20);
if (win.__rsGetMultiTabDiagnostics().mountedTabId !== eTabId || rsHost.backend.cells.get('0:0:0') === 'GHOST_CLOSED_F') {
  throw new Error('#13-2 FAILURE: Late desktop-tab-bytes resurrected a closed tab!');
}

// Verify `handleOpenDialog` with `delivery: 'inline-base64'` hydrates and mounts the opened tab cleanly!
rsHost.dispatchEvent({ type: 'rs-host-action', detail: { action: 'open-file' }, preventDefault() {} });
await sleep(35);
if (rsHost.backend.cells.get('0:0:0') !== 'OPENED_VIA_DIALOG_INLINE') {
  throw new Error(`#13-2 handleOpenDialog inline-base64 failed, got ${rsHost.backend.cells?.get?.('0:0:0')}`);
}

// --- CHECK N-1, N-2, C-2, C-3 (Modal shortcut blocking, focus return, pointer cancel on blur) ---
const tabsBeforeModalKey = hostTabs.length;
const printDlg = elements.get('rs-print-dialog');
printDlg.showModal();
// Pressing Ctrl+N while `<dialog open>` MUST NOT create a new tab!
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'n', preventDefault() {} });
await sleep(20);
if (hostTabs.length !== tabsBeforeModalKey) {
  throw new Error('N-2 FAILURE: Global Ctrl+N fired while <dialog open> was active!');
}
const focusBeforeClose = rsHost.focusCount + mirrorEl.focusCount;
printDlg.close();
await sleep(10);
if (rsHost.focusCount + mirrorEl.focusCount <= focusBeforeClose) {
  throw new Error('N-1 / C-2 FAILURE: Closing <dialog> did not return keyboard focus to the spreadsheet grid!');
}

win.__rsHostSetFocused(false);
if (pointerCancelCalls < 1) {
  throw new Error('C-3 FAILURE: Window blur (__rsHostSetFocused(false)) must cancel active pointer drag interactions!');
}

console.log('ALL_DESKTOP_AUDIT_A3_A6_B7_B9_UX_OK');
"#;

    let workspace = PersistentTestDir::new("desktop-bridge-audit-vm");
    let harness_path = workspace.path().join("audit_bridge_harness.mjs");
    fs::write(&harness_path, harness).expect("write Node audit harness script");

    let out = Command::new("node")
        .arg(&harness_path)
        .arg(&js_path)
        .output()
        .expect("run Node audit regression harness");

    assert!(
        out.status.success(),
        "Node audit harness failed:\nSTDOUT: {}\nSTDERR: {}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(
        String::from_utf8_lossy(&out.stdout).contains("ALL_DESKTOP_AUDIT_A3_A6_B7_B9_UX_OK")
    );
}
