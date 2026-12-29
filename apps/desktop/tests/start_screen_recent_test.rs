//! Integration tests for `R3` 0-Tab Start Screen, Persistent `recent-files.json` (`MAX_RECENT_FILES = 15`),
//! `file.listRecent` / `file.openRecent` / `file.removeRecent`, and last-tab close returning `"no-tabs"`.

use std::fs;
use std::path::PathBuf;
use std::time::{Duration, Instant};

use rspreadsheet_desktop::document_manager::{DocumentManager, MAX_RECENT_FILES, TabId};
use rspreadsheet_desktop::ipc_router::{
    HostSideEffect, IpcRequest, IpcRouter, STAGED_PAYLOAD_TTL,
};
use rspreadsheet_model::{CellValue, ColId, RowId, SheetId, SheetStore, Workbook};
use rspreadsheet_xlsx::{EmptyFormulaSource, write_xlsx_bytes};
use serde_json::{Value, json};

struct PersistentTestDir(PathBuf);

impl PersistentTestDir {
    fn new(tag: &str) -> Self {
        let base = std::env::current_dir()
            .expect("cwd")
            .join("target")
            .join("desktop-test-appdata")
            .join(format!("{tag}-{}", std::process::id()));
        if base.exists() {
            let _ = fs::remove_dir_all(&base);
        }
        fs::create_dir_all(&base).expect("create test dir");
        Self(base)
    }

    fn path(&self) -> &std::path::Path {
        &self.0
    }
}

impl Drop for PersistentTestDir {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.0);
    }
}

fn sample_xlsx_bytes(label: &str) -> Vec<u8> {
    let mut wb = Workbook::empty();
    let sid = wb.strings.intern(label);
    let mut sheet = SheetStore::new(SheetId(0), "Trang tính 1");
    sheet.set_value(RowId(0), ColId(0), CellValue::Text(sid));
    let _ = wb.push_sheet(sheet);
    write_xlsx_bytes(&wb, &EmptyFormulaSource).expect("encode sample xlsx")
}

#[test]
fn cold_startup_zero_tabs_recent_persistence_15_cap_missing_prune_and_last_tab_close() {
    let workspace = PersistentTestDir::new("r3-start-screen-recent");
    let app_data = workspace.path().join("AppData");
    let files_dir = workspace.path().join("Workbooks");
    fs::create_dir_all(&files_dir).unwrap();

    // 1. Cold startup without `create_blank_tab`: 0 tabs, `activeTabId == null`, `recentFiles == []`
    let mut router = IpcRouter::new(&app_data, None, false).unwrap();
    assert_eq!(router.docs.tab_count(), 0);
    assert!(router.docs.active_tab_id().is_none());

    let env_resp = router
        .dispatch(IpcRequest {
            request_id: "env-0".to_string(),
            method: "app.getEnv".to_string(),
            params: json!({}),
        })
        .immediate_response
        .unwrap()
        .result
        .unwrap();
    assert_eq!(env_resp["tabs"].as_array().unwrap().len(), 0);
    assert!(env_resp["activeTabId"].is_null());
    assert_eq!(env_resp["recentFiles"].as_array().unwrap().len(), 0);

    // 2. Open 17 distinct `.xlsx` files -> `recent-files.json` retains the newest 15 (`MAX_RECENT_FILES`)
    let mut paths = Vec::new();
    for idx in 1..=17 {
        let p = files_dir.join(format!("BaoCao_{idx:02}.xlsx"));
        fs::write(&p, sample_xlsx_bytes(&format!("FILE_{idx}"))).unwrap();
        let _ = router.docs.open_file(&p).unwrap();
        paths.push(p);
    }
    assert_eq!(router.docs.list_recent_files().len(), MAX_RECENT_FILES);
    assert_eq!(router.docs.list_recent_files()[0].title, "BaoCao_17.xlsx");
    assert_eq!(
        router.docs.list_recent_files()[MAX_RECENT_FILES - 1].title,
        "BaoCao_03.xlsx"
    );

    // Case-insensitive re-open on Windows moves existing entry to index 0 without duplicating
    if cfg!(windows) {
        let upper_variant = PathBuf::from(paths[4].to_string_lossy().to_uppercase());
        let _ = router.docs.open_file(&upper_variant).unwrap();
        assert_eq!(router.docs.list_recent_files().len(), MAX_RECENT_FILES);
        assert!(
            router.docs.list_recent_files()[0]
                .title
                .eq_ignore_ascii_case("BaoCao_05.xlsx")
        );
    }

    // 3. Reload a fresh `DocumentManager` from `app_data` -> `recent-files.json` survives restart!
    drop(router);
    let reloaded_docs = DocumentManager::new(&app_data).unwrap();
    assert_eq!(reloaded_docs.tab_count(), 0);
    assert_eq!(reloaded_docs.list_recent_files().len(), MAX_RECENT_FILES);
    drop(reloaded_docs);

    // 4. `file.removeRecent` + `file.openRecent` on a deleted disk file returns `RECENT_FILE_MISSING`
    //    and auto-prunes the stale path from `recent-files.json`.
    let mut router2 = IpcRouter::new(&app_data, None, false).unwrap();
    let rm_target = paths[15].to_string_lossy().into_owned(); // BaoCao_16.xlsx
    let rm_res = router2
        .dispatch(IpcRequest {
            request_id: "rm-1".to_string(),
            method: "file.removeRecent".to_string(),
            params: json!({ "path": rm_target }),
        })
        .immediate_response
        .unwrap()
        .result
        .unwrap();
    assert_eq!(rm_res["recentFiles"].as_array().unwrap().len(), MAX_RECENT_FILES - 1);

    let deleted_target = &paths[16]; // BaoCao_17.xlsx
    fs::remove_file(deleted_target).unwrap();
    let missing_resp = router2
        .dispatch(IpcRequest {
            request_id: "open-missing".to_string(),
            method: "file.openRecent".to_string(),
            params: json!({ "path": deleted_target.to_string_lossy() }),
        })
        .immediate_response
        .unwrap();
    assert!(!missing_resp.ok);
    let err_obj = missing_resp.error.unwrap();
    assert_eq!(err_obj.code, "RECENT_FILE_MISSING");
    let pruned_list: &Vec<Value> = err_obj.details.as_ref().unwrap()["recentFiles"]
        .as_array()
        .unwrap();
    assert_eq!(pruned_list.len(), MAX_RECENT_FILES - 2);

    // 5. `file.openRecent` on an existing file opens Tab 1, and `tab.close` on that sole tab
    //    returns `delivery == "no-tabs"` + `activeTabId == null` + empty window title!
    let valid_target = &paths[10]; // BaoCao_11.xlsx
    let opened_resp = router2
        .dispatch(IpcRequest {
            request_id: "open-ok".to_string(),
            method: "file.openRecent".to_string(),
            params: json!({ "path": valid_target.to_string_lossy() }),
        })
        .immediate_response
        .unwrap()
        .result
        .unwrap();
    let sole_tid = opened_resp["activeTabId"].as_u64().unwrap();
    assert_eq!(opened_resp["tabs"].as_array().unwrap().len(), 1);

    let close_sole = router2.dispatch(IpcRequest {
        request_id: "close-sole".to_string(),
        method: "tab.close".to_string(),
        params: json!({
            "tabId": sole_tid,
            "discardRecovery": true,
            "clientCreatesBlankSession": true,
        }),
    });
    assert!(matches!(
        close_sole.side_effect,
        Some(HostSideEffect::UpdateWindowTitle { ref title }) if title.is_empty()
    ));
    let close_body = close_sole.immediate_response.unwrap().result.unwrap();
    assert_eq!(close_body["delivery"], "no-tabs");
    assert!(close_body["activeTabId"].is_null());
    assert_eq!(close_body["tabs"].as_array().unwrap().len(), 0);
}

#[test]
fn staged_client_payload_ttl_reaps_orphaned_uploads_after_60s() {
    let workspace = PersistentTestDir::new("pr112-staged-payload-ttl");
    let app_data = workspace.path().join("AppData");
    let out_dir = workspace.path().join("Saved");
    fs::create_dir_all(&out_dir).unwrap();
    let mut router = IpcRouter::new(&app_data, None, false).unwrap();
    let tid = router.docs.create_blank_tab(None).unwrap().info.tab_id;
    let staged_bytes = sample_xlsx_bytes("STAGED_PAYLOAD_MARKER");

    router
        .stage_client_payload(TabId(tid), Some(1), staged_bytes.clone())
        .unwrap();
    assert_eq!(router.reap_expired_staged_payloads(Instant::now()), 0);

    let after_ttl = Instant::now() + STAGED_PAYLOAD_TTL + Duration::from_secs(1);
    assert_eq!(router.reap_expired_staged_payloads(after_ttl), 1);
    assert_eq!(router.reap_expired_staged_payloads(after_ttl), 0);

    // Saving with `useStagedPayload: true` after TTL eviction falls back to the blank tab bytes
    // (confirming the expired `staged_bytes` buffer was genuinely dropped from memory).
    let dest = out_dir.join("after_reap.xlsx");
    let save_resp = router
        .dispatch(IpcRequest {
            request_id: "save-after-reap".to_string(),
            method: "file.saveAs".to_string(),
            params: json!({
                "tabId": tid,
                "path": dest.to_string_lossy(),
                "useStagedPayload": true,
                "snapshotSeq": 2
            }),
        })
        .immediate_response
        .unwrap();
    assert!(save_resp.ok);
    let written = fs::read(&dest).unwrap();
    assert_ne!(written, staged_bytes);
}

#[test]
fn author_vietqr_napas247_emvco_payload_crc16_and_offline_svg_have_zero_branch_or_swift() {
    use rspreadsheet_desktop::lan_server::{
        build_author_vietqr_payload, crc16_ccitt_false, generate_author_vietqr_svg,
    };

    // Standard EMVCo check vector: CRC-16/CCITT-FALSE("123456789") == 0x29B1
    assert_eq!(crc16_ccitt_false(b"123456789"), 0x29B1);

    let payload = build_author_vietqr_payload();
    assert!(payload.starts_with("000201010211"));
    assert!(payload.contains("0010A000000727"));
    assert!(payload.contains("0006970415"));
    assert!(payload.contains("0112106875866606"));
    assert!(payload.contains("0208QRIBFTTA"));
    assert!(payload.contains("53037045802VN6304"));
    assert_eq!(payload.len(), 93);

    // Recomputing CRC over prefix (`..89`) must match the trailing 4 uppercase hex digits (`89..93`).
    let expected_crc = format!("{:04X}", crc16_ccitt_false(&payload.as_bytes()[..89]));
    assert_eq!(&payload[89..], expected_crc);

    let upper = payload.to_ascii_uppercase();
    for forbidden in ["SWIFT", "ICBV", "BRANCH", "HANOI", "HCM", "SAIGON"] {
        assert!(!upper.contains(forbidden), "payload must not contain {forbidden}");
    }

    let svg = generate_author_vietqr_svg().expect("offline VietQR SVG");
    assert!(svg.starts_with("<svg ") && svg.ends_with("</svg>"));
    assert!(svg.contains("aria-label=\"VietQR NAPAS 247\""));
}
