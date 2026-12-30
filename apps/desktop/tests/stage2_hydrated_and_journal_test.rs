//! Stage 2 regression tests for Desktop `RSWB\x01` hydrated open/save, unpinned disk `.xlsx` tabs,
//! binary payload staging (`/__ipc/stage-payload`), and `< 1 ms` incremental crash-recovery delta journals.

use std::fs;
use std::path::PathBuf;

use http::{HeaderMap, HeaderValue, Method, StatusCode};
use rspreadsheet_desktop::document_manager::{
    DocumentError, TabId, prepare_file_for_open_hydrated,
};
use rspreadsheet_desktop::ipc_router::{HostSideEffect, IpcRequest, IpcRouter};
use rspreadsheet_desktop::webview_host::{
    BINARY_STAGE_PAYLOAD_PATH, UiAssetRoots, IPC_TOKEN_HEADER, build_binary_stage_payload_http_response,
    is_binary_stage_payload_uri, validate_binary_ipc_payload_header,
    validate_binary_ipc_payload_request, validate_binary_recovery_request_with_seq,
};
use rspreadsheet_model::{CellCoord, CellValue, FormulaId, StyleId, Workbook};
use rspreadsheet_xlsx::{
    DeferredFormula, EmptyFormulaSource, LoadOptions, RSWB_MAGIC, decode_hydrated_xlsx_bundle,
    encode_hydrated_xlsx_bundle, read_xlsx_bytes, write_xlsx_bytes,
};
use serde_json::json;

fn make_scoped_test_dir(tag: &str) -> PathBuf {
    let mut nonce = [0u8; 4];
    let _ = getrandom::fill(&mut nonce);
    let id = u32::from_le_bytes(nonce);
    let base = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("..")
        .join("..")
        .join("target")
        .join("desktop-test-appdata")
        .join(format!("stage2-{tag}-{}-{id:08x}", std::process::id()));
    fs::create_dir_all(&base).expect("create scoped test dir");
    base
}

fn build_sample_xlsx_with_formula() -> Vec<u8> {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("Tổng hợp").expect("add sheet");
    let label_sid = wb.strings.intern("Doanh thu Q4");
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        let (r0, c0) = sheet.ensure_cell_ids(0, 0).unwrap();
        let (r1, _) = sheet.ensure_cell_ids(1, 0).unwrap();
        let (r2, _) = sheet.ensure_cell_ids(2, 0).unwrap();
        sheet.set_cell(r0, c0, CellValue::Number(125.5), None, StyleId::DEFAULT);
        sheet.set_cell(r1, c0, CellValue::Number(274.5), None, StyleId::DEFAULT);
        sheet.set_cell(r2, c0, CellValue::Text(label_sid), None, StyleId::DEFAULT);
    }
    write_xlsx_bytes(&wb, &EmptyFormulaSource).expect("serialize sample xlsx")
}

#[test]
fn hydrated_open_delivers_rswb_and_staged_rswb_save_persists_valid_xlsx() {
    let root = make_scoped_test_dir("hydrated-rswb");
    let app_data = root.join("AppData").join("RSpreadsheet");
    let work_dir = root.join("workbooks");
    fs::create_dir_all(&work_dir).unwrap();

    let src_xlsx_bytes = build_sample_xlsx_with_formula();
    let src_path = work_dir.join("bao-cao-80mb-sim.xlsx");
    fs::write(&src_path, &src_xlsx_bytes).unwrap();

    let prepared = prepare_file_for_open_hydrated(&src_path).expect("hydrated open");
    let mut router = IpcRouter::new(&app_data, None, true).expect("init router");
    let opened = router.docs.commit_prepared_file(prepared, false);

    assert!(
        opened.transfer_xlsx_bytes.starts_with(&RSWB_MAGIC),
        "hydrated open must deliver flat RSWB\\x01 bytes instead of compressed ZIP"
    );
    assert_eq!(
        opened.info.byte_length,
        src_xlsx_bytes.len(),
        "tab metadata must report the on-disk .xlsx byte length even when cached_xlsx_bytes is unpinned"
    );

    let (decoded_wb, _, _) =
        decode_hydrated_xlsx_bundle(&opened.transfer_xlsx_bytes).expect("decode RSWB");
    assert_eq!(
        decoded_wb.sheets[0].get_value_at(0, 0),
        CellValue::Number(125.5)
    );

    // Stage an edited RSWB\x01 payload via `/__ipc/stage-payload` (0 Base64!) and save with `file.saveAs`.
    let uri = format!(
        "rspreadsheet://localhost{BINARY_STAGE_PAYLOAD_PATH}?tabId={}&seq=1",
        opened.info.tab_id
    );
    assert!(is_binary_stage_payload_uri(&uri));

    let mut headers = HeaderMap::new();
    headers.insert(
        IPC_TOKEN_HEADER,
        HeaderValue::from_str(router.ipc_token()).unwrap(),
    );
    let (validated_tid, validated_seq) = validate_binary_ipc_payload_request(
        &Method::POST,
        &uri,
        &headers,
        router.ipc_token(),
        &opened.transfer_xlsx_bytes,
    )
    .expect("validate stage-payload request");
    assert_eq!(validated_tid, TabId(opened.info.tab_id));
    assert_eq!(validated_seq, Some(1));

    // P-B1: Verified `RSWB\x01` bundles > 128 MiB (up to 768 MiB) must pass binary IPC validation,
    // while non-RSWB raw `.xlsx` payloads > 128 MiB must still be rejected with 413 PAYLOAD_TOO_LARGE!
    assert_eq!(
        validate_binary_ipc_payload_header(
            &Method::POST,
            &uri,
            &headers,
            router.ipc_token(),
            &RSWB_MAGIC,
            240 * 1024 * 1024,
        ),
        Ok((TabId(opened.info.tab_id), Some(1)))
    );
    assert_eq!(
        validate_binary_ipc_payload_header(
            &Method::POST,
            &uri,
            &headers,
            router.ipc_token(),
            &RSWB_MAGIC,
            768 * 1024 * 1024 + 1,
        )
        .unwrap_err()
        .0,
        StatusCode::PAYLOAD_TOO_LARGE
    );
    assert_eq!(
        validate_binary_ipc_payload_header(
            &Method::POST,
            &uri,
            &headers,
            router.ipc_token(),
            b"PK\x03\x04",
            200 * 1024 * 1024,
        )
        .unwrap_err()
        .0,
        StatusCode::PAYLOAD_TOO_LARGE
    );
    assert_eq!(
        validate_binary_recovery_request_with_seq(
            &Method::POST,
            &uri,
            &headers,
            router.ipc_token(),
            200 * 1024 * 1024,
        )
        .unwrap_err()
        .0,
        StatusCode::PAYLOAD_TOO_LARGE
    );

    let mut edited_wb = decoded_wb;
    let sheet_id = edited_wb.sheets[0].id;
    let (r3, c0) = edited_wb.sheets[0].ensure_cell_ids(3, 0).unwrap();
    edited_wb.sheets[0].set_cell(
        r3,
        c0,
        CellValue::Number(400.0),
        Some(FormulaId(1)),
        StyleId::DEFAULT,
    );
    let deferred = vec![DeferredFormula {
        coord: CellCoord {
            sheet: sheet_id,
            row: r3,
            col: c0,
        },
        formula_id: FormulaId(1),
        raw_xml_formula: "SUM(A1:A2)".to_string(),
        formula: "SUM(A1:A2)".to_string(),
        is_dynamic_array: false,
        array_ref: None,
        shared_group_index: None,
        needs_recalc: false,
    }];
    let edited_rswb = encode_hydrated_xlsx_bundle(&edited_wb, &deferred, None);

    let stage_resp = build_binary_stage_payload_http_response(
        &mut router,
        validated_tid,
        validated_seq,
        edited_rswb,
    );
    assert_eq!(stage_resp.status(), StatusCode::OK);

    let saved_dest = work_dir.join("da-luu-tu-rswb.xlsx");
    let save_out = router.dispatch(IpcRequest {
        request_id: "save-rswb-1".to_string(),
        method: "file.saveAs".to_string(),
        params: json!({
            "tabId": opened.info.tab_id,
            "path": saved_dest.to_string_lossy(),
            "useStagedPayload": true,
            "snapshotSeq": 1,
        }),
    });
    let resp = save_out.immediate_response.expect("immediate save response");
    assert!(resp.ok, "RSWB save failed: {:?}", resp.error);

    let persisted_bytes = fs::read(&saved_dest).expect("read saved .xlsx");
    assert!(
        persisted_bytes.starts_with(b"PK\x03\x04"),
        "saved output on disk must be a valid OpenXML .xlsx ZIP archive"
    );
    let (reloaded_wb, reloaded_formulas) =
        read_xlsx_bytes(&persisted_bytes, &LoadOptions::default()).expect("parse saved .xlsx");
    assert_eq!(
        reloaded_wb.sheets[0].get_value_at(3, 0),
        CellValue::Number(400.0)
    );
    assert_eq!(reloaded_formulas.len(), 1);
    assert_eq!(reloaded_formulas[0].formula, "SUM(A1:A2)");

    drop(router);
    let _ = fs::remove_dir_all(&root);
}
#[test]
fn incremental_journal_recovery_skips_80mb_xlsx_copy_and_detects_crc32_tampering() {
    let root = make_scoped_test_dir("journal-recovery");
    let app_data = root.join("AppData").join("RSpreadsheet");
    let work_dir = root.join("workbooks");
    fs::create_dir_all(&work_dir).unwrap();

    let orig_path = work_dir.join("so-cai.xlsx");
    fs::write(&orig_path, build_sample_xlsx_with_formula()).unwrap();

    let crashed_tab_id: u64;
    let untitled_tab_id: u64;
    {
        let mut router = IpcRouter::new(&app_data, None, false).expect("init router 1");
        let opened = router.docs.open_file(&orig_path).expect("open disk xlsx");
        crashed_tab_id = opened.info.tab_id;

        // Append two incremental journal batches to the disk-backed `.xlsx` tab.
        let append1 = router.dispatch(IpcRequest {
            request_id: "j1".to_string(),
            method: "recovery.appendJournal".to_string(),
            params: json!({
                "tabId": crashed_tab_id,
                "snapshotSeq": 1,
                "activeSheetIndex": 0,
                "ops": [
                    { "m": "set_cell_input", "a": [0, 0, 1, "Đã sửa ô B1", 1700000001u64] }
                ]
            }),
        });
        assert!(append1.immediate_response.unwrap().ok);

        let append2 = router.dispatch(IpcRequest {
            request_id: "j2".to_string(),
            method: "recovery.appendJournal".to_string(),
            params: json!({
                "tabId": crashed_tab_id,
                "snapshotSeq": 2,
                "activeSheetIndex": 0,
                "ops": [
                    { "m": "set_cell_input", "a": [0, 1, 1, "=A1+A2", 1700000002u64] }
                ]
            }),
        });
        assert!(append2.immediate_response.unwrap().ok);

        // Also test untitled tab incremental journal recovery (writes tiny base .recovery.xlsx + .recovery.journal).
        let blank = router.docs.create_blank_tab(None).expect("create blank");
        untitled_tab_id = blank.info.tab_id;
        let append_blank = router.dispatch(IpcRequest {
            request_id: "j3".to_string(),
            method: "recovery.appendJournal".to_string(),
            params: json!({
                "tabId": untitled_tab_id,
                "snapshotSeq": 1,
                "activeSheetIndex": 0,
                "ops": [
                    { "m": "set_cell_input", "a": [0, 0, 0, "chưa lưu", 1700000003u64] }
                ]
            }),
        });
        assert!(append_blank.immediate_response.unwrap().ok);

        router.drain_pending_recovery_writes();
        // Watchdog / close flush must preserve journal recovery without writing `tab-<crashed>.recovery.xlsx`!
        assert_eq!(router.docs.flush_dirty_tabs_recovery(), 2);

        let rec_dir = router.docs.recovery_dir();
        assert!(
            !rec_dir
                .join(format!("tab-{crashed_tab_id}.recovery.xlsx"))
                .exists(),
            "disk-backed .xlsx tab MUST NOT duplicate an 80 MB .recovery.xlsx file on disk!"
        );
        assert!(
            rec_dir
                .join(format!("tab-{crashed_tab_id}.recovery.journal"))
                .is_file(),
            "incremental .recovery.journal must exist on disk"
        );
        assert!(
            rec_dir
                .join(format!("tab-{untitled_tab_id}.recovery.xlsx"))
                .is_file(),
            "untitled tab must persist its 3 KB base .recovery.xlsx alongside .recovery.journal"
        );
    }

    // Relaunch fresh `IpcRouter`: verify both sessions are listed and restore with full `journalOps`.
    {
        let mut router2 = IpcRouter::new(&app_data, None, false).expect("init router 2");
        let sessions = router2
            .docs
            .list_recoverable_sessions()
            .expect("list recoverable");
        assert_eq!(sessions.len(), 2);

        let restore_disk = router2.dispatch(IpcRequest {
            request_id: "rest-1".to_string(),
            method: "recovery.restore".to_string(),
            params: json!({ "tabId": crashed_tab_id }),
        });
        let body = restore_disk
            .immediate_response
            .unwrap()
            .result
            .expect("restore result");
        let ops = body["journalOps"].as_array().expect("journalOps array");
        assert_eq!(ops.len(), 2);
        assert_eq!(ops[0]["a"][3], "Đã sửa ô B1");
        assert_eq!(ops[1]["a"][3], "=A1+A2");

        // Tamper with the untitled session's `.recovery.journal` byte and verify CRC-32 rejection!
        let untitled_journal = router2
            .docs
            .recovery_dir()
            .join(format!("tab-{untitled_tab_id}.recovery.journal"));
        let mut raw_j = fs::read(&untitled_journal).unwrap();
        raw_j[2] ^= 0xFF;
        fs::write(&untitled_journal, &raw_j).unwrap();

        let err = router2
            .docs
            .restore_recovery_session(TabId(untitled_tab_id))
            .expect_err("tampered journal must be rejected");
        assert!(
            matches!(err, DocumentError::CorruptRecovery { .. }),
            "expected CorruptRecovery on journal CRC-32 mismatch, got {err:?}"
        );
    }

    // B-L5: If `orig_path` is modified outside the app after a crash, `base_is_original_path`
    // detects the `source_byte_len` / `source_mtime_ms` mismatch instead of replaying stale ops!
    let ext_mod_tab_id: u64;
    {
        let app_data_ext = root.join("AppDataExt").join("RSpreadsheet");
        let mut router_ext = IpcRouter::new(&app_data_ext, None, false).expect("init router ext");
        let opened = router_ext.docs.open_file(&orig_path).expect("open orig");
        ext_mod_tab_id = opened.info.tab_id;
        let append = router_ext.dispatch(IpcRequest {
            request_id: "j-ext".to_string(),
            method: "recovery.appendJournal".to_string(),
            params: json!({
                "tabId": ext_mod_tab_id,
                "snapshotSeq": 1,
                "activeSheetIndex": 0,
                "ops": [
                    { "m": "set_cell_input", "a": [0, 0, 0, "sửa trước khi đổi file ngoài", 1700000099u64] }
                ]
            }),
        });
        assert!(append.immediate_response.unwrap().ok);
        router_ext.drain_pending_recovery_writes();

        // Modify `orig_path` outside the app (changing its byte length)
        let mut bigger_wb = Workbook::empty();
        let sid = bigger_wb.add_sheet("Khác").unwrap();
        let (r0, c0) = bigger_wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 0).unwrap();
        bigger_wb.sheet_mut(sid).unwrap().set_cell(
            r0,
            c0,
            CellValue::Number(999_999.0),
            None,
            StyleId::DEFAULT,
        );
        for row in 1..40 {
            let (rid, cid) = bigger_wb.sheet_mut(sid).unwrap().ensure_cell_ids(row, 0).unwrap();
            bigger_wb.sheet_mut(sid).unwrap().set_cell(
                rid,
                cid,
                CellValue::Number(f64::from(row)),
                None,
                StyleId::DEFAULT,
            );
        }
        fs::write(
            &orig_path,
            write_xlsx_bytes(&bigger_wb, &EmptyFormulaSource).unwrap(),
        )
        .unwrap();

        let mut router_relaunch =
            IpcRouter::new(&app_data_ext, None, false).expect("relaunch router ext");
        let ext_sessions = router_relaunch.docs.list_recoverable_sessions().unwrap();
        assert_eq!(
            ext_sessions.len(),
            1,
            "B-L5 / B9: session whose original file changed on disk must NOT vanish silently"
        );
        assert!(
            ext_sessions[0].source_changed_on_disk,
            "B-L5 / B9: manifest must flag source_changed_on_disk = true instead of clean in-place replay"
        );
        let restored_draft = router_relaunch
            .docs
            .restore_recovery_session(TabId(ext_mod_tab_id))
            .expect("conflicted session restores safely as untitled Save-As draft");
        assert!(
            restored_draft.info.file_path.is_none() && restored_draft.info.requires_save_as,
            "B-L5 / B9: conflicted session must detach from original file path and require Save As"
        );
    }

    let _ = fs::remove_dir_all(&root);
}

#[test]
fn multitab_ipc_zero_reload_switch_background_close_active_close_and_hydrated_cold_switch() {
    let root = make_scoped_test_dir("multitab-zero-reload");
    let app_data = root.join("AppData").join("RSpreadsheet");
    let work_dir = root.join("workbooks");
    fs::create_dir_all(&work_dir).unwrap();

    let f1_path = work_dir.join("bang-tinh-1.xlsx");
    let f2_path = work_dir.join("don-hang-88mb-sim.xlsx");
    let f3_path = work_dir.join("cold-tab.xlsx");
    let xlsx_bytes = build_sample_xlsx_with_formula();
    fs::write(&f1_path, &xlsx_bytes).unwrap();
    fs::write(&f2_path, &xlsx_bytes).unwrap();
    fs::write(&f3_path, &xlsx_bytes).unwrap();

    let mut router = IpcRouter::new(&app_data, None, true).expect("init router");
    let t1 = router
        .docs
        .commit_prepared_file(prepare_file_for_open_hydrated(&f1_path).unwrap(), false)
        .info
        .tab_id;
    let t2 = router
        .docs
        .commit_prepared_file(prepare_file_for_open_hydrated(&f2_path).unwrap(), false)
        .info
        .tab_id;

    // `tab.new` with `clientCreatesBlankSession: true` must return `"client-blank"` (`0` SharedBuffer!)
    let new_out = router.dispatch(IpcRequest {
        request_id: "mt-new".to_string(),
        method: "tab.new".to_string(),
        params: json!({ "clientCreatesBlankSession": true }),
    });
    assert!(matches!(
        new_out.side_effect,
        Some(HostSideEffect::UpdateWindowTitle { .. })
    ));
    let new_body = new_out.immediate_response.unwrap().result.unwrap();
    assert_eq!(new_body["delivery"], "client-blank");
    let t3 = new_body["activeTabId"].as_u64().unwrap();

    // Remove `f1_path` and `f2_path` from disk! Any accidental disk reload during `tab.switch` or
    // `tab.close` on already-loaded tabs would immediately fail with `FILE_IO_ERROR`!
    fs::remove_file(&f1_path).unwrap();
    fs::remove_file(&f2_path).unwrap();

    // 1. Switch Tab 3 -> Tab 1 -> Tab 2 -> Tab 1 with `clientHasLiveSession: true`: 0 disk reads, 0 SharedBuffer!
    for target in [t1, t2, t1] {
        let sw = router.dispatch(IpcRequest {
            request_id: format!("sw-{target}"),
            method: "tab.switch".to_string(),
            params: json!({
                "tabId": target,
                "clientHasLiveSession": true,
            }),
        });
        assert!(
            matches!(sw.side_effect, Some(HostSideEffect::UpdateWindowTitle { .. })),
            "live tab switch must only update window title, never SendSharedBuffer"
        );
        let body = sw.immediate_response.unwrap().result.unwrap();
        assert_eq!(body["delivery"], "already-loaded");
        assert_eq!(body["activeTabId"], target);
        assert!(body.get("xlsxBase64").is_none());
    }

    // 2. Close background Tab 3 while viewing Tab 1 (`loadedTabIds: [t1, t2]`): 0 reload of Tab 1!
    let close_bg = router.dispatch(IpcRequest {
        request_id: "cl-bg".to_string(),
        method: "tab.close".to_string(),
        params: json!({
            "tabId": t3,
            "discardRecovery": true,
            "loadedTabIds": [t1, t2],
            "clientCreatesBlankSession": true,
        }),
    });
    let close_bg_body = close_bg.immediate_response.unwrap().result.unwrap();
    assert_eq!(close_bg_body["delivery"], "already-loaded");
    assert_eq!(close_bg_body["activeTabId"], t1);
    assert!(matches!(
        close_bg.side_effect,
        Some(HostSideEffect::UpdateWindowTitle { .. })
    ));

    // 3. Close currently active Tab 1 (`loadedTabIds: [t2]`): switches to surviving Tab 2 with 0 disk reload!
    let close_act = router.dispatch(IpcRequest {
        request_id: "cl-act".to_string(),
        method: "tab.close".to_string(),
        params: json!({
            "tabId": t1,
            "discardRecovery": true,
            "loadedTabIds": [t2],
            "clientCreatesBlankSession": true,
        }),
    });
    let close_act_body = close_act.immediate_response.unwrap().result.unwrap();
    assert_eq!(close_act_body["delivery"], "already-loaded");
    assert_eq!(close_act_body["activeTabId"], t2);

    // 4. Close the last remaining Tab 2: returns `"no-tabs"` (`0` open tabs -> Start Screen)!
    let close_last = router.dispatch(IpcRequest {
        request_id: "cl-last".to_string(),
        method: "tab.close".to_string(),
        params: json!({
            "tabId": t2,
            "discardRecovery": true,
            "loadedTabIds": [],
            "clientCreatesBlankSession": true,
        }),
    });
    let close_last_body = close_last.immediate_response.unwrap().result.unwrap();
    assert_eq!(close_last_body["delivery"], "no-tabs");
    assert!(close_last_body["activeTabId"].is_null());
    assert_eq!(close_last_body["tabs"].as_array().unwrap().len(), 0);
    assert!(matches!(
        close_last.side_effect,
        Some(HostSideEffect::UpdateWindowTitle { ref title }) if title.is_empty()
    ));

    // 5. Cold uncached tab switch (`clientHasLiveSession: false`) MUST deliver hydrated `RSWB\x01` via SharedBuffer!
    let t_cold = router.docs.open_file(&f3_path).unwrap().info.tab_id;
    let cold_sw = router.dispatch(IpcRequest {
        request_id: "sw-cold".to_string(),
        method: "tab.switch".to_string(),
        params: json!({
            "tabId": t_cold,
            "clientHasLiveSession": false,
        }),
    });
    let cold_body = cold_sw.immediate_response.unwrap().result.unwrap();
    assert_eq!(cold_body["delivery"], "shared-buffer");
    match cold_sw.side_effect {
        Some(HostSideEffect::SendSharedBuffer { bytes, .. }) => {
            assert!(
                bytes.starts_with(&RSWB_MAGIC),
                "cold uncached tab switch must hydrate RSWB\\x01 instead of raw .xlsx!"
            );
        }
        other => panic!("expected SendSharedBuffer with RSWB\\x01, got {other:?}"),
    }

    let _ = fs::remove_dir_all(&root);
}

#[test]
fn desktop_bridge_multitab_live_sessions_zero_reload_and_exact_wasm_free() {
    use std::process::Command;

    let roots = UiAssetRoots::discover().expect("discover UI assets");
    let js_path = roots.ui_dir.join("desktop-bridge.js");

    let harness = r#"
import fs from 'node:fs';
import vm from 'node:vm';

const bridgePath = process.argv[1];
let src = fs.readFileSync(bridgePath, 'utf8');

const enginePool = [];
let nextEngineId = 1;

src = src
  .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/core['"];?/, `
    const WasmBackendAdapter = class {
      constructor(opts = {}) {
        this.kind = 'wasm';
        this.locale = opts.localeId || 'vi-VN';
        this.rawEngine = new opts.wasmModule.WorkbookEngine(this.locale);
        this.isDisposed = false;
        this.contentVer = 1;
        this.journal = [];
      }
      async init() {}
      setLocale(loc) { this.locale = loc; }
      getContentVersion() { return this.contentVer; }
      getActiveSheetIndex() { return 0; }
      listSheets() { return [{ id: 0, index: 0, name: 'Sheet1', hidden: false }]; }
      getSheetViewFlags() { return { showGridlines: true, showFormulas: false }; }
      drainRecoveryJournal() { return { complete: true, ops: this.journal.splice(0) }; }
      resetRecoveryJournal() { this.journal.length = 0; }
      replayRecoveryJournal() {}
      async loadBytes(bytes) {
        this.rawEngine.loadedMarker = bytes[0] ?? 0;
        this.rawEngine.loadCalls += 1;
      }
      async loadSharedBufferChunks(buf, len, release) {
        const view = new Uint8Array(buf, 0, len);
        this.rawEngine.loadedMarker = view[0] ?? 0;
        this.rawEngine.loadCalls += 1;
        release();
      }
      async exportRswb() { return new Uint8Array([0x52, 0x53, 0x57, 0x42, 0x01, this.rawEngine.id]); }
      async saveXlsx() { return new Uint8Array([0x50, 0x4B, 0x03, 0x04, this.rawEngine.id]); }
      dispose() {
        if (this.isDisposed) return;
        this.isDisposed = true;
        this.rawEngine.free();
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
    WorkbookEngine: class MockRawEngine {
      constructor(locale) {
        this.id = __nextEngineId();
        this.locale = locale;
        this.loadedMarker = 0;
        this.loadCalls = 0;
        this.freeCount = 0;
        __recordEngine(this);
      }
      free() {
        this.freeCount += 1;
        if (this.freeCount > 1) {
          throw new Error('DOUBLE_FREE_DETECTED on WorkbookEngine #' + this.id);
        }
      }
    },
  })`);

const elements = new Map();
const winListeners = new Map();
const webviewListeners = new Map();

function makeEl(id, tag = 'div') {
  const elListeners = new Map();
  const attrs = new Map();
  const children = [];
  const node = {
    id,
    tagName: tag.toUpperCase(),
    hidden: false,
    disabled: false,
    open: false,
    value: '',
    checked: false,
    dataset: {},
    innerHTML: '',
    textContent: '',
    className: '',
    children,
    classList: { add() {}, remove() {}, contains() { return false; } },
    setAttribute: (k, v) => attrs.set(k, String(v)),
    getAttribute: (k) => attrs.get(k) ?? null,
    removeAttribute: (k) => attrs.delete(k),
    appendChild: (ch) => { children.push(ch); return ch; },
    append: (...chs) => { children.push(...chs); },
    querySelectorAll: () => [],
    scrollIntoView: () => {},
    focus: () => {},
    showModal: () => { node.open = true; },
    close: () => { node.open = false; },
    addEventListener: (ev, fn) => {
      if (!elListeners.has(ev)) elListeners.set(ev, []);
      elListeners.get(ev).push(fn);
    },
    dispatchEvent: (evObj) => {
      for (const fn of (elListeners.get(evObj.type) || [])) fn(evObj);
    },
    click: () => {
      for (const fn of (elListeners.get('click') || [])) fn({ preventDefault(){}, stopPropagation(){} });
    },
  };
  if (id) elements.set(id, node);
  return node;
}

for (const id of [
  'rs-host', 'rs-print-host', 'rs-doc-tabs', 'rs-toast',
  'rs-recovery-banner', 'rs-recovery-summary', 'rs-lan-recovery-banner', 'rs-lan-recovery-summary',
  'rs-lan-dialog', 'lan-inactive-panel', 'lan-active-panel',
  'lan-qr-box', 'lan-url-input', 'lan-pin-display', 'lan-peer-summary',
  'btn-share-lan', 'lan-btn-label', 'lan-live-dot',
  'rs-print-dialog', 'rs-print-preview-frame', 'rs-save-warning-dialog', 'save-warning-list',
  'btn-new-tab', 'btn-open-file', 'btn-save-file', 'btn-save-as',
  'btn-print-pdf', 'btn-toggle-theme', 'btn-lan-start', 'btn-lan-stop',
  'btn-export-pdf', 'btn-system-print', 'btn-recovery-restore', 'btn-recovery-discard',
  'rs-join-lan-dialog', 'form-join-lan', 'join-lan-error',
  'icon-theme-sun', 'icon-theme-moon', 'print-gridlines', 'print-headings'
]) makeEl(id);

const rsHost = elements.get('rs-host');
rsHost.setAttribute('locale', 'vi-VN');
let attachCalls = 0;
let liveViewState = { activeSheetIndex: 0, scrollX: 0, scrollY: 0, zoom: 1, sheetScrolls: {}, inputState: null };
rsHost.setAnimationsPaused = () => {};
rsHost.beginLoadingIndicator = () => {};
rsHost.updateLoadingProgress = () => {};
rsHost.endLoadingIndicator = () => {};
rsHost.loadSharedBufferChunks = async () => {
  throw new Error('el.loadSharedBufferChunks on shared element must NOT be called when per-tab WasmBackendAdapter is active!');
};
rsHost.captureViewState = () => structuredClone(liveViewState);
rsHost.attachBackend = (nextBackend, viewState) => {
  attachCalls += 1;
  rsHost.backend = nextBackend;
  liveViewState = viewState
    ? structuredClone(viewState)
    : { activeSheetIndex: 0, scrollX: 0, scrollY: 0, zoom: 1, sheetScrolls: {}, inputState: null };
};

let hostTabs = [
  { tabId: 1, title: 'Bảng tính 1.xlsx', formatBadge: 'XLSX', dirty: false },
];
let hostActiveTabId = 1;
let nextHostTabSeq = 2;
const rpcLog = [];

const webview = {
  addEventListener: (ev, fn) => {
    if (!webviewListeners.has(ev)) webviewListeners.set(ev, []);
    webviewListeners.get(ev).push(fn);
  },
  releaseBuffer: () => {},
};

const win = {
  location: { pathname: '/index.html', protocol: 'rspreadsheet:', host: 'localhost' },
  chrome: { webview },
  ipc: {
    postMessage: (raw) => {
      const req = JSON.parse(raw);
      rpcLog.push(req);
      queueMicrotask(() => {
        let result = {};
        if (req.method === 'app.getEnv') {
          result = {
            theme: 'light',
            ipcToken: 'tok-multitab',
            tabs: structuredClone(hostTabs),
            activeTabId: hostActiveTabId,
            recoverableSessions: [],
            recoverableLanSessions: [],
            lanStatus: { active: false },
          };
        } else if (req.method === 'tab.new') {
          const id = nextHostTabSeq++;
          const info = { tabId: id, title: `Bảng tính ${id}.xlsx`, formatBadge: 'XLSX', dirty: false };
          hostTabs.push(info);
          hostActiveTabId = id;
          result = {
            tab: info,
            tabs: structuredClone(hostTabs),
            activeTabId: hostActiveTabId,
            delivery: req.params.clientCreatesBlankSession ? 'client-blank' : 'shared-buffer',
          };
        } else if (req.method === 'tab.switch') {
          if (!req.params.clientHasLiveSession) {
            throw new Error('Expected clientHasLiveSession=true on already-loaded tab switch!');
          }
          hostActiveTabId = req.params.tabId;
          const info = hostTabs.find((t) => t.tabId === hostActiveTabId);
          result = {
            tab: info,
            tabs: structuredClone(hostTabs),
            activeTabId: hostActiveTabId,
            delivery: 'already-loaded',
          };
        } else if (req.method === 'tab.close') {
          const cid = req.params.tabId;
          const pos = hostTabs.findIndex((t) => t.tabId === cid);
          hostTabs.splice(pos, 1);
          if (hostTabs.length === 0) {
            hostActiveTabId = null;
            result = {
              closedTabId: cid,
              tab: null,
              tabs: [],
              activeTabId: null,
              delivery: 'no-tabs',
            };
          } else {
            if (hostActiveTabId === cid) {
              hostActiveTabId = hostTabs[Math.min(pos, hostTabs.length - 1)].tabId;
            }
            const loaded = req.params.loadedTabIds || [];
            if (!loaded.includes(hostActiveTabId)) {
              throw new Error(`Surviving tab ${hostActiveTabId} missing from loadedTabIds=${JSON.stringify(loaded)}`);
            }
            result = {
              closedTabId: cid,
              tab: hostTabs.find((t) => t.tabId === hostActiveTabId),
              tabs: structuredClone(hostTabs),
              activeTabId: hostActiveTabId,
              delivery: 'already-loaded',
            };
          }
        } else if (req.method === 'tab.markDirty' || req.method === 'recovery.appendJournal' || req.method === 'file.ackSharedBuffer') {
          result = { ok: true };
        }
        win.__RS_DESKTOP_ON_HOST_MESSAGE__({
          type: 'response',
          requestId: req.requestId,
          ok: true,
          result,
        });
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
  confirm: () => true,
  requestAnimationFrame: (cb) => { setTimeout(cb, 0); return 1; },
  setTimeout,
  clearTimeout,
  setInterval: () => 1,
  clearInterval: () => {},
  btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
  atob: (s) => Buffer.from(s, 'base64').toString('binary'),
};

const docEl = makeEl('html-root', 'html');
const ctx = vm.createContext({
  window: win,
  document: {
    documentElement: docEl,
    getElementById: (id) => elements.get(id) ?? null,
    querySelectorAll: () => [],
    createElement: (tag) => makeEl('', tag),
  },
  WebAssembly,
  structuredClone,
  fetch: async () => ({ ok: true, status: 200, json: async () => ({ ok: true }) }),
  performance: { now: () => 10 },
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
  JSON,
  Math,
  Date,
  console,
  queueMicrotask,
  __nextEngineId: () => nextEngineId++,
  __recordEngine: (e) => enginePool.push(e),
});

vm.runInContext(src, ctx);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
await sleep(25);

// Tab 1 is initialized with Engine #1. Scroll + start uncommitted edit on Tab 1:
const tab1Backend = rsHost.backend;
const tab1Engine = tab1Backend.rawEngine;
liveViewState = {
  activeSheetIndex: 0,
  scrollX: 140,
  scrollY: 520,
  zoom: 1.25,
  sheetScrolls: { 0: { scrollX: 140, scrollY: 520 } },
  inputState: {
    activeCell: { row: 4, col: 2 },
    selectionAnchor: { row: 4, col: 2 },
    selectionEnd: { row: 7, col: 3 },
    selectionScope: 'cells',
    extraRanges: [],
    editing: {
      coord: { row: 4, col: 2 },
      sheetIdx: 0,
      source: 'mirror',
      openingText: '',
      openedByTyping: true,
      dirty: true,
      needsWrap: false,
      draftText: '=SUM(A1:A10',
      selectionStart: 11,
      selectionEnd: 11,
    },
  },
};

// Simulate opening File 2 (88 MB) via WebView2 SharedBuffer into Tab 2:
const t2Id = nextHostTabSeq++;
const t2Info = { tabId: t2Id, title: '销售订单明细信息_filtered.xlsx', formatBadge: 'XLSX', dirty: false };
hostTabs.push(t2Info);
hostActiveTabId = 2;
win.__RS_DESKTOP_ON_HOST_MESSAGE__({
  type: 'event',
  event: 'desktop-tabs-changed',
  payload: { tabs: structuredClone(hostTabs), activeTabId: 2 },
});
const sb2 = new Uint8Array([88, 1, 2, 3]).buffer;
for (const fn of (webviewListeners.get('sharedbufferreceived') || [])) {
  await fn({
    additionalData: JSON.stringify({ transferId: 'tr-88mb', tabId: 2, byteLength: 4 }),
    getBuffer: () => sb2,
  });
}
await sleep(25);

const tab2Backend = rsHost.backend;
const tab2Engine = tab2Backend.rawEngine;
if (tab2Backend === tab1Backend || tab2Engine.id === tab1Engine.id) {
  throw new Error('Opening Tab 2 MUST allocate a separate WasmBackendAdapter instead of overwriting Tab 1!');
}
if (tab1Engine.freeCount !== 0 || tab1Engine.loadCalls !== 0) {
  throw new Error('Tab 1 engine must remain untouched & unfreed when Tab 2 opens!');
}
if (tab2Engine.loadedMarker !== 88 || tab2Engine.loadCalls !== 1) {
  throw new Error(`Expected Tab 2 engine loaded once with marker 88, got marker=${tab2Engine.loadedMarker} calls=${tab2Engine.loadCalls}`);
}
liveViewState.scrollY = 12000;

// Click `+` (`btn-new-tab`) -> creates Tab 3 with `client-blank` (`0` loadCalls!)
elements.get('btn-new-tab').click();
await sleep(25);
const tab3Backend = rsHost.backend;
const tab3Engine = tab3Backend.rawEngine;
if (win.__rsGetMultiTabDiagnostics().liveSessionCount !== 3) {
  throw new Error(`Expected 3 live TabSessions, got ${JSON.stringify(win.__rsGetMultiTabDiagnostics())}`);
}

// Rapidly switch Tab 3 -> Tab 1 -> Tab 2 -> Tab 1 via Ctrl+Tab!
// Tab 3 -> Tab 1
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'Tab', preventDefault() {} });
await sleep(20);
if (rsHost.backend !== tab1Backend) throw new Error('Expected Tab 1 backend active');
if (liveViewState.scrollY !== 520 || liveViewState.zoom !== 1.25 || liveViewState.inputState?.editing?.draftText !== '=SUM(A1:A10') {
  throw new Error(`Tab 1 viewState / edit draft was NOT preserved! Got ${JSON.stringify(liveViewState)}`);
}
// Tab 1 -> Tab 2
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'Tab', preventDefault() {} });
await sleep(20);
if (rsHost.backend !== tab2Backend || liveViewState.scrollY !== 12000) {
  throw new Error(`Tab 2 viewState was NOT preserved! Got scrollY=${liveViewState.scrollY}`);
}
// Tab 2 -> Tab 3 -> Tab 1
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'Tab', preventDefault() {} });
await sleep(15);
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'Tab', preventDefault() {} });
await sleep(20);
if (rsHost.backend !== tab1Backend) throw new Error('Expected back on Tab 1');
if (tab1Engine.loadCalls !== 0 || tab2Engine.loadCalls !== 1 || tab3Engine.loadCalls !== 0) {
  throw new Error(`ZERO reloads allowed across rapid tab switches! calls=${[tab1Engine.loadCalls, tab2Engine.loadCalls, tab3Engine.loadCalls]}`);
}

// Case A: Close background Tab 3 while viewing Tab 1 (click close button on Tab 3's DOM pill)
const attachBeforeBgClose = attachCalls;
const tab3Btn = elements.get('rs-doc-tabs').children.find((b) => b.dataset.tabId === '3');
const tab3CloseSpan = tab3Btn.children.find((c) => c.className === 'rs-tab-close');
tab3CloseSpan.click();
await sleep(25);
if (attachCalls !== attachBeforeBgClose || rsHost.backend !== tab1Backend) {
  throw new Error('Closing background Tab 3 MUST NOT re-attach or disturb active Tab 1!');
}
if (tab3Engine.freeCount !== 1) {
  throw new Error(`Expected closed Tab 3 WorkbookEngine.free() called once, got ${tab3Engine.freeCount}`);
}

// Case B1: Close currently active Tab 1 (`Ctrl+W`) -> switches instantly to Tab 2 (`0` reload!) and frees Tab 1!
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'w', preventDefault() {} });
await sleep(25);
if (rsHost.backend !== tab2Backend || tab2Engine.loadCalls !== 1 || liveViewState.scrollY !== 12000) {
  throw new Error('Closing active Tab 1 must switch instantly to live Tab 2 without reloading!');
}
if (tab1Engine.freeCount !== 1) {
  throw new Error(`Expected closed Tab 1 WorkbookEngine.free() called once, got ${tab1Engine.freeCount}`);
}

// Case B2: Close last remaining Tab 2 (`Ctrl+W`) -> returns to 0-tab Start Screen (`0` live sessions) and frees Tab 2!
win.dispatchWindowEvent({ type: 'keydown', ctrlKey: true, key: 'w', preventDefault() {} });
await sleep(25);
if (tab2Engine.freeCount !== 1) {
  throw new Error(`Expected closed Tab 2 WorkbookEngine.free() called once, got ${tab2Engine.freeCount}`);
}
const diag = win.__rsGetMultiTabDiagnostics();
if (diag.liveSessionCount !== 0 || diag.disposedTabEngineCount !== 3 || diag.activeTabId !== null) {
  throw new Error(`Unexpected final multi-tab diagnostics: ${JSON.stringify(diag)}`);
}

console.log('MULTITAB_ZERO_RELOAD_AND_FREE_OK');
"#;

    let out = Command::new("node")
        .arg("--input-type=module")
        .arg("-e")
        .arg(harness)
        .arg(&js_path)
        .output()
        .expect("run Node multi-tab desktop-bridge harness");

    assert!(
        out.status.success(),
        "Node multi-tab harness failed:\nSTDOUT: {}\nSTDERR: {}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(
        String::from_utf8_lossy(&out.stdout).contains("MULTITAB_ZERO_RELOAD_AND_FREE_OK"),
        "unexpected stdout: {}",
        String::from_utf8_lossy(&out.stdout)
    );
}

#[test]
fn t2_d1_d2_win32_working_set_trim_shared_buffer_close_and_webview2_args() {
    use rspreadsheet_desktop::webview_host::{
        WRY_DEFAULT_WEBVIEW2_ARGS, resolve_webview2_browser_args,
    };
    use rspreadsheet_desktop::win_webview2::{SharedBufferRegistry, trim_host_process_memory};
    use std::sync::Arc;
    use std::sync::atomic::{AtomicUsize, Ordering};
    use std::time::Instant;

    // 1. Verify Edge WebView2 process flags preserve WASM JIT AND keep hardware GPU compositing
    //    ENABLED by default for 60fps Canvas 2D, while honoring `RSPREADSHEET_DISABLE_GPU=1` opt-in.
    assert!(WRY_DEFAULT_WEBVIEW2_ARGS.contains("--renderer-process-limit=1"));
    assert!(WRY_DEFAULT_WEBVIEW2_ARGS.contains("--process-per-site"));
    assert!(
        !WRY_DEFAULT_WEBVIEW2_ARGS.contains("--disable-gpu"),
        "Hardware GPU compositing MUST remain enabled by default!"
    );
    assert!(!WRY_DEFAULT_WEBVIEW2_ARGS.contains("--disable-gpu-compositing"));
    assert!(!WRY_DEFAULT_WEBVIEW2_ARGS.contains("--disable-software-rasterizer"));
    let software_fallback_args = resolve_webview2_browser_args(true, None);
    assert!(software_fallback_args.contains("--disable-gpu"));
    assert!(software_fallback_args.contains("--disable-gpu-compositing"));
    assert!(software_fallback_args.contains("--disable-software-rasterizer"));
    assert!(WRY_DEFAULT_WEBVIEW2_ARGS.contains("SpareRendererForSitePerProcess"));
    assert!(WRY_DEFAULT_WEBVIEW2_ARGS.contains("BackForwardCache"));
    assert!(
        !WRY_DEFAULT_WEBVIEW2_ARGS.to_ascii_lowercase().contains("jitless"),
        "MUST NEVER disable V8 WebAssembly JIT!"
    );

    // 2. Verify SharedBufferRegistry::close_transfer invokes immediate handle closure & host memory trim
    let closed_count = Arc::new(AtomicUsize::new(0));
    let mut reg = SharedBufferRegistry::new();
    let c1 = Arc::clone(&closed_count);
    let tx_id = reg.register_with_closer(Instant::now(), move || {
        c1.fetch_add(1, Ordering::SeqCst);
    });
    assert_eq!(reg.active_count(), 1);
    assert!(reg.close_transfer(&tx_id));
    assert_eq!(reg.active_count(), 0);
    assert_eq!(closed_count.load(Ordering::SeqCst), 1);

    // 3. On Windows, allocate & fault 96 MiB of transient heap pages, drop them, and measure real OS WorkingSetSize!
    #[cfg(windows)]
    {
        #[repr(C)]
        #[derive(Default)]
        struct ProcessMemoryCounters {
            cb: u32,
            page_fault_count: u32,
            peak_working_set_size: usize,
            working_set_size: usize,
            quota_peak_paged_pool_usage: usize,
            quota_paged_pool_usage: usize,
            quota_peak_non_paged_pool_usage: usize,
            quota_non_paged_pool_usage: usize,
            pagefile_usage: usize,
            peak_pagefile_usage: usize,
        }

        #[link(name = "kernel32")]
        unsafe extern "system" {
            fn GetCurrentProcess() -> *mut core::ffi::c_void;
            fn K32GetProcessMemoryInfo(
                process: *mut core::ffi::c_void,
                ppsmem_counters: *mut ProcessMemoryCounters,
                cb: u32,
            ) -> i32;
        }

        fn current_working_set_bytes() -> usize {
            let mut counters = ProcessMemoryCounters {
                cb: std::mem::size_of::<ProcessMemoryCounters>() as u32,
                ..ProcessMemoryCounters::default()
            };
            unsafe {
                let ok = K32GetProcessMemoryInfo(
                    GetCurrentProcess(),
                    &mut counters,
                    counters.cb,
                );
                assert_ne!(ok, 0, "K32GetProcessMemoryInfo failed");
            }
            counters.working_set_size
        }

        // Allocate 8 chunks x 12 MiB = 96 MiB on the Windows NT Heap (matching transient RSWB/XML buffers)
        let mut chunks: Vec<Vec<u8>> = (0..8)
            .map(|k| {
                let mut v = vec![0u8; 12 * 1024 * 1024];
                for page in (0..v.len()).step_by(4096) {
                    v[page] = (k as u8).wrapping_add(1);
                }
                std::hint::black_box(v)
            })
            .collect();
        let ws_during_alloc = current_working_set_bytes();
        assert!(
            ws_during_alloc >= 64 * 1024 * 1024,
            "expected >= 64 MiB resident while holding 96 MiB faulted pages, got {ws_during_alloc} B"
        );
        chunks.clear();
        drop(chunks);

        trim_host_process_memory();
        let ws_after_trim = current_working_set_bytes();
        assert!(
            ws_after_trim < 32 * 1024 * 1024 && ws_after_trim * 2 < ws_during_alloc,
            "expected HeapCompact + K32EmptyWorkingSet to drop Working Set below 32 MiB (from {} MiB -> {} MiB)",
            ws_during_alloc / (1024 * 1024),
            ws_after_trim / (1024 * 1024),
        );
    }
    #[cfg(not(windows))]
    {
        trim_host_process_memory();
    }
}

#[test]
fn rswb_binary_recovery_save_off_thread_and_hydrated_recovery_restore() {
    use rspreadsheet_desktop::webview_host::build_binary_recovery_http_response_owned_fast;
    use std::time::Instant;

    let root = make_scoped_test_dir("rswb-recovery-fast");
    let app_data = root.join("AppData").join("RSpreadsheet");
    let work_dir = root.join("workbooks");
    fs::create_dir_all(&work_dir).unwrap();

    // Build a realistic multi-thousand-row workbook (~40,000 cells) to verify zero `.xlsx` DEFLATE on BinaryRecoverySave
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("Đơn hàng lớn").unwrap();
    let s1 = wb.strings.intern("KH-2026-VN-0001");
    {
        let sh = wb.sheet_mut(sid).unwrap();
        sh.ensure_grid_size(4000, 10).unwrap();
        for r in 0..4000u32 {
            let rid = sh.rows.id_at(r).unwrap();
            for c in 0..10u32 {
                let cid = sh.cols.id_at(c).unwrap();
                let val = if c == 0 {
                    CellValue::Text(s1)
                } else {
                    CellValue::Number(f64::from(r * 10 + c) * 1.25)
                };
                sh.set_cell(rid, cid, val, None, StyleId::DEFAULT);
            }
        }
    }
    let disk_xlsx = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let disk_path = work_dir.join("large-orders.xlsx");
    fs::write(&disk_path, &disk_xlsx).unwrap();

    let rswb_payload = encode_hydrated_xlsx_bundle(&wb, &[], None);
    assert!(rswb_payload.starts_with(&RSWB_MAGIC));

    let rswb_tab_id: u64;
    let journal_tab_id: u64;
    {
        let mut router = IpcRouter::new(&app_data, None, true).expect("init router");
        let blank = router.docs.create_blank_tab(None).unwrap();
        rswb_tab_id = blank.info.tab_id;

        // 1. Measure Win32 caller-thread cost of `build_binary_recovery_http_response_owned_fast` with raw `RSWB\x01`:
        let t0 = Instant::now();
        let resp = build_binary_recovery_http_response_owned_fast(
            &mut router,
            TabId(rswb_tab_id),
            Some(1),
            rswb_payload.clone(),
        );
        let ui_thread_elapsed = t0.elapsed();
        assert_eq!(resp.status(), StatusCode::OK);
        assert!(
            ui_thread_elapsed.as_millis() < 25,
            "Win32 caller thread MUST return immediately without DEFLATE/CRC stall, took {:?}",
            ui_thread_elapsed
        );

        // 2. Also open disk `.xlsx` + append journal (including `undo` & `redo`) to verify `recovery.restore` hydrates `RSWB\x01`!
        let prepared_disk = prepare_file_for_open_hydrated(&disk_path).unwrap();
        let opened_disk = router.docs.commit_prepared_file(prepared_disk, false);
        journal_tab_id = opened_disk.info.tab_id;
        let j_out = router.dispatch(IpcRequest {
            request_id: "j-undo".to_string(),
            method: "recovery.appendJournal".to_string(),
            params: json!({
                "tabId": journal_tab_id,
                "snapshotSeq": 1,
                "activeSheetIndex": 0,
                "ops": [
                    { "m": "set_cell_input", "a": [0, 0, 1, "9999", 1700000010u64] },
                    { "m": "undo", "a": [1700000011u64] },
                    { "m": "redo", "a": [1700000012u64] }
                ]
            }),
        });
        assert!(j_out.immediate_response.unwrap().ok);

        router.drain_pending_recovery_writes();
        let rec_dir = router.docs.recovery_dir();
        assert!(
            rec_dir
                .join(format!("tab-{rswb_tab_id}.recovery.rswb"))
                .is_file(),
            "RSWB recovery MUST be written directly as .recovery.rswb!"
        );
        assert!(
            !rec_dir
                .join(format!("tab-{rswb_tab_id}.recovery.xlsx"))
                .exists(),
            "RSWB recovery MUST NOT waste 18s re-compressing a .recovery.xlsx file!"
        );
    }

    // Relaunch fresh `IpcRouter` with `use_shared_buffer_transport = true`:
    // Both `.recovery.rswb` AND `base_is_original_path` `.xlsx` MUST list in O(1) and restore as `RSWB\x01`!
    {
        let mut router2 = IpcRouter::new(&app_data, None, true).expect("relaunch router");
        let t_list = Instant::now();
        let sessions = router2.docs.list_recoverable_sessions().unwrap();
        let list_elapsed = t_list.elapsed();
        assert_eq!(sessions.len(), 2);
        assert!(
            list_elapsed.as_millis() < 50,
            "O(1) list_recoverable_sessions took too long: {:?}",
            list_elapsed
        );

        // Restore `.recovery.rswb` -> direct `RSWB\x01` SharedBuffer!
        let rest_rswb = router2.dispatch(IpcRequest {
            request_id: "rest-rswb".to_string(),
            method: "recovery.restore".to_string(),
            params: json!({ "tabId": rswb_tab_id }),
        });
        assert!(rest_rswb.immediate_response.unwrap().ok);
        match rest_rswb.side_effect {
            Some(HostSideEffect::SendSharedBuffer { bytes, .. }) => {
                assert!(
                    bytes.starts_with(&RSWB_MAGIC),
                    "Restoring .recovery.rswb must deliver RSWB\\x01 via SharedBuffer!"
                );
                assert_eq!(bytes.len(), rswb_payload.len());
            }
            other => panic!("expected SendSharedBuffer for .recovery.rswb, got {other:?}"),
        }

        // Restore `base_is_original_path` `.xlsx` + journal -> hydrated `RSWB\x01` SharedBuffer (NOT raw .xlsx ZIP)!
        let rest_disk = router2.dispatch(IpcRequest {
            request_id: "rest-disk".to_string(),
            method: "recovery.restore".to_string(),
            params: json!({ "tabId": journal_tab_id }),
        });
        assert!(rest_disk.immediate_response.unwrap().ok);
        match rest_disk.side_effect {
            Some(HostSideEffect::SendSharedBuffer {
                bytes, journal_ops, ..
            }) => {
                assert!(
                    bytes.starts_with(&RSWB_MAGIC),
                    "Restoring base_is_original_path .xlsx MUST hydrate RSWB\\x01 instead of sending slow ZIP to WASM32!"
                );
                assert_eq!(journal_ops.len(), 3);
                assert_eq!(journal_ops[1]["m"], "undo");
                assert_eq!(journal_ops[2]["m"], "redo");
            }
            other => panic!("expected SendSharedBuffer for hydrated disk restore, got {other:?}"),
        }
    }

    let _ = fs::remove_dir_all(&root);
}

#[test]
fn desktop_bridge_undo_redo_wal_journal_zero_snapshot_and_bug1_bug4c_guards() {
    use std::process::Command;

    let roots = UiAssetRoots::discover().expect("discover UI assets");
    let js_path = roots.ui_dir.join("desktop-bridge.js");

    let harness = r#"
import fs from 'node:fs';
import vm from 'node:vm';

const bridgePath = process.argv[1];
let src = fs.readFileSync(bridgePath, 'utf8');

let exportRswbCalls = 0;
let saveXlsxCalls = 0;

src = src
  .replace(/import\s*\{[^}]*\}\s*from\s*['"]@rspreadsheet\/core['"];?/, `
    const EmptyPlaceholderBackend = class { constructor() { this.kind = 'placeholder'; } };
    const WORKBOOK_TEMPLATES = [];
    const applyWorkbookTemplate = () => {};
    const pickLocalizedTemplateText = (v) => (typeof v === 'string' ? v : v?.vi || '');
    const WasmBackendAdapter = class {
      constructor(opts = {}) {
        this.kind = 'wasm';
        this.locale = opts.localeId || 'vi-VN';
        this.isDisposed = false;
        this.contentVer = 1;
        this.journal = [];
        this.editSubs = new Set();
      }
      async init() {}
      setLocale(loc) { this.locale = loc; }
      getContentVersion() { return this.contentVer; }
      getActiveSheetIndex() { return 0; }
      listSheets() { return [{ id: 0, index: 0, name: 'Sheet1', hidden: false }]; }
      getSheetViewFlags() { return { showGridlines: true, showFormulas: false }; }
      subscribeEdits(fn) { this.editSubs.add(fn); return () => this.editSubs.delete(fn); }
      undoDepth() { return this.depth ?? 0; }
      emitEdit(kind, op) {
        this.contentVer += 1;
        this.depth = this.undoDepth() + (kind === 'undo' ? -1 : 1);
        if (op) this.journal.push(op);
        for (const fn of this.editSubs) fn({ kind, sheetIndex: 0 });
      }
      drainRecoveryJournal() { return { complete: true, ops: this.journal.splice(0) }; }
      resetRecoveryJournal() { this.journal.length = 0; }
      replayRecoveryJournal() {}
      async loadSharedBufferChunks(_buf, _len, release) { release(); }
      async exportRswb() { exportRswbCalls += 1; return new Uint8Array([0x52, 0x53, 0x57, 0x42, 0x01, 1]); }
      async saveXlsx() { saveXlsxCalls += 1; return new Uint8Array([0x50, 0x4B, 0x03, 0x04, 1]); }
      dispose() { this.isDisposed = true; }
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
const webviewListeners = new Map();

function makeEl(id, tag = 'div') {
  const elListeners = new Map();
  const attrs = new Map();
  const children = [];
  const node = {
    id,
    tagName: tag.toUpperCase(),
    hidden: false,
    disabled: false,
    open: false,
    value: '',
    checked: false,
    dataset: {},
    style: {},
    innerHTML: '',
    textContent: '',
    className: '',
    children,
    classList: { add() {}, remove() {}, contains() { return false; } },
    setAttribute: (k, v) => attrs.set(k, String(v)),
    getAttribute: (k) => attrs.get(k) ?? null,
    removeAttribute: (k) => attrs.delete(k),
    appendChild: (ch) => { children.push(ch); return ch; },
    append: (...chs) => { children.push(...chs); },
    querySelector: (sel) => {
      if (sel === 'option[value="Custom"]') {
        return children.find((c) => c.value === 'Custom') ?? null;
      }
      return null;
    },
    querySelectorAll: () => [],
    scrollIntoView: () => {},
    focus: () => {},
    showModal: () => { node.open = true; },
    close: () => { node.open = false; },
    addEventListener: (ev, fn) => {
      if (!elListeners.has(ev)) elListeners.set(ev, []);
      elListeners.get(ev).push(fn);
    },
    dispatchEvent: (evObj) => {
      for (const fn of (elListeners.get(evObj.type) || [])) fn(evObj);
    },
    click: () => {
      for (const fn of (elListeners.get('click') || [])) fn({ preventDefault(){}, stopPropagation(){} });
    },
  };
  if (id) elements.set(id, node);
  return node;
}

for (const id of [
  'rs-host', 'rs-print-host', 'rs-doc-tabs', 'rs-toast',
  'rs-recovery-banner', 'rs-recovery-summary', 'rs-lan-recovery-banner', 'rs-lan-recovery-summary',
  'rs-lan-dialog', 'lan-inactive-panel', 'lan-active-panel',
  'lan-qr-box', 'lan-url-input', 'lan-pin-display', 'lan-peer-summary',
  'btn-share-lan', 'lan-btn-label', 'lan-live-dot',
  'rs-print-dialog', 'rs-print-preview-frame', 'rs-save-warning-dialog', 'save-warning-list',
  'btn-new-tab', 'btn-open-file', 'btn-save-file', 'btn-save-as',
  'btn-print-pdf', 'btn-toggle-theme', 'btn-lan-start', 'btn-lan-stop',
  'btn-export-pdf', 'btn-system-print', 'btn-recovery-restore', 'btn-recovery-discard',
  'rs-join-lan-dialog', 'form-join-lan', 'join-lan-error',
  'icon-theme-sun', 'icon-theme-moon', 'print-gridlines', 'print-headings',
  'print-paper-size', 'print-orientation', 'print-fit-mode', 'print-scale-percent',
  'print-fit-wide', 'print-fit-tall', 'print-margins-preset',
  'print-margin-top', 'print-margin-right', 'print-margin-bottom', 'print-margin-left',
  'print-center-horiz', 'print-center-vert', 'print-repeat-rows', 'print-repeat-cols',
  'print-page-order', 'print-black-white', 'print-header-preset', 'print-header-custom',
  'print-footer-preset', 'print-footer-custom', 'print-scope', 'print-pages-mode',
  'print-page-from', 'print-page-to', 'print-ignore-area', 'print-ignore-area-row'
]) makeEl(id);

const rsHost = elements.get('rs-host');
rsHost.setAttribute('locale', 'vi-VN');
rsHost.showPageBreaks = false;
let commitActiveEditReturn = true;
rsHost.commitActiveEdit = () => commitActiveEditReturn;

const sheetPageSetup = {
  paperSize: 'Custom',
  customPaperWidthMm: 182,
  customPaperHeightMm: 257,
  orientation: 'portrait',
  fitMode: 'fit-columns',
  scalePercent: 100,
  fitToWidth: 1,
  fitToHeight: 0,
  marginsMm: { top: 19.05, right: 17.78, bottom: 19.05, left: 17.78, header: 7.62, footer: 7.62 },
  centerHorizontally: false,
  centerVertically: false,
  pageOrder: 'down-then-over',
  repeatHeaderRows: 2,
  repeatHeaderCols: 0,
  showGridlines: true,
  showHeadings: false,
  blackAndWhite: false,
  headerTemplate: '',
  footerTemplate: '',
};
const pageSetupPatches = [];
rsHost.controller = {
  get printSetup() { return sheetPageSetup; },
  updatePrintSetup: (patch) => {
    pageSetupPatches.push(structuredClone(patch));
    Object.assign(sheetPageSetup, patch);
  },
  computePrintPlan: () => ({ totalPages: 1, paperWidthMm: 182, paperHeightMm: 257 }),
  renderPrintPagesHtml: () => '<html><body>B5</body></html>',
};
rsHost.setAnimationsPaused = () => {};
rsHost.captureViewState = () => ({ activeSheetIndex: 0 });
rsHost.attachBackend = (b) => { rsHost.backend = b; };

const rpcCalls = [];
const hostTabs = [{ tabId: 1, title: 'Orders.xlsx', formatBadge: 'XLSX', dirty: false }];

const win = {
  location: { pathname: '/index.html', protocol: 'rspreadsheet:', host: 'localhost' },
  chrome: {
    webview: {
      addEventListener: (ev, fn) => {
        if (!webviewListeners.has(ev)) webviewListeners.set(ev, []);
        webviewListeners.get(ev).push(fn);
      },
      releaseBuffer: () => {},
    },
  },
  ipc: {
    postMessage: (raw) => {
      const req = JSON.parse(raw);
      rpcCalls.push(req);
      queueMicrotask(() => {
        let result = { ok: true };
        if (req.method === 'app.getEnv') {
          result = {
            theme: 'light',
            ipcToken: 'tok-wal',
            tabs: structuredClone(hostTabs),
            activeTabId: 1,
            recoverableSessions: [],
            recoverableLanSessions: [],
            lanStatus: { active: false },
          };
        }
        win.__RS_DESKTOP_ON_HOST_MESSAGE__({
          type: 'response',
          requestId: req.requestId,
          ok: true,
          result,
        });
      });
    },
  },
  addEventListener: (ev, fn) => {
    if (!winListeners.has(ev)) winListeners.set(ev, []);
    winListeners.get(ev).push(fn);
  },
  confirm: () => true,
  requestAnimationFrame: (cb) => { setTimeout(cb, 0); return 1; },
  setTimeout,
  clearTimeout,
  setInterval: () => 1,
  clearInterval: () => {},
  btoa: (s) => Buffer.from(s, 'binary').toString('base64'),
  atob: (s) => Buffer.from(s, 'base64').toString('binary'),
};

let recoveryFetchCount = 0;
const ctx = vm.createContext({
  window: win,
  document: {
    documentElement: makeEl('html-root', 'html'),
    getElementById: (id) => elements.get(id) ?? null,
    querySelector: () => null,
    querySelectorAll: () => [],
    createElement: (tag) => makeEl('', tag),
  },
  WebAssembly,
  structuredClone,
  fetch: async (url) => {
    if (String(url).includes('/__ipc/recovery-save')) recoveryFetchCount += 1;
    return { ok: true, status: 200, json: async () => ({ ok: true }) };
  },
  performance: { now: () => 10 },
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

// Hydrate Tab 1 via SharedBuffer
const sb = new Uint8Array([1, 2, 3, 4]).buffer;
for (const fn of (webviewListeners.get('sharedbufferreceived') || [])) {
  await fn({
    additionalData: JSON.stringify({ transferId: 'tr-1', tabId: 1, byteLength: 4 }),
    getBuffer: () => sb,
  });
}
await sleep(25);

// 1. Mắt xích A: Drag/edit cell -> Ctrl+Z (undo) -> Ctrl+Y (redo) MUST use recovery.appendJournal (0 full snapshots!)
const backend = rsHost.backend;
backend.emitEdit('cell', { m: 'set_cell_input', a: [0, 2, 1, '42', 100] });
backend.emitEdit('undo', { m: 'undo', a: [101] });
backend.emitEdit('redo', { m: 'redo', a: [102] });
await sleep(750);

if (exportRswbCalls !== 0 || saveXlsxCalls !== 0 || recoveryFetchCount !== 0) {
  throw new Error(`Undo/Redo MUST NOT dump full RSWB/XLSX snapshot! exportRswb=${exportRswbCalls}, saveXlsx=${saveXlsxCalls}, fetch=${recoveryFetchCount}`);
}
const journalRpcs = rpcCalls.filter((r) => r.method === 'recovery.appendJournal');
if (journalRpcs.length !== 1 || journalRpcs[0].params.ops.length !== 3) {
  throw new Error(`Expected 1 recovery.appendJournal RPC with 3 ops (edit, undo, redo), got ${JSON.stringify(journalRpcs)}`);
}

// 2. BUG-1: Invalid active cell edit blocks BOTH openPrintDialog AND handleHostCloseRequested!
commitActiveEditReturn = false;
elements.get('btn-print-pdf').click();
if (elements.get('rs-print-dialog').open) {
  throw new Error('BUG-1: openPrintDialog must abort when commitActiveEdit() === false!');
}
win.__RS_DESKTOP_ON_HOST_MESSAGE__({ type: 'event', event: 'desktop-window-close-requested', payload: {} });
await sleep(20);
const confirmCloseAbort = rpcCalls.find((r) => r.method === 'app.confirmClose');
if (!confirmCloseAbort || confirmCloseAbort.params.confirm !== false) {
  throw new Error(`BUG-1: desktop-window-close-requested must send confirmClose(false) when active edit is invalid! Got ${JSON.stringify(confirmCloseAbort)}`);
}

// 3. Valid edit opens Print Dialog WITHOUT forcing el.showPageBreaks = true, defaults header/footer to 'none',
//    and preserves CustomMm B5 (182x257) when changing Orientation (BUG-4c)!
commitActiveEditReturn = true;
elements.get('btn-print-pdf').click();
if (!elements.get('rs-print-dialog').open) {
  throw new Error('Expected print dialog to open after valid commitActiveEdit()');
}
if (rsHost.showPageBreaks !== false) {
  throw new Error('Opening Print Dialog MUST NOT force el.showPageBreaks = true!');
}
if (elements.get('print-header-preset').value !== 'none' || elements.get('print-footer-preset').value !== 'none') {
  throw new Error(`Expected header/footer preset 'none', got ${elements.get('print-header-preset').value} / ${elements.get('print-footer-preset').value}`);
}
if (elements.get('print-paper-size').value !== 'Custom') {
  throw new Error(`BUG-4c: CustomMm B5 paperSize must stay 'Custom', got ${elements.get('print-paper-size').value}`);
}
elements.get('print-orientation').value = 'landscape';
elements.get('print-orientation').dispatchEvent({ type: 'change' });
if (pageSetupPatches.length !== 1 || 'paperSize' in pageSetupPatches[0] || pageSetupPatches[0].orientation !== 'landscape') {
  throw new Error(`BUG-4c: Changing orientation must send sparse patch { orientation: 'landscape' } without overwriting paperSize! Got ${JSON.stringify(pageSetupPatches)}`);
}

console.log('WAL_UNDO_REDO_BUG1_BUG4C_OK');
"#;

    let out = Command::new("node")
        .arg("--input-type=module")
        .arg("-e")
        .arg(harness)
        .arg(&js_path)
        .output()
        .expect("run Node WAL undo/redo & BUG-1/BUG-4c harness");

    assert!(
        out.status.success(),
        "Node WAL/BUG-1/BUG-4c harness failed:\nSTDOUT: {}\nSTDERR: {}",
        String::from_utf8_lossy(&out.stdout),
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(
        String::from_utf8_lossy(&out.stdout).contains("WAL_UNDO_REDO_BUG1_BUG4C_OK"),
        "unexpected stdout: {}",
        String::from_utf8_lossy(&out.stdout)
    );
}
