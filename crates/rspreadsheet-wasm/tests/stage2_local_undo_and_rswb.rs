//! Stage 2 verification suite for `LocalDeltaUndo` (opt-in `CollabReplica`), chunked
//! `WorkbookLoadSession` ingestion (`0` double-buffering), and `RSWB\x01` hydrated load/export.

use rspreadsheet_wasm::{WorkbookEngine, WorkbookLoadSession};
use rspreadsheet_xlsx::{
    LoadOptions, MapFormulaSource, RSWB_MAGIC, decode_hydrated_xlsx_bundle, read_xlsx_bytes,
    write_xlsx_bytes_with_xf0,
};

#[test]
fn loaded_xlsx_and_rswb_stay_unbootstrapped_across_edits_and_undo_redo_then_sync_cleanly() {
    let mut seed = WorkbookEngine::new("vi-VN");
    seed.set_cell_input_native(0, 0, 0, "100", 1000.0).unwrap();
    seed.set_cell_input_native(0, 1, 0, "200", 1001.0).unwrap();
    seed.set_cell_input_native(0, 0, 1, "=SUM(A1:A2)", 1002.0)
        .unwrap();
    seed.set_cell_input_native(0, 0, 3, "=SEQUENCE(3)", 1003.0)
        .unwrap();
    let xlsx_bytes = seed.save_xlsx_native().unwrap();

    // Load from `.xlsx`: must NOT bootstrap `CollabReplica` even with dynamic-array spill ghosts!
    let mut eng = WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap();
    assert!(
        !eng.is_collab_bootstrapped(),
        "loaded workbook must keep CollabReplica unbootstrapped"
    );
    assert_eq!(eng.get_cell_display(0, 0, 1), "300");
    assert_eq!(eng.get_cell_display(0, 1, 3), "2");

    // 1. Grouped single-cell + formula edit + style + axis size + hide + freeze + merge
    eng.begin_edit_group();
    eng.set_cell_input_native(0, 0, 0, "500", 2000.0).unwrap();
    eng.set_cell_input_native(0, 2, 1, "=B1*2", 2000.0).unwrap();
    eng.end_edit_group();
    assert!(!eng.is_collab_bootstrapped());
    assert_eq!(eng.get_cell_display(0, 0, 1), "700");
    assert_eq!(eng.get_cell_display(0, 2, 1), "1400");

    // 2. Blocker on spill ghost D2 -> `#SPILL!`, then Undo restores clean spill!
    eng.set_cell_input_native(0, 1, 3, "chan", 2010.0).unwrap();
    assert!(!eng.is_collab_bootstrapped());
    assert_eq!(eng.get_cell_display(0, 0, 3), "#SPILL!");
    assert!(eng.undo(2011.0));
    assert!(!eng.is_collab_bootstrapped());
    assert_eq!(eng.get_cell_display(0, 0, 3), "1");
    assert_eq!(eng.get_cell_display(0, 1, 3), "2");
    assert_eq!(eng.get_cell_display(0, 2, 3), "3");

    // 3. Formatting, clear, fill, copy/paste, row height, col width, hide, freeze
    eng.apply_styles_native(0, "0 0 0 1\tb=1", 2020.0).unwrap();
    eng.set_axis_size_native(0, false, &[0, 0], 48.0, 2021.0)
        .unwrap();
    eng.set_axis_size_native(0, true, &[0, 0], 160.0, 2022.0)
        .unwrap();
    eng.set_hidden_native(0, false, &[5, 5], true, 2023.0)
        .unwrap();
    eng.set_freeze_native(0, 1, 1, 2024.0).unwrap();
    eng.fill_range_native(0, &[0, 0, 1, 0], &[0, 0, 3, 0], "copy", 2025.0)
        .unwrap();
    eng.copy_range(0, &[0, 0, 1, 0], false);
    eng.paste_native(0, &[0, 5, 1, 5], "all", "none", false, false, 2026.0)
        .unwrap();
    eng.clear_range_native(0, &[3, 0, 3, 0], 2027.0).unwrap();
    assert!(
        !eng.is_collab_bootstrapped(),
        "all common spreadsheet edits must execute via LocalDeltaUndo without CollabReplica bootstrap"
    );
    assert_eq!(eng.get_cell_display(0, 0, 5), "500");
    assert!(eng.is_row_hidden(0, 5));

    // Undo all the way back to initial loaded state and Redo forward
    let mut undo_steps = 0;
    while eng.undo(2100.0 + f64::from(undo_steps)) {
        undo_steps += 1;
    }
    assert!(undo_steps >= 7);
    assert!(!eng.is_collab_bootstrapped());
    assert_eq!(eng.get_cell_display(0, 0, 0), "100");
    assert_eq!(eng.get_cell_display(0, 0, 1), "300");
    assert_eq!(eng.get_cell_formula(0, 2, 1), None);
    assert!(!eng.is_row_hidden(0, 5));

    assert!(eng.redo(2200.0)); // re-applies grouped edit (A1=500, B3==B1*2)
    assert!(!eng.is_collab_bootstrapped());
    assert_eq!(eng.get_cell_display(0, 0, 0), "500");
    assert_eq!(eng.get_cell_display(0, 2, 1), "1400");

    // 4. Transition to LAN collaboration (`collab_export_delta_native(&[])` -> `join_room_native`)
    //    must include every local edit & formula made before bootstrap!
    #[cfg(feature = "collab")]
    {
        let room_delta = eng.collab_export_delta_native(&[]).unwrap();
        let peer = WorkbookEngine::join_room_native("vi-VN", 99, &room_delta, 2300.0).unwrap();
        assert_eq!(peer.get_cell_display(0, 0, 0), "500");
        assert_eq!(peer.get_cell_display(0, 0, 1), "700");
        assert_eq!(peer.get_cell_display(0, 2, 1), "1400");
        assert_eq!(peer.get_cell_formula(0, 2, 1).as_deref(), Some("=B1*2"));
        assert_eq!(peer.get_cell_display(0, 2, 3), "3");
    }
}

#[test]
fn chunked_load_session_and_rswb_export_roundtrip_without_double_buffering() {
    let mut author = WorkbookEngine::new("en-US");
    author
        .set_cell_input_native(0, 0, 0, "Doanh thu Quý 4", 100.0)
        .unwrap();
    author
        .set_cell_input_native(0, 1, 0, "1250.75", 101.0)
        .unwrap();
    author
        .set_cell_input_native(0, 2, 0, "=ROUND(A2*1.1, 2)", 102.0)
        .unwrap();
    author
        .set_cell_input_native(0, 0, 2, "=SEQUENCE(2, 2)", 103.0)
        .unwrap();

    // 1. Export `RSWB\x01` directly from `WorkbookEngine`
    let rswb = author.export_rswb_native();
    assert!(rswb.starts_with(&RSWB_MAGIC));

    // 2. Stream `rswb` into `WorkbookLoadSession` in tiny 61-byte chunks
    let mut sess = WorkbookLoadSession::begin_chunked_native(rswb.len(), false).unwrap();
    for chunk in rswb.chunks(61) {
        sess.push_chunk_native(chunk).unwrap();
    }
    sess.finish_chunks_native().unwrap();
    while !sess.step_native(512).unwrap() {}
    let mut loaded = sess.finish_native().unwrap();
    loaded.set_locale("en-US");
    assert!(!loaded.is_collab_bootstrapped());
    assert_eq!(loaded.get_cell_display(0, 0, 0), "Doanh thu Quý 4");
    assert_eq!(loaded.get_cell_display(0, 1, 0), "1250.75");
    assert_eq!(loaded.get_cell_display(0, 2, 0), "1375.83");
    assert_eq!(
        loaded.get_cell_formula(0, 2, 0).as_deref(),
        Some("=ROUND(A2*1.1,2)")
    );
    assert_eq!(loaded.get_cell_display(0, 1, 3), "4");

    // 3. Native host path: decode `RSWB\x01` -> `write_xlsx_bytes_with_xf0` produces valid `.xlsx`
    let (wb, deferred, xf0) = decode_hydrated_xlsx_bundle(&rswb).unwrap();
    let src = MapFormulaSource::from_deferred(&deferred);
    let host_xlsx = write_xlsx_bytes_with_xf0(&wb, &src, xf0.as_ref()).unwrap();
    let (re_wb, re_fmlas) = read_xlsx_bytes(&host_xlsx, &LoadOptions::default()).unwrap();
    assert_eq!(re_fmlas.len(), 2);
    assert_eq!(re_wb.sheets[0].get_value_at(1, 0).as_number(), Some(1250.75));

    // 4. Chunked `.xlsx` ingestion also works identically
    let mut xlsx_sess = WorkbookLoadSession::begin_chunked_native(host_xlsx.len(), false).unwrap();
    for chunk in host_xlsx.chunks(127) {
        xlsx_sess.push_chunk_native(chunk).unwrap();
    }
    xlsx_sess.finish_chunks_native().unwrap();
    let from_xlsx = xlsx_sess.finish_native().unwrap();
    assert!(!from_xlsx.is_collab_bootstrapped());
    assert_eq!(from_xlsx.get_cell_display(0, 1, 3), "4");
}

#[cfg(feature = "collab")]
#[test]
fn round1_breaker_regressions_post_lan_undo_no_split_brain_per_step_granularity_and_freeze_sync() {
    let mut seed = WorkbookEngine::new("en-US");
    seed.set_cell_input_native(0, 1, 1, "10", 100.0).unwrap(); // B2 = 10
    seed.set_cell_input_native(0, 2, 1, "5", 101.0).unwrap(); // B3 = 5
    seed.set_cell_input_native(0, 3, 3, "1100000", 102.0)
        .unwrap(); // D4 = 1100000
    seed.set_cell_input_native(0, 3, 4, "=B2+B3", 103.0)
        .unwrap(); // E4 = "=B2+B3" (loaded formula with lazy `collab_src: None`)
    let xlsx_bytes = seed.save_xlsx_native().unwrap();

    // --- B-L1 (`A2.4`) + B-L2 (`A2.5`): Post-export `undo()` promotes lazy_collab_cache (0 split-brain!)
    //     AND preserves per-step undo granularity across LAN activation! ---
    let mut p1 = WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap();
    p1.set_collab_peer_id(11);
    p1.set_cell_input_native(0, 1, 1, "50", 200.0).unwrap(); // Step 1: B2 = 50
    p1.set_cell_input_native(0, 2, 1, "60", 201.0).unwrap(); // Step 2: B3 = 60
    p1.set_cell_input_native(0, 11, 0, "tag", 202.0).unwrap(); // Step 3: A12 = "tag"
    p1.set_cell_input_native(0, 11, 1, "=D4+100", 203.0)
        .unwrap(); // Step 4: B12 = 1100100
    assert!(!p1.is_collab_bootstrapped());

    // Turn on LAN via `collab_export_delta_native(&[])` (populates `lazy_collab_cache` via `&self`).
    let init_delta = p1.collab_export_delta_native(&[]).unwrap();
    let mut p2 = WorkbookEngine::join_room_native("en-US", 22, &init_delta, 210.0).unwrap();
    assert_eq!(p2.get_cell_display(0, 11, 1), "1100100");
    assert_eq!(p2.get_cell_display(0, 1, 1), "50");
    assert_eq!(p2.get_cell_display(0, 2, 1), "60");

    // Immediately call `p1.undo()` BEFORE any post-LAN edit (`A2.4`):
    // must promote `lazy_collab_cache` -> `self.collab` and emit a clean CRDT undo delta to `p2`!
    assert!(p1.undo(220.0));
    assert!(
        p1.is_collab_bootstrapped(),
        "post-LAN undo() must promote lazy_collab_cache instead of wiping it"
    );
    assert_eq!(p1.get_cell_display(0, 11, 1), "");
    assert_eq!(p1.get_cell_display(0, 11, 0), "tag"); // Step 3 still intact!

    let delta_undo_step4 = p1
        .collab_export_delta_native(&p2.collab_state_vector())
        .unwrap();
    p2.collab_import_delta_native(&delta_undo_step4, 221.0)
        .unwrap();
    assert_eq!(
        p2.get_cell_display(0, 11, 1),
        "",
        "Peer #2 must converge after Peer #1 post-LAN undo (0 split-brain)"
    );

    // Next 2 undos verify `B-L2` (`A2.5`) per-step undo granularity:
    assert!(p1.undo(222.0)); // Undoes Step 3 (A12 -> ""), keeping B3=60 & B2=50!
    assert_eq!(p1.get_cell_display(0, 11, 0), "");
    assert_eq!(p1.get_cell_display(0, 2, 1), "60");
    assert_eq!(p1.get_cell_display(0, 1, 1), "50");

    assert!(p1.undo(223.0)); // Undoes ONLY Step 2 (B3: 60 -> 5), while B2 STAYS 50!
    assert_eq!(p1.get_cell_display(0, 2, 1), "5");
    assert_eq!(
        p1.get_cell_display(0, 1, 1),
        "50",
        "B-L2: pre-LAN edits must undo one step at a time, not all at once!"
    );

    assert!(p1.undo(224.0)); // Undoes Step 1 (B2: 50 -> 10)
    assert_eq!(p1.get_cell_display(0, 1, 1), "10");

    let delta_rest = p1
        .collab_export_delta_native(&p2.collab_state_vector())
        .unwrap();
    p2.collab_import_delta_native(&delta_rest, 225.0).unwrap();
    assert_eq!(p2.get_cell_display(0, 1, 1), "10");
    assert_eq!(p2.get_cell_display(0, 2, 1), "5");

    // --- B-L4 (`A4.5`): `set_freeze_native` in local mode syncs to Peer #2 loading the same `.xlsx`! ---
    let mut f1 = WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap();
    let mut f2 = WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap();
    f1.set_collab_peer_id(31);
    f2.set_collab_peer_id(32);

    f1.set_cell_input_native(0, 0, 0, "dong-bang", 300.0)
        .unwrap();
    f1.set_freeze_native(0, 2, 1, 301.0).unwrap();
    assert!(!f1.is_collab_bootstrapped());

    let f2_sv = f2.collab_state_vector();
    let freeze_delta = f1.collab_export_delta_native(&f2_sv).unwrap();
    f2.collab_import_delta_native(&freeze_delta, 302.0).unwrap();
    assert_eq!(f2.get_cell_display(0, 0, 0), "dong-bang");
    let f2_metrics = f2.sheet_metrics(0);
    assert_eq!(
        (f2_metrics[6] as u32, f2_metrics[7] as u32),
        (2, 1),
        "B-L4: freeze panes set before LAN bootstrap must sync to peers holding the same base .xlsx"
    );

    // Structural mutations (`add_sheet` / `rename_sheet` / `delete_sheet`) after multiple pre-LAN
    // local transactions must project immediately (`defer_projection_depth == 0`)!
    let mut s1 = WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap();
    s1.set_cell_input_native(0, 0, 0, "b1", 400.0).unwrap();
    s1.set_cell_input_native(0, 0, 1, "b2", 401.0).unwrap();
    s1.set_cell_input_native(0, 0, 2, "b3", 402.0).unwrap();
    let added_idx = s1.add_sheet(Some("Tam".to_string()));
    assert_eq!(s1.sheet_count(), 2);
    s1.rename_sheet_native(0, "Chinh").unwrap();
    assert!(s1.delete_sheet(added_idx));
    assert_eq!(s1.sheet_count(), 1);
    assert!(s1.undo(403.0));
    assert_eq!(s1.sheet_count(), 2);

    // --- R2-A2.4a: First edit on B2 ("10" -> "777") evicted past `MAX_DEPTH = 128`, followed by
    //     a second edit on B2 ("777" -> "888"), then LAN activation + 1 `undo()` must step back to
    //     `"777"` (NOT jump all the way back to `"10"`) on both Peer #1 and Peer #2! ---
    let mut ev1 = WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap();
    ev1.set_collab_peer_id(41);
    assert_eq!(ev1.get_cell_display(0, 1, 1), "10"); // S_0: B2 = 10
    ev1.set_cell_input_native(0, 1, 1, "777", 500.0).unwrap(); // Step 1: B2 = 777
    for step in 0..130u32 {
        ev1.set_cell_input_native(0, 20 + step, 0, &format!("pad-{step}"), 501.0 + f64::from(step))
            .unwrap();
    }
    ev1.set_cell_input_native(0, 1, 1, "888", 700.0).unwrap(); // Step 132: B2 = 888 (Step 1 evicted!)
    assert!(!ev1.is_collab_bootstrapped());

    let ev_init_delta = ev1.collab_export_delta_native(&[]).unwrap();
    let mut ev2 = WorkbookEngine::join_room_native("en-US", 42, &ev_init_delta, 701.0).unwrap();
    assert_eq!(ev2.get_cell_display(0, 1, 1), "888");
    // Loaded formula E4 (=B2+B3) must also sync via lazy `collab_src` and evaluate 888 + 5 = 893:
    assert_eq!(ev2.get_cell_display(0, 3, 4), "893");

    assert!(ev1.undo(702.0));
    assert_eq!(
        ev1.get_cell_display(0, 1, 1),
        "777",
        "R2-A2.4a: 1 undo after evicted first edit must restore intermediate value 777, not S_0 (10)"
    );
    assert_eq!(ev1.get_cell_display(0, 3, 4), "782");
    let ev_undo_delta = ev1
        .collab_export_delta_native(&ev2.collab_state_vector())
        .unwrap();
    ev2.collab_import_delta_native(&ev_undo_delta, 703.0)
        .unwrap();
    assert_eq!(
        ev2.get_cell_display(0, 1, 1),
        "777",
        "R2-A2.4a: Peer #2 must also converge on intermediate value 777"
    );
    assert_eq!(ev2.get_cell_display(0, 3, 4), "782");

    // --- R2-A2.4b: Non-evicted edit on B2 ("10" -> "50") undone after Peer #2 concurrently writes
    //     `"9999"` must NOT emit a spurious base op or clobber Peer #2's concurrent edit! ---
    let mut c1 = WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap();
    let mut c2 = WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap();
    c1.set_collab_peer_id(51);
    c2.set_collab_peer_id(52);
    c1.set_cell_input_native(0, 1, 1, "50", 800.0).unwrap();
    let c2_sv0 = c2.collab_state_vector();
    let c1_d0 = c1.collab_export_delta_native(&c2_sv0).unwrap();
    c2.collab_import_delta_native(&c1_d0, 801.0).unwrap();
    assert_eq!(c2.get_cell_display(0, 1, 1), "50");

    // Peer #2 concurrently edits B2 = "9999" before receiving Peer #1's undo:
    c2.set_cell_input_native(0, 1, 1, "9999", 810.0).unwrap();
    let c2_d1 = c2
        .collab_export_delta_native(&c1.collab_state_vector())
        .unwrap();

    // Peer #1 undoes its own `"50"` edit, then both peers exchange deltas:
    assert!(c1.undo(805.0));
    assert_eq!(c1.get_cell_display(0, 1, 1), "10");
    let c1_undo_d = c1.collab_export_delta_native(&c2_sv0).unwrap();
    c2.collab_import_delta_native(&c1_undo_d, 811.0).unwrap();
    c1.collab_import_delta_native(&c2_d1, 811.0).unwrap();
    assert_eq!(
        c1.get_cell_display(0, 1, 1),
        "9999",
        "R2-A2.4b: Peer #1 undo must not clobber Peer #2 concurrent edit"
    );
    assert_eq!(c2.get_cell_display(0, 1, 1), "9999");
}

#[test]
fn round1_rswb_768mib_ceiling_accepts_large_expected_rswb_and_rejects_oversized_xlsx_header() {
    let over_128_mib = rspreadsheet_wasm::MAX_WASM_INPUT_BYTES + 1024;
    // Non-RSWB header claiming >128 MiB is rejected immediately on the first chunk (`PK\x03\x04` = .xlsx)!
    let mut bad_zip = WorkbookLoadSession::begin_chunked_native(over_128_mib, false).unwrap();
    let err = bad_zip
        .push_chunk_native(b"PK\x03\x04fake-oversized-zip")
        .expect_err("non-RSWB chunked session > 128 MiB must be rejected on chunk 1");
    assert_eq!(err.code(), "WASM_INPUT_TOO_LARGE");

    // >768 MiB is rejected up front even before chunks arrive
    let over_768_mib = rspreadsheet_wasm::MAX_RSWB_INPUT_BYTES + 1;
    assert!(WorkbookLoadSession::begin_chunked_native(over_768_mib, false).is_err());
}

#[test]
fn t2_d3_rswb_stream_decoder_load_session_handles_1byte_magic_splits_and_rejects_truncation() {
    let mut author = WorkbookEngine::new("vi-VN");
    author
        .set_cell_input_native(0, 0, 0, "Đơn hàng #2026-VN", 100.0)
        .unwrap();
    author
        .set_cell_input_native(0, 0, 1, "199500.5", 101.0)
        .unwrap();
    author
        .set_cell_input_native(0, 0, 2, "42", 102.0)
        .unwrap();
    author
        .set_cell_input_native(0, 0, 3, "=ROUND(B1*C1, 2)", 103.0)
        .unwrap();
    author
        .apply_styles_native(0, "0 0 0 3\tb=1&bg=#F3F4F6", 104.0)
        .unwrap();

    let rswb = author.export_rswb_native();
    assert!(rswb.starts_with(&RSWB_MAGIC));

    // 1. Adversarial 1-byte chunks across the 5-byte `RSWB\x01` magic boundary, then 7-byte chunks:
    let mut sess = WorkbookLoadSession::begin_chunked_native(rswb.len(), false).unwrap();
    for &b in &rswb[..5] {
        sess.push_chunk_native(std::slice::from_ref(&b)).unwrap();
    }
    for chunk in rswb[5..].chunks(7) {
        sess.push_chunk_native(chunk).unwrap();
    }
    sess.finish_chunks_native().unwrap();
    assert!(
        sess.push_chunk_native(b"extra").is_err(),
        "push_chunk after finish_chunks must be rejected"
    );
    assert_eq!(sess.phase(), "finalizing");
    assert!((sess.progress() - 1.0).abs() < 1e-9);

    let mut loaded = sess.finish_native().unwrap();
    loaded.set_locale("en-US");
    assert_eq!(loaded.get_cell_display(0, 0, 0), "Đơn hàng #2026-VN");
    assert_eq!(loaded.get_cell_display(0, 0, 1), "199500.5");
    assert_eq!(loaded.get_cell_display(0, 0, 2), "42");
    assert_eq!(loaded.get_cell_display(0, 0, 3), "8379021");

    // 2. Truncated `RSWB\x01` stream must fail cleanly (never panic or silently produce blank workbook):
    let truncated_len = (rswb.len() / 2).max(6);
    let mut trunc_sess = WorkbookLoadSession::begin_chunked_native(rswb.len(), false).unwrap();
    trunc_sess
        .push_chunk_native(&rswb[..truncated_len])
        .unwrap();
    trunc_sess.finish_chunks_native().unwrap();
    assert!(
        trunc_sess.finish_native().is_err(),
        "truncated RSWB stream must return an error on finish"
    );
}

#[test]
fn pr_review_3_collab_preserves_legacy_implicit_and_modern_dynamic_array_flags() {
    use rspreadsheet_model::{CellCoord, CellValue, FormulaId, Workbook};
    use rspreadsheet_xlsx::{FormulaExport, OpcArchive};

    // Build a pre-XLDAPR legacy .xlsx: A1=10, A2=20, A3=30, B2=<f>A1:A3*10</f> (no t="array", no XLDAPR).
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let sh = wb.sheet_mut(s0).unwrap();
    sh.ensure_grid_size(10, 6).unwrap();
    let r0 = sh.rows.id_at(0).unwrap();
    let r1 = sh.rows.id_at(1).unwrap();
    let r2 = sh.rows.id_at(2).unwrap();
    let c0 = sh.cols.id_at(0).unwrap();
    let c1 = sh.cols.id_at(1).unwrap();
    sh.set_value(r0, c0, CellValue::Number(10.0));
    sh.set_value(r1, c0, CellValue::Number(20.0));
    sh.set_value(r2, c0, CellValue::Number(30.0));
    sh.set_value(r1, c1, CellValue::Number(200.0));
    sh.set_formula(r1, c1, Some(FormulaId(1)));
    let mut fsrc = MapFormulaSource::default();
    fsrc.insert_coord(
        CellCoord::new(s0, r1, c1),
        FormulaExport {
            xml_formula: "A1:A3*10".to_string(),
            is_dynamic_array: false,
            spill_ref: None,
        },
    );
    let legacy_xlsx = write_xlsx_bytes_with_xf0(&wb, &fsrc, None).unwrap();

    // Peer 1 loads the legacy .xlsx and recalculates from scratch:
    let mut p1 = WorkbookEngine::load_bytes_native(&legacy_xlsx, true).unwrap();
    p1.set_collab_peer_id(71);
    assert_eq!(p1.get_cell_display(0, 1, 1), "200");
    assert_eq!(p1.get_cell_display(0, 2, 1), "");

    // Peer 1 enters a brand-new modern Excel 365 dynamic-array formula `=A1:A3*2` at C1 (row 0, col 2)
    // and triggers CRDT bootstrap + remote peer sync.
    p1.set_cell_input_native(0, 0, 2, "=A1:A3*2", 100.0).unwrap();
    assert_eq!(p1.get_cell_display(0, 0, 2), "20");
    assert_eq!(p1.get_cell_display(0, 1, 2), "40");
    assert_eq!(p1.get_cell_display(0, 2, 2), "60");

    let init_delta = p1.collab_export_delta_native(&[]).unwrap();
    let mut p2 = WorkbookEngine::join_room_native("en-US", 72, &init_delta, 101.0).unwrap();
    assert!(p2.is_collab_bootstrapped());

    // Peer 2 (active collab) must keep BOTH:
    // - Legacy pre-XLDAPR B2 (`=A1:A3*10`) as implicit intersection -> 200 (no spill into B3)
    // - Modern newly typed C1 (`=A1:A3*2`) as dynamic array -> spills C1:C3 = [20, 40, 60]
    assert_eq!(p2.get_cell_display(0, 1, 1), "200");
    assert_eq!(p2.get_cell_display(0, 2, 1), "");
    assert_eq!(p2.get_cell_display(0, 0, 2), "20");
    assert_eq!(p2.get_cell_display(0, 1, 2), "40");
    assert_eq!(p2.get_cell_display(0, 2, 2), "60");

    // In active collab mode on Peer 2, overwrite BOTH C1 and B2, then undo to exercise
    // `sync_formulas_after_collab` on both modern dynamic-array and legacy implicit-intersection formulas!
    p2.set_cell_input_native(0, 0, 2, "999", 110.0).unwrap();
    assert_eq!(p2.get_cell_display(0, 0, 2), "999");
    assert_eq!(p2.get_cell_display(0, 1, 2), "");
    assert!(p2.undo(111.0));
    // Modern `=A1:A3*2` must STILL spill after collab undo (must NOT flip to `is_legacy_implicit = true`)!
    assert_eq!(p2.get_cell_display(0, 0, 2), "20");
    assert_eq!(p2.get_cell_display(0, 1, 2), "40");
    assert_eq!(p2.get_cell_display(0, 2, 2), "60");

    p2.set_cell_input_native(0, 1, 1, "888", 112.0).unwrap();
    assert_eq!(p2.get_cell_display(0, 1, 1), "888");
    assert!(p2.undo(113.0));
    // Legacy `=A1:A3*10` must STILL stay implicit-intersection scalar after collab undo!
    assert_eq!(p2.get_cell_display(0, 1, 1), "200");
    assert_eq!(p2.get_cell_display(0, 2, 1), "");

    // Sync Peer 2's collab history back into Peer 1 (activating Peer 1's live collab) and mutate A2 -> 25!
    let d_back = p2
        .collab_export_delta_native(&p1.collab_state_vector())
        .unwrap();
    p1.collab_import_delta_native(&d_back, 114.0).unwrap();
    assert!(p1.is_collab_bootstrapped());

    p1.set_cell_input_native(0, 1, 0, "25", 115.0).unwrap();
    let d2 = p1
        .collab_export_delta_native(&p2.collab_state_vector())
        .unwrap();
    p2.collab_import_delta_native(&d2, 116.0).unwrap();
    for eng in [&p1, &p2] {
        assert_eq!(eng.get_cell_display(0, 1, 1), "250");
        assert_eq!(eng.get_cell_display(0, 2, 1), "");
        assert_eq!(eng.get_cell_display(0, 0, 2), "20");
        assert_eq!(eng.get_cell_display(0, 1, 2), "50");
        assert_eq!(eng.get_cell_display(0, 2, 2), "60");
    }

    // Exported `.xlsx` from Peer 2 must keep B2 as plain `<f>A1:A3*10</f>` (no `t="array"`).
    let out_xlsx = p2.save_xlsx_native().unwrap();
    let arch = OpcArchive::read(&out_xlsx).unwrap();
    let xml = String::from_utf8_lossy(arch.get("xl/worksheets/sheet1.xml").unwrap());
    let b2_pos = xml.find("r=\"B2\"").expect("B2 present in sheet1.xml");
    let b2_snippet = &xml[b2_pos..(b2_pos + 120).min(xml.len())];
    assert!(
        b2_snippet.contains("<f>A1:A3*10</f>") && !b2_snippet.contains("t=\"array\""),
        "legacy B2 must export without t=\"array\", got: {b2_snippet}"
    );
}
