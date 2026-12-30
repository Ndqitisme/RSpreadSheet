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

#[cfg(feature = "collab")]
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

#[test]
fn regression_a1_loaded_workbook_overwrites_preserve_formulas_on_undo() {
    use rspreadsheet_model::{CellCoord, CellValue, FormulaId, Workbook};
    use rspreadsheet_xlsx::FormulaExport;

    // Build a workbook with:
    // - A1 = 1, B1 = `=A1*2` (cached 2)
    // - A2 = 10, B2 = `=A2*3` (cached 30)
    // - A3 = "Nguyen Van", C1 = "An", C2 = "Binh", D1 = "Nguyen Van An", D2 = `=A1*2` (cached 2, overwritten by flash_fill)
    // - A4 = "Nguyen Thi" (for flash_fill context)
    // - E1 = "Alpha,Beta", F1 = `=A1*2` (cached 2, overwritten by split_text)
    // - G1 = unparseable verbatim formula `_xlfn.FUTURE_VENDOR_OP(A1;;)` with cached 42
    // - Rows 6..=9 (indices 5..=8) in cols H..I (7..=8) for sort / remove_duplicates / remove_blank_rows / randomize_range
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let sh = wb.sheet_mut(s0).unwrap();
    sh.ensure_grid_size(20, 14).unwrap();
    let mut fsrc = MapFormulaSource::default();
    let put_num = |sh: &mut rspreadsheet_model::SheetStore, r: u32, c: u32, v: f64| {
        let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
        sh.set_value(rid, cid, CellValue::Number(v));
    };
    let put_txt = |wb: &mut Workbook, r: u32, c: u32, s: &str| {
        let sid = wb.strings.intern(s);
        let sh = wb.sheet_mut(s0).unwrap();
        let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
        sh.set_value(rid, cid, CellValue::Text(sid));
    };
    let mut next_fid = 1u32;
    let mut put_fmla =
        |wb: &mut Workbook, fsrc: &mut MapFormulaSource, r: u32, c: u32, xml: &str, cached: f64| {
            let sh = wb.sheet_mut(s0).unwrap();
            let (rid, cid) = sh.cell_ids_at(r, c).unwrap();
            sh.set_value(rid, cid, CellValue::Number(cached));
            sh.set_formula(rid, cid, Some(FormulaId(next_fid)));
            next_fid += 1;
            fsrc.insert_coord(
                CellCoord::new(s0, rid, cid),
                FormulaExport {
                    xml_formula: xml.to_string(),
                    is_dynamic_array: false,
                    spill_ref: None,
                },
            );
        };

    {
        let sh = wb.sheet_mut(s0).unwrap();
        put_num(sh, 0, 0, 1.0); // A1 = 1
        put_num(sh, 1, 0, 10.0); // A2 = 10
    }
    put_fmla(&mut wb, &mut fsrc, 0, 1, "A1*2", 2.0); // B1 = =A1*2 -> 2
    put_fmla(&mut wb, &mut fsrc, 1, 1, "A2*3", 30.0); // B2 = =A2*3 -> 30
    put_txt(&mut wb, 12, 0, "Nguyen An"); // A13
    put_txt(&mut wb, 13, 0, "Tran Binh"); // A14
    put_txt(&mut wb, 14, 0, "Le Cuong"); // A15
    put_txt(&mut wb, 12, 1, "An"); // B13 seed for flash_fill (B14 blank, B15 formula =A1*2)
    put_fmla(&mut wb, &mut fsrc, 14, 1, "A1*2", 2.0); // B15 = =A1*2 -> 2
    put_txt(&mut wb, 0, 8, "Alpha,Beta"); // I1 (separated by >=2 blank cols from D!)
    put_fmla(&mut wb, &mut fsrc, 0, 9, "A1*2", 2.0); // J1 = =A1*2 -> 2
    put_fmla(&mut wb, &mut fsrc, 0, 10, "FUTURE_BAD_SYNTAX((A1)", 42.0); // K1 verbatim -> 42

    // Data block H6:I9 (rows 5..=8, cols 7..=8):
    // Row 5: H6="Dup", I6=100
    // Row 6: H7="Dup", I7=`=A1*2` (removed by remove_duplicates!)
    // Row 7: blank (H8="", I8="")
    // Row 8: H9="Unique", I9=`=A1*2` (compacted up over blank row 7 by remove_blank_rows!)
    put_txt(&mut wb, 5, 7, "Dup");
    {
        let sh = wb.sheet_mut(s0).unwrap();
        put_num(sh, 5, 8, 100.0);
    }
    put_txt(&mut wb, 6, 7, "Dup");
    put_fmla(&mut wb, &mut fsrc, 6, 8, "A1*2", 2.0);
    put_txt(&mut wb, 8, 7, "Unique");
    put_fmla(&mut wb, &mut fsrc, 8, 8, "A1*2", 2.0);

    let xlsx_bytes = write_xlsx_bytes_with_xf0(&wb, &fsrc, None).unwrap();
    let seed_for_rswb = WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap();
    let rswb_bytes = seed_for_rswb.export_rswb_native();

    let load_via = |use_rswb: bool| -> WorkbookEngine {
        let mut eng = if use_rswb {
            let mut sess =
                WorkbookLoadSession::begin_chunked_native(rswb_bytes.len(), false).unwrap();
            for ch in rswb_bytes.chunks(97) {
                sess.push_chunk_native(ch).unwrap();
            }
            sess.finish_chunks_native().unwrap();
            while !sess.step_native(64).unwrap() {}
            sess.finish_native().unwrap()
        } else {
            WorkbookEngine::load_bytes_native(&xlsx_bytes, false).unwrap()
        };
        eng.set_locale("en-US");
        assert!(!eng.is_collab_bootstrapped());
        eng
    };

    let assert_b1_live_formula = |eng: &mut WorkbookEngine, ctx: &str| {
        assert_eq!(
            eng.get_cell_formula(0, 0, 1).as_deref(),
            Some("=A1*2"),
            "{ctx}: B1 must keep formula =A1*2 after undo"
        );
        assert_eq!(
            eng.get_cell_display(0, 0, 1),
            "2",
            "{ctx}: B1 must display 2 after undo"
        );
        // Prove B1 is genuinely bound in CalcGraph by mutating A1 -> 5 and undoing back to 1!
        eng.set_cell_input_native(0, 0, 0, "5", 9000.0).unwrap();
        assert_eq!(
            eng.get_cell_display(0, 0, 1),
            "10",
            "{ctx}: B1 formula must recalculate dynamically when A1 changes"
        );
        assert!(eng.undo(9001.0));
        assert_eq!(eng.get_cell_display(0, 0, 1), "2");
    };

    for use_rswb in [false, true] {
        let tag = if use_rswb { "RSWB" } else { "XLSX" };

        // 1. clear_range_native (Delete key) + undo + redo + undo
        {
            let mut eng = load_via(use_rswb);
            eng.clear_range_native(0, &[0, 1, 0, 1], 100.0).unwrap();
            assert_eq!(eng.get_cell_display(0, 0, 1), "");
            assert_eq!(eng.get_cell_formula(0, 0, 1), None);
            assert!(eng.undo(101.0));
            assert!(!eng.is_collab_bootstrapped());
            assert_b1_live_formula(&mut eng, &format!("{tag}/clear_range"));
            // Redo clear, then undo again
            eng.clear_range_native(0, &[0, 1, 0, 1], 102.0).unwrap();
            assert!(eng.undo(103.0));
            assert!(eng.redo(104.0));
            assert_eq!(eng.get_cell_formula(0, 0, 1), None);
            assert!(eng.undo(105.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/clear_range_redo_undo"));
        }

        // 2. Direct manual overwrite (ungrouped & grouped: empty, number, auto-date, forced-text)
        for input in ["", "99", "2026-12-29", "'0123"] {
            let mut eng = load_via(use_rswb);
            eng.set_cell_input_native(0, 0, 1, input, 200.0).unwrap();
            assert_eq!(eng.get_cell_formula(0, 0, 1), None);
            assert!(
                eng.undo(201.0),
                "{tag}/set_cell_input({input}) must undo in 1 step"
            );
            assert_b1_live_formula(&mut eng, &format!("{tag}/set_cell_input_ungrouped({input})"));

            eng.begin_edit_group();
            eng.set_cell_input_native(0, 0, 1, input, 202.0).unwrap();
            eng.end_edit_group();
            assert!(eng.undo(203.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/set_cell_input_grouped({input})"));
        }

        // 3. apply_batch_tsv_native overwriting B1:B2
        {
            let mut eng = load_via(use_rswb);
            eng.apply_batch_tsv_native(0, 0, 1, "777\n888", 300.0)
                .unwrap();
            assert_eq!(eng.get_cell_formula(0, 0, 1), None);
            assert_eq!(eng.get_cell_formula(0, 1, 1), None);
            assert!(eng.undo(301.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/apply_batch_tsv"));
            assert_eq!(eng.get_cell_formula(0, 1, 1).as_deref(), Some("=A2*3"));
        }

        // 4. Copy + Paste ("all" & "values") and external paste_cells_native overwriting B1
        for mode in ["all", "values"] {
            let mut eng = load_via(use_rswb);
            eng.copy_range(0, &[0, 0, 0, 0], false); // copy plain A1=1
            eng.paste_native(0, &[0, 1, 0, 1], mode, "none", false, false, 400.0)
                .unwrap();
            assert_eq!(eng.get_cell_formula(0, 0, 1), None);
            assert!(eng.undo(401.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/paste({mode})"));
        }
        {
            let mut eng = load_via(use_rswb);
            eng.paste_cells_native(
                0,
                &[0, 1, 0, 1],
                &[],
                "555",
                None,
                "",
                &[],
                "all",
                "none",
                false,
                false,
                410.0,
            )
            .unwrap();
            assert_eq!(eng.get_cell_formula(0, 0, 1), None);
            assert!(eng.undo(411.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/paste_cells"));
        }

        // 5. Fill / Series: fill_range ("copy" & "series"), fill_right, fill_down, fill_steps
        for fill_mode in ["copy", "series"] {
            let mut eng = load_via(use_rswb);
            // Drag fill horizontally from A1 (plain 1) over B1 (=A1*2)
            eng.fill_range_native(0, &[0, 0, 0, 0], &[0, 0, 0, 1], fill_mode, 500.0)
                .unwrap();
            assert_eq!(eng.get_cell_formula(0, 0, 1), None);
            assert!(eng.undo(501.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/fill_range({fill_mode})"));
        }
        {
            let mut eng = load_via(use_rswb);
            assert_eq!(eng.fill_right(0, 0, 0, 0, 1), 1);
            assert_eq!(eng.get_cell_formula(0, 0, 1), None);
            assert!(eng.undo(510.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/fill_right"));
        }
        {
            let mut eng = load_via(use_rswb);
            // Copy plain B13="An" down over B14..B15 (`B15` has `=A1*2`) via fill_down!
            assert_eq!(eng.fill_down(0, 12, 1, 14, 1), 2);
            assert_eq!(eng.get_cell_formula(0, 14, 1), None);
            assert!(eng.undo(520.0));
            assert_eq!(eng.get_cell_formula(0, 14, 1).as_deref(), Some("=A1*2"));
            assert_eq!(eng.get_cell_display(0, 14, 1), "2");
        }
        {
            let mut eng = load_via(use_rswb);
            eng.fill_steps_native(0, &[0, 0, 0, 1], true, "linear", "10", "", 530.0)
                .unwrap();
            assert_eq!(eng.get_cell_formula(0, 0, 1), None);
            assert!(eng.undo(531.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/fill_steps"));
        }

        // 6. Smart Data & Goal Seek: flash_fill (fills B14 while protecting formula B15), randomize_range, goal_seek
        {
            let mut eng = load_via(use_rswb);
            let ff_json = eng.flash_fill(0, 12, 1, 14, 1);
            assert!(
                ff_json.contains("\"filled\":1"),
                "flash_fill expected 1 filled cell (B14, protecting formula B15), got {ff_json}"
            );
            assert_eq!(eng.get_cell_display(0, 13, 1), "Binh");
            assert_eq!(eng.get_cell_formula(0, 14, 1).as_deref(), Some("=A1*2"));
            assert!(eng.undo(600.0));
            assert_eq!(eng.get_cell_display(0, 13, 1), "");
            assert_eq!(eng.get_cell_formula(0, 14, 1).as_deref(), Some("=A1*2"));

            // randomize_range over B13:B15 (shuffles plain B13="An", blank B14, and formula B15=`=A1*2`) + undo
            let rnd_json = eng.randomize_range(0, 12, 1, 14, 1, 1.0);
            assert!(rnd_json.contains("\"shuffledRows\":3"));
            assert!(eng.undo(605.0));
            assert_eq!(eng.get_cell_display(0, 12, 1), "An");
            assert_eq!(eng.get_cell_display(0, 13, 1), "");
            assert_eq!(
                eng.get_cell_formula(0, 14, 1).as_deref(),
                Some("=A1*2"),
                "{tag}/randomize_range: B15 formula must survive undo"
            );
            assert_eq!(eng.get_cell_display(0, 14, 1), "2");

            // goal_seek_native on A1 -> B1=20, plus undo
            let gs = eng.goal_seek_native(0, (0, 1), 20.0, (0, 0), 610.0).unwrap();
            assert!(gs.is_some());
            assert_eq!(eng.get_cell_display(0, 0, 1), "20");
            assert!(eng.undo(611.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/goal_seek"));
        }

        // 7. Data Tools: split_text overwriting J1 (`=A1*2`), remove_duplicates, remove_blank_rows, sort_range
        {
            let mut eng = load_via(use_rswb);
            eng.split_text_with_options_native(
                0,
                &[0, 8, 0, 8],
                ",",
                false,
                None,
                None,
                &[],
                &[0, 8],
                700.0,
            )
            .unwrap();
            assert_eq!(eng.get_cell_display(0, 0, 9), "Beta");
            assert_eq!(eng.get_cell_formula(0, 0, 9), None);
            assert!(eng.undo(701.0));
            assert_eq!(
                eng.get_cell_formula(0, 0, 9).as_deref(),
                Some("=A1*2"),
                "{tag}/split_text: J1 formula must survive undo"
            );
            assert_eq!(eng.get_cell_display(0, 0, 9), "2");
        }
        {
            let mut eng = load_via(use_rswb);
            let removed = eng
                .remove_duplicates_native(0, &[5, 7, 8, 8], &[7], 710.0)
                .unwrap();
            assert_eq!(removed, 1);
            assert!(eng.undo(711.0));
            assert_eq!(
                eng.get_cell_formula(0, 6, 8).as_deref(),
                Some("=A1*2"),
                "{tag}/remove_duplicates: I7 formula must survive undo"
            );
            assert_eq!(eng.get_cell_formula(0, 8, 8).as_deref(), Some("=A1*2"));
        }
        {
            let mut eng = load_via(use_rswb);
            let rb_json = eng.remove_blank_rows(0, 5, 7, 8, 8);
            assert_eq!(rb_json, "{\"removedRows\":1}");
            assert!(eng.undo(720.0));
            assert_eq!(
                eng.get_cell_formula(0, 6, 8).as_deref(),
                Some("=A1*2"),
                "{tag}/remove_blank_rows: I7 formula must survive undo"
            );
            assert_eq!(
                eng.get_cell_formula(0, 8, 8).as_deref(),
                Some("=A1*2"),
                "{tag}/remove_blank_rows: I9 formula must survive undo"
            );
        }
        {
            let mut eng = load_via(use_rswb);
            // Sort A1:B2 descending by col 0 -> plain/formula rows swap over loaded formula cells
            eng.sort_range_native(0, &[0, 0, 1, 1], &[0, 0, 1, 0], &[], 730.0)
                .unwrap();
            assert!(eng.undo(731.0));
            assert_b1_live_formula(&mut eng, &format!("{tag}/sort_range"));
            assert_eq!(eng.get_cell_formula(0, 1, 1).as_deref(), Some("=A2*3"));
        }

        // 8. Verbatim unparseable formula K1 (`=FUTURE_BAD_SYNTAX((A1)` cached 42) survives clear + undo
        {
            let mut eng = load_via(use_rswb);
            assert_eq!(
                eng.get_cell_formula(0, 0, 10).as_deref(),
                Some("=FUTURE_BAD_SYNTAX((A1)")
            );
            assert_eq!(eng.get_cell_display(0, 0, 10), "42");
            eng.clear_range_native(0, &[0, 10, 0, 10], 800.0).unwrap();
            assert_eq!(eng.get_cell_formula(0, 0, 10), None);
            assert!(eng.undo(801.0));
            assert_eq!(
                eng.get_cell_formula(0, 0, 10).as_deref(),
                Some("=FUTURE_BAD_SYNTAX((A1)"),
                "{tag}/verbatim_clear: K1 verbatim formula must survive undo"
            );
            assert_eq!(eng.get_cell_display(0, 0, 10), "42");

            // Also verify post-undo LAN sync replicates restored formulas cleanly!
            #[cfg(feature = "collab")]
            {
                let delta = eng.collab_export_delta_native(&[]).unwrap();
                let peer = WorkbookEngine::join_room_native("en-US", 88, &delta, 810.0).unwrap();
                assert_eq!(peer.get_cell_formula(0, 0, 1).as_deref(), Some("=A1*2"));
                assert_eq!(peer.get_cell_display(0, 0, 1), "2");
                assert_eq!(
                    peer.get_cell_formula(0, 0, 10).as_deref(),
                    Some("=FUTURE_BAD_SYNTAX((A1)")
                );
                assert_eq!(peer.get_cell_display(0, 0, 10), "42");
            }
        }
    }
}

#[test]
fn regression_a2_all_14_array_formulas_survive_xlsx_and_rswb_save_reopen_and_edit() {
    use rspreadsheet_model::{CellCoord, CellValue, FormulaId, Workbook};
    use rspreadsheet_xlsx::FormulaExport;

    let mut author = WorkbookEngine::new("en-US");
    // A1:A5 = [10, 20, 30, 40, 50]
    for (r, v) in ["10", "20", "30", "40", "50"].into_iter().enumerate() {
        author
            .set_cell_input_native(0, r as u32, 0, v, 10.0 + r as f64)
            .unwrap();
    }
    // B1:B5 = [2, 3, 4, 5, 6]
    for (r, v) in ["2", "3", "4", "5", "6"].into_iter().enumerate() {
        author
            .set_cell_input_native(0, r as u32, 1, v, 20.0 + r as f64)
            .unwrap();
    }
    // C1:C5 = ["Táo", "Cam", "Táo", "Xoài", "Táo"]
    for (r, v) in ["Táo", "Cam", "Táo", "Xoài", "Táo"].into_iter().enumerate() {
        author
            .set_cell_input_native(0, r as u32, 2, v, 30.0 + r as f64)
            .unwrap();
    }
    // D1:D5 = ["Loại 1", "Loại 1", "Loại 2", "Loại 1", "Loại 1"]
    for (r, v) in ["Loại 1", "Loại 1", "Loại 2", "Loại 1", "Loại 1"]
        .into_iter()
        .enumerate()
    {
        author
            .set_cell_input_native(0, r as u32, 3, v, 40.0 + r as f64)
            .unwrap();
    }
    // E1:E5 = ["KHO-100", "KHO-200", "KHO-300", "KHO-400", "KHO-500"]
    for (r, v) in ["KHO-100", "KHO-200", "KHO-300", "KHO-400", "KHO-500"]
        .into_iter()
        .enumerate()
    {
        author
            .set_cell_input_native(0, r as u32, 4, v, 50.0 + r as f64)
            .unwrap();
    }
    // F1 = 0 (starts at 0 so the array branch of I3 is initially untaken at save time!)
    author.set_cell_input_native(0, 0, 5, "0", 60.0).unwrap();

    // 14 array formula patterns (+ untaken IF branch + multi-cell TRANSPOSE spill):
    // Pattern 1 deliberately sits on row 1 (G2) where implicit intersection on A1:A3*2 gives A2*2 = 40 instead of 120!
    // Patterns 2..14 sit on rows 6..18 outside A1:E5 where implicit intersection gives #VALUE!!
    let cases: &[(u32, u32, &str, &str, &str)] = &[
        // (row, col, formula, expected_initial_A1_10, expected_after_A1_15)
        (1, 6, "=SUM(A1:A3*2)", "120", "130"),
        (6, 6, "=SUM(A1:A5*B1:B5)", "700", "710"),
        (7, 6, "=SUM((C1:C5=\"Táo\")*A1:A5)", "90", "95"),
        (8, 6, "=SUMPRODUCT((C1:C5=\"Táo\")*(B1:B5>=4)*A1:A5)", "80", "80"),
        (9, 6, "=AVERAGE(IF(C1:C5=\"Táo\",A1:A5))", "30", "31.6666666666667"),
        (10, 6, "=MIN(IF(C1:C5=\"Táo\",A1:A5))", "10", "15"),
        (11, 6, "=MAX(IF(C1:C5=\"Táo\",A1:A5))", "50", "50"),
        (12, 6, "=MEDIAN(IF(C1:C5=\"Táo\",A1:A5))", "30", "30"),
        (13, 6, "=LARGE(IF(C1:C5=\"Táo\",A1:A5),2)", "30", "30"),
        (14, 6, "=COUNT(IF(A1:A5>=15,B1:B5))", "4", "5"),
        (
            15,
            6,
            "=INDEX(E1:E5,MATCH(1,(C1:C5=\"Táo\")*(D1:D5=\"Loại 2\"),0))",
            "KHO-300",
            "KHO-300",
        ),
        (16, 6, "=MMULT(TRANSPOSE(A1:A3),B1:B3)", "200", "210"),
        (
            17,
            6,
            "=SUM(IF(C1:C5=\"Táo\",IF(B1:B5>=2,A1:A5*2,0),0))",
            "180",
            "190",
        ),
        (18, 6, "=SUM(LEN(E1:E5))", "35", "35"),
        (
            19,
            6,
            "=LOOKUP(2,1/((C1:C5=\"Táo\")*(D1:D5=\"Loại 2\")),E1:E5)",
            "KHO-300",
            "KHO-300",
        ),
        (
            20,
            6,
            "=VLOOKUP(\"KHO-300\",IF({1,0},E1:E5,A1:A5),2,0)",
            "30",
            "30",
        ),
    ];

    for (idx, &(r, c, fmla, exp_init, _)) in cases.iter().enumerate() {
        author
            .set_cell_input_native(0, r, c, fmla, 100.0 + idx as f64)
            .unwrap();
        assert_eq!(
            author.get_cell_display(0, r, c),
            exp_init,
            "initial eval mismatch for pattern #{}: {fmla}",
            idx + 1
        );
    }
    // Multi-cell TRANSPOSE spill I1:K1 + untaken conditional array branch I3
    author
        .set_cell_input_native(0, 0, 8, "=TRANSPOSE(A1:A3)", 200.0)
        .unwrap();
    author
        .set_cell_input_native(0, 2, 8, "=IF(F1=1,SUM(A1:A3*2),0)", 201.0)
        .unwrap();
    assert_eq!(author.get_cell_display(0, 0, 8), "10");
    assert_eq!(author.get_cell_display(0, 0, 9), "20");
    assert_eq!(author.get_cell_display(0, 0, 10), "30");
    assert_eq!(author.get_cell_display(0, 2, 8), "0");

    let saved_xlsx = author.save_xlsx_native().unwrap();
    let saved_rswb = author.export_rswb_native();

    // Test reopen across: (1) .xlsx recalc=false, (2) .xlsx recalc=true, (3) RSWB chunked recalc=false, (4) RSWB chunked recalc=true
    for (label, use_rswb, recalc_on_load) in [
        ("xlsx/cached", false, false),
        ("xlsx/recalc", false, true),
        ("rswb/cached", true, false),
        ("rswb/recalc", true, true),
    ] {
        let mut reopened = if use_rswb {
            let mut sess =
                WorkbookLoadSession::begin_chunked_native(saved_rswb.len(), recalc_on_load)
                    .unwrap();
            for ch in saved_rswb.chunks(113) {
                sess.push_chunk_native(ch).unwrap();
            }
            sess.finish_chunks_native().unwrap();
            while !sess.step_native(128).unwrap() {}
            sess.finish_native().unwrap()
        } else {
            WorkbookEngine::load_bytes_native(&saved_xlsx, recalc_on_load).unwrap()
        };
        reopened.set_locale("en-US");

        for (idx, &(r, c, fmla, exp_init, _)) in cases.iter().enumerate() {
            assert_eq!(
                reopened.get_cell_display(0, r, c),
                exp_init,
                "{label} before edit: pattern #{} ({fmla}) mismatch",
                idx + 1
            );
        }

        // Edit dependent cell A1: 10 -> 15 and F1: 0 -> 1!
        reopened
            .set_cell_input_native(0, 0, 0, "15", 500.0)
            .unwrap();
        reopened.set_cell_input_native(0, 0, 5, "1", 501.0).unwrap();

        for (idx, &(r, c, fmla, _, exp_after)) in cases.iter().enumerate() {
            assert_eq!(
                reopened.get_cell_display(0, r, c),
                exp_after,
                "{label} after editing A1=15: pattern #{} ({fmla}) mismatch",
                idx + 1
            );
        }
        assert_eq!(reopened.get_cell_display(0, 0, 8), "15");
        assert_eq!(reopened.get_cell_display(0, 0, 9), "20");
        assert_eq!(reopened.get_cell_display(0, 0, 10), "30");
        assert_eq!(
            reopened.get_cell_display(0, 2, 8),
            "130",
            "{label}: untaken IF branch containing SUM(A1:A3*2) must evaluate as array after F1=1"
        );
    }

    // Also verify an external / pre-existing .xlsx saved WITHOUT `cm="1"` / `t="array"` (e.g. openpyxl / older save)
    // evaluates `=SUM(A1:A3*2)`, `=MAX(IF(...))`, `=INDEX(..., MATCH(1, (...)*(...), 0))` accurately on dependent edit!
    let mut ext_wb = Workbook::new();
    let s0 = ext_wb.active_sheet;
    {
        let sh = ext_wb.sheet_mut(s0).unwrap();
        sh.ensure_grid_size(12, 8).unwrap();
        for (r, v) in [10.0, 20.0, 30.0].into_iter().enumerate() {
            let (rid, cid) = sh.cell_ids_at(r as u32, 0).unwrap();
            sh.set_value(rid, cid, CellValue::Number(v));
        }
    }
    let mut ext_fsrc = MapFormulaSource::default();
    {
        let sh = ext_wb.sheet_mut(s0).unwrap();
        let (rid, cid) = sh.cell_ids_at(1, 1).unwrap(); // B2 (row 1, col 1)
        sh.set_value(rid, cid, CellValue::Number(120.0));
        sh.set_formula(rid, cid, Some(FormulaId(1)));
        ext_fsrc.insert_coord(
            CellCoord::new(s0, rid, cid),
            FormulaExport {
                xml_formula: "SUM(A1:A3*2)".to_string(),
                is_dynamic_array: false,
                spill_ref: None,
            },
        );
    }
    let ext_xlsx = write_xlsx_bytes_with_xf0(&ext_wb, &ext_fsrc, None).unwrap();
    let mut ext_eng = WorkbookEngine::load_bytes_native(&ext_xlsx, false).unwrap();
    ext_eng.set_locale("en-US");
    assert_eq!(ext_eng.get_cell_display(0, 1, 1), "120");
    ext_eng.set_cell_input_native(0, 0, 0, "15", 600.0).unwrap();
    assert_eq!(
        ext_eng.get_cell_display(0, 1, 1),
        "130",
        "external .xlsx without cm=1 must evaluate =SUM(A1:A3*2) as 130 (not 40!) after editing A1"
    );
}

#[test]
fn regression_b1_consecutive_and_multi_row_col_delete_undo_preserves_full_formula_ranges() {
    // 1. Fresh workbook (peer_id == 0 bootstrap axes): A1..A4 = 1,2,3,4; B10 = =SUM(A1:A4) = 10
    let mut eng = WorkbookEngine::new("en-US");
    for (r, v) in ["1", "2", "3", "4"].into_iter().enumerate() {
        eng.set_cell_input_native(0, r as u32, 0, v, 10.0 + r as f64)
            .unwrap();
    }
    eng.set_cell_input_native(0, 9, 1, "=SUM(A1:A4)", 20.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 9, 1), "10");

    // Consecutive bottom deletes: Row 4 (val 4) then Row 3 (val 3), then Undo 1 step -> must be 6 (1+2+3), NOT 3!
    eng.delete_rows(0, 3, 1, 30.0); // deletes A4=4 -> B9 is now at row 8
    assert_eq!(eng.get_cell_display(0, 8, 1), "6");
    assert_eq!(eng.get_cell_formula(0, 8, 1).as_deref(), Some("=SUM(A1:A3)"));

    eng.delete_rows(0, 2, 1, 31.0); // deletes A3=3 -> B9 moves to row 7
    assert_eq!(eng.get_cell_display(0, 7, 1), "3");
    assert_eq!(eng.get_cell_formula(0, 7, 1).as_deref(), Some("=SUM(A1:A2)"));

    assert!(eng.undo(32.0)); // Undoes deletion of A3=3 -> formula moves back to row 8 and MUST include A3!
    assert_eq!(
        eng.get_cell_formula(0, 8, 1).as_deref(),
        Some("=SUM(A1:A3)"),
        "B1 bottom consecutive delete + 1 undo must restore A3 into SUM(A1:A3)"
    );
    assert_eq!(
        eng.get_cell_display(0, 8, 1),
        "6",
        "B1 bottom consecutive delete + 1 undo must sum 1+2+3 = 6"
    );

    assert!(eng.undo(33.0)); // 2nd undo restores A4=4 -> 1+2+3+4 = 10
    assert_eq!(eng.get_cell_formula(0, 9, 1).as_deref(), Some("=SUM(A1:A4)"));
    assert_eq!(eng.get_cell_display(0, 9, 1), "10");

    // Redo x2 and Undo x2 cycle
    assert!(eng.redo(34.0));
    assert_eq!(eng.get_cell_display(0, 8, 1), "6");
    assert!(eng.redo(35.0));
    assert_eq!(eng.get_cell_display(0, 7, 1), "3");
    assert!(eng.undo(36.0));
    assert_eq!(eng.get_cell_display(0, 8, 1), "6");
    assert!(eng.undo(37.0));
    assert_eq!(eng.get_cell_display(0, 9, 1), "10");

    // Single-step 2-row deletion (`delete_rows(count = 2)`) at bottom, middle, and top + 1 undo -> 10!
    for (at_row, expected_after_del) in [(2u32, "3"), (1u32, "5"), (0u32, "7")] {
        eng.delete_rows(0, at_row, 2, 40.0 + at_row as f64);
        assert_eq!(eng.get_cell_display(0, 7, 1), expected_after_del);
        assert!(eng.undo(50.0 + at_row as f64));
        assert_eq!(
            eng.get_cell_display(0, 9, 1),
            "10",
            "single-step 2-row delete at {at_row} + 1 undo must restore 10"
        );
        assert_eq!(eng.get_cell_formula(0, 9, 1).as_deref(), Some("=SUM(A1:A4)"));
    }

    // Adversarial causal guard: brand-new row inserted AFTER deleting Row 4 must NOT be absorbed into shrunk SUM(A1:A3)!
    eng.delete_rows(0, 3, 1, 60.0);
    assert_eq!(eng.get_cell_display(0, 8, 1), "6");
    eng.insert_rows(0, 3, 1, 61.0);
    eng.set_cell_input_native(0, 3, 0, "999", 62.0).unwrap();
    assert_eq!(
        eng.get_cell_formula(0, 9, 1).as_deref(),
        Some("=SUM(A1:A3)"),
        "newly inserted post-deletion row at dead boundary must not expand shrunk range"
    );
    assert_eq!(eng.get_cell_display(0, 9, 1), "6");
    assert!(eng.undo(63.0)); // undo 999
    assert!(eng.undo(64.0)); // undo insert_rows
    assert!(eng.undo(65.0)); // undo delete_rows -> back to 10!
    assert_eq!(eng.get_cell_display(0, 9, 1), "10");

    // 2. Added sheet initial grid (`add_sheet`, peer_id != 0 initial 100x26 axes):
    //    test BOTH top (lo) and bottom (hi) consecutive row deletes + 1 undo, AND left/right col deletes + 1 undo!
    let s1 = eng.add_sheet(Some(String::from("Added")));
    for (r, v) in ["1", "2", "3", "4"].into_iter().enumerate() {
        eng.set_cell_input_native(s1, r as u32, 0, v, 72.0 + r as f64)
            .unwrap();
    }
    eng.set_cell_input_native(s1, 8, 1, "=SUM(A1:A4)", 78.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(s1, 8, 1), "10");

    // Top consecutive deletes on Added sheet initial rows: delete Row 1 (val 1 -> 9), delete new Row 1 (val 2 -> 7), Undo 1 step -> MUST be 9!
    eng.delete_rows(s1, 0, 1, 80.0);
    assert_eq!(eng.get_cell_display(s1, 7, 1), "9");
    eng.delete_rows(s1, 0, 1, 81.0);
    assert_eq!(eng.get_cell_display(s1, 6, 1), "7");
    assert!(eng.undo(82.0));
    assert_eq!(
        eng.get_cell_display(s1, 7, 1),
        "9",
        "B1 top consecutive delete on Added sheet rows + 1 undo must restore row 2 (2+3+4 = 9)"
    );
    assert_eq!(
        eng.get_cell_formula(s1, 7, 1).as_deref(),
        Some("=SUM(A1:A3)")
    );
    assert!(eng.undo(83.0));
    assert_eq!(eng.get_cell_display(s1, 8, 1), "10");

    // Bottom consecutive deletes on Added sheet initial rows: delete Row 4 (val 4 -> 6), delete Row 3 (val 3 -> 3), Undo 1 step -> MUST be 6!
    eng.delete_rows(s1, 3, 1, 84.0);
    assert_eq!(eng.get_cell_display(s1, 7, 1), "6");
    eng.delete_rows(s1, 2, 1, 85.0);
    assert_eq!(eng.get_cell_display(s1, 6, 1), "3");
    assert!(eng.undo(86.0));
    assert_eq!(
        eng.get_cell_display(s1, 7, 1),
        "6",
        "B1 bottom consecutive delete on Added sheet rows + 1 undo must restore row 3 (1+2+3 = 6)"
    );
    assert!(eng.undo(87.0));
    assert_eq!(eng.get_cell_display(s1, 8, 1), "10");

    // 3. Columns (`delete_cols`) on both Sheet 0 and Added sheet: C1..F1 (cols 2..=5) = 1,2,3,4; A10 = =SUM(C1:F1) = 10
    for target_sheet in [0u16, s1] {
        for (offset, v) in ["1", "2", "3", "4"].into_iter().enumerate() {
            eng.set_cell_input_native(target_sheet, 0, (2 + offset) as u32, v, 91.0 + offset as f64)
                .unwrap();
        }
        eng.set_cell_input_native(target_sheet, 9, 0, "=SUM(C1:F1)", 96.0)
            .unwrap();
        assert_eq!(eng.get_cell_display(target_sheet, 9, 0), "10");

        // Multi-col delete (2 cols at right, middle, left) + 1 undo -> 10
        for (at_col, expected_after_del) in [(4u32, "3"), (3u32, "5"), (2u32, "7")] {
            eng.delete_cols(target_sheet, at_col, 2, 96.5);
            assert_eq!(eng.get_cell_display(target_sheet, 9, 0), expected_after_del);
            assert!(eng.undo(96.8));
            assert_eq!(eng.get_cell_display(target_sheet, 9, 0), "10");
        }

        // Consecutive right-boundary col deletes + 1 undo -> 6, 2nd undo -> 10
        eng.delete_cols(target_sheet, 5, 1, 97.0);
        assert_eq!(eng.get_cell_display(target_sheet, 9, 0), "6");
        eng.delete_cols(target_sheet, 4, 1, 98.0);
        assert_eq!(eng.get_cell_display(target_sheet, 9, 0), "3");
        assert!(eng.undo(99.0));
        assert_eq!(
            eng.get_cell_display(target_sheet, 9, 0),
            "6",
            "B1 right-boundary consecutive col delete + 1 undo on sheet {target_sheet} must restore col E (1+2+3 = 6)"
        );
        assert!(eng.undo(100.0));
        assert_eq!(eng.get_cell_display(target_sheet, 9, 0), "10");

        // Consecutive left-boundary col deletes + 1 undo -> 9, 2nd undo -> 10
        eng.delete_cols(target_sheet, 2, 1, 101.0);
        assert_eq!(eng.get_cell_display(target_sheet, 9, 0), "9");
        eng.delete_cols(target_sheet, 2, 1, 102.0);
        assert_eq!(eng.get_cell_display(target_sheet, 9, 0), "7");
        assert!(eng.undo(103.0));
        assert_eq!(
            eng.get_cell_display(target_sheet, 9, 0),
            "9",
            "B1 left-boundary consecutive col delete + 1 undo on sheet {target_sheet} must restore col D (2+3+4 = 9)"
        );
        assert!(eng.undo(104.0));
        assert_eq!(eng.get_cell_display(target_sheet, 9, 0), "10");
    }

    // 4. Loaded `.xlsx` & `RSWB` workbooks (transitioning from unbootstrapped LocalDeltaUndo into CollabReplica on delete_rows)
    let saved_xlsx = eng.save_xlsx_native().unwrap();
    let saved_rswb = eng.export_rswb_native();
    for bytes in [&saved_xlsx, &saved_rswb] {
        let mut loaded = WorkbookEngine::load_bytes_native(bytes, false).unwrap();
        loaded.set_locale("en-US");
        assert!(!loaded.is_collab_bootstrapped());
        // Perform a pre-delete local edit so `build_replica_from_baseline_and_local_edits` is exercised!
        loaded
            .set_cell_input_native(0, 15, 0, "local-note", 200.0)
            .unwrap();
        assert!(!loaded.is_collab_bootstrapped());

        loaded.delete_rows(0, 2, 2, 201.0); // single-step 2-row delete
        assert_eq!(loaded.get_cell_display(0, 7, 1), "3");
        assert!(loaded.undo(202.0));
        assert_eq!(loaded.get_cell_display(0, 9, 1), "10");

        loaded.delete_rows(0, 3, 1, 203.0); // consecutive 2x 1-row delete
        loaded.delete_rows(0, 2, 1, 204.0);
        assert_eq!(loaded.get_cell_display(0, 7, 1), "3");
        assert!(loaded.undo(205.0));
        assert_eq!(loaded.get_cell_display(0, 8, 1), "6");
        assert!(loaded.undo(206.0));
        assert_eq!(loaded.get_cell_display(0, 9, 1), "10");
    }
}

#[test]
fn regression_c3_style_reset_clears_font_family_and_font_size_to_workbook_default() {
    use rspreadsheet_model::{CellStyle, Workbook};

    // 1. Blank workbook (default font: None / UI default, size: 11pt):
    let mut eng = WorkbookEngine::new("vi-VN");
    eng.set_cell_input_native(0, 0, 0, "Doanh thu", 10.0)
        .unwrap();
    eng.apply_styles_native(
        0,
        "0 0 0 0\tfont=Georgia\tsize=24\tb=1\ti=1\tu=1\ts=1\tfg=FFFF0000\tbg=FFFFFF00",
        11.0,
    )
    .unwrap();
    let styled_snap = eng.cell_snapshot(0, 0, 0);
    assert!(
        styled_snap.contains("\"fontFamily\":\"Georgia\"")
            && styled_snap.contains("\"fontSizePt\":24")
            && styled_snap.contains("\"bold\":true"),
        "expected Georgia 24pt bold in snapshot, got: {styled_snap}"
    );

    // Apply empty `font=` and `size=` reset patch (as emitted by Clear Formats):
    eng.apply_styles_native(
        0,
        "0 0 0 0\tfont=\tsize=\tb=0\ti=0\tu=0\ts=0\tfg=\tbg=\tha=general\tva=middle\tindent=0\tfmt=general\tbt=none:\tbr=none:\tbb=none:\tbl=none:",
        12.0,
    )
    .unwrap();
    let reset_snap = eng.cell_snapshot(0, 0, 0);
    assert!(
        !reset_snap.contains("fontFamily")
            && !reset_snap.contains("fontSizePt")
            && !reset_snap.contains("\"bold\":true"),
        "C3: empty font= and size= must reset font family and size back to 11pt default, got: {reset_snap}"
    );
    assert_eq!(eng.get_cell_display(0, 0, 0), "Doanh thu");

    // Undo restores Georgia 24pt bold; Redo clears back to default!
    assert!(eng.undo(13.0));
    let undone_snap = eng.cell_snapshot(0, 0, 0);
    assert!(
        undone_snap.contains("\"fontFamily\":\"Georgia\"")
            && undone_snap.contains("\"fontSizePt\":24")
    );
    assert!(eng.redo(14.0));
    let redone_snap = eng.cell_snapshot(0, 0, 0);
    assert!(!redone_snap.contains("fontFamily") && !redone_snap.contains("fontSizePt"));

    // 2. Loaded `.xlsx` with custom workbook Normal style (`xf[0]` = Times New Roman, 13pt):
    let wb = Workbook::new();
    let xf0 = CellStyle {
        font_family: Some(String::from("Times New Roman")),
        font_size_pt: 13.0,
        ..CellStyle::default()
    };
    let xlsx_with_xf0 =
        write_xlsx_bytes_with_xf0(&wb, &MapFormulaSource::default(), Some(&xf0)).unwrap();
    let mut loaded = WorkbookEngine::load_bytes_native(&xlsx_with_xf0, false).unwrap();
    loaded
        .set_cell_input_native(0, 1, 1, "Báo cáo", 20.0)
        .unwrap();
    loaded
        .apply_styles_native(0, "1 1 1 1\tfont=Courier New\tsize=28\tb=1", 21.0)
        .unwrap();
    let custom_snap = loaded.cell_snapshot(0, 1, 1);
    assert!(
        custom_snap.contains("\"fontFamily\":\"Courier New\"")
            && custom_snap.contains("\"fontSizePt\":28")
    );

    // Resetting via `font=\tsize=\tb=0` on a custom-xf0 workbook must restore `xf0` (Times New Roman 13pt)!
    loaded
        .apply_styles_native(0, "1 1 1 1\tfont=\tsize=\tb=0", 22.0)
        .unwrap();
    let xf0_reset_snap = loaded.cell_snapshot(0, 1, 1);
    assert!(
        xf0_reset_snap.contains("\"fontFamily\":\"Times New Roman\"")
            && xf0_reset_snap.contains("\"fontSizePt\":13")
            && !xf0_reset_snap.contains("\"bold\":true"),
        "C3: resetting font=/size= on custom-xf0 workbook must restore xf0 Times New Roman 13pt, got: {xf0_reset_snap}"
    );

    // Also verify `clear_formats_native` and `reset=1` over huge open-ended range `[0, 0, 1000000, 25]`
    loaded
        .apply_styles_native(0, "1 1 1 1\tfont=Impact\tsize=36\ti=1\tbg=FF00FF00", 23.0)
        .unwrap();
    loaded
        .clear_formats_native(0, &[0, 0, 1_000_000, 25], 24.0)
        .unwrap();
    let cleared_snap = loaded.cell_snapshot(0, 1, 1);
    assert!(
        cleared_snap.contains("\"fontFamily\":\"Times New Roman\"")
            && cleared_snap.contains("\"fontSizePt\":13")
            && !cleared_snap.contains("\"italic\":true")
            && !cleared_snap.contains("bgColor"),
        "C3: clear_formats_native must restore workbook xf0 style cleanly, got: {cleared_snap}"
    );
    assert_eq!(loaded.get_cell_display(0, 1, 1), "Báo cáo");
}

#[test]
fn vi_vn_unambiguous_comma_separator_decimal_guard_and_wrap_grow_only_row_height() {
    let mut eng = WorkbookEngine::new("vi-VN");
    eng.set_cell_input_native(0, 0, 0, "10", 1.0).unwrap();
    eng.set_cell_input_native(0, 0, 1, "20", 2.0).unwrap();

    // 1. Unambiguous comma argument separator in vi-VN without breaking Vietnamese decimal comma:
    eng.set_cell_input_native(0, 0, 2, "=SUM(A1, B1)", 3.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 2), "30");

    // `=SUM(10,5, 2)` must parse `10,5` as 10.5 and `, ` as ArgSep -> 12,5 (never 10 + 5 + 2 = 17!)
    eng.set_cell_input_native(0, 0, 3, "=SUM(10,5, 2)", 4.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 3), "12,5");

    // `=SUM(A1,5)` must parse `,` after cell ref `A1` as ArgSep -> 10 + 5 = 15
    eng.set_cell_input_native(0, 0, 4, "=SUM(A1,5)", 5.0)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 0, 4), "15");

    // Omitted arguments before digits in vi-VN (`,,2`, `, ,1`, `,,5`) must parse as empty ArgSep + integer,
    // while leading-comma decimals (`=,5`, `=IF(A1>0; ,5; 1)`) stay decimal `0,5`:
    eng.set_cell_input_native(0, 1, 0, "-5", 5.1).unwrap(); // A2 = -5
    eng.set_cell_input_native(0, 0, 1, "99", 5.2).unwrap(); // B1 = 99
    eng.set_cell_input_native(0, 1, 1, "=INDEX(A1:B1,,2)", 5.3)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 1, 1), "99");
    eng.set_cell_input_native(0, 1, 2, "=OFFSET(A1,,1)", 5.4)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 1, 2), "99");
    eng.set_cell_input_native(0, 1, 3, "=IF(A2>0,,5)", 5.5)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 1, 3), "5");
    eng.set_cell_input_native(0, 1, 4, "=,5", 5.6).unwrap();
    assert_eq!(eng.get_cell_display(0, 1, 4), "0,5");
    eng.set_cell_input_native(0, 1, 5, "=IF(A1>0; ,5; 1)", 5.7)
        .unwrap();
    assert_eq!(eng.get_cell_display(0, 1, 5), "0,5");

    // Broken syntax containing unquoted `[0-9],[0-9]` must NOT fall back blindly to EN_US:
    assert!(
        eng.set_cell_input_native(0, 0, 5, "=SUM(10,5+)", 6.0)
            .is_err(),
        "invalid vi-VN formula with decimal comma must fail cleanly"
    );
    assert!(
        eng.set_cell_input_native(0, 0, 5, "=SUM(1,5, 2+)", 7.0)
            .is_err(),
        "dangling operator with vi-VN decimal comma must fail cleanly"
    );

    // 2. Grow-only row auto-height when applying `wrap=1` (1 Undo step, never shrinks taller user row):
    let default_h = eng.row_height_px(0, 2);
    eng.set_cell_input_native(0, 2, 0, "Dòng 1\nDòng 2\nDòng 3", 10.0)
        .unwrap();
    eng.apply_styles_native(0, "2 0 2 0\twrap=1", 11.0).unwrap();
    let grown_h = eng.row_height_px(0, 2);
    assert!(
        grown_h > default_h + 15.0,
        "wrap=1 on 3-line cell must grow row height ({default_h} -> {grown_h})"
    );
    assert!(eng.undo(12.0));
    assert!(
        (eng.row_height_px(0, 2) - default_h).abs() < 0.5,
        "single Undo must restore original row height"
    );

    // Pre-sized tall user row (96px) must never shrink when enabling wrap=1 on short text:
    eng.set_cell_input_native(0, 3, 0, "Ngắn", 13.0).unwrap();
    eng.set_row_height(0, 3, 96.0, 14.0).unwrap();
    eng.apply_styles_native(0, "3 0 3 0\twrap=1", 15.0).unwrap();
    assert!(
        (eng.row_height_px(0, 3) - 96.0).abs() < 0.5,
        "wrap=1 must be grow-only and preserve taller user row height 96px"
    );
}
