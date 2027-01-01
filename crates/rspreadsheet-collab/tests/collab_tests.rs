//! Comprehensive integration & adversarial test suite for `rspreadsheet-collab`:
//! - HLC strict monotonicity, 16-bit logical carry, backward clock resilience, future drift guard
//! - Base-256 `FracKey` ordering, `RowId`/`ColId` tie-breaking, and 2,000-insert index-0 rebalancing
//! - 3-peer concurrent 2D CRDT convergence across all 6 delivery permutations, duplicate delivery,
//!   out-of-order op reversal, and gap-aware `StateVector` synchronization
//! - Per-Peer transaction-scoped Undo/Redo preserving collaborators' concurrent edits
//! - Time-Travel (`checkout_at`) & `RSSN v2` snapshot compaction / catch-up
//! - `RSWS v1` byte-for-byte wire compatibility against `@rspreadsheet/collab` golden vectors,
//!   exhaustive truncation fuzzing, reserved flag checks, and `16 MiB` hard frame ceiling

use rspreadsheet_collab::{
    AckCheckpointFrame, ClientHelloFrame, CollabError, CollabReplica, CrdtValue,
    DEFAULT_MAX_DRIFT_MS, ErrorFrame, FracKey, HLC_MAX_LOGICAL, Hlc, HlcClock,
    JS_MAX_SAFE_INTEGER, LocalMutation, MAX_COLOR_SLOT, MAX_FRACKEY_LEN, MAX_RSWS_FRAME_BYTES,
    OpDeltaFrame, PeerPresence, PresenceUpdateFrame, RSWS_PROTOCOL_VERSION, RswsCodecOptions,
    RswsErrorKind, RswsFrame, RswsPeerPresence, ServerWelcomeFrame, StableCellCoord,
    StableCellRange, StateVector, VisualCellCoord, VisualCellRange, decode_compacted_state,
    decode_rsop_delta, decode_rsws_frame, decode_rsws_frame_with_options, encode_rsop_delta,
    encode_rsws_frame, encode_rsws_frame_with_options, is_retryable_rsws_error_code,
    rebalance_around_index, rebalance_window, rsws_error_code,
};
use rspreadsheet_model::{
    AxisMetric, BorderEdge, BorderStyle, CellBorders, CellCoord, CellError, CellStyle, CellValue,
    ColId, HorizontalAlign, MergedRegion, RowId, RuleId, SheetId, SheetStore, UnderlineStyle, Workbook,
};

fn decode_hex(hex: &str) -> Vec<u8> {
    assert_eq!(hex.len() % 2, 0, "hex string must have even length");
    let mut out = Vec::with_capacity(hex.len() / 2);
    let bytes = hex.as_bytes();
    for i in (0..bytes.len()).step_by(2) {
        let hi = (bytes[i] as char).to_digit(16).expect("valid hex digit") as u8;
        let lo = (bytes[i + 1] as char)
            .to_digit(16)
            .expect("valid hex digit") as u8;
        out.push((hi << 4) | lo);
    }
    out
}

/* ============================================================================
 * 1. Hybrid Logical Clock (HLC) Monotonicity & Drift Guards
 * ============================================================================ */

#[test]
fn hlc_strict_monotonicity_backward_clock_logical_carry_and_drift_rejection() {
    let mut clock = HlcClock::new(7);

    // Tick at now_ms = 0 must still produce > Hlc::ZERO
    let t0 = clock.tick(0);
    assert!(t0 > Hlc::ZERO);
    assert_eq!(t0.wall_ms(), 0);
    assert_eq!(t0.logical(), 1);
    assert_eq!(t0.peer_id, 7);

    // Normal forward progression resets logical counter to 0
    let t1 = clock.tick(50_000);
    assert_eq!(t1.wall_ms(), 50_000);
    assert_eq!(t1.logical(), 0);
    assert!(t1 > t0);

    // Physical clock jumps backward by 40 seconds -> HLC remains strictly monotonic!
    let t2 = clock.tick(10_000);
    assert_eq!(t2.wall_ms(), 50_000);
    assert_eq!(t2.logical(), 1);
    assert!(t2 > t1);

    // 70,000 rapid ticks within the same millisecond must carry cleanly past u16::MAX (65,535)
    // into wall_ms + 1 without wrapping backward!
    let mut prev = t2;
    for _ in 0..70_000 {
        let next = clock.tick(50_000);
        assert!(next > prev, "HLC must strictly increase across logical 16-bit carry");
        prev = next;
    }
    assert_eq!(prev.wall_ms(), 50_001);
    assert!(prev.logical() > 0);

    // Observing a remote clock slightly ahead within drift tolerance advances local HLC past remote
    let remote_ok = Hlc::new(60_000, HLC_MAX_LOGICAL, 99);
    let after_obs = clock
        .observe(remote_ok, 55_000)
        .expect("5s drift is within default 300s limit");
    assert!(after_obs > remote_ok);
    assert_eq!(after_obs.wall_ms(), 60_001);
    assert_eq!(after_obs.logical(), 0);

    // Observing a remote clock beyond `now_ms + DEFAULT_MAX_DRIFT_MS` is rejected without poisoning local clock!
    let before_bad = clock.current();
    let remote_poison = Hlc::new(55_000 + DEFAULT_MAX_DRIFT_MS + 1, 0, 99);
    let err = clock
        .observe(remote_poison, 55_000)
        .expect_err("excessive future drift must fail");
    assert!(matches!(err, CollabError::ClockDriftExceeded { .. }));
    assert_eq!(
        clock.current(),
        before_bad,
        "rejected future HLC must not poison local clock"
    );

    // Peer ID tie-breaker provides total order at identical (wall_ms, logical)
    assert!(Hlc::new(12345, 3, 1) < Hlc::new(12345, 3, 2));
}

/* ============================================================================
 * 2. FracKey & 2,000 Consecutive Index-0 Insertions Rebalance Test
 * ============================================================================ */

#[test]
fn frackey_between_edge_cases_and_2000_insertions_at_index_zero_stay_bounded() {
    // Adversarial carry-chain boundary `[0x7F, 0xFF, ..., 0xFF]` vs `[0x80]`
    let left_chain = FracKey(vec![0x7F, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF]);
    let right_80 = FracKey(vec![0x80]);
    let mid = FracKey::between(Some(&left_chain), Some(&right_80));
    assert!(mid.is_valid());
    assert!(left_chain < mid && mid < right_80);

    // Invalid keys (empty or trailing 0x00) and inverted bounds are rejected
    assert_eq!(FracKey::try_from_bytes(vec![]), Err(CollabError::InvalidFracKey));
    assert_eq!(
        FracKey::try_from_bytes(vec![0x80, 0x00]),
        Err(CollabError::InvalidFracKey)
    );
    assert_eq!(
        FracKey::try_between(Some(&right_80), Some(&left_chain)),
        Err(CollabError::InvalidFracKeyOrder)
    );

    // Direct FracKey test: 2,000 consecutive insertions at index 0 with automatic window rebalance
    let mut items: Vec<(u32, FracKey)> = Vec::with_capacity(2_000);
    for seq in 0..2_000u32 {
        let right = items.first().map(|(_, k)| k);
        let key = FracKey::between(None, right);
        let needs_reb = key.len() > MAX_FRACKEY_LEN;
        items.insert(0, (seq, key));
        if needs_reb {
            let cur_keys: Vec<FracKey> = items.iter().map(|(_, k)| k.clone()).collect();
            let (lo, hi, rebalanced) = rebalance_around_index(&cur_keys, 0, 12).unwrap();
            for (slot, new_k) in items[lo..hi].iter_mut().zip(rebalanced) {
                slot.1 = new_k;
            }
        }
        assert!(
            items[0].1.len() <= MAX_FRACKEY_LEN,
            "key length at iteration {seq} exceeded 24 bytes: {}",
            items[0].1.len()
        );
    }

    assert_eq!(items.len(), 2_000);
    for i in 0..2_000 {
        // Inserted 0, 1, ..., 1999 always at index 0 -> final order must be 1999, 1998, ..., 0
        assert_eq!(items[i].0, (1_999 - i) as u32);
        assert!(items[i].1.is_valid());
        assert!(
            items[i].1.len() <= MAX_FRACKEY_LEN,
            "key[{i}] len {} > 24",
            items[i].1.len()
        );
        if i + 1 < items.len() {
            assert!(items[i].1 < items[i + 1].1, "strictly ascending keys at {i}");
        }
    }

    // Explicit `rebalance_window` slice test
    let mut slice = vec![
        FracKey(vec![0x00, 0x00, 0x00, 0x01]),
        FracKey(vec![0x00, 0x00, 0x00, 0x02]),
        FracKey(vec![0x00, 0x00, 0x00, 0x03]),
    ];
    rebalance_window(&mut slice, None, Some(&FracKey(vec![0x80]))).unwrap();
    assert!(slice[0] < slice[1] && slice[1] < slice[2] && slice[2] < FracKey(vec![0x80]));
    assert!(slice.iter().all(|k| k.len() == 1));
}

#[test]
fn replica_2000_consecutive_row_insertions_at_index_zero_rebalance_and_converge() {
    let sheet = SheetId(0);
    let mut wb_a = Workbook::empty();
    wb_a.push_sheet(SheetStore::with_dimensions(sheet, "Sheet1", 1, 2))
        .unwrap();

    let mut wb_b = wb_a.clone();
    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 1_000);
    rep_b.bootstrap_from_workbook(&wb_b, 1_000);

    let c0 = wb_a.sheet(sheet).unwrap().cols.id_at(0).unwrap();

    for i in 0..2_000u32 {
        let now = 2_000 + (i as u64);
        rep_a.apply_local_mutation(
            &mut wb_a,
            LocalMutation::InsertRows {
                sheet,
                at_visual_idx: 0,
                count: 1,
            },
            now,
        );
        let inserted_rid = wb_a.sheet(sheet).unwrap().rows.id_at(0).unwrap();
        let fk = rep_a.row_frackey(sheet, inserted_rid).unwrap();
        assert!(
            fk.len() <= MAX_FRACKEY_LEN,
            "CollabReplica row FracKey exceeded 24 bytes at insert #{i}: len={}",
            fk.len()
        );
        rep_a.apply_local_mutation(
            &mut wb_a,
            LocalMutation::set_cell_value(sheet, inserted_rid, c0, i as f64),
            now,
        );
    }

    assert_eq!(wb_a.sheet(sheet).unwrap().rows.len(), 2_001);
    for (idx, rid) in wb_a.sheet(sheet).unwrap().rows.iter() {
        let fk = rep_a.row_frackey(sheet, rid).unwrap();
        assert!(fk.len() <= MAX_FRACKEY_LEN);
        if idx < 2_000 {
            let expected = (1_999 - idx) as f64;
            assert_eq!(
                wb_a.sheet(sheet).unwrap().get_value(rid, c0),
                CellValue::Number(expected)
            );
        }
    }

    // Replicate to Peer B and verify 100% convergence
    let sv_b = rep_b.encode_state_vector();
    let delta = rep_a.export_delta_since(&sv_b).unwrap();
    rep_b.import_remote_delta(&mut wb_b, &delta, 5_000).unwrap();
    assert_eq!(wb_a, wb_b);
}

/* ============================================================================
 * 3. 3-Peer Concurrent Convergence Across All Permutations, Duplicates & Reversed Ops
 * ============================================================================ */

#[test]
fn three_peers_concurrent_edits_tombstones_moves_merges_sheets_converge_all_permutations() {
    let s0 = SheetId(0);
    let mut base_wb = Workbook::empty();
    let mut init_sheet = SheetStore::with_dimensions(s0, "Sheet1", 6, 5);
    let r0 = init_sheet.rows.id_at(0).unwrap();
    let r1 = init_sheet.rows.id_at(1).unwrap();
    let r2 = init_sheet.rows.id_at(2).unwrap(); // Will be tombstoned by Peer B while Peer C edits it!
    let r3 = init_sheet.rows.id_at(3).unwrap();
    let r4 = init_sheet.rows.id_at(4).unwrap();
    let r5 = init_sheet.rows.id_at(5).unwrap();
    let c0 = init_sheet.cols.id_at(0).unwrap();
    let c1 = init_sheet.cols.id_at(1).unwrap();
    let c2 = init_sheet.cols.id_at(2).unwrap();
    let c3 = init_sheet.cols.id_at(3).unwrap();
    let c4 = init_sheet.cols.id_at(4).unwrap();

    init_sheet.set_value(r0, c0, CellValue::Number(1.0));
    init_sheet.set_value(r2, c1, CellValue::Number(50.0));
    init_sheet
        .add_merge(MergedRegion::new(r4, c0, r5, c1))
        .unwrap();
    base_wb.push_sheet(init_sheet).unwrap();

    // Generate concurrent offline deltas on Peers A (1), B (2), and C (3)
    let mut wb_a_orig = base_wb.clone();
    let mut rep_a_orig = CollabReplica::new(1);
    rep_a_orig.bootstrap_from_workbook(&wb_a_orig, 1_000);
    let base_sv = rep_a_orig.encode_state_vector();

    let mut wb_b_orig = base_wb.clone();
    let mut rep_b_orig = CollabReplica::new(2);
    rep_b_orig.bootstrap_from_workbook(&wb_b_orig, 1_000);

    let mut wb_c_orig = base_wb.clone();
    let mut rep_c_orig = CollabReplica::new(3);
    rep_c_orig.bootstrap_from_workbook(&wb_c_orig, 1_000);

    // --- Peer A concurrent actions ---
    // 1. Insert 2 rows at visual index 1 (same spot as Peer B & C!)
    rep_a_orig.apply_local_mutation(
        &mut wb_a_orig,
        LocalMutation::InsertRows {
            sheet: s0,
            at_visual_idx: 1,
            count: 2,
        },
        2_000,
    );
    let ra_ins0 = wb_a_orig.sheet(s0).unwrap().rows.id_at(1).unwrap();
    rep_a_orig.apply_local_mutation(
        &mut wb_a_orig,
        LocalMutation::set_cell_value(s0, ra_ins0, c0, "Hàng mới từ Peer A"),
        2_005,
    );
    // 2. Move r3 to visual index 0
    rep_a_orig.apply_local_mutation(
        &mut wb_a_orig,
        LocalMutation::MoveRow {
            sheet: s0,
            row: r3,
            target_visual_idx: 0,
        },
        2_010,
    );
    // 3. Edit A1 (`(r0, c0)`) with formula and resize column c0
    rep_a_orig.apply_local_mutation(
        &mut wb_a_orig,
        LocalMutation::set_cell_formula(s0, r0, c0, "=SUM(B1:B5)", 150.0),
        2_015,
    );
    rep_a_orig.apply_local_mutation(
        &mut wb_a_orig,
        LocalMutation::SetColMetric {
            sheet: s0,
            col: c0,
            metric: AxisMetric::explicit(180),
        },
        2_020,
    );
    // 4. Add a new worksheet and populate a cell on it
    rep_a_orig.apply_local_mutation(
        &mut wb_a_orig,
        LocalMutation::AddSheet {
            name: "Báo cáo Q4".to_owned(),
        },
        2_025,
    );
    let s_q4 = wb_a_orig.sheet_id_by_name("Báo cáo Q4").unwrap();
    rep_a_orig.apply_local_mutation(
        &mut wb_a_orig,
        LocalMutation::InsertRows {
            sheet: s_q4,
            at_visual_idx: 0,
            count: 2,
        },
        2_026,
    );
    rep_a_orig.apply_local_mutation(
        &mut wb_a_orig,
        LocalMutation::InsertCols {
            sheet: s_q4,
            at_visual_idx: 0,
            count: 2,
        },
        2_027,
    );
    let q4_r0 = wb_a_orig.sheet(s_q4).unwrap().rows.id_at(0).unwrap();
    let q4_c0 = wb_a_orig.sheet(s_q4).unwrap().cols.id_at(0).unwrap();
    rep_a_orig.apply_local_mutation(
        &mut wb_a_orig,
        LocalMutation::set_cell_value(s_q4, q4_r0, q4_c0, 2026.0),
        2_028,
    );

    // --- Peer B concurrent actions ---
    // 1. Insert 2 rows at the EXACT SAME visual index 1!
    rep_b_orig.apply_local_mutation(
        &mut wb_b_orig,
        LocalMutation::InsertRows {
            sheet: s0,
            at_visual_idx: 1,
            count: 2,
        },
        2_000,
    );
    let rb_ins0 = wb_b_orig.sheet(s0).unwrap().rows.id_at(1).unwrap();
    rep_b_orig.apply_local_mutation(
        &mut wb_b_orig,
        LocalMutation::set_cell_value(s0, rb_ins0, c1, "Hàng mới từ Peer B"),
        2_006,
    );
    // 2. Delete row `r2` (Tombstone!)
    rep_b_orig.apply_local_mutation(
        &mut wb_b_orig,
        LocalMutation::DeleteRows {
            sheet: s0,
            rows: vec![r2],
        },
        2_012,
    );
    // 3. Style `(r0, c0)` bold + Warm Stone accent fill, and overwrite `(r0, c0)` at newer HLC 2_030
    let bold_style = CellStyle {
        bold: true,
        italic: true,
        underline: UnderlineStyle::Single,
        fg_argb: Some(0xFF1F_2937),
        bg_argb: Some(0xFFFE_F3C7),
        borders: CellBorders::all(BorderEdge::new(BorderStyle::Thin, Some(0xFFD9_7706))),
        h_align: HorizontalAlign::Right,
        ..CellStyle::default()
    };
    rep_b_orig.apply_local_mutation(
        &mut wb_b_orig,
        LocalMutation::SetStyle {
            sheet: s0,
            row: r0,
            col: c0,
            style: bold_style.clone(),
        },
        2_018,
    );
    rep_b_orig.apply_local_mutation(
        &mut wb_b_orig,
        LocalMutation::set_cell_value(s0, r0, c0, 999.5),
        2_030,
    );
    // 4. Add merge `c2..c3` on `r0..r1` and rename Sheet1
    rep_b_orig.apply_local_mutation(
        &mut wb_b_orig,
        LocalMutation::AddMerge {
            sheet: s0,
            region: MergedRegion::new(r0, c2, r1, c3),
        },
        2_032,
    );
    rep_b_orig.apply_local_mutation(
        &mut wb_b_orig,
        LocalMutation::RenameSheet {
            sheet: s0,
            new_name: "Tổng hợp".to_owned(),
        },
        2_035,
    );

    // --- Peer C concurrent actions ---
    // 1. Also insert 1 row at visual index 1!
    rep_c_orig.apply_local_mutation(
        &mut wb_c_orig,
        LocalMutation::InsertRows {
            sheet: s0,
            at_visual_idx: 1,
            count: 1,
        },
        2_000,
    );
    // 2. Edit a cell ON ROW `r2` (which Peer B concurrently deleted!) + move `r2`!
    rep_c_orig.apply_local_mutation(
        &mut wb_c_orig,
        LocalMutation::set_cell_value(s0, r2, c1, "Sửa trên hàng bị xóa"),
        2_040,
    );
    rep_c_orig.apply_local_mutation(
        &mut wb_c_orig,
        LocalMutation::MoveRow {
            sheet: s0,
            row: r2,
            target_visual_idx: 5,
        },
        2_041,
    );
    // 3. Insert column at visual index 0, move column c2, delete column c4
    rep_c_orig.apply_local_mutation(
        &mut wb_c_orig,
        LocalMutation::InsertCols {
            sheet: s0,
            at_visual_idx: 0,
            count: 1,
        },
        2_042,
    );
    rep_c_orig.apply_local_mutation(
        &mut wb_c_orig,
        LocalMutation::MoveCol {
            sheet: s0,
            col: c2,
            target_visual_idx: 0,
        },
        2_043,
    );
    rep_c_orig.apply_local_mutation(
        &mut wb_c_orig,
        LocalMutation::DeleteCols {
            sheet: s0,
            cols: vec![c4],
        },
        2_044,
    );
    // 4. Overlapping merge on `(r0..r1, c3..c3/c1..c2)` at higher HLC 2_050 (beats Peer B's `c2..c3` merge!)
    rep_c_orig.apply_local_mutation(
        &mut wb_c_orig,
        LocalMutation::AddMerge {
            sheet: s0,
            region: MergedRegion::new(r0, c1, r1, c2),
        },
        2_050,
    );

    let delta_a = rep_a_orig.export_delta_since(&base_sv).unwrap();
    let delta_b = rep_b_orig.export_delta_since(&base_sv).unwrap();
    let delta_c = rep_c_orig.export_delta_since(&base_sv).unwrap();

    // Also construct a completely REVERSED-OP delta (where DeleteRow, SetCell, MoveRow precede InsertRow & AddSheet!)
    let mut all_ops = Vec::new();
    all_ops.extend(decode_rsop_delta(&delta_a).unwrap());
    all_ops.extend(decode_rsop_delta(&delta_b).unwrap());
    all_ops.extend(decode_rsop_delta(&delta_c).unwrap());
    all_ops.reverse();
    let reversed_all_delta = encode_rsop_delta(&all_ops);

    let deltas = [&delta_a, &delta_b, &delta_c];
    let permutations: [[usize; 3]; 6] = [
        [0, 1, 2],
        [0, 2, 1],
        [1, 0, 2],
        [1, 2, 0],
        [2, 0, 1],
        [2, 1, 0],
    ];

    let mut reference_wb: Option<Workbook> = None;

    for perm in permutations {
        let mut wb = base_wb.clone();
        let mut rep = CollabReplica::new(10);
        rep.bootstrap_from_workbook(&wb, 1_000);

        // Apply in permutation order
        for &idx in &perm {
            rep.import_remote_delta(&mut wb, deltas[idx], 3_000)
                .unwrap();
        }
        // Re-apply every delta a SECOND time in reverse order to verify 100% idempotency!
        for &idx in perm.iter().rev() {
            let dirty_dup = rep
                .import_remote_delta(&mut wb, deltas[idx], 3_005)
                .unwrap();
            assert!(
                dirty_dup.is_empty(),
                "duplicate delta delivery must be a strict 0-dirty no-op"
            );
        }

        // Verify semantic outcomes on the converged workbook
        let main_sheet = wb.sheet(s0).expect("s0 exists");
        assert_eq!(main_sheet.name, "Tổng hợp");
        assert!(
            !main_sheet.rows.contains(r2),
            "tombstoned row r2 must remain deleted even when Peer C edited and moved it concurrently"
        );
        assert!(
            !main_sheet.cols.contains(c4),
            "tombstoned col c4 must remain deleted"
        );
        assert_eq!(
            main_sheet.get_value(r0, c0),
            CellValue::Number(999.5),
            "Peer B's newer HLC value on A1 wins"
        );
        let a1_style = main_sheet.get_style(r0, c0);
        assert_eq!(wb.styles.get(a1_style), &bold_style);
        assert_eq!(main_sheet.cols.metric_of(c0).size_px, 180);
        assert!(wb.sheet_by_name("Báo cáo Q4").is_some());

        match &reference_wb {
            None => reference_wb = Some(wb),
            Some(expected) => assert_eq!(
                &wb, expected,
                "permutation {perm:?} diverged from reference workbook!"
            ),
        }
    }

    // Also verify convergence when ALL individual ops arrive in strict reverse causal order
    let mut wb_rev = base_wb.clone();
    let mut rep_rev = CollabReplica::new(11);
    rep_rev.bootstrap_from_workbook(&wb_rev, 1_000);
    rep_rev
        .import_remote_delta(&mut wb_rev, &reversed_all_delta, 3_000)
        .unwrap();
    assert_eq!(&wb_rev, reference_wb.as_ref().unwrap());

    // Also verify Peer A, Peer B, Peer C themselves converge identically when receiving each other's deltas
    rep_a_orig
        .import_remote_delta(&mut wb_a_orig, &delta_b, 3_000)
        .unwrap();
    rep_a_orig
        .import_remote_delta(&mut wb_a_orig, &delta_c, 3_000)
        .unwrap();

    rep_b_orig
        .import_remote_delta(&mut wb_b_orig, &delta_c, 3_000)
        .unwrap();
    rep_b_orig
        .import_remote_delta(&mut wb_b_orig, &delta_a, 3_000)
        .unwrap();

    rep_c_orig
        .import_remote_delta(&mut wb_c_orig, &delta_a, 3_000)
        .unwrap();
    rep_c_orig
        .import_remote_delta(&mut wb_c_orig, &delta_b, 3_000)
        .unwrap();

    assert_eq!(wb_a_orig, wb_b_orig);
    assert_eq!(wb_b_orig, wb_c_orig);
    assert_eq!(&wb_a_orig, reference_wb.as_ref().unwrap());
}

#[test]
fn gap_aware_state_vector_recovers_missing_middle_op_after_out_of_order_delivery() {
    let s0 = SheetId(0);
    let mut wb_a = Workbook::empty();
    wb_a.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 3, 1))
        .unwrap();
    let mut wb_b = wb_a.clone();

    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 100);
    rep_b.bootstrap_from_workbook(&wb_b, 100);
    let sv0 = rep_b.encode_state_vector();

    let r0 = wb_a.sheet(s0).unwrap().rows.id_at(0).unwrap();
    let r1 = wb_a.sheet(s0).unwrap().rows.id_at(1).unwrap();
    let r2 = wb_a.sheet(s0).unwrap().rows.id_at(2).unwrap();
    let c0 = wb_a.sheet(s0).unwrap().cols.id_at(0).unwrap();

    // Peer A emits 3 sequential ops: seq=1, seq=2, seq=3
    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r0, c0, 11.0), 200);
    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r1, c0, 22.0), 201);
    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r2, c0, 33.0), 202);

    let full_ops = decode_rsop_delta(&rep_a.export_delta_since(&sv0).unwrap()).unwrap();
    assert_eq!(full_ops.len(), 3);

    // Deliver ONLY seq=1 and seq=3 to Peer B (dropping seq=2 in the middle!)
    let gapped_delta = encode_rsop_delta(&[full_ops[0].clone(), full_ops[2].clone()]);
    rep_b
        .import_remote_delta(&mut wb_b, &gapped_delta, 300)
        .unwrap();
    assert_eq!(wb_b.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(11.0));
    assert_eq!(wb_b.sheet(s0).unwrap().get_value(r1, c0), CellValue::Empty);
    assert_eq!(wb_b.sheet(s0).unwrap().get_value(r2, c0), CellValue::Number(33.0));

    // Encode Peer B's gap-aware state vector and ask Peer A for missing ops
    let sv_b_gapped = rep_b.encode_state_vector();
    let missing = rep_a.export_delta_since(&sv_b_gapped).unwrap();
    let missing_ops = decode_rsop_delta(&missing).unwrap();
    assert_eq!(
        missing_ops.len(),
        1,
        "exact gap-aware StateVector must request ONLY missing op seq=2"
    );
    assert_eq!(missing_ops[0].id.seq, 2);

    rep_b.import_remote_delta(&mut wb_b, &missing, 305).unwrap();
    assert_eq!(wb_a, wb_b);
}

/* ============================================================================
 * 4. Per-Peer Transaction-Scoped Undo & Redo (Never Overwrites Collaborators!)
 * ============================================================================ */

#[test]
fn per_peer_undo_and_redo_preserve_collaborator_edits_while_reverting_own_cells() {
    let s0 = SheetId(0);
    let mut wb_a = Workbook::empty();
    wb_a.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 4))
        .unwrap();
    let mut wb_b = wb_a.clone();

    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 1_000);
    rep_b.bootstrap_from_workbook(&wb_b, 1_000);

    let r0 = wb_a.sheet(s0).unwrap().rows.id_at(0).unwrap();
    let r1 = wb_a.sheet(s0).unwrap().rows.id_at(1).unwrap();
    let c0 = wb_a.sheet(s0).unwrap().cols.id_at(0).unwrap(); // Col A
    let c1 = wb_a.sheet(s0).unwrap().cols.id_at(1).unwrap(); // Col B

    // Peer A transaction: sets A1 = 10 and B1 = 500 (plus custom style on B1)
    let style_a = CellStyle {
        bold: true,
        ..CellStyle::default()
    };
    rep_a.begin_transaction();
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::set_cell_value(s0, r0, c0, 10.0), // A1 = 10
        1_100,
    );
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::set_cell_value(s0, r0, c1, 500.0), // B1 = 500
        1_100,
    );
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::SetStyle {
            sheet: s0,
            row: r0,
            col: c1,
            style: style_a.clone(),
        },
        1_100,
    );
    rep_a.commit_transaction();

    // Sync Peer A -> Peer B
    let d_a1 = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d_a1, 1_150).unwrap();
    assert_eq!(wb_a, wb_b);

    // Peer B overwrites A1 = 20 and writes A2 = 30
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::set_cell_value(s0, r0, c0, 20.0), // A1 = 20
        1_200,
    );
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::set_cell_value(s0, r1, c0, 30.0), // A2 = 30
        1_201,
    );

    // Sync Peer B -> Peer A
    let d_b1 = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &d_b1, 1_250).unwrap();
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(20.0));
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r1, c0), CellValue::Number(30.0));
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c1), CellValue::Number(500.0));

    // Peer A presses Undo!
    let undone_coords = rep_a.undo(&mut wb_a, 1_300);
    // Only B1 should be dirtied/reverted; A1 MUST keep Peer B's 20.0 and A2 MUST keep 30.0!
    assert_eq!(undone_coords, vec![CellCoord::new(s0, r0, c1)]);
    assert_eq!(
        wb_a.sheet(s0).unwrap().get_value(r0, c0),
        CellValue::Number(20.0),
        "Peer A Undo MUST NOT overwrite Peer B's newer edit A1=20!"
    );
    assert_eq!(
        wb_a.sheet(s0).unwrap().get_value(r1, c0),
        CellValue::Number(30.0),
        "Peer A Undo MUST NOT affect Peer B's A2=30!"
    );
    assert_eq!(
        wb_a.sheet(s0).unwrap().get_value(r0, c1),
        CellValue::Empty,
        "Peer A's untouched B1 must be cleanly reverted"
    );
    assert!(wb_a.sheet(s0).unwrap().get_style(r0, c1).is_default());

    // Sync Peer A's Undo -> Peer B
    let d_undo = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d_undo, 1_310).unwrap();
    assert_eq!(wb_a, wb_b);

    // Peer A presses Redo! A1 MUST STILL stay 20.0 while B1 is restored to 500.0 + bold!
    let redone_coords = rep_a.redo(&mut wb_a, 1_400);
    assert_eq!(redone_coords, vec![CellCoord::new(s0, r0, c1)]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(20.0));
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c1), CellValue::Number(500.0));
    let b1_sid = wb_a.sheet(s0).unwrap().get_style(r0, c1);
    assert_eq!(wb_a.styles.get(b1_sid), &style_a);

    let d_redo = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d_redo, 1_410).unwrap();
    assert_eq!(wb_a, wb_b);

    // Also test Undo of DeleteRows restores tombstoned row AND its cells!
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::DeleteRows {
            sheet: s0,
            rows: vec![r1],
        },
        1_500,
    );
    assert!(!wb_a.sheet(s0).unwrap().rows.contains(r1));
    rep_a.undo(&mut wb_a, 1_550);
    assert!(wb_a.sheet(s0).unwrap().rows.contains(r1));
    assert_eq!(
        wb_a.sheet(s0).unwrap().get_value(r1, c0),
        CellValue::Number(30.0)
    );
}

/* ============================================================================
 * 5. Time-Travel (`checkout_at`) & Snapshot Compaction (`RSSN v2`)
 * ============================================================================ */

#[test]
fn time_travel_checkout_at_and_compacted_snapshot_preserve_state_and_bound_ram() {
    let s0 = SheetId(0);
    let mut wb = Workbook::empty();
    wb.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 4))
        .unwrap();

    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, 1_000);
    let snap_wb_t0 = wb.clone();
    let hlc_t0 = rep.current_hlc();

    let r0 = wb.sheet(s0).unwrap().rows.id_at(0).unwrap();
    let r1 = wb.sheet(s0).unwrap().rows.id_at(1).unwrap();
    let c0 = wb.sheet(s0).unwrap().cols.id_at(0).unwrap();
    let c1 = wb.sheet(s0).unwrap().cols.id_at(1).unwrap();

    // Milestone T1: set cells and add merge
    rep.apply_local_mutation(&mut wb, LocalMutation::set_cell_value(s0, r0, c0, 100.0), 2_000);
    rep.apply_local_mutation(
        &mut wb,
        LocalMutation::set_cell_value(s0, r1, c1, "Giai đoạn 1"),
        2_010,
    );
    rep.apply_local_mutation(
        &mut wb,
        LocalMutation::AddMerge {
            sheet: s0,
            region: MergedRegion::new(r0, c0, r0, c1),
        },
        2_020,
    );
    let snap_wb_t1 = wb.clone();
    let hlc_t1 = rep.current_hlc();

    // Milestone T2: overwrite A1 300 times (simulating heavy op-log growth), remove merge, rename sheet
    for step in 1..=300 {
        rep.apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(s0, r0, c0, (100 + step) as f64),
            3_000 + step as u64,
        );
    }
    rep.apply_local_mutation(
        &mut wb,
        LocalMutation::RemoveMerge {
            sheet: s0,
            region: MergedRegion::new(r0, c0, r0, c1),
        },
        4_000,
    );
    rep.apply_local_mutation(
        &mut wb,
        LocalMutation::RenameSheet {
            sheet: s0,
            new_name: "Đã chốt".to_owned(),
        },
        4_010,
    );
    let snap_wb_t2 = wb.clone();
    let hlc_t2 = rep.current_hlc();

    // Verify Time-Travel `checkout_at` reconstructs exact historical workbooks!
    assert_eq!(rep.checkout_at(hlc_t0), snap_wb_t0);
    assert_eq!(rep.checkout_at(hlc_t1), snap_wb_t1);
    assert_eq!(rep.checkout_at(hlc_t2), snap_wb_t2);

    // Verify op-log grew > 300 ops before compaction, and export compacted snapshot
    assert!(rep.oplog_len() > 300);
    let old_delta_all = rep.export_delta_since(&[]).unwrap();
    let compacted_bytes = rep.export_compacted_snapshot(&wb);
    assert!(
        compacted_bytes.len() < old_delta_all.len(),
        "compacted snapshot ({} B) must be smaller than uncompacted 300-overwrite op-log ({} B)",
        compacted_bytes.len(),
        old_delta_all.len()
    );

    // Import compacted snapshot into a brand-new replica -> 0 op-log RAM, 100% workbook match!
    let mut restored_wb = Workbook::empty();
    let mut restored_rep = CollabReplica::new(5);
    restored_rep
        .import_compacted_snapshot(&mut restored_wb, &compacted_bytes)
        .unwrap();
    assert_eq!(restored_rep.oplog_len(), 0);
    assert_eq!(restored_wb, snap_wb_t2);

    // Re-importing old pre-compaction delta into `restored_rep` must be 100% deduplicated by compacted StateVector!
    let dup_dirty = restored_rep
        .import_remote_delta(&mut restored_wb, &old_delta_all, 5_000)
        .unwrap();
    assert!(dup_dirty.is_empty());
    assert_eq!(restored_rep.oplog_len(), 0);

    // A brand-new Peer D syncing from `restored_rep` (post-compaction!) via `export_delta_since(&[])`
    // must STILL converge 100% to `snap_wb_t2`!
    let mut wb_d = Workbook::empty();
    let mut rep_d = CollabReplica::new(6);
    let catchup_delta = restored_rep.export_delta_since(&[]).unwrap();
    rep_d
        .import_remote_delta(&mut wb_d, &catchup_delta, 5_010)
        .unwrap();
    assert_eq!(wb_d, snap_wb_t2);

    // In-place `compact_oplog` also drops oplog_len to 0 while keeping future edits working
    rep.compact_oplog();
    assert_eq!(rep.oplog_len(), 0);
    rep.apply_local_mutation(&mut wb, LocalMutation::set_cell_value(s0, r0, c0, 777.0), 6_000);
    let post_compact_delta = rep
        .export_delta_since(&restored_rep.encode_state_vector())
        .unwrap();
    restored_rep
        .import_remote_delta(&mut restored_wb, &post_compact_delta, 6_010)
        .unwrap();
    assert_eq!(wb, restored_wb);
}

/* ============================================================================
 * 6. RSWS v1 Byte-for-Byte Wire Compatibility with `packages/collab/src/protocol.ts`
 * ============================================================================ */

#[test]
fn rsws_v1_matches_typescript_golden_wire_vectors_byte_for_byte() {
    let cases: Vec<(&str, RswsFrame, &str)> = vec![
        (
            "hello_full",
            RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "phong-ke-toan-Q4".to_owned(),
                auth_token_or_pin: "482910".to_owned(),
                state_vector: vec![1, 2, 3, 255],
                display_name: Some("Nguyễn Minh Anh".to_owned()),
            }),
            "010201100070686f6e672d6b652d746f616e2d5134060034383239313004000000010203ff11004e677579e1bb856e204d696e6820416e68",
        ),
        (
            "hello_min",
            RswsFrame::ClientHello(ClientHelloFrame {
                protocol_version: RSWS_PROTOCOL_VERSION,
                room_id: "minimal-hello".to_owned(),
                auth_token_or_pin: String::new(),
                state_vector: Vec::new(),
                display_name: None,
            }),
            "0102000d006d696e696d616c2d68656c6c6f000000000000",
        ),
        (
            "welcome",
            RswsFrame::ServerWelcome(ServerWelcomeFrame {
                assigned_peer_id: 0x0102_0304,
                color_slot: 11,
                missing_delta: vec![0x52, 0x53, 0x4f, 0x50, 0x01],
                active_peers: vec![
                    RswsPeerPresence {
                        peer_id: 7,
                        display_name: "Trần Hữu Lộc".to_owned(),
                        color_slot: 0,
                        active_sheet_id: SheetId(2),
                        cursor: Some(VisualCellCoord::new(1024, 15)),
                        selection: Some(VisualCellRange::new(10, 1, 20, 5)),
                        stable_cursor: None,
                        stable_selection: None,
                    },
                    RswsPeerPresence::new(8, "Viewer", 5, SheetId(0)),
                ],
                room_timezone_offset_minutes: 0,
            }),
            "02040302010b0500000052534f50010200030700000000020012005472e1baa76e2048e1bbaf75204ce1bb9963000400000f0000000a00000001000000140000000500000000080000000500000600566965776572",
        ),
        (
            "welcome_tz_plus7",
            RswsFrame::ServerWelcome(ServerWelcomeFrame {
                assigned_peer_id: 9,
                color_slot: 2,
                missing_delta: vec![1, 2],
                active_peers: Vec::new(),
                room_timezone_offset_minutes: 420,
            }),
            "080109000000020200000001020000a401",
        ),
        (
            "op_delta_full",
            RswsFrame::OpDelta(OpDeltaFrame {
                delta: vec![10, 20, 30, 40, 50],
                origin_peer_id: Some(42),
                client_seq: Some(7),
            }),
            "0303050000000a141e28322a0000000700000000000000",
        ),
        (
            "op_delta_min",
            RswsFrame::OpDelta(OpDeltaFrame {
                delta: vec![99, 100],
                origin_peer_id: None,
                client_seq: None,
            }),
            "0300020000006364",
        ),
        (
            "presence_u32",
            RswsFrame::PresenceUpdate(PresenceUpdateFrame {
                presence: RswsPeerPresence {
                    peer_id: 101,
                    display_name: "Lê Thu Hà".to_owned(),
                    color_slot: 3,
                    active_sheet_id: SheetId(1),
                    cursor: Some(VisualCellCoord::new(50_000, 255)),
                    selection: Some(VisualCellRange::new(100, 2, 105, 4)),
                    stable_cursor: None,
                    stable_selection: None,
                },
                leaving: false,
            }),
            "0403650000000301000b004cc3aa205468752048c3a050c30000ff00000064000000020000006900000004000000",
        ),
        (
            "presence_u64",
            RswsFrame::PresenceUpdate(PresenceUpdateFrame {
                presence: RswsPeerPresence {
                    peer_id: 102,
                    display_name: "Phạm Quốc Bảo".to_owned(),
                    color_slot: 6,
                    active_sheet_id: SheetId(2),
                    cursor: None,
                    selection: None,
                    stable_cursor: Some(StableCellCoord::new(
                        RowId((8192u64 << 40) | 12345),
                        ColId(u64::MAX),
                    )),
                    stable_selection: Some(StableCellRange::new(
                        RowId((9000u64 << 40) | 1),
                        ColId((9000u64 << 40) | 2),
                        RowId((9000u64 << 40) | 50),
                        ColId((9000u64 << 40) | 60),
                    )),
                },
                leaving: false,
            }),
            "040b6600000006020013005068e1baa16d205175e1bb91632042e1baa36f3930000000002000ffffffffffffffff0100000000282300020000000028230032000000002823003c00000000282300",
        ),
        (
            "presence_leaving",
            RswsFrame::PresenceUpdate(PresenceUpdateFrame {
                presence: RswsPeerPresence::new(101, "Lê Thu Hà", 3, SheetId(1)),
                leaving: true,
            }),
            "0404650000000301000b004cc3aa205468752048c3a0",
        ),
        (
            "ack_full",
            RswsFrame::AckCheckpoint(AckCheckpointFrame {
                state_vector: vec![9, 8, 7, 6],
                server_timestamp_ms: Some(1_798_180_958_123),
                acked_client_seq: Some(42),
            }),
            "05030400000009080706abefefaba20100002a00000000000000",
        ),
        (
            "ack_min",
            RswsFrame::AckCheckpoint(AckCheckpointFrame {
                state_vector: vec![1],
                server_timestamp_ms: None,
                acked_client_seq: None,
            }),
            "05000100000001",
        ),
        (
            "error_frame",
            RswsFrame::Error(ErrorFrame {
                error_code: rsws_error_code::AUTH_FAILED,
                reason: "Sai mã PIN phòng họp (thử lại sau)".to_owned(),
                rejected_client_seq: None,
            }),
            "7fd1072a00536169206dc3a32050494e207068c3b26e672068e1bb8d7020287468e1bbad206ce1baa1692073617529",
        ),
        (
            "error_pin_short",
            RswsFrame::Error(ErrorFrame {
                error_code: 0x07d1,
                reason: "PIN".to_owned(),
                rejected_client_seq: None,
            }),
            "7fd107030050494e",
        ),
        (
            "error_frame_with_rejected_seq",
            RswsFrame::Error(ErrorFrame {
                error_code: rsws_error_code::FORBIDDEN_WRITE,
                reason: "RO".to_owned(),
                rejected_client_seq: Some(42),
            }),
            "7d01d4070200524f2a00000000000000",
        ),
    ];

    for (label, expected_frame, expected_hex) in &cases {
        let expected_bytes = decode_hex(expected_hex);
        let encoded = encode_rsws_frame(expected_frame)
            .unwrap_or_else(|e| panic!("encode failed for {label}: {e}"));
        assert_eq!(
            encoded, expected_bytes,
            "wire bytes mismatch against @rspreadsheet/collab for {label}"
        );

        let decoded = decode_rsws_frame(&expected_bytes)
            .unwrap_or_else(|e| panic!("decode failed for {label}: {e}"));
        assert_eq!(
            &decoded, expected_frame,
            "decoded struct mismatch for {label}"
        );

        // Exhaustively verify EVERY truncated prefix `1..len` fails with TruncatedFrame,
        // and trailing 1 garbage byte fails with TrailingBytes!
        for cut in 1..expected_bytes.len() {
            let err = decode_rsws_frame(&expected_bytes[..cut]).unwrap_err();
            assert_eq!(
                err.kind,
                RswsErrorKind::TruncatedFrame,
                "truncated prefix cut={cut}/{} of {label} must return TruncatedFrame",
                expected_bytes.len()
            );
        }
        let mut with_trailing = expected_bytes.clone();
        with_trailing.push(0xFE);
        let trail_err = decode_rsws_frame(&with_trailing).unwrap_err();
        assert_eq!(trail_err.kind, RswsErrorKind::TrailingBytes);
    }

    // Verify `PeerPresence` -> `RswsPeerPresence` StableId conversion
    let domain_presence = PeerPresence {
        peer_id: 77,
        display_name: "Nguyễn Văn B".to_owned(),
        color_slot: MAX_COLOR_SLOT,
        active_sheet: SheetId(3),
        cursor: Some((RowId::new(1, 5), ColId::new(1, 9))),
        selection: Some((
            RowId::new(1, 1),
            ColId::new(1, 1),
            RowId::new(1, 10),
            ColId::new(1, 4),
        )),
    };
    let wire_p = RswsPeerPresence::from(&domain_presence);
    let bytes = encode_rsws_frame(&RswsFrame::PresenceUpdate(PresenceUpdateFrame {
        presence: wire_p.clone(),
        leaving: false,
    }))
    .unwrap();
    assert_eq!(bytes[1], 0x0B); // HasCursor (0x01) | HasSelection (0x02) | CoordIsStableU64 (0x08)
    let round = decode_rsws_frame(&bytes).unwrap();
    assert_eq!(
        round,
        RswsFrame::PresenceUpdate(PresenceUpdateFrame {
            presence: wire_p,
            leaving: false,
        })
    );

    // Retryable error code classification matches TypeScript
    assert!(is_retryable_rsws_error_code(rsws_error_code::RATE_LIMITED));
    assert!(is_retryable_rsws_error_code(rsws_error_code::SERVER_BUSY));
    assert!(is_retryable_rsws_error_code(rsws_error_code::INTERNAL_ERROR));
    assert!(!is_retryable_rsws_error_code(rsws_error_code::AUTH_FAILED));
    assert!(!is_retryable_rsws_error_code(rsws_error_code::FRAME_TOO_LARGE));
}

#[test]
fn rsws_v1_enforces_16_mib_hard_ceiling_and_rejects_reserved_flags_and_corrupted_fields() {
    // 1. Exact 16 MiB OP_DELTA (1 tag + 1 flags + 4 len + payload = 16,777,216 B) succeeds!
    let mut exact_payload = vec![0u8; MAX_RSWS_FRAME_BYTES - 6];
    exact_payload[0] = 0xDE;
    *exact_payload.last_mut().unwrap() = 0xAD;

    let exact_bytes = encode_rsws_frame(&RswsFrame::OpDelta(OpDeltaFrame {
        delta: exact_payload,
        origin_peer_id: None,
        client_seq: None,
    }))
    .expect("exact 16 MiB frame must succeed");
    assert_eq!(exact_bytes.len(), MAX_RSWS_FRAME_BYTES);

    match decode_rsws_frame(&exact_bytes).expect("exact 16 MiB decode must succeed") {
        RswsFrame::OpDelta(f) => {
            assert_eq!(f.delta.len(), MAX_RSWS_FRAME_BYTES - 6);
            assert_eq!(f.delta[0], 0xDE);
            assert_eq!(*f.delta.last().unwrap(), 0xAD);
        }
        other => panic!("expected OpDelta, got {other:?}"),
    }

    // 2. 16 MiB + 1 byte MUST reject whole frame without truncation on BOTH encode and decode!
    let oversized_encode = encode_rsws_frame(&RswsFrame::OpDelta(OpDeltaFrame {
        delta: vec![0u8; MAX_RSWS_FRAME_BYTES - 5],
        origin_peer_id: None,
        client_seq: None,
    }))
    .unwrap_err();
    assert_eq!(oversized_encode.kind, RswsErrorKind::FrameTooLarge);

    let mut oversized_raw = vec![0u8; MAX_RSWS_FRAME_BYTES + 1];
    oversized_raw[0] = 0x03;
    let oversized_decode = decode_rsws_frame(&oversized_raw).unwrap_err();
    assert_eq!(oversized_decode.kind, RswsErrorKind::FrameTooLarge);

    // Custom smaller `max_frame_bytes` override
    let small_opts = RswsCodecOptions {
        max_frame_bytes: Some(16),
    };
    assert_eq!(
        encode_rsws_frame_with_options(
            &RswsFrame::OpDelta(OpDeltaFrame {
                delta: vec![0u8; 20],
                origin_peer_id: None,
                client_seq: None,
            }),
            small_opts,
        )
        .unwrap_err()
        .kind,
        RswsErrorKind::FrameTooLarge
    );
    assert_eq!(
        decode_rsws_frame_with_options(&[0x03; 17], small_opts)
            .unwrap_err()
            .kind,
        RswsErrorKind::FrameTooLarge
    );
    assert_eq!(
        decode_rsws_frame_with_options(&[0x03], RswsCodecOptions { max_frame_bytes: Some(0) })
            .unwrap_err()
            .kind,
        RswsErrorKind::InvalidField
    );

    // 3. Empty buffer and unknown tags
    assert_eq!(
        decode_rsws_frame(&[]).unwrap_err().kind,
        RswsErrorKind::EmptyFrame
    );
    for bad_tag in [0x00u8, 0x06, 0x07, 0x7E, 0x80, 0xFF] {
        assert_eq!(
            decode_rsws_frame(&[bad_tag, 0x00]).unwrap_err().kind,
            RswsErrorKind::UnknownFrameType
        );
    }

    // 4. Unsupported protocol version
    let mut bad_ver = encode_rsws_frame(&RswsFrame::ClientHello(ClientHelloFrame {
        protocol_version: RSWS_PROTOCOL_VERSION,
        room_id: "r".to_owned(),
        auth_token_or_pin: String::new(),
        state_vector: Vec::new(),
        display_name: None,
    }))
    .unwrap();
    bad_ver[1] = 1;
    assert_eq!(
        decode_rsws_frame(&bad_ver).unwrap_err().kind,
        RswsErrorKind::UnsupportedProtocolVersion
    );

    // 5. Reserved flag bits across all flag-bearing frames
    let mut bad_hello_flags = encode_rsws_frame(&RswsFrame::ClientHello(ClientHelloFrame {
        protocol_version: RSWS_PROTOCOL_VERSION,
        room_id: "r".to_owned(),
        auth_token_or_pin: String::new(),
        state_vector: Vec::new(),
        display_name: None,
    }))
    .unwrap();
    bad_hello_flags[2] = 0x02;
    assert_eq!(
        decode_rsws_frame(&bad_hello_flags).unwrap_err().kind,
        RswsErrorKind::InvalidField
    );

    let mut bad_delta_flags = encode_rsws_frame(&RswsFrame::OpDelta(OpDeltaFrame {
        delta: vec![1],
        origin_peer_id: None,
        client_seq: None,
    }))
    .unwrap();
    bad_delta_flags[1] = 0x04;
    assert_eq!(
        decode_rsws_frame(&bad_delta_flags).unwrap_err().kind,
        RswsErrorKind::InvalidField
    );

    let mut bad_presence_flags =
        encode_rsws_frame(&RswsFrame::PresenceUpdate(PresenceUpdateFrame {
            presence: RswsPeerPresence::new(1, "A", 0, SheetId(0)),
            leaving: false,
        }))
        .unwrap();
    bad_presence_flags[1] = 0x10;
    assert_eq!(
        decode_rsws_frame(&bad_presence_flags).unwrap_err().kind,
        RswsErrorKind::InvalidField
    );

    let mut bad_ack_flags = encode_rsws_frame(&RswsFrame::AckCheckpoint(AckCheckpointFrame {
        state_vector: vec![1],
        server_timestamp_ms: None,
        acked_client_seq: None,
    }))
    .unwrap();
    bad_ack_flags[1] = 0x80;
    assert_eq!(
        decode_rsws_frame(&bad_ack_flags).unwrap_err().kind,
        RswsErrorKind::InvalidField
    );

    // 6. Invalid UTF-8, out-of-range colorSlot (12 > 11), mixed u32/u64 coords, > JS_MAX_SAFE_INTEGER, and u32::MAX anti-OOM
    let bad_utf8 = [0x7Fu8, 0xD1, 0x07, 0x02, 0x00, 0xFF, 0xFE];
    assert_eq!(
        decode_rsws_frame(&bad_utf8).unwrap_err().kind,
        RswsErrorKind::InvalidUtf8
    );

    let mut bad_color = encode_rsws_frame(&RswsFrame::ServerWelcome(ServerWelcomeFrame {
        assigned_peer_id: 1,
        color_slot: 0,
        missing_delta: Vec::new(),
        active_peers: Vec::new(),
        room_timezone_offset_minutes: 0,
    }))
    .unwrap();
    bad_color[5] = 12;
    assert_eq!(
        decode_rsws_frame(&bad_color).unwrap_err().kind,
        RswsErrorKind::InvalidField
    );

    let mixed_presence = RswsPeerPresence {
        peer_id: 1,
        display_name: "A".to_owned(),
        color_slot: 0,
        active_sheet_id: SheetId(0),
        cursor: Some(VisualCellCoord::new(0, 0)),
        selection: None,
        stable_cursor: None,
        stable_selection: Some(StableCellRange::new(
            RowId(1),
            ColId(1),
            RowId(2),
            ColId(2),
        )),
    };
    assert_eq!(
        encode_rsws_frame(&RswsFrame::PresenceUpdate(PresenceUpdateFrame {
            presence: mixed_presence,
            leaving: false,
        }))
        .unwrap_err()
        .kind,
        RswsErrorKind::InvalidField
    );

    assert_eq!(
        encode_rsws_frame(&RswsFrame::OpDelta(OpDeltaFrame {
            delta: vec![1],
            origin_peer_id: None,
            client_seq: Some(JS_MAX_SAFE_INTEGER + 1),
        }))
        .unwrap_err()
        .kind,
        RswsErrorKind::InvalidField
    );

    let huge_claimed_len = [0x03u8, 0x00, 0xFF, 0xFF, 0xFF, 0xFF, 0x01];
    assert_eq!(
        decode_rsws_frame(&huge_claimed_len).unwrap_err().kind,
        RswsErrorKind::TruncatedFrame
    );
}

/* ============================================================================
 * 7. Binary Fuzzing of `RSOP v1`, `RSSV v1`, and `RSSN v2` Decoders (Zero Panics!)
 * ============================================================================ */

#[test]
fn rsop_rssv_and_rssn_decoders_reject_truncated_and_corrupted_buffers_without_panicking() {
    let s0 = SheetId(0);
    let mut wb = Workbook::empty();
    wb.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 2, 2))
        .unwrap();
    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, 100);
    let r0 = wb.sheet(s0).unwrap().rows.id_at(0).unwrap();
    let c0 = wb.sheet(s0).unwrap().cols.id_at(0).unwrap();
    rep.apply_local_mutation(
        &mut wb,
        LocalMutation::set_cell_value(s0, r0, c0, CrdtValue::error(CellError::Div0)),
        200,
    );
    rep.apply_local_mutation(
        &mut wb,
        LocalMutation::SetStyle {
            sheet: s0,
            row: r0,
            col: c0,
            style: CellStyle {
                bold: true,
                num_fmt_code: Some("#,##0.00".to_owned()),
                ..CellStyle::default()
            },
        },
        201,
    );

    let sv_bytes = rep.encode_state_vector();
    let delta_bytes = rep.export_delta_since(&[]).unwrap();
    let snap_bytes = rep.export_compacted_snapshot(&wb);

    // Every non-empty truncated prefix of `sv_bytes` (1..len) must return Err, never panic!
    for cut in 1..sv_bytes.len() {
        assert!(StateVector::decode(&sv_bytes[..cut]).is_err());
    }
    let mut sv_trailing = sv_bytes.clone();
    sv_trailing.push(0x00);
    assert!(StateVector::decode(&sv_trailing).is_err());

    // Every truncated prefix of `delta_bytes` (0..len) must return Err, never panic!
    for cut in 0..delta_bytes.len() {
        assert!(decode_rsop_delta(&delta_bytes[..cut]).is_err());
    }
    let mut delta_trailing = delta_bytes.clone();
    delta_trailing.push(0x99);
    assert!(decode_rsop_delta(&delta_trailing).is_err());

    // Atomic import check: corrupting the very end of `delta_bytes` must leave receiver completely unmodified!
    let mut wb_clean = Workbook::empty();
    let mut rep_clean = CollabReplica::new(9);
    let mut corrupted = delta_bytes.clone();
    corrupted.pop();
    assert!(
        rep_clean
            .import_remote_delta(&mut wb_clean, &corrupted, 500)
            .is_err()
    );
    assert_eq!(rep_clean.oplog_len(), 0);

    // Every truncated prefix of `snap_bytes` (0..len) must return Err, never panic!
    for cut in 0..snap_bytes.len() {
        assert!(decode_compacted_state(&snap_bytes[..cut]).is_err());
    }
    let mut snap_trailing = snap_bytes.clone();
    snap_trailing.push(0xAA);
    assert!(decode_compacted_state(&snap_trailing).is_err());

    // Huge varint op_count in 10-byte RSOP header must immediately fail without OOM allocation!
    let huge_rsop = [b'R', b'S', b'O', b'P', 0x01, 0xFF, 0xFF, 0xFF, 0xFF, 0x0F];
    assert!(matches!(
        decode_rsop_delta(&huge_rsop),
        Err(CollabError::TruncatedBuffer { .. })
    ));
}

/* ============================================================================
 * 8. Adversarial Sheet Conflicts & Lossless Metadata Snapshot Round-Trip
 * ============================================================================ */

#[test]
fn concurrent_duplicate_sheet_names_and_concurrent_last_sheet_deletions_converge_safely() {
    // 1. Two peers offline both add a sheet with the exact same name "Doanh thu"
    let base_wb = Workbook::new();
    let mut wb_a = base_wb.clone();
    let mut wb_b = base_wb.clone();
    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 100);
    rep_b.bootstrap_from_workbook(&wb_b, 100);
    let sv0 = rep_a.encode_state_vector();

    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::AddSheet {
            name: "Doanh thu".to_owned(),
        },
        200,
    );
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::AddSheet {
            name: "Doanh thu".to_owned(),
        },
        200,
    );

    let da = rep_a.export_delta_since(&sv0).unwrap();
    let db = rep_b.export_delta_since(&sv0).unwrap();

    rep_a.import_remote_delta(&mut wb_a, &db, 300).unwrap();
    rep_b.import_remote_delta(&mut wb_b, &da, 300).unwrap();

    // Both workbooks must converge 100% identically with 3 distinct sheets ("Sheet1", "Doanh thu", "Doanh thu (2)")
    assert_eq!(wb_a, wb_b);
    assert_eq!(wb_a.sheets.len(), 3);
    assert!(wb_a.sheet_by_name("Doanh thu").is_some());
    assert!(wb_a.sheet_by_name("Doanh thu (2)").is_some());

    // 2. Now Peer A deletes "Sheet1" & "Doanh thu" offline (leaving "Doanh thu (2)"),
    //    while Peer B concurrently deletes "Doanh thu (2)" offline (leaving "Sheet1" & "Doanh thu"),
    //    then Peer A also had only 1 left — test the extreme case where 2 sheets exist and A deletes S0 while B deletes S1!
    let mut two_wb = Workbook::new();
    let s1_id = two_wb.add_sheet("Sheet2").unwrap();
    let s0_id = SheetId(0);

    let mut w1 = two_wb.clone();
    let mut w2 = two_wb.clone();
    let mut r1 = CollabReplica::new(1);
    let mut r2 = CollabReplica::new(2);
    r1.bootstrap_from_workbook(&w1, 1_000);
    r2.bootstrap_from_workbook(&w2, 1_000);
    let sv_two = r1.encode_state_vector();

    r1.apply_local_mutation(&mut w1, LocalMutation::RemoveSheet { sheet: s0_id }, 1_100);
    r2.apply_local_mutation(&mut w2, LocalMutation::RemoveSheet { sheet: s1_id }, 1_200);

    let d1 = r1.export_delta_since(&sv_two).unwrap();
    let d2 = r2.export_delta_since(&sv_two).unwrap();
    r1.import_remote_delta(&mut w1, &d2, 1_300).unwrap();
    r2.import_remote_delta(&mut w2, &d1, 1_300).unwrap();

    // Even when all sheets were concurrently tombstoned offline, both peers deterministically retain
    // the exact same surviving visible sheet without crashing or diverging!
    assert_eq!(w1, w2);
    assert_eq!(w1.sheets.len(), 1);
}

#[test]
fn snapshot_preserves_comments_hyperlinks_page_setup_defined_names_and_unknown_parts() {
    use rspreadsheet_model::{
        AutoFilterState, CellComment, ColumnFilter, ColumnFilterKind, ComparisonOperator,
        ConditionalFormatKind, ConditionalFormatRule, DataValidationKind, DataValidationRule,
        DefinedName, DxfStyle, Hyperlink, PageOrientation, PaperSize, RichTextRun, SortOrder,
        SortSpec, StableRange, TableColumnDef, TableDef, TableStyleInfo, TotalsRowFunction,
        ValidationErrorStyle,
    };

    let s0 = SheetId(0);
    let mut wb = Workbook::empty();
    let mut sheet = SheetStore::with_dimensions(s0, "Kho hàng", 3, 3);
    sheet.frozen_rows = 1;
    sheet.frozen_cols = 1;
    sheet.page_setup.orientation = PageOrientation::Landscape;
    sheet.page_setup.paper_size = PaperSize::A3;
    sheet.page_setup.print_gridlines = true;
    sheet.raw_ext_lst = Some(b"<extLst><ext uri=\"{123}\"/></extLst>".to_vec());

    let r0 = sheet.rows.id_at(0).unwrap();
    let r2 = sheet.rows.id_at(2).unwrap();
    let c0 = sheet.cols.id_at(0).unwrap();
    let c2 = sheet.cols.id_at(2).unwrap();
    let full_range = StableRange::new(r0, c0, r2, c2);

    sheet.conditional_formats.push(ConditionalFormatRule {
        id: RuleId(1),
        ranges: vec![full_range],
        priority: 1,
        stop_if_true: true,
        kind: ConditionalFormatKind::CellValue {
            operator: ComparisonOperator::GreaterThan,
            formula1: "100".to_owned(),
            formula2: None,
            style: DxfStyle {
                bold: Some(true),
                bg_argb: Some(0xFFDD_FFDD),
                ..DxfStyle::default()
            },
        },
    });
    sheet.data_validations.push(DataValidationRule {
        id: RuleId(1),
        ranges: vec![full_range],
        kind: DataValidationKind::List {
            source: "\"Nhập,Xuất,Tồn\"".to_owned(),
            show_dropdown: true,
        },
        allow_blank: false,
        show_input_message: true,
        prompt_title: Some("Loại phiếu".to_owned()),
        prompt_message: Some("Chọn loại phiếu hợp lệ".to_owned()),
        show_error_message: true,
        error_style: ValidationErrorStyle::Stop,
        error_title: Some("Sai giá trị".to_owned()),
        error_message: Some("Chỉ nhận Nhập/Xuất/Tồn".to_owned()),
    });
    sheet.auto_filter = Some(AutoFilterState {
        range: full_range,
        column_filters: vec![ColumnFilter {
            col: c0,
            kind: ColumnFilterKind::Custom {
                    conditions: vec![rspreadsheet_model::FilterCondition {
                        operator: rspreadsheet_model::ComparisonOperator::Equal,
                        value: "*SP-*".to_owned(),
                    }],
                    any: false,
                },
        }],
        sort_specs: vec![SortSpec {
            col: c0,
            order: SortOrder::Ascending,
        }],
    });
    sheet.tables.push(TableDef {
        id: 1,
        name: "BangKho".to_owned(),
        display_name: "BangKho".to_owned(),
        range: full_range,
        header_row_count: 1,
        totals_row_count: 1,
        columns: vec![TableColumnDef {
            id: 1,
            col: c0,
            name: "Mã SP".to_owned(),
            calculated_column_formula: None,
            totals_row_label: Some("Tổng".to_owned()),
            totals_row_function: Some(TotalsRowFunction::Count),
            totals_row_formula: None,
        }],
        style_info: TableStyleInfo::default(),
        auto_filter: None,
    });

    sheet.set_comment(
        r0,
        c0,
        Some(CellComment {
            author: "Minh".to_owned(),
            text: "Kiểm kho cuối quý".to_owned(),
            resolved: false,
        }),
    );
    sheet.set_hyperlink(
        r0,
        c0,
        Some(Hyperlink {
            target: "https://example.com".to_owned(),
            location: None,
            tooltip: Some("Mở trang".to_owned()),
            display: Some("Link".to_owned()),
        }),
    );
    sheet.set_rich_text(
        r0,
        c0,
        Some(vec![RichTextRun {
            text: "Đậm".to_owned(),
            bold: true,
            ..RichTextRun::default()
        }]),
    );
    sheet.set_checkbox(r0, c0, true);
    wb.push_sheet(sheet).unwrap();

    wb.set_defined_name(DefinedName::new("VungDuLieu", None, "'Kho hàng'!$A$1:$C$3"));
    wb.unknown_parts
        .raw_zip_entries
        .insert("xl/charts/chart1.xml".to_owned(), b"<c:chartSpace/>".to_vec().into());

    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, 500);
    let snap = rep.export_compacted_snapshot(&wb);

    let mut restored_wb = Workbook::empty();
    let mut restored_rep = CollabReplica::new(2);
    restored_rep
        .import_compacted_snapshot(&mut restored_wb, &snap)
        .unwrap();

    assert_eq!(restored_wb, wb);

    // The same workbook as 0.1.0 stored it.
    let old_snap = include_bytes!("data/snapshot-0.1.0.rssn");
    let mut old_rep = CollabReplica::new(3);
    old_rep.import_compacted_snapshot(&mut restored_wb, old_snap).unwrap();
    assert_eq!(restored_wb, wb);
    old_rep.apply_local_mutation(
        &mut restored_wb,
        LocalMutation::SetComment { sheet: s0, row: r0, col: c0, comment: None },
        600,
    );
    let extra = restored_wb.sheet(s0).unwrap().get_extra(r0, c0);
    assert!(extra.is_some_and(|e| e.comment.is_none() && e.hyperlink.is_some()));
}

#[test]
fn undo_insert_row_protects_collaborator_data_and_move_row_dissolves_torn_merge_cleanly() {
    let s0 = SheetId(0);
    let mut wb_a = Workbook::empty();
    wb_a.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 3))
        .unwrap();
    let mut wb_b = wb_a.clone();
    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 1_000);
    rep_b.bootstrap_from_workbook(&wb_b, 1_000);

    // 1. Peer A inserts 2 rows `[R_ins0, R_ins1]` at index 0 in one transaction
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::InsertRows {
            sheet: s0,
            at_visual_idx: 0,
            count: 2,
        },
        1_100,
    );
    let r_ins0 = wb_a.sheet(s0).unwrap().rows.id_at(0).unwrap();
    let r_ins1 = wb_a.sheet(s0).unwrap().rows.id_at(1).unwrap();
    let c0 = wb_a.sheet(s0).unwrap().cols.id_at(0).unwrap();
    let c1 = wb_a.sheet(s0).unwrap().cols.id_at(1).unwrap();

    // Sync to Peer B; Peer B writes important data on `r_ins0` while leaving `r_ins1` empty
    let d1 = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d1, 1_150).unwrap();
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::set_cell_value(s0, r_ins0, c0, 1_500_000.0),
        1_200,
    );
    let d2 = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &d2, 1_250).unwrap();

    // Peer A presses Undo on `InsertRows`:
    // `r_ins0` (populated by Peer B!) MUST be preserved, while empty `r_ins1` is cleanly undone!
    rep_a.undo(&mut wb_a, 1_300);
    assert!(
        wb_a.sheet(s0).unwrap().rows.contains(r_ins0),
        "Undo of InsertRows MUST NOT delete row containing Peer B's newly typed data!"
    );
    assert_eq!(
        wb_a.sheet(s0).unwrap().get_value(r_ins0, c0),
        CellValue::Number(1_500_000.0)
    );
    assert!(
        !wb_a.sheet(s0).unwrap().rows.contains(r_ins1),
        "Empty row r_ins1 inserted by Peer A should be cleanly undone"
    );

    // 2. Test MoveRow across a 2-row merge: dissolves torn merge (never stretches across 5 rows!)
    //    and Undo restores BOTH the row position AND the merged region!
    let mr0 = wb_a.sheet(s0).unwrap().rows.id_at(1).unwrap();
    let mr1 = wb_a.sheet(s0).unwrap().rows.id_at(2).unwrap();
    let merge = MergedRegion::new(mr0, c0, mr1, c1);
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::AddMerge {
            sheet: s0,
            region: merge,
        },
        1_400,
    );
    assert_eq!(wb_a.sheet(s0).unwrap().active_merges().len(), 1);

    // Moving top row `mr0` down to visual index 4 tears/inverts the merge -> must dissolve cleanly
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::MoveRow {
            sheet: s0,
            row: mr0,
            target_visual_idx: 4,
        },
        1_500,
    );
    assert!(
        wb_a.sheet(s0).unwrap().active_merges().is_empty(),
        "Moving top anchor row below bottom anchor must dissolve torn merge instead of stretching it"
    );

    // Undoing the MoveRow restores BOTH `mr0` back to index 1 AND re-activates the 2x2 merge!
    rep_a.undo(&mut wb_a, 1_550);
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(mr0), Some(1));
    assert_eq!(wb_a.sheet(s0).unwrap().active_merges().len(), 1);
}

/* ============================================================================
 * 9. Regression Suite for Verification Findings N1..N3, V1..V3, L1..L3
 * ============================================================================ */

#[test]
fn regression_n1_multi_step_consecutive_undo_redo_same_target_with_collaborator_safety() {
    let s0 = SheetId(0);
    let mut wb_a = Workbook::empty();
    wb_a.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 4))
        .unwrap();
    let mut wb_b = wb_a.clone();
    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 1_000);
    rep_b.bootstrap_from_workbook(&wb_b, 1_000);

    let r0 = wb_a.sheet(s0).unwrap().rows.id_at(0).unwrap();
    let r1 = wb_a.sheet(s0).unwrap().rows.id_at(1).unwrap();
    let c0 = wb_a.sheet(s0).unwrap().cols.id_at(0).unwrap();
    let c1 = wb_a.sheet(s0).unwrap().cols.id_at(1).unwrap();
    let c2 = wb_a.sheet(s0).unwrap().cols.id_at(2).unwrap();
    let a1 = CellCoord::new(s0, r0, c0);

    // 1. 3 consecutive transactions on A1 interleaved with remote deltas on B1 & C1
    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r0, c0, 10.0), 1_100);
    rep_b.apply_local_mutation(&mut wb_b, LocalMutation::set_cell_value(s0, r0, c1, 111.0), 1_120);
    let d_b1 = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &d_b1, 1_130).unwrap();

    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r0, c0, 20.0), 1_200);
    rep_b.apply_local_mutation(&mut wb_b, LocalMutation::set_cell_value(s0, r0, c2, 222.0), 1_220);
    let d_b2 = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &d_b2, 1_230).unwrap();

    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r0, c0, 30.0), 1_300);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(30.0));

    // Ctrl+Z 3 consecutive times: 30 -> 20 -> 10 -> Empty
    assert_eq!(rep_a.undo(&mut wb_a, 1_400), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(20.0));
    assert_eq!(rep_a.undo(&mut wb_a, 1_410), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(10.0));
    assert_eq!(rep_a.undo(&mut wb_a, 1_420), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Empty);
    // Remote B1 and C1 remain intact
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c1), CellValue::Number(111.0));
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c2), CellValue::Number(222.0));

    // Ctrl+Y 3 consecutive times: Empty -> 10 -> 20 -> 30
    assert_eq!(rep_a.redo(&mut wb_a, 1_500), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(10.0));
    assert_eq!(rep_a.redo(&mut wb_a, 1_510), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(20.0));
    assert_eq!(rep_a.redo(&mut wb_a, 1_520), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(30.0));

    // Undo once (30 -> 20), write new edit (20 -> 99), then Undo 3 times (99 -> 20 -> 10 -> Empty)
    assert_eq!(rep_a.undo(&mut wb_a, 1_530), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(20.0));
    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r0, c0, 99.0), 1_540);
    assert_eq!(rep_a.undo(&mut wb_a, 1_550), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(20.0));
    assert_eq!(rep_a.undo(&mut wb_a, 1_560), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(10.0));
    assert_eq!(rep_a.undo(&mut wb_a, 1_570), vec![a1]);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r0, c0), CellValue::Empty);

    // 2. Multi-step consecutive Undo/Redo on MoveRow and RenameSheet
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::MoveRow {
            sheet: s0,
            row: r0,
            target_visual_idx: 2,
        },
        1_600,
    );
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::MoveRow {
            sheet: s0,
            row: r0,
            target_visual_idx: 3,
        },
        1_610,
    );
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::MoveRow {
            sheet: s0,
            row: r0,
            target_visual_idx: 1,
        },
        1_620,
    );
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(r0), Some(1));
    rep_a.undo(&mut wb_a, 1_630);
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(r0), Some(3));
    rep_a.undo(&mut wb_a, 1_640);
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(r0), Some(2));
    rep_a.undo(&mut wb_a, 1_650);
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(r0), Some(0));
    rep_a.redo(&mut wb_a, 1_660);
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(r0), Some(2));
    rep_a.redo(&mut wb_a, 1_670);
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(r0), Some(3));
    rep_a.undo(&mut wb_a, 1_680);
    rep_a.undo(&mut wb_a, 1_690);
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(r0), Some(0));

    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::RenameSheet {
            sheet: s0,
            new_name: "Bản 1".to_owned(),
        },
        1_700,
    );
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::RenameSheet {
            sheet: s0,
            new_name: "Bản 2".to_owned(),
        },
        1_710,
    );
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::RenameSheet {
            sheet: s0,
            new_name: "Bản 3".to_owned(),
        },
        1_720,
    );
    rep_a.undo(&mut wb_a, 1_730);
    assert_eq!(wb_a.sheet(s0).unwrap().name, "Bản 2");
    rep_a.undo(&mut wb_a, 1_740);
    assert_eq!(wb_a.sheet(s0).unwrap().name, "Bản 1");
    rep_a.undo(&mut wb_a, 1_750);
    assert_eq!(wb_a.sheet(s0).unwrap().name, "Sheet1");

    // 3. Collaborator edit BETWEEN Tx1 and Tx2 MUST still be preserved on 2nd Undo!
    // Peer A sets A2 = 10 -> Peer B sets A2 = 999 -> Peer A sets A2 = 20 -> Undo #1 -> 999, Undo #2 -> stays 999!
    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r1, c0, 10.0), 1_800);
    let d_sync1 = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d_sync1, 1_810).unwrap();

    rep_b.apply_local_mutation(&mut wb_b, LocalMutation::set_cell_value(s0, r1, c0, 999.0), 1_820);
    let d_sync2 = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &d_sync2, 1_830).unwrap();
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r1, c0), CellValue::Number(999.0));

    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r1, c0, 20.0), 1_840);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r1, c0), CellValue::Number(20.0));

    // Undo #1 reverts Peer A's 20.0 back to Peer B's 999.0
    rep_a.undo(&mut wb_a, 1_850);
    assert_eq!(wb_a.sheet(s0).unwrap().get_value(r1, c0), CellValue::Number(999.0));

    // Undo #2 MUST NOT overwrite Peer B's 999.0 back to Empty!
    let dirty_second = rep_a.undo(&mut wb_a, 1_860);
    assert!(dirty_second.is_empty());
    assert_eq!(
        wb_a.sheet(s0).unwrap().get_value(r1, c0),
        CellValue::Number(999.0),
        "2nd Undo must never overwrite intervening collaborator value 999.0"
    );
}

#[test]
fn regression_n2_cross_deleted_survivor_sheet_heals_for_all_mutations_and_never_disappears_on_add_sheet() {
    use rspreadsheet_model::WorkbookError;

    // Setup 2-sheet initial workbook with data on Sheet2
    let mut init_wb = Workbook::empty();
    let s0 = SheetId(0);
    let s1 = SheetId(1);
    init_wb
        .push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 3, 3))
        .unwrap();
    let mut s1_store = SheetStore::with_dimensions(s1, "Sheet2", 3, 3);
    let s1_r0 = s1_store.rows.id_at(0).unwrap();
    let s1_c0 = s1_store.cols.id_at(0).unwrap();
    s1_store.set_value(s1_r0, s1_c0, CellValue::Number(420.0));
    init_wb.push_sheet(s1_store).unwrap();

    // --- Subcase A: Cross-delete offline -> immediately AddSheet("Sheet3") -> Sheet2 MUST NOT vanish! ---
    let mut w1 = init_wb.clone();
    let mut w2 = init_wb.clone();
    let mut r1 = CollabReplica::new(1);
    let mut r2 = CollabReplica::new(2);
    r1.bootstrap_from_workbook(&w1, 1_000);
    r2.bootstrap_from_workbook(&w2, 1_000);
    let sv0 = r1.encode_state_vector();

    r1.apply_local_mutation(&mut w1, LocalMutation::RemoveSheet { sheet: s0 }, 1_100);
    r2.apply_local_mutation(&mut w2, LocalMutation::RemoveSheet { sheet: s1 }, 1_200);

    let d1 = r1.export_delta_since(&sv0).unwrap();
    let d2 = r2.export_delta_since(&sv0).unwrap();
    r1.import_remote_delta(&mut w1, &d2, 1_300).unwrap();
    r2.import_remote_delta(&mut w2, &d1, 1_300).unwrap();
    assert_eq!(w1, w2);
    assert_eq!(w1.sheets.len(), 1);
    assert_eq!(w1.sheets[0].id, s1);
    assert_eq!(w1.sheets[0].name, "Sheet2");

    // Removing the lone survivor sheet or editing dead non-survivor s0 must fail cleanly
    assert_eq!(
        r1.try_apply_local_mutation(&mut w1, LocalMutation::RemoveSheet { sheet: s1 }, 1_310),
        Err(CollabError::Workbook(WorkbookError::CannotRemoveLastVisibleSheet))
    );
    assert_eq!(
        r1.try_apply_local_mutation(
            &mut w1,
            LocalMutation::RenameSheet {
                sheet: s0,
                new_name: "Ma".to_owned()
            },
            1_311
        ),
        Err(CollabError::Workbook(WorkbookError::SheetNotFound(s0)))
    );

    // Duplicate check against survivor's name must also reject AddSheet("sheet2")
    assert!(matches!(
        r1.try_apply_local_mutation(
            &mut w1,
            LocalMutation::AddSheet {
                name: "sheet2".to_owned()
            },
            1_315
        ),
        Err(CollabError::Workbook(WorkbookError::DuplicateSheetName(_)))
    ));

    // Immediately call AddSheet("Sheet3"): survivor "Sheet2" MUST remain alive alongside "Sheet3"!
    r1.try_apply_local_mutation(
        &mut w1,
        LocalMutation::AddSheet {
            name: "Sheet3".to_owned(),
        },
        1_320,
    )
    .expect("AddSheet after cross-delete must succeed");
    assert_eq!(w1.sheets.len(), 2, "Survivor Sheet2 must not vanish when Sheet3 is added");
    assert_eq!(w1.sheet(s1).unwrap().get_value(s1_r0, s1_c0), CellValue::Number(420.0));
    assert!(w1.sheet_by_name("Sheet3").is_some());

    let d_add = r1.export_delta_since(&r2.encode_state_vector()).unwrap();
    r2.import_remote_delta(&mut w2, &d_add, 1_330).unwrap();
    assert_eq!(w1, w2);

    // Undoing AddSheet("Sheet3") removes Sheet3 while keeping healed Sheet2 alive!
    r1.undo(&mut w1, 1_340);
    assert_eq!(w1.sheets.len(), 1);
    assert_eq!(w1.sheets[0].id, s1);

    // --- Subcase B: Cross-delete offline -> execute every mutation type directly on survivor sheet ---
    let mut wa = init_wb.clone();
    let mut wb = init_wb;
    let mut ra = CollabReplica::new(1);
    let mut rb = CollabReplica::new(2);
    ra.bootstrap_from_workbook(&wa, 2_000);
    rb.bootstrap_from_workbook(&wb, 2_000);
    let sv_init = ra.encode_state_vector();

    ra.apply_local_mutation(&mut wa, LocalMutation::RemoveSheet { sheet: s0 }, 2_100);
    rb.apply_local_mutation(&mut wb, LocalMutation::RemoveSheet { sheet: s1 }, 2_200);
    let da = ra.export_delta_since(&sv_init).unwrap();
    let db = rb.export_delta_since(&sv_init).unwrap();
    ra.import_remote_delta(&mut wa, &db, 2_300).unwrap();
    rb.import_remote_delta(&mut wb, &da, 2_300).unwrap();

    // Execute SetCell, SetStyle, InsertRows, InsertCols, MoveRow, DeleteRows, AddMerge, RenameSheet on `s1`
    ra.try_apply_local_mutation(
        &mut wa,
        LocalMutation::set_cell_value(s1, s1_r0, s1_c0, 999.0),
        2_310,
    )
    .expect("SetCell on survivor must succeed");
    ra.try_apply_local_mutation(
        &mut wa,
        LocalMutation::SetStyle {
            sheet: s1,
            row: s1_r0,
            col: s1_c0,
            style: CellStyle {
                bold: true,
                ..CellStyle::default()
            },
        },
        2_311,
    )
    .expect("SetStyle on survivor must succeed");
    ra.try_apply_local_mutation(
        &mut wa,
        LocalMutation::InsertRows {
            sheet: s1,
            at_visual_idx: 0,
            count: 1,
        },
        2_312,
    )
    .expect("InsertRows on survivor must succeed");
    ra.try_apply_local_mutation(
        &mut wa,
        LocalMutation::InsertCols {
            sheet: s1,
            at_visual_idx: 0,
            count: 1,
        },
        2_313,
    )
    .expect("InsertCols on survivor must succeed");
    let top_row = wa.sheet(s1).unwrap().rows.id_at(0).unwrap();
    let row_1 = wa.sheet(s1).unwrap().rows.id_at(1).unwrap();
    let col_0 = wa.sheet(s1).unwrap().cols.id_at(0).unwrap();
    let col_1 = wa.sheet(s1).unwrap().cols.id_at(1).unwrap();
    ra.try_apply_local_mutation(
        &mut wa,
        LocalMutation::MoveRow {
            sheet: s1,
            row: top_row,
            target_visual_idx: 2,
        },
        2_314,
    )
    .expect("MoveRow on survivor must succeed");
    ra.try_apply_local_mutation(
        &mut wa,
        LocalMutation::AddMerge {
            sheet: s1,
            region: MergedRegion::new(row_1, col_0, top_row, col_1),
        },
        2_315,
    )
    .expect("AddMerge on survivor must succeed");
    let last_row = wa.sheet(s1).unwrap().rows.id_at(3).unwrap();
    ra.try_apply_local_mutation(
        &mut wa,
        LocalMutation::DeleteRows {
            sheet: s1,
            rows: vec![last_row],
        },
        2_316,
    )
    .expect("DeleteRows on survivor must succeed");
    ra.try_apply_local_mutation(
        &mut wa,
        LocalMutation::RenameSheet {
            sheet: s1,
            new_name: "Đã hồi sinh".to_owned(),
        },
        2_317,
    )
    .expect("RenameSheet on survivor must succeed");
    ra.try_apply_local_mutation(
        &mut wa,
        LocalMutation::AddSheet {
            name: "SheetMới".to_owned(),
        },
        2_318,
    )
    .expect("AddSheet after editing survivor must succeed");

    assert_eq!(wa.sheets.len(), 2);
    assert!(wa.sheet_by_name("Đã hồi sinh").is_some());
    assert!(wa.sheet_by_name("SheetMới").is_some());
    assert_eq!(wa.sheet(s1).unwrap().get_value(s1_r0, s1_c0), CellValue::Number(999.0));

    let d_heal = ra.export_delta_since(&rb.encode_state_vector()).unwrap();
    rb.import_remote_delta(&mut wb, &d_heal, 2_400).unwrap();
    assert_eq!(wa, wb);

    // --- Subcase C: Cross-delete offline -> Peer 1 presses Undo on RemoveSheet(s0) -> BOTH s0 and survivor s1 stay live! ---
    let mut wu1 = Workbook::empty();
    wu1.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 2, 2))
        .unwrap();
    wu1.push_sheet(SheetStore::with_dimensions(s1, "Sheet2", 2, 2))
        .unwrap();
    let mut wu2 = wu1.clone();
    let mut ru1 = CollabReplica::new(1);
    let mut ru2 = CollabReplica::new(2);
    ru1.bootstrap_from_workbook(&wu1, 3_000);
    ru2.bootstrap_from_workbook(&wu2, 3_000);
    let sv_u = ru1.encode_state_vector();

    ru1.apply_local_mutation(&mut wu1, LocalMutation::RemoveSheet { sheet: s0 }, 3_100);
    ru2.apply_local_mutation(&mut wu2, LocalMutation::RemoveSheet { sheet: s1 }, 3_200);
    let du1 = ru1.export_delta_since(&sv_u).unwrap();
    let du2 = ru2.export_delta_since(&sv_u).unwrap();
    ru1.import_remote_delta(&mut wu1, &du2, 3_300).unwrap();
    ru2.import_remote_delta(&mut wu2, &du1, 3_300).unwrap();
    assert_eq!(wu1.sheets.len(), 1);
    assert_eq!(wu1.sheets[0].id, s1);

    // Peer 1 undoes RemoveSheet(s0): Sheet1 comes back AND survivor Sheet2 MUST remain alive!
    ru1.undo(&mut wu1, 3_400);
    assert_eq!(wu1.sheets.len(), 2);
    let du_undo = ru1.export_delta_since(&ru2.encode_state_vector()).unwrap();
    ru2.import_remote_delta(&mut wu2, &du_undo, 3_410).unwrap();
    assert_eq!(wu1, wu2);
}

#[test]
fn regression_n3a_rebalance_never_ejects_collaborator_row_on_undo_and_preserves_moverow_undo() {
    let s0 = SheetId(0);
    let mut wb_a = Workbook::empty();
    wb_a.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 2))
        .unwrap();
    let mut wb_b = wb_a.clone();
    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 1_000);
    rep_b.bootstrap_from_workbook(&wb_b, 1_000);

    let orig_last = wb_a.sheet(s0).unwrap().rows.id_at(3).unwrap();
    let c0 = wb_a.sheet(s0).unwrap().cols.id_at(0).unwrap();

    // First perform an explicit user MoveRow on `orig_last` to index 0 so it sits in `undo_stack`
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::MoveRow {
            sheet: s0,
            row: orig_last,
            target_visual_idx: 0,
        },
        1_050,
    );
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(orig_last), Some(0));

    // Peer A inserts at idx = 0 until the exact step where rebalance triggers (step 191: 192nd insert)
    let mut rebalance_step = None;
    for step in 0..200u32 {
        let ops_before = rep_a.oplog_len();
        rep_a.apply_local_mutation(
            &mut wb_a,
            LocalMutation::InsertRows {
                sheet: s0,
                at_visual_idx: 0,
                count: 1,
            },
            1_100 + (step as u64),
        );
        let ops_emitted = rep_a.oplog_len() - ops_before;
        if ops_emitted > 1 {
            rebalance_step = Some(step);
            break;
        }
    }
    assert!(
        rebalance_step.is_some(),
        "must hit automatic FracKey rebalance within 200 index-0 insertions"
    );

    // Sync right after the rebalance-triggering InsertRows transaction to Peer B!
    let d_to_b = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d_to_b, 2_000).unwrap();
    assert_eq!(wb_a, wb_b);

    // Peer B inserts 1 row `r_b` at `visual_idx = 3` and writes data on it, then syncs back to A
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::InsertRows {
            sheet: s0,
            at_visual_idx: 3,
            count: 1,
        },
        2_100,
    );
    let r_b = wb_b.sheet(s0).unwrap().rows.id_at(3).unwrap();
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::set_cell_value(s0, r_b, c0, "Hàng của B tại dòng 3"),
        2_101,
    );
    let d_to_a = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &d_to_a, 2_200).unwrap();
    assert_eq!(wb_a.sheet(s0).unwrap().rows.index_of(r_b), Some(3));

    // Peer A presses Undo ONCE (undoing the exact InsertRows at idx=0 that triggered rebalance!):
    // Removing 1 row above idx=3 must shift `r_b` cleanly from idx=3 to idx=2 (NEVER ejecting it to 123!)
    rep_a.undo(&mut wb_a, 2_300);
    assert_eq!(
        wb_a.sheet(s0).unwrap().rows.index_of(r_b),
        Some(2),
        "Undo of rebalance-triggering InsertRows must shift r_b from 3 to 2, never ejecting it!"
    );

    let d_undo = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d_undo, 2_310).unwrap();
    assert_eq!(wb_a, wb_b);

    // Undo all remaining InsertRows of Peer A, then Undo the initial MoveRow of `orig_last`!
    let inserts_done = rebalance_step.unwrap(); // remaining InsertRows on stack
    for k in 0..inserts_done {
        rep_a.undo(&mut wb_a, 2_400 + (k as u64));
    }
    // Now `orig_last` is back behind `r_b` (at idx 0 or 1); Undo the initial `MoveRow(orig_last)`!
    rep_a.undo(&mut wb_a, 3_000);
    assert_eq!(
        wb_a.sheet(s0).unwrap().rows.index_of(orig_last),
        Some(wb_a.sheet(s0).unwrap().rows.len() - 1),
        "MoveRow expected_hlc must survive subsequent axis rebalancing and undo cleanly to bottom"
    );
}

#[test]
fn regression_n3b_concurrent_offline_rebalances_with_ties_never_invert_original_rows_or_cols() {
    let s0 = SheetId(0);
    let mut base_wb = Workbook::empty();
    base_wb
        .push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 20, 20))
        .unwrap();

    let orig_rows: Vec<RowId> = base_wb.sheet(s0).unwrap().rows.as_slice().to_vec();
    let orig_cols: Vec<ColId> = base_wb.sheet(s0).unwrap().cols.as_slice().to_vec();

    let mut wb_a = base_wb.clone();
    let mut wb_b = base_wb;
    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 1_000);
    rep_b.bootstrap_from_workbook(&wb_b, 1_000);

    // Create 2 concurrent tie points at visual indices 2 and 12 (which becomes 13 after first tie!)
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::InsertRows {
            sheet: s0,
            at_visual_idx: 2,
            count: 1,
        },
        1_100,
    );
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::InsertRows {
            sheet: s0,
            at_visual_idx: 2,
            count: 1,
        },
        1_100,
    );
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::InsertRows {
            sheet: s0,
            at_visual_idx: 13,
            count: 1,
        },
        1_110,
    );
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::InsertRows {
            sheet: s0,
            at_visual_idx: 13,
            count: 1,
        },
        1_110,
    );
    // Same 2 tie points on columns
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::InsertCols {
            sheet: s0,
            at_visual_idx: 2,
            count: 1,
        },
        1_120,
    );
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::InsertCols {
            sheet: s0,
            at_visual_idx: 2,
            count: 1,
        },
        1_120,
    );
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::InsertCols {
            sheet: s0,
            at_visual_idx: 13,
            count: 1,
        },
        1_130,
    );
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::InsertCols {
            sheet: s0,
            at_visual_idx: 13,
            count: 1,
        },
        1_130,
    );

    // Sync both peers so they share the exact 2-tie state before going offline
    let d_tie_a = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    let d_tie_b = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &d_tie_b, 1_200).unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d_tie_a, 1_200).unwrap();
    assert_eq!(wb_a, wb_b);

    // Verify the 2 ties exist at indices (2, 3) and (14, 15)
    let r_tie1_l = wb_a.sheet(s0).unwrap().rows.id_at(2).unwrap();
    let r_tie1_r = wb_a.sheet(s0).unwrap().rows.id_at(3).unwrap();
    assert_eq!(rep_a.row_frackey(s0, r_tie1_l), rep_a.row_frackey(s0, r_tie1_r));

    let sv_synced = rep_a.encode_state_vector();

    // Now go OFFLINE:
    // Peer A (lower HLC: 2_000..2_250) inserts 250 rows at idx = 3 (triggering BOTH tie resolution AND >24B rebalance!)
    // Peer B (higher HLC: 5_000..5_250) inserts 250 rows at idx = 15 (triggering BOTH tie resolution AND >24B rebalance!)
    for step in 0..250u64 {
        rep_a.apply_local_mutation(
            &mut wb_a,
            LocalMutation::InsertRows {
                sheet: s0,
                at_visual_idx: 3,
                count: 1,
            },
            2_000 + step,
        );
        rep_b.apply_local_mutation(
            &mut wb_b,
            LocalMutation::InsertRows {
                sheet: s0,
                at_visual_idx: 15,
                count: 1,
            },
            5_000 + step,
        );
    }
    for step in 0..250u64 {
        rep_a.apply_local_mutation(
            &mut wb_a,
            LocalMutation::InsertCols {
                sheet: s0,
                at_visual_idx: 3,
                count: 1,
            },
            2_500 + step,
        );
        rep_b.apply_local_mutation(
            &mut wb_b,
            LocalMutation::InsertCols {
                sheet: s0,
                at_visual_idx: 15,
                count: 1,
            },
            5_500 + step,
        );
    }

    // Merge offline deltas in both directions
    let da_off = rep_a.export_delta_since(&sv_synced).unwrap();
    let db_off = rep_b.export_delta_since(&sv_synced).unwrap();
    rep_a.import_remote_delta(&mut wb_a, &db_off, 9_000).unwrap();
    rep_b.import_remote_delta(&mut wb_b, &da_off, 9_000).unwrap();
    assert_eq!(wb_a, wb_b);

    // Every original row `orig_rows[0..20]` and original column `orig_cols[0..20]` MUST retain
    // its strict original relative order (`orig[i]` strictly before `orig[i + 1]`)!
    let final_sheet = wb_a.sheet(s0).unwrap();
    let mut prev_r_pos = None;
    for (idx, &orig_r) in orig_rows.iter().enumerate() {
        let cur_pos = final_sheet
            .rows
            .index_of(orig_r)
            .expect("original row must exist");
        if let Some(prev) = prev_r_pos {
            assert!(
                prev < cur_pos,
                "original row #{idx} ({orig_r:?} at {cur_pos}) inverted behind row #{} (at {prev})!",
                idx - 1
            );
        }
        prev_r_pos = Some(cur_pos);
    }
    for (_, rid) in final_sheet.rows.iter() {
        let fk = rep_a.row_frackey(s0, rid).unwrap();
        assert!(fk.len() <= MAX_FRACKEY_LEN);
    }

    let mut prev_c_pos = None;
    for (idx, &orig_c) in orig_cols.iter().enumerate() {
        let cur_pos = final_sheet
            .cols
            .index_of(orig_c)
            .expect("original col must exist");
        if let Some(prev) = prev_c_pos {
            assert!(
                prev < cur_pos,
                "original col #{idx} ({orig_c:?} at {cur_pos}) inverted behind col #{} (at {prev})!",
                idx - 1
            );
        }
        prev_c_pos = Some(cur_pos);
    }
    for (_, cid) in final_sheet.cols.iter() {
        let fk = rep_a.col_frackey(s0, cid).unwrap();
        assert!(fk.len() <= MAX_FRACKEY_LEN);
    }
}

#[test]
fn regression_v1_checkout_at_after_compact_oplog_clamps_to_horizon_and_try_checkout_at_errors() {
    let s0 = SheetId(0);
    let mut wb = Workbook::empty();
    wb.push_sheet(SheetStore::with_dimensions(s0, "Kho gốc", 3, 2))
        .unwrap();

    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, 1_000);
    assert_eq!(rep.min_checkout_hlc(), None);

    let r0 = wb.sheet(s0).unwrap().rows.id_at(0).unwrap();
    let r1 = wb.sheet(s0).unwrap().rows.id_at(1).unwrap();
    let c0 = wb.sheet(s0).unwrap().cols.id_at(0).unwrap();

    // T1: sheet = "Kho gốc", 3 rows, A1 = 100.0
    rep.apply_local_mutation(&mut wb, LocalMutation::set_cell_value(s0, r0, c0, 100.0), 2_000);
    let hlc_t1 = rep.current_hlc();
    let wb_t1 = wb.clone();
    assert_eq!(rep.try_checkout_at(hlc_t1).unwrap(), wb_t1);

    // T2: rename to "Kho mới", delete r1 (2 rows left), write A1 = 200.0 -> then compact_oplog()!
    rep.apply_local_mutation(
        &mut wb,
        LocalMutation::RenameSheet {
            sheet: s0,
            new_name: "Kho mới".to_owned(),
        },
        3_000,
    );
    rep.apply_local_mutation(
        &mut wb,
        LocalMutation::DeleteRows {
            sheet: s0,
            rows: vec![r1],
        },
        3_010,
    );
    rep.apply_local_mutation(&mut wb, LocalMutation::set_cell_value(s0, r0, c0, 200.0), 3_020);
    let hlc_t2 = rep.current_hlc();
    let wb_t2 = wb.clone();

    rep.compact_oplog();
    assert_eq!(rep.min_checkout_hlc(), Some(hlc_t2));

    // T3: write A1 = 300.0 after compaction
    rep.apply_local_mutation(&mut wb, LocalMutation::set_cell_value(s0, r0, c0, 300.0), 4_000);
    let hlc_t3 = rep.current_hlc();
    let wb_t3 = wb.clone();

    // Querying T1 < T2 via `try_checkout_at` returns explicit `HistoryCompacted` error
    assert_eq!(
        rep.try_checkout_at(hlc_t1),
        Err(CollabError::HistoryCompacted {
            requested_hlc: hlc_t1,
            min_available_hlc: hlc_t2,
        })
    );

    // Querying T1 < T2 via `checkout_at` clamps cleanly to T2 (`wb_t2`: "Kho mới", 2 rows, A1 = 200.0)
    // instead of fabricating a non-existent ghost workbook ("Sheet1", A1 = Empty)!
    let clamped_wb = rep.checkout_at(hlc_t1);
    assert_eq!(clamped_wb, wb_t2);
    assert_eq!(clamped_wb.sheet(s0).unwrap().name, "Kho mới");
    assert_eq!(clamped_wb.sheet(s0).unwrap().get_value(r0, c0), CellValue::Number(200.0));

    // Querying T2 and T3 >= horizon matches 100%
    assert_eq!(rep.try_checkout_at(hlc_t2).unwrap(), wb_t2);
    assert_eq!(rep.try_checkout_at(hlc_t3).unwrap(), wb_t3);
    assert_eq!(rep.checkout_at(hlc_t2), wb_t2);
    assert_eq!(rep.checkout_at(hlc_t3), wb_t3);
}

#[test]
fn regression_v2_redo_protects_new_collaborator_data_and_never_removes_last_visible_sheet() {
    // 1. Row & Column Redo protection: Peer A deletes row1 -> Undo -> Peer B writes on row1 -> Peer A Redo
    let s0 = SheetId(0);
    let s1 = SheetId(1);
    let mut wb_a = Workbook::empty();
    wb_a.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 3, 3))
        .unwrap();
    wb_a.push_sheet(SheetStore::with_dimensions(s1, "Sheet2", 2, 2))
        .unwrap();
    let mut wb_b = wb_a.clone();

    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 1_000);
    rep_b.bootstrap_from_workbook(&wb_b, 1_000);

    let r1 = wb_a.sheet(s0).unwrap().rows.id_at(1).unwrap();
    let c0 = wb_a.sheet(s0).unwrap().cols.id_at(0).unwrap();
    let c1 = wb_a.sheet(s0).unwrap().cols.id_at(1).unwrap();

    // Peer A deletes `r1`, then Undoes the deletion (restoring `r1`)
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::DeleteRows {
            sheet: s0,
            rows: vec![r1],
        },
        1_100,
    );
    assert!(!wb_a.sheet(s0).unwrap().rows.contains(r1));
    rep_a.undo(&mut wb_a, 1_200);
    assert!(wb_a.sheet(s0).unwrap().rows.contains(r1));

    let d1 = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d1, 1_250).unwrap();

    // Peer B writes new data onto the live `r1` and syncs back to Peer A
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::set_cell_value(s0, r1, c0, "Dữ liệu mới của B"),
        1_300,
    );
    let d2 = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &d2, 1_350).unwrap();

    // Peer A presses Redo on `DeleteRows(r1)` -> MUST refuse to tombstone `r1`!
    let redo_dirty = rep_a.redo(&mut wb_a, 1_400);
    assert!(redo_dirty.is_empty());
    assert!(
        wb_a.sheet(s0).unwrap().rows.contains(r1),
        "Redo of DeleteRows must not hide collaborator's newly written data on r1"
    );

    // Same for DeleteCols(c1) -> Undo -> Peer B writes on c1 -> Peer A Redo
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::DeleteCols {
            sheet: s0,
            cols: vec![c1],
        },
        1_500,
    );
    rep_a.undo(&mut wb_a, 1_550);
    let dc1 = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &dc1, 1_560).unwrap();

    let r0 = wb_b.sheet(s0).unwrap().rows.id_at(0).unwrap();
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::set_cell_value(s0, r0, c1, 888.0),
        1_600,
    );
    let dc2 = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &dc2, 1_610).unwrap();

    assert!(rep_a.redo(&mut wb_a, 1_650).is_empty());
    assert!(wb_a.sheet(s0).unwrap().cols.contains(c1));

    // 2. Sheet Redo protection: Peer A deletes `s1` ("Sheet2") -> Undo -> Peer B deletes `s0` ("Sheet1") -> Peer A Redo!
    rep_a.apply_local_mutation(&mut wb_a, LocalMutation::RemoveSheet { sheet: s1 }, 2_000);
    assert!(wb_a.sheet(s1).is_none());
    rep_a.undo(&mut wb_a, 2_100);
    assert!(wb_a.sheet(s1).is_some());

    let ds1 = rep_a
        .export_delta_since(&rep_b.encode_state_vector())
        .unwrap();
    rep_b.import_remote_delta(&mut wb_b, &ds1, 2_150).unwrap();

    // Peer B deletes `s0`, leaving `s1` as the ONLY remaining visible sheet!
    rep_b.apply_local_mutation(&mut wb_b, LocalMutation::RemoveSheet { sheet: s0 }, 2_200);
    let ds2 = rep_b
        .export_delta_since(&rep_a.encode_state_vector())
        .unwrap();
    rep_a.import_remote_delta(&mut wb_a, &ds2, 2_250).unwrap();
    assert_eq!(wb_a.sheets.len(), 1);
    assert_eq!(wb_a.sheets[0].id, s1);

    // Peer A presses Redo on `RemoveSheet(s1)` -> MUST refuse to tombstone the last visible sheet!
    assert!(rep_a.redo(&mut wb_a, 2_300).is_empty());
    assert_eq!(wb_a.sheets.len(), 1);
    let s1_r0 = wb_a.sheet(s1).unwrap().rows.id_at(0).unwrap();
    let s1_c0 = wb_a.sheet(s1).unwrap().cols.id_at(0).unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::set_cell_value(s1, s1_r0, s1_c0, 55.0),
            2_350,
        )
        .expect("s1 must stay genuinely alive and editable after refused Redo");
    assert_eq!(wb_a.sheet(s1).unwrap().get_value(s1_r0, s1_c0), CellValue::Number(55.0));
}

#[test]
fn regression_v3_catchup_after_compaction_closes_state_vector_gaps_and_relays_cleanly() {
    let s0 = SheetId(0);
    let mut wb1 = Workbook::empty();
    wb1.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 2))
        .unwrap();
    let mut rep1 = CollabReplica::new(1);
    rep1.bootstrap_from_workbook(&wb1, 1_000);

    let r0 = wb1.sheet(s0).unwrap().rows.id_at(0).unwrap();
    let r1 = wb1.sheet(s0).unwrap().rows.id_at(1).unwrap();
    let r2 = wb1.sheet(s0).unwrap().rows.id_at(2).unwrap();
    let r3 = wb1.sheet(s0).unwrap().rows.id_at(3).unwrap();
    let c0 = wb1.sheet(s0).unwrap().cols.id_at(0).unwrap();

    // Emit seq = 1..=5 on Peer 1 where seq = 5 overwrites seq = 1 on `(r0, c0)`!
    rep1.apply_local_mutation(&mut wb1, LocalMutation::set_cell_value(s0, r0, c0, 10.0), 2_001); // seq 1 (superseded!)
    rep1.apply_local_mutation(&mut wb1, LocalMutation::set_cell_value(s0, r1, c0, 20.0), 2_002); // seq 2
    rep1.apply_local_mutation(&mut wb1, LocalMutation::set_cell_value(s0, r2, c0, 30.0), 2_003); // seq 3
    rep1.apply_local_mutation(&mut wb1, LocalMutation::set_cell_value(s0, r3, c0, 40.0), 2_004); // seq 4
    rep1.apply_local_mutation(&mut wb1, LocalMutation::set_cell_value(s0, r0, c0, 50.0), 2_005); // seq 5

    rep1.compact_oplog();
    assert_eq!(rep1.oplog_len(), 0);

    // Brand-new Peer 2 catches up from compacted Peer 1 via `export_delta_since(&[])`
    let catchup = rep1.export_delta_since(&[]).unwrap();
    for cut in 0..catchup.len() {
        assert!(decode_rsop_delta(&catchup[..cut]).is_err());
    }
    let mut catchup_trailing = catchup.clone();
    catchup_trailing.push(0x77);
    assert!(decode_rsop_delta(&catchup_trailing).is_err());

    let mut wb2 = Workbook::empty();
    let mut rep2 = CollabReplica::new(2);
    rep2.import_remote_delta(&mut wb2, &catchup, 3_000).unwrap();
    assert_eq!(wb2, wb1);

    // Peer 2's StateVector for Peer 1 MUST be contiguous_seq == 5 with ZERO out_of_order gaps!
    let sv2_bytes = rep2.encode_state_vector();
    let sv2 = StateVector::decode(&sv2_bytes).unwrap();
    let prog1_on_2 = sv2.peers.get(&1).expect("Peer 1 progress recorded");
    assert_eq!(prog1_on_2.contiguous_seq, 5);
    assert!(
        prog1_on_2.out_of_order.is_empty(),
        "Compacted catch-up must not leave permanent out_of_order holes: {:?}",
        prog1_on_2.out_of_order
    );

    // Subsequent `export_delta_since(&sv2_bytes)` must see `covers == true` and emit 0 ops!
    let next_delta = rep1.export_delta_since(&sv2_bytes).unwrap();
    assert!(decode_rsop_delta(&next_delta).unwrap().is_empty());

    // Duplicate re-import of `catchup` is a strict 0-dirty no-op
    assert!(
        rep2.import_remote_delta(&mut wb2, &catchup, 3_010)
            .unwrap()
            .is_empty()
    );

    // Reversing all ops in `catchup` (putting CompactedWatermark first!) still converges 100%!
    let mut rev_ops = decode_rsop_delta(&catchup).unwrap();
    rev_ops.reverse();
    let rev_bytes = encode_rsop_delta(&rev_ops);
    let mut wb3 = Workbook::empty();
    let mut rep3 = CollabReplica::new(3);
    rep3.import_remote_delta(&mut wb3, &rev_bytes, 3_020).unwrap();
    assert_eq!(wb3, wb1);
    let sv3 = StateVector::decode(&rep3.encode_state_vector()).unwrap();
    assert_eq!(sv3.peers[&1].contiguous_seq, 5);
    assert!(sv3.peers[&1].out_of_order.is_empty());

    // Multi-hop relay: brand-new Peer 4 catches up from uncompacted Peer 2 (`rep2.export_delta_since(&[])`)!
    let relay_delta = rep2.export_delta_since(&[]).unwrap();
    let mut wb4 = Workbook::empty();
    let mut rep4 = CollabReplica::new(4);
    rep4.import_remote_delta(&mut wb4, &relay_delta, 3_030).unwrap();
    assert_eq!(wb4, wb1);
    let sv4 = StateVector::decode(&rep4.encode_state_vector()).unwrap();
    assert_eq!(sv4.peers[&1].contiguous_seq, 5);
    assert!(sv4.peers[&1].out_of_order.is_empty());
}

#[test]
fn regression_l1_add_and_rename_sheet_check_deduplicated_workbook_names() {
    use rspreadsheet_model::WorkbookError;

    let base_wb = Workbook::new();
    let mut wb_a = base_wb.clone();
    let mut wb_b = base_wb;
    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 100);
    rep_b.bootstrap_from_workbook(&wb_b, 100);
    let sv0 = rep_a.encode_state_vector();

    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::AddSheet {
            name: "Kho Hàng".to_owned(),
        },
        200,
    );
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::AddSheet {
            name: "Kho Hàng".to_owned(),
        },
        200,
    );

    let da = rep_a.export_delta_since(&sv0).unwrap();
    let db = rep_b.export_delta_since(&sv0).unwrap();
    rep_a.import_remote_delta(&mut wb_a, &db, 300).unwrap();
    rep_b.import_remote_delta(&mut wb_b, &da, 300).unwrap();
    assert_eq!(wb_a, wb_b);
    assert!(wb_a.sheet_by_name("Kho Hàng").is_some());
    let s_dedup = wb_a.sheet_id_by_name("Kho Hàng (2)").unwrap();

    // `AddSheet("kho hàng (2)")` MUST fail with DuplicateSheetName instead of creating `"kho hàng (2) (2)"`!
    assert!(matches!(
        rep_a.try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::AddSheet {
                name: "kho hàng (2)".to_owned(),
            },
            310,
        ),
        Err(CollabError::Workbook(WorkbookError::DuplicateSheetName(_)))
    ));
    assert_eq!(wb_a.sheets.len(), 3);

    // `RenameSheet` on Sheet1 to `"kho hàng (2)"` MUST ALSO fail with DuplicateSheetName!
    assert!(matches!(
        rep_a.try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::RenameSheet {
                sheet: SheetId(0),
                new_name: "kho hàng (2)".to_owned(),
            },
            320,
        ),
        Err(CollabError::Workbook(WorkbookError::DuplicateSheetName(_)))
    ));

    // Explicitly adopting `"Kho Hàng (2)"` on `s_dedup` itself (which already owns that display name) succeeds!
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::RenameSheet {
                sheet: s_dedup,
                new_name: "Kho Hàng (2)".to_owned(),
            },
            330,
        )
        .expect("sheet owning resolved name 'Kho Hàng (2)' can adopt it explicitly");
    assert_eq!(wb_a.sheet(s_dedup).unwrap().name, "Kho Hàng (2)");
}

#[test]
fn regression_l2_and_l3_full_32bit_peer_id_axis_minting_without_collision_and_try_between_clean() {
    // L3: Fallible `FracKey::try_between` handles valid & invalid bounds cleanly with zero `.expect`/`.unwrap`
    let k1 = FracKey::try_between(None, None).unwrap();
    let k2 = FracKey::try_between(Some(&k1), None).unwrap();
    assert!(k1 < k2);
    assert_eq!(
        FracKey::try_between(Some(&k2), Some(&k1)),
        Err(CollabError::InvalidFracKeyOrder)
    );

    // L2: Test peer_id = 0, peer_id = 1, peer_id = 0x0002_0304, peer_id = 0x0102_0304, and
    // peer_id = 0x0102_0303 (which collided with 0x0002_0304 under `((id - 1) % 0xFF_FFFF) + 1`!)
    let s0 = SheetId(0);
    let mut base_wb = Workbook::empty();
    base_wb
        .push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 2, 2))
        .unwrap();

    let peer_ids: [u32; 5] = [0, 1, 0x0002_0304, 0x0102_0304, 0x0102_0303];
    let mut wbs: Vec<Workbook> = peer_ids.iter().map(|_| base_wb.clone()).collect();
    let mut reps: Vec<CollabReplica> = peer_ids
        .iter()
        .map(|&pid| {
            let mut r = CollabReplica::new(pid);
            r.bootstrap_from_workbook(&base_wb, 1_000);
            r
        })
        .collect();
    let sv0 = reps[0].encode_state_vector();

    let mut minted_rows = std::collections::BTreeSet::new();
    let mut minted_cols = std::collections::BTreeSet::new();

    for i in 0..peer_ids.len() {
        reps[i].apply_local_mutation(
            &mut wbs[i],
            LocalMutation::InsertRows {
                sheet: s0,
                at_visual_idx: 0,
                count: 1,
            },
            2_000 + (i as u64),
        );
        reps[i].apply_local_mutation(
            &mut wbs[i],
            LocalMutation::InsertCols {
                sheet: s0,
                at_visual_idx: 0,
                count: 1,
            },
            2_100 + (i as u64),
        );
        let rid = wbs[i].sheet(s0).unwrap().rows.id_at(0).unwrap();
        let cid = wbs[i].sheet(s0).unwrap().cols.id_at(0).unwrap();
        assert!(
            minted_rows.insert(rid),
            "duplicate RowId {rid:?} minted by peer {:#x}!",
            peer_ids[i]
        );
        assert!(
            minted_cols.insert(cid),
            "duplicate ColId {cid:?} minted by peer {:#x}!",
            peer_ids[i]
        );
        reps[i].apply_local_mutation(
            &mut wbs[i],
            LocalMutation::set_cell_value(s0, rid, cid, (100 + i) as f64),
            2_200 + (i as u64),
        );
    }

    // Exchange all offline deltas among all 5 peers -> 2 + 5 = 7 distinct rows and 7 distinct cols!
    let deltas: Vec<Vec<u8>> = reps
        .iter()
        .map(|r| r.export_delta_since(&sv0).unwrap())
        .collect();
    for i in 0..peer_ids.len() {
        for (j, d) in deltas.iter().enumerate() {
            if i != j {
                reps[i].import_remote_delta(&mut wbs[i], d, 3_000).unwrap();
            }
        }
    }
    for i in 1..peer_ids.len() {
        assert_eq!(wbs[0], wbs[i]);
    }
    assert_eq!(wbs[0].sheet(s0).unwrap().rows.len(), 7);
    assert_eq!(wbs[0].sheet(s0).unwrap().cols.len(), 7);
}

/// Blank cells allocated together must all accept edits, and an ID dropped by a rebuild must be
/// refused instead of losing the edit.
#[test]
fn cells_allocated_before_the_first_edit_keep_later_edits() {
    let mut wb = Workbook::new();
    let s0 = wb.sheets[0].id;
    let mut rep = CollabReplica::new(7);
    rep.bootstrap_from_workbook(&wb, 1_000);
    let mut ids: Vec<_> = (0..4)
        .map(|c| wb.sheet_mut(s0).unwrap().ensure_cell_ids(c, c).unwrap())
        .collect();
    let (last_row, last_col) = ids.pop().unwrap();
    for (i, (row, col)) in ids.into_iter().enumerate() {
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::set_cell_value(s0, row, col, format!("ô {i}").as_str()),
            1_100 + i as u64,
        )
        .unwrap();
    }

    let mut remote_wb = Workbook::empty();
    let mut remote = CollabReplica::new(8);
    let delta = rep.export_delta_since(&remote.encode_state_vector()).unwrap();
    remote.import_remote_delta(&mut remote_wb, &delta, 2_000).unwrap();
    for (who, w) in [("local", &wb), ("remote", &remote_wb)] {
        for i in 0..3u32 {
            let value = w.sheet(s0).unwrap().get_value_at(i, i);
            let text = value.as_text().map(|id| w.strings.get(id).to_string());
            assert_eq!(text, Some(format!("ô {i}")), "{who} cell {i}");
        }
    }

    rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::RenameSheet { sheet: s0, new_name: "Kho".into() },
        2_100,
    )
    .unwrap();
    let late = rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::set_cell_value(s0, last_row, last_col, "mất"),
        2_101,
    );
    assert_eq!(late, Err(CollabError::UnknownAxisId));
}

#[test]
fn regression_r1_color_filter_hidden_by_filter_copy_defined_names_and_compact_bootstrap() {
    use rspreadsheet_collab::{Record, RecordKey};
    use rspreadsheet_model::{
        AutoFilterState, AxisMetric, ColumnFilter, ColumnFilterKind, DefinedName, StyleId,
    };

    // 1. Color Filter (#31 #1), hidden_by_filter (#31 #7), CopySheetContents DefinedName (#31 #25)
    let mut wb = Workbook::new();
    let s0 = wb.sheets[0].id;
    wb.sheet_mut(s0).unwrap().ensure_grid_size(10, 4).unwrap();
    let r2 = wb.sheet(s0).unwrap().rows.id_at(2).unwrap();
    let c0 = wb.sheet(s0).unwrap().cols.id_at(0).unwrap();
    let c1 = wb.sheet(s0).unwrap().cols.id_at(1).unwrap();
    let range = wb
        .sheet(s0)
        .unwrap()
        .stable_range(rspreadsheet_model::VisualRect::normalized(0, 0, 5, 2))
        .unwrap();

    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, 1_000);

    // Apply Color Filter (both cell fill & font auto) and hidden_by_filter + sheet-scoped DefinedName
    let af = AutoFilterState {
        range,
        column_filters: vec![
            ColumnFilter {
                col: c0,
                kind: ColumnFilterKind::Color {
                    cell_color: true,
                    color_argb: Some(0xFFFF_0000),
                },
            },
            ColumnFilter {
                col: c1,
                kind: ColumnFilterKind::Color {
                    cell_color: false,
                    color_argb: None,
                },
            },
            ColumnFilter {
                col: c1,
                kind: ColumnFilterKind::Period {
                    period: rspreadsheet_model::FilterPeriod::from_name("thisMonth").unwrap(),
                    window: Some((46357.0, 46388.0)),
                },
            },
            ColumnFilter {
                col: c0,
                kind: ColumnFilterKind::Icon {
                    set: rspreadsheet_model::IconSetKind::Quarters5,
                    icon: Some(4),
                },
            },
            ColumnFilter {
                col: c0,
                kind: ColumnFilterKind::Icon {
                    set: rspreadsheet_model::IconSetKind::Flags3,
                    icon: None,
                },
            },
            ColumnFilter {
                col: c1,
                kind: ColumnFilterKind::ForeignIcon {
                    set: "5Boxes".to_string(),
                    icon: Some(3),
                },
            },
        ],
        sort_specs: Vec::new(),
    };
    rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::SetAutoFilter {
            sheet: s0,
            filter: Some(af.clone()),
        },
        1_010,
    )
    .unwrap();
    let mut metric = AxisMetric::default_for(21);
    metric.hidden = true;
    metric.hidden_by_hand = true;
    metric.hidden_by_filter = true;
    rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::SetRowMetric {
            sheet: s0,
            row: r2,
            metric,
        },
        1_020,
    )
    .unwrap();
    rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::SetRecord {
            key: RecordKey::DefinedName(Some(s0), "localn".to_string()),
            record: Some(Record::DefinedName(DefinedName::new(
                "LocalN",
                Some(s0),
                "Sheet1!$A$1:$A$5",
            ))),
        },
        1_030,
    )
    .unwrap();

    // Add second sheet & CopySheetContents -> must copy LocalN scoped to s1!
    rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::AddSheet {
            name: "Sheet1 (2)".to_string(),
        },
        1_040,
    )
    .unwrap();
    let s1 = wb.sheet_id_by_name("Sheet1 (2)").unwrap();
    rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::CopySheetContents {
            from: s0,
            to: s1,
        },
        1_050,
    )
    .unwrap();

    assert!(
        wb.defined_names
            .iter()
            .any(|n| n.scope == Some(s1) && n.name == "LocalN"),
        "CopySheetContents must duplicate sheet-scoped DefinedName onto target sheet"
    );

    // Sync via RSOP delta AND via RSSN v2 compacted snapshot to a fresh peer
    let mut peer_wb = Workbook::empty();
    let mut peer = CollabReplica::new(2);
    let delta = rep.export_delta_since(&peer.encode_state_vector()).unwrap();
    peer.import_remote_delta(&mut peer_wb, &delta, 2_000).unwrap();

    assert_eq!(peer_wb.sheet(s0).unwrap().auto_filter.as_ref(), Some(&af));
    let m_peer = peer_wb.sheet(s0).unwrap().rows.metric_of(r2);
    assert!(m_peer.hidden && m_peer.hidden_by_hand && m_peer.hidden_by_filter);
    assert!(
        peer_wb
            .defined_names
            .iter()
            .any(|n| n.scope == Some(s1) && n.name == "LocalN")
    );

    let snap = rep.export_compacted_snapshot(&wb);
    let mut snap_wb = Workbook::empty();
    let mut snap_peer = CollabReplica::new(3);
    snap_peer
        .import_compacted_snapshot(&mut snap_wb, &snap)
        .unwrap();
    assert_eq!(snap_wb.sheet(s0).unwrap().auto_filter.as_ref(), Some(&af));
    let m_snap = snap_wb.sheet(s0).unwrap().rows.metric_of(r2);
    assert!(m_snap.hidden && m_snap.hidden_by_hand && m_snap.hidden_by_filter);

    // 2. Compact bootstrap (#32 #6): 2,000 cells -> 0 bootstrap oplog entries, exact COW delta, checkout_at & compaction
    let mut big_wb = Workbook::new();
    let bs0 = big_wb.sheets[0].id;
    let bold_sid = big_wb.styles.intern(CellStyle {
        bold: true,
        ..CellStyle::default()
    });
    {
        let st = big_wb.sheet_mut(bs0).unwrap();
        st.ensure_grid_size(200, 10).unwrap();
    }
    for r in 0..200u32 {
        for c in 0..10u32 {
            let val = if c % 2 == 0 {
                CellValue::Number((r * 10 + c) as f64)
            } else {
                let tid = big_wb.strings.intern(&format!("row-{r}"));
                CellValue::Text(tid)
            };
            let st = big_wb.sheet_mut(bs0).unwrap();
            let (rid, cid) = st.ensure_cell_ids(r, c).unwrap();
            st.set_cell(rid, cid, val, None, if r == 0 { bold_sid } else { StyleId::DEFAULT });
        }
    }

    let mut big_rep = CollabReplica::new(10);
    big_rep.bootstrap_from_workbook(&big_wb, 5_000);
    assert_eq!(
        big_rep.oplog_len(),
        0,
        "bootstrap_from_workbook must not bloat oplog with bootstrap ops"
    );

    // Mutate one bootstrap cell and verify remote sync + checkout_at
    let (br0, bc0) = big_wb.sheet(bs0).unwrap().cell_ids_at(0, 0).unwrap();
    big_rep
        .try_apply_local_mutation(
            &mut big_wb,
            LocalMutation::set_cell_value(bs0, br0, bc0, 9999.0),
            6_000,
        )
        .unwrap();
    assert_eq!(big_rep.oplog_len(), 1);

    let mut sync_wb = Workbook::empty();
    let mut sync_rep = CollabReplica::new(11);
    let full_delta = big_rep
        .export_delta_since(&sync_rep.encode_state_vector())
        .unwrap();
    sync_rep
        .import_remote_delta(&mut sync_wb, &full_delta, 6_500)
        .unwrap();
    assert_eq!(
        sync_wb.sheet(bs0).unwrap().get_value_at(0, 0),
        CellValue::Number(9999.0)
    );
    assert_eq!(
        sync_wb.sheet(bs0).unwrap().get_value_at(199, 8),
        CellValue::Number(1998.0)
    );
    let t_sid = sync_wb
        .sheet(bs0)
        .unwrap()
        .get_value_at(199, 9)
        .as_text()
        .unwrap();
    assert_eq!(sync_wb.strings.get(t_sid), "row-199");

    // Checkout at time before edit (5_500) must reconstruct original 0.0 from COW overwritten record!
    let past_wb = big_rep.try_checkout_at(Hlc::new(5_500, 0, 0)).unwrap();
    assert_eq!(
        past_wb.sheet(bs0).unwrap().get_value_at(0, 0),
        CellValue::Number(0.0)
    );
}

#[test]
fn regression_r2_deterministic_extras_bootstrap_cse_flag_and_default_style() {
    use rspreadsheet_collab::{
        BOOTSTRAP_PEER_ID, CellContent, CollabReplica, CrdtOp, CrdtValue, Hlc, LocalMutation, OpId,
        OpPayload, StateVector,
    };
    use rspreadsheet_model::{CellComment, CellCoord, CellStyle, Hyperlink, Workbook};

    // 1. #49 #3: Deterministic bootstrap across 8 empty cells carrying only comments/hyperlinks.
    let make_wb = || {
        let mut wb = Workbook::new();
        let s0 = wb.sheets[0].id;
        let sh = wb.sheet_mut(s0).unwrap();
        sh.ensure_grid_size(12, 12).unwrap();
        for i in 0..8u32 {
            let (rid, cid) = sh.ensure_cell_ids(i, i).unwrap();
            if i % 2 == 0 {
                sh.set_comment(
                    rid,
                    cid,
                    Some(CellComment {
                        author: "A".to_string(),
                        text: format!("note-{i}"),
                        resolved: false,
                    }),
                );
            } else {
                sh.set_hyperlink(
                    rid,
                    cid,
                    Some(Hyperlink {
                        target: format!("https://example.com/{i}"),
                        location: None,
                        tooltip: None,
                        display: None,
                    }),
                );
            }
        }
        wb
    };

    let mut first_delta = None;
    for _ in 0..10 {
        let wb = make_wb();
        let mut rep = CollabReplica::new(1);
        rep.bootstrap_from_workbook(&wb, 0);
        let delta = rep.export_delta_since(&[]).unwrap();
        match &first_delta {
            None => first_delta = Some(delta),
            Some(expected) => assert_eq!(
                &delta, expected,
                "bootstrap_from_workbook with extras-only cells must produce byte-identical deltas"
            ),
        }
    }

    // 2. #49 #8 + #9: is_cse_array and SetDefaultStyle survive RSOP delta, compact_oplog, RSSN v2, and undo/redo.
    let mut wb = Workbook::new();
    let s0 = wb.sheets[0].id;
    let (r0, c0) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    let coord = CellCoord::new(s0, r0, c0);
    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, 0);

    let sv = StateVector::decode(&rep.encode_state_vector()).unwrap();
    let base_seq = sv.max_seq_for_peer(BOOTSTRAP_PEER_ID);
    let arial = CellStyle {
        font_family: Some("Times New Roman".to_string()),
        font_size_pt: 12.0,
        ..CellStyle::default()
    };
    rep.seed_bootstrap_formula_ops(
        vec![
            CrdtOp {
                id: OpId::new(BOOTSTRAP_PEER_ID, base_seq + 1),
                hlc: Hlc::new(1, 1, BOOTSTRAP_PEER_ID),
                payload: OpPayload::SetDefaultStyle {
                    style: Some(arial.clone()),
                },
            },
            CrdtOp {
                id: OpId::new(BOOTSTRAP_PEER_ID, base_seq + 2),
                hlc: Hlc::new(1, 1, BOOTSTRAP_PEER_ID),
                payload: OpPayload::SetCellContent {
                    coord,
                    content: CellContent {
                        value: CrdtValue::number(42.0),
                        formula: Some("=SUM(A2:A4*B2:B4)".to_string()),
                        is_cse_array: true,
                    },
                },
            },
        ],
        1,
    )
    .unwrap();

    assert!(rep.cell_is_cse_array(coord));
    assert_eq!(rep.default_style(), Some(&arial));

    // Edit CSE cell to constant then undo -> is_cse_array must be restored!
    rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::set_cell_value(s0, r0, c0, 999.0),
        100,
    )
    .unwrap();
    assert!(!rep.cell_is_cse_array(coord));
    assert!(!rep.undo(&mut wb, 110).is_empty());
    assert!(rep.cell_is_cse_array(coord));

    // RSOP delta sync to fresh peer -> preserves both is_cse_array and default_style.
    let delta = rep.export_delta_since(&[]).unwrap();
    let mut peer_wb = Workbook::empty();
    let mut peer = CollabReplica::new(2);
    peer.import_remote_delta(&mut peer_wb, &delta, 200).unwrap();
    assert!(peer.cell_is_cse_array(coord));
    assert_eq!(peer.default_style(), Some(&arial));

    // Compact oplog + RSSN v2 snapshot + post-compaction RSOP delta -> still preserves both!
    rep.compact_oplog();
    let post_compact_delta = rep.export_delta_since(&[]).unwrap();
    let mut peer3_wb = Workbook::empty();
    let mut peer3 = CollabReplica::new(3);
    peer3
        .import_remote_delta(&mut peer3_wb, &post_compact_delta, 300)
        .unwrap();
    assert!(peer3.cell_is_cse_array(coord));
    assert_eq!(peer3.default_style(), Some(&arial));

    let snap = rep.export_compacted_snapshot(&wb);
    let mut snap_wb = Workbook::empty();
    let mut snap_peer = CollabReplica::new(4);
    snap_peer
        .import_compacted_snapshot(&mut snap_wb, &snap)
        .unwrap();
    assert!(snap_peer.cell_is_cse_array(coord));
    assert_eq!(snap_peer.default_style(), Some(&arial));
}

#[test]
fn round2_incremental_undo_redo_and_remote_delta_match_full_materialization() {
    use rspreadsheet_collab::{
        CollabReplica, FreezePanes, LocalMutation, Record, RecordKey,
    };
    use rspreadsheet_model::{
        AutoFilterState, AxisMetric, CellComment, CellCoord, CellStyle, ColumnFilter,
        ColumnFilterKind, ComparisonOperator, ConditionalFormatKind, ConditionalFormatRule,
        DefinedName, DxfStyle, Hyperlink, MergedRegion, RuleId, StableRange,
    };

    let mut wb_a = Workbook::new();
    let s0 = wb_a.sheets[0].id;
    wb_a.sheets[0].ensure_grid_size(10, 6).unwrap();
    let (r0, c0) = wb_a.sheets[0].cell_ids_at(0, 0).unwrap();
    let (r1, c1) = wb_a.sheets[0].cell_ids_at(1, 1).unwrap();

    let mut rep_a = CollabReplica::new(1);
    rep_a.bootstrap_from_workbook(&wb_a, 100);
    let mut wb_b = wb_a.clone();
    let mut rep_b = CollabReplica::new(2);
    rep_b.bootstrap_from_workbook(&wb_b, 100);

    let epoch_a0 = rep_a.projection_epoch();
    let epoch_b0 = rep_b.projection_epoch();

    // Non-structural mutations across every supported op type.
    let style = CellStyle {
        bold: true,
        bg_argb: Some(0xFFFF_EE00),
        ..CellStyle::default()
    };

    let af = AutoFilterState {
        range: StableRange::new(r0, c0, r1, c1),
        column_filters: vec![ColumnFilter {
            col: c0,
            kind: ColumnFilterKind::Values {
                allowed: std::collections::HashSet::from(["100".to_string()]),
                dates: Vec::new(),
                include_blanks: false,
            },
        }],
        sort_specs: Vec::new(),
    };
    let cf = ConditionalFormatRule {
        id: RuleId(7),
        ranges: vec![StableRange::new(r0, c0, r1, c1)],
        priority: 1,
        stop_if_true: false,
        kind: ConditionalFormatKind::CellValue {
            operator: ComparisonOperator::GreaterThan,
            formula1: "10".to_string(),
            formula2: None,
            style: DxfStyle {
                bold: Some(true),
                ..DxfStyle::default()
            },
        },
    };
    let link = Hyperlink {
        target: "https://example.com".to_string(),
        location: None,
        tooltip: Some("Docs".to_string()),
        display: None,
    };

    let sv_b0 = rep_b.encode_state_vector();
    rep_a
        .try_apply_local_mutation(&mut wb_a, LocalMutation::set_cell_value(s0, r0, c0, 123.0), 200)
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::SetStyle {
                sheet: s0,
                row: r0,
                col: c0,
                style: style.clone(),
            },
            201,
        )
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::SetComment {
                sheet: s0,
                row: r0,
                col: c0,
                comment: Some(CellComment {
                    author: "Alice".to_string(),
                    text: "Check".to_string(),
                    resolved: false,
                }),
            },
            202,
        )
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::SetRowMetric {
                sheet: s0,
                row: r1,
                metric: AxisMetric::explicit(45),
            },
            203,
        )
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::SetColMetric {
                sheet: s0,
                col: c1,
                metric: AxisMetric::explicit(160),
            },
            204,
        )
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::SetFreeze {
                sheet: s0,
                freeze: FreezePanes { rows: 1, cols: 1 },
            },
            205,
        )
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::SetAutoFilter {
                sheet: s0,
                filter: Some(af),
            },
            206,
        )
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::SetRecord {
                key: RecordKey::Hyperlink(CellCoord::new(s0, r0, c0)),
                record: Some(Record::Hyperlink(link)),
            },
            207,
        )
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::SetRecord {
                key: RecordKey::ConditionalFormat(s0, RuleId(7)),
                record: Some(Record::ConditionalFormat(cf)),
            },
            208,
        )
        .unwrap();

    // Remote delta import on peer B must stay incremental (ZERO projection_epoch bump)
    // AND match full `materialize_workbook()`!
    let delta = rep_a.export_delta_since(&sv_b0).unwrap();
    rep_b.import_remote_delta(&mut wb_b, &delta, 210).unwrap();
    assert_eq!(
        rep_b.projection_epoch(),
        epoch_b0,
        "non-structural import_remote_delta must not bump projection_epoch"
    );
    let mat_b = rep_b.checkout_at(rep_b.current_hlc());
    assert_eq!(wb_b.sheets[0].get_value(r0, c0), mat_b.sheets[0].get_value(r0, c0));
    assert_eq!(
        wb_b.styles.get(wb_b.sheets[0].get_style(r0, c0)),
        mat_b.styles.get(mat_b.sheets[0].get_style(r0, c0))
    );
    assert_eq!(wb_b.sheets[0].get_comment(r0, c0), mat_b.sheets[0].get_comment(r0, c0));
    assert_eq!(wb_b.sheets[0].rows.metric_of(r1), mat_b.sheets[0].rows.metric_of(r1));
    assert_eq!(wb_b.sheets[0].cols.metric_of(c1), mat_b.sheets[0].cols.metric_of(c1));
    assert_eq!(wb_b.sheets[0].frozen_rows, mat_b.sheets[0].frozen_rows);
    assert_eq!(wb_b.sheets[0].frozen_cols, mat_b.sheets[0].frozen_cols);
    assert_eq!(wb_b.sheets[0].auto_filter, mat_b.sheets[0].auto_filter);
    assert_eq!(
        wb_b.sheets[0].get_hyperlink(r0, c0),
        mat_b.sheets[0].get_hyperlink(r0, c0)
    );
    assert_eq!(
        wb_b.sheets[0].conditional_formats,
        mat_b.sheets[0].conditional_formats
    );

    // Undo ALL 9 non-structural mutations on peer A -> projection_epoch stays unchanged and
    // matches full materialization at every step!
    for step in 0..9u64 {
        rep_a.undo(&mut wb_a, 300 + step);
        assert_eq!(
            rep_a.projection_epoch(),
            epoch_a0,
            "non-structural undo #{step} must not bump projection_epoch"
        );
        let mat_a = rep_a.checkout_at(rep_a.current_hlc());
        assert_eq!(wb_a.sheets[0].get_value(r0, c0), mat_a.sheets[0].get_value(r0, c0));
        assert_eq!(wb_a.sheets[0].get_comment(r0, c0), mat_a.sheets[0].get_comment(r0, c0));
        assert_eq!(wb_a.sheets[0].rows.metric_of(r1), mat_a.sheets[0].rows.metric_of(r1));
        assert_eq!(wb_a.sheets[0].cols.metric_of(c1), mat_a.sheets[0].cols.metric_of(c1));
        assert_eq!(wb_a.sheets[0].frozen_rows, mat_a.sheets[0].frozen_rows);
        assert_eq!(wb_a.sheets[0].auto_filter, mat_a.sheets[0].auto_filter);
        assert_eq!(
            wb_a.sheets[0].conditional_formats,
            mat_a.sheets[0].conditional_formats
        );
    }

    // Redo ALL 9 non-structural mutations on peer A -> projection_epoch still unchanged!
    for step in 0..9u64 {
        rep_a.redo(&mut wb_a, 400 + step);
        assert_eq!(
            rep_a.projection_epoch(),
            epoch_a0,
            "non-structural redo #{step} must not bump projection_epoch"
        );
    }
    let mat_a_redone = rep_a.checkout_at(rep_a.current_hlc());
    assert_eq!(wb_a.sheets[0].get_value(r0, c0), mat_a_redone.sheets[0].get_value(r0, c0));
    assert_eq!(
        wb_a.sheets[0].conditional_formats,
        mat_a_redone.sheets[0].conditional_formats
    );

    // Merging cells moves no row, column or formula: both sides show it without a rebuild, and so does
    // undoing it.
    let sv_b1 = rep_b.encode_state_vector();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::AddMerge {
                sheet: s0,
                region: MergedRegion::new(r0, c0, r1, c1),
            },
            500,
        )
        .unwrap();
    let d_merge = rep_a.export_delta_since(&sv_b1).unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d_merge, 505).unwrap();
    let merged = [MergedRegion::new(r0, c0, r1, c1)];
    assert_eq!(wb_a.sheets[0].merges(), merged);
    assert_eq!(wb_b.sheets[0].merges(), merged);
    assert_eq!(rep_b.checkout_at(rep_b.current_hlc()).sheets[0].merges(), merged);
    rep_a.undo(&mut wb_a, 506);
    assert!(wb_a.sheets[0].merges().is_empty());
    rep_a.redo(&mut wb_a, 507);
    assert_eq!(wb_a.sheets[0].merges(), merged);
    assert_eq!(rep_a.projection_epoch(), epoch_a0);
    assert_eq!(rep_b.projection_epoch(), epoch_b0);

    // `SetRecord(DefinedName)` MUST fall back cleanly and bump `projection_epoch`.
    let ep_before_dn = rep_b.projection_epoch();
    let sv_b2 = rep_b.encode_state_vector();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::SetRecord {
                key: RecordKey::DefinedName(None, "Tax".to_string()),
                record: Some(Record::DefinedName(DefinedName::new("Tax", None, "0.1"))),
            },
            510,
        )
        .unwrap();
    let d_dn = rep_a.export_delta_since(&sv_b2).unwrap();
    rep_b.import_remote_delta(&mut wb_b, &d_dn, 515).unwrap();
    assert!(
        rep_b.projection_epoch() > ep_before_dn,
        "DefinedName delta must bump projection_epoch for full recalc"
    );
}

#[test]
fn round3_lww_losing_set_cell_content_preserves_live_formula_and_spill_ghost() {
    use rspreadsheet_model::{CellCoord, CellValue, FormulaId, StyleId};

    let s0 = SheetId(0);
    let mut wb_a = Workbook::empty();
    wb_a.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 4))
        .unwrap();
    let mut wb_b = wb_a.clone();

    let mut rep_a = CollabReplica::new(1);
    let mut rep_b = CollabReplica::new(2);
    rep_a.bootstrap_from_workbook(&wb_a, 100);
    rep_b.bootstrap_from_workbook(&wb_b, 100);
    let sv0 = rep_a.encode_state_vector();

    let r0 = wb_a.sheets[0].rows.id_at(0).unwrap();
    let r1 = wb_a.sheets[0].rows.id_at(1).unwrap();
    let c0 = wb_a.sheets[0].cols.id_at(0).unwrap();
    let c1 = wb_a.sheets[0].cols.id_at(1).unwrap();

    // Peer A sets A1 = formula "=1+2" (empty CRDT value, mirroring WorkbookEngine) at t=200
    // and writes + clears A2 so A2 has winning CRDT Empty at t=210.
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::set_cell_formula(s0, r0, c0, "=1+2", CrdtValue::Empty),
            200,
        )
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::set_cell_value(s0, r1, c0, 10.0),
            205,
        )
        .unwrap();
    rep_a
        .try_apply_local_mutation(
            &mut wb_a,
            LocalMutation::set_cell_value(s0, r1, c0, CrdtValue::Empty),
            210,
        )
        .unwrap();

    // Attach live FormulaId + computed value on A1 and live spill ghost value on A2 in wb_a.
    let fid = FormulaId(7);
    wb_a.sheets[0].set_cell(r0, c0, CellValue::Number(3.0), Some(fid), StyleId::DEFAULT);
    wb_a.sheets[0].set_value(r1, c0, CellValue::Number(2.0));
    let epoch_before = rep_a.projection_epoch();

    // Peer B (offline at older timestamps t=150..151) writes stale values to A1 and A2.
    rep_b
        .try_apply_local_mutation(
            &mut wb_b,
            LocalMutation::set_cell_value(s0, r0, c0, 999.0),
            150,
        )
        .unwrap();
    rep_b
        .try_apply_local_mutation(
            &mut wb_b,
            LocalMutation::set_cell_value(s0, r1, c0, 888.0),
            151,
        )
        .unwrap();
    let stale_only_delta = rep_b.export_delta_since(&sv0).unwrap();

    // Importing stale-only losing ops must NOT touch wb_a[A1] (formula/value) or wb_a[A2] (ghost).
    let dirty1 = rep_a
        .import_remote_delta(&mut wb_a, &stale_only_delta, 250)
        .unwrap();
    assert!(dirty1.is_empty());
    assert_eq!(rep_a.projection_epoch(), epoch_before);
    assert_eq!(wb_a.sheets[0].get_formula(r0, c0), Some(fid));
    assert_eq!(wb_a.sheets[0].get_value(r0, c0), CellValue::Number(3.0));
    assert_eq!(wb_a.sheets[0].get_value(r1, c0), CellValue::Number(2.0));

    // Now test a MIXED delta from Peer C containing BOTH an older losing op on A1 (t=160)
    // and a newer winning op on B1 (t=260).
    let mut wb_c = Workbook::empty();
    wb_c.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 4))
        .unwrap();
    let mut rep_c = CollabReplica::new(3);
    rep_c.bootstrap_from_workbook(&wb_c, 100);
    rep_c
        .try_apply_local_mutation(
            &mut wb_c,
            LocalMutation::set_cell_value(s0, r0, c0, 777.0),
            160,
        )
        .unwrap();
    rep_c
        .try_apply_local_mutation(
            &mut wb_c,
            LocalMutation::set_cell_value(s0, r0, c1, 42.0),
            260,
        )
        .unwrap();
    let mixed_delta = rep_c.export_delta_since(&sv0).unwrap();

    let dirty2 = rep_a
        .import_remote_delta(&mut wb_a, &mixed_delta, 270)
        .unwrap();
    assert_eq!(dirty2, vec![CellCoord::new(s0, r0, c1)]);
    assert_eq!(rep_a.projection_epoch(), epoch_before);
    assert_eq!(wb_a.sheets[0].get_formula(r0, c0), Some(fid));
    assert_eq!(wb_a.sheets[0].get_value(r0, c0), CellValue::Number(3.0));
    assert_eq!(wb_a.sheets[0].get_value(r1, c0), CellValue::Number(2.0));
    assert_eq!(wb_a.sheets[0].get_value(r0, c1), CellValue::Number(42.0));
}

#[test]
fn b1_cell_protection_rsop_and_rssn_v2_roundtrip_and_backwards_compat() {
    use rspreadsheet_collab::{CrdtOp, OpId, OpPayload};
    use rspreadsheet_model::CellProtection;

    let mut wb = Workbook::empty();
    let s0 = SheetId(0);
    wb.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 4))
        .unwrap();
    let r0 = wb.sheets[0].rows.id_at(0).unwrap();
    let c0 = wb.sheets[0].cols.id_at(0).unwrap();
    let c1 = wb.sheets[0].cols.id_at(1).unwrap();
    let c2 = wb.sheets[0].cols.id_at(2).unwrap();
    let c3 = wb.sheets[0].cols.id_at(3).unwrap();

    let unlocked = CellStyle {
        bold: true,
        protection: Some(CellProtection {
            locked: false,
            hidden: false,
        }),
        ..CellStyle::default()
    };
    let hidden = CellStyle {
        protection: Some(CellProtection {
            locked: true,
            hidden: true,
        }),
        ..CellStyle::default()
    };
    let unlocked_hidden = CellStyle {
        protection: Some(CellProtection {
            locked: false,
            hidden: true,
        }),
        ..CellStyle::default()
    };
    let explicit_locked = CellStyle {
        protection: Some(CellProtection {
            locked: true,
            hidden: false,
        }),
        ..CellStyle::default()
    };

    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, 100);
    let sv0 = rep.encode_state_vector();

    for (col, style, ts) in [
        (c0, unlocked.clone(), 101u64),
        (c1, hidden.clone(), 102u64),
        (c2, unlocked_hidden.clone(), 103u64),
        (c3, explicit_locked.clone(), 104u64),
    ] {
        rep.try_apply_local_mutation(
            &mut wb,
            LocalMutation::SetStyle {
                sheet: s0,
                row: r0,
                col,
                style,
            },
            ts,
        )
        .unwrap();
    }

    // 1. RSOP v1 delta sync preserves all 4 CellProtection states.
    let delta = rep.export_delta_since(&sv0).unwrap();
    let mut wb2 = Workbook::empty();
    wb2.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 4, 4))
        .unwrap();
    let mut rep2 = CollabReplica::new(2);
    rep2.bootstrap_from_workbook(&wb2, 100);
    rep2.import_remote_delta(&mut wb2, &delta, 200).unwrap();

    let st2 = |col| wb2.styles.get(wb2.sheets[0].get_style(r0, col)).clone();
    assert_eq!(st2(c0), unlocked);
    assert_eq!(st2(c1), hidden);
    assert_eq!(st2(c2), unlocked_hidden);
    assert_eq!(st2(c3), explicit_locked);

    // 2. RSSN v2 compacted snapshot preserves all 4 CellProtection states.
    let snap = rep.export_compacted_snapshot(&wb);
    let mut wb3 = Workbook::empty();
    let mut rep3 = CollabReplica::new(3);
    rep3.import_compacted_snapshot(&mut wb3, &snap).unwrap();
    let st3 = |col| wb3.styles.get(wb3.sheets[0].get_style(r0, col)).clone();
    assert_eq!(st3(c0), unlocked);
    assert_eq!(st3(c1), hidden);
    assert_eq!(st3(c2), unlocked_hidden);
    assert_eq!(st3(c3), explicit_locked);

    // 3. Backwards compatibility: style with protection == None encodes identical bool_flags (<= 0x1F)
    //    and invalid reserved combinations (0x40 or 0x80 without 0x20) are rejected as CorruptedPayload.
    let plain_bold = CellStyle {
        bold: true,
        protection: None,
        ..CellStyle::default()
    };
    let op = CrdtOp {
        id: OpId::new(9, 1),
        hlc: Hlc::new(500, 0, 9),
        payload: OpPayload::SetCellStyle {
            coord: CellCoord::new(s0, r0, c0),
            style: plain_bold.clone(),
        },
    };
    let mut raw_delta = encode_rsop_delta(&[op]);
    let decoded = decode_rsop_delta(&raw_delta).unwrap();
    assert_eq!(decoded.len(), 1);
    match &decoded[0].payload {
        OpPayload::SetCellStyle { style, .. } => {
            assert_eq!(style, &plain_bold);
            assert_eq!(style.protection, None);
        }
        other => panic!("unexpected op {other:?}"),
    }

    // Locate the single bool_flags byte (0x01 after font_size_pt=11.0f32 LE [0x00, 0x00, 0x30, 0x41])
    // and corrupt it to 0x41 (unlocked bit set WITHOUT present bit 0x20) -> must fail decode!
    let f11 = 11.0f32.to_bits().to_le_bytes();
    let pos = raw_delta
        .windows(5)
        .position(|w| w[0..4] == f11 && w[4] == 0x01)
        .expect("locate bool_flags byte");
    raw_delta[pos + 4] = 0x41;
    assert!(matches!(
        decode_rsop_delta(&raw_delta),
        Err(CollabError::CorruptedPayload { .. })
    ));
    raw_delta[pos + 4] = 0x81;
    assert!(matches!(
        decode_rsop_delta(&raw_delta),
        Err(CollabError::CorruptedPayload { .. })
    ));
}

#[test]
fn chunked_attachments_are_idempotent_out_of_order_rollback_safe_and_recover_on_reconnect() {
    use rspreadsheet_collab::oplog::{BaselineSyncChunk, CrdtOp, OpId, OpPayload};
    use std::sync::Arc;

    // 1. Build a host workbook carrying a multi-chunk raw ZIP part (12 KiB).
    let mut host_wb = Workbook::new();
    host_wb.sheets[0].ensure_grid_size(2, 2).unwrap();
    let payload: Vec<u8> = (0..12_288).map(|i| ((i * 31) % 251) as u8).collect();
    host_wb
        .unknown_parts
        .raw_zip_entries
        .insert("xl/media/chunked_test.bin".to_string(), Arc::from(payload.as_slice()));

    let mut host = CollabReplica::new(1);
    host.bootstrap_from_workbook(&host_wb, 100);

    let empty_sv = StateVector::default().encode();
    let deltas = host.export_deltas_since(&empty_sv, 6 * 1024).unwrap();
    assert!(
        deltas.len() >= 3,
        "expected multiple chunked deltas, got {}",
        deltas.len()
    );

    // 2. Out-of-order delivery (reverse order!) + duplicate replay of every delta MUST succeed
    //    idempotently and reconstruct the exact 12 KiB attachment.
    let mut wb_ooo = Workbook::empty();
    let mut peer_ooo = CollabReplica::new(2);
    for d in deltas.iter().rev() {
        peer_ooo.import_remote_delta(&mut wb_ooo, d, 200).unwrap();
    }
    for d in &deltas {
        peer_ooo.import_remote_delta(&mut wb_ooo, d, 201).unwrap();
    }
    assert_eq!(
        wb_ooo
            .unknown_parts
            .raw_zip_entries
            .get("xl/media/chunked_test.bin")
            .map(|b| b.as_ref()),
        Some(payload.as_slice())
    );

    // 3. Batch rollback on error: chunk 0 followed by an overlapping chunk 1 in the same delta
    //    batch must pass decode, fail inside the reassembler, and roll back chunk 0 cleanly so a
    //    subsequent valid stream with a different total_len succeeds.
    let bad_batch = encode_rsop_delta(&[
        CrdtOp {
            id: OpId::new(0, 1),
            hlc: Hlc::ZERO,
            payload: OpPayload::WorkbookBaselineSync(Box::new(
                BaselineSyncChunk::RawZipEntryChunk {
                    path: "xl/media/rollback.bin".to_string(),
                    total_len: 100,
                    offset: 0,
                    bytes: Arc::from(vec![1u8; 50]),
                },
            )),
        },
        CrdtOp {
            id: OpId::new(0, 1),
            hlc: Hlc::ZERO,
            payload: OpPayload::WorkbookBaselineSync(Box::new(
                BaselineSyncChunk::RawZipEntryChunk {
                    path: "xl/media/rollback.bin".to_string(),
                    total_len: 100,
                    offset: 25,
                    bytes: Arc::from(vec![2u8; 50]), // overlaps [0..50) -> reassembler error + rollback
                },
            )),
        },
    ]);
    let mut wb_rb = Workbook::new();
    let mut peer_rb = CollabReplica::new(3);
    peer_rb.bootstrap_from_workbook(&wb_rb, 250);
    assert!(peer_rb.import_remote_delta(&mut wb_rb, &bad_batch, 300).is_err());
    // Now deliver a clean 2-chunk stream for the same path with different total_len (60 bytes):
    // must succeed because chunk 0 (total_len=100) was rolled back!
    let good_stream = encode_rsop_delta(&[
        CrdtOp {
            id: OpId::new(0, 1),
            hlc: Hlc::ZERO,
            payload: OpPayload::WorkbookBaselineSync(Box::new(
                BaselineSyncChunk::RawZipEntryChunk {
                    path: "xl/media/rollback.bin".to_string(),
                    total_len: 60,
                    offset: 0,
                    bytes: Arc::from(vec![7u8; 30]),
                },
            )),
        },
        CrdtOp {
            id: OpId::new(0, 1),
            hlc: Hlc::ZERO,
            payload: OpPayload::WorkbookBaselineSync(Box::new(
                BaselineSyncChunk::RawZipEntryChunk {
                    path: "xl/media/rollback.bin".to_string(),
                    total_len: 60,
                    offset: 30,
                    bytes: Arc::from(vec![8u8; 30]),
                },
            )),
        },
    ]);
    peer_rb.import_remote_delta(&mut wb_rb, &good_stream, 301).unwrap();
    assert_eq!(
        wb_rb
            .unknown_parts
            .raw_zip_entries
            .get("xl/media/rollback.bin")
            .map(|b| b.len()),
        Some(60)
    );

    // 4. Mid-catch-up disconnect & reconnect recovery: client receives chunk 0 AND one live edit
    //    from peer 1 (so its StateVector is non-empty!) before disconnecting, then reconnects.
    let s0 = host_wb.sheets[0].id;
    let r0 = host_wb.sheets[0].rows.id_at(0).unwrap();
    let c0 = host_wb.sheets[0].cols.id_at(0).unwrap();
    host.apply_local_mutation(
        &mut host_wb,
        LocalMutation::SetCell {
            sheet: s0,
            row: r0,
            col: c0,
            value: CrdtValue::number(99.0),
            formula: None,
        },
        400,
    );
    let live_edit_delta = host.export_delta_since(&host.encode_state_vector()).unwrap();
    let _ = live_edit_delta;
    let all_deltas = host.export_deltas_since(&empty_sv, 6 * 1024).unwrap();
    let mut wb_reconn = Workbook::empty();
    let mut peer_reconn = CollabReplica::new(4);
    // Receive ONLY the first delta (partial attachment) + the last delta (which has peer 1's live edit)
    peer_reconn
        .import_remote_delta(&mut wb_reconn, &all_deltas[0], 410)
        .unwrap();
    let partial_sv_before = peer_reconn.encode_state_vector();
    // Simulate a live op making remote_sv non-empty while bootstrap_watermark is NOT yet covered:
    let mut live_only_sv = StateVector::default();
    live_only_sv.mark_seen(OpId::new(99, 1));
    let reconnect_deltas = host
        .export_deltas_since(&live_only_sv.encode(), 6 * 1024)
        .unwrap();
    let _ = partial_sv_before;
    for d in &reconnect_deltas {
        peer_reconn
            .import_remote_delta(&mut wb_reconn, d, 420)
            .unwrap();
    }
    assert_eq!(
        wb_reconn
            .unknown_parts
            .raw_zip_entries
            .get("xl/media/chunked_test.bin")
            .map(|b| b.as_ref()),
        Some(payload.as_slice()),
        "reconnecting with non-empty StateVector before bootstrap completion must finish attachment sync"
    );
}

#[test]
fn chunk_reassembler_resets_on_chunk_size_change_caps_chunk_count_and_rolls_back_mixed_batch() {
    use std::sync::Arc;
    use rspreadsheet_collab::CellContent;
    use rspreadsheet_collab::oplog::{BaselineSyncChunk, CrdtOp, OpId, OpPayload};

    let mut wb = Workbook::empty();
    let s0 = SheetId(0);
    wb.push_sheet(SheetStore::with_dimensions(s0, "Sheet1", 2, 2))
        .unwrap();
    let r0 = wb.sheets[0].rows.id_at(0).unwrap();
    let c0 = wb.sheets[0].cols.id_at(0).unwrap();

    let mut peer = CollabReplica::new(10);
    peer.bootstrap_from_workbook(&wb, 1_000);

    // 1. Reconnect with different chunk size: receive first 20 bytes of a 100-byte payload, then
    //    reconnect and re-receive the same payload in 40+60 byte chunks starting at offset 0.
    let expected: Vec<u8> = (0u8..100).collect();
    let partial_old = encode_rsop_delta(&[CrdtOp {
        id: OpId::new(0, 1),
        hlc: Hlc::ZERO,
        payload: OpPayload::WorkbookBaselineSync(Box::new(
            BaselineSyncChunk::RawZipEntryChunk {
                path: "xl/media/reconn_resize.bin".to_string(),
                total_len: 100,
                offset: 0,
                bytes: Arc::from(&expected[..20]),
            },
        )),
    }]);
    peer.import_remote_delta(&mut wb, &partial_old, 1_010).unwrap();

    let new_c0 = encode_rsop_delta(&[CrdtOp {
        id: OpId::new(0, 1),
        hlc: Hlc::ZERO,
        payload: OpPayload::WorkbookBaselineSync(Box::new(
            BaselineSyncChunk::RawZipEntryChunk {
                path: "xl/media/reconn_resize.bin".to_string(),
                total_len: 100,
                offset: 0,
                bytes: Arc::from(&expected[..40]),
            },
        )),
    }]);
    let new_c1 = encode_rsop_delta(&[CrdtOp {
        id: OpId::new(0, 1),
        hlc: Hlc::ZERO,
        payload: OpPayload::WorkbookBaselineSync(Box::new(
            BaselineSyncChunk::RawZipEntryChunk {
                path: "xl/media/reconn_resize.bin".to_string(),
                total_len: 100,
                offset: 40,
                bytes: Arc::from(&expected[40..]),
            },
        )),
    }]);
    peer.import_remote_delta(&mut wb, &new_c0, 1_020).unwrap();
    peer.import_remote_delta(&mut wb, &new_c1, 1_030).unwrap();
    assert_eq!(
        wb.unknown_parts
            .raw_zip_entries
            .get("xl/media/reconn_resize.bin")
            .map(|b| b.as_ref()),
        Some(expected.as_slice()),
        "reconnecting with a different chunk size at offset 0 must reset stale stream cleanly"
    );

    // 2. Mixed batch atomicity: a valid cell edit followed by an invalid overlapping chunk MUST
    //    fail and leave wb, oplog, and StateVector completely unchanged.
    let sv_before = peer.encode_state_vector();
    let mixed_bad = encode_rsop_delta(&[
        CrdtOp {
            id: OpId::new(22, 1),
            hlc: Hlc::new(1_040, 0, 22),
            payload: OpPayload::SetCellContent {
                coord: CellCoord::new(s0, r0, c0),
                content: CellContent {
                    value: CrdtValue::number(777.0),
                    formula: None,
                    is_cse_array: false,
                },
            },
        },
        CrdtOp {
            id: OpId::new(0, 1),
            hlc: Hlc::ZERO,
            payload: OpPayload::WorkbookBaselineSync(Box::new(
                BaselineSyncChunk::RawZipEntryChunk {
                    path: "xl/media/atomic_bad.bin".to_string(),
                    total_len: 50,
                    offset: 0,
                    bytes: Arc::from(vec![1u8; 25]),
                },
            )),
        },
        CrdtOp {
            id: OpId::new(0, 1),
            hlc: Hlc::ZERO,
            payload: OpPayload::WorkbookBaselineSync(Box::new(
                BaselineSyncChunk::RawZipEntryChunk {
                    path: "xl/media/atomic_bad.bin".to_string(),
                    total_len: 50,
                    offset: 10,
                    bytes: Arc::from(vec![2u8; 25]),
                },
            )),
        },
    ]);
    assert!(
        peer.import_remote_delta(&mut wb, &mixed_bad, 1_040).is_err(),
        "mixed batch with overlapping chunk must fail"
    );
    assert_eq!(
        peer.encode_state_vector(),
        sv_before,
        "StateVector must not advance when a mixed batch rolls back"
    );
    assert_eq!(
        wb.sheets[0].get_value(r0, c0),
        CellValue::Empty,
        "cell mutation preceding a failing chunk in the same batch must not be committed"
    );

    // 3. Per-stream chunk count cap: >4096 tiny 1-byte chunks for one stream must be rejected.
    let tiny_ops: Vec<CrdtOp> = (0u32..4097)
        .map(|off| CrdtOp {
            id: OpId::new(0, 1),
            hlc: Hlc::ZERO,
            payload: OpPayload::WorkbookBaselineSync(Box::new(
                BaselineSyncChunk::RawZipEntryChunk {
                    path: "xl/media/tiny_flood.bin".to_string(),
                    total_len: 5000,
                    offset: off,
                    bytes: Arc::from(vec![0x41u8; 1]),
                },
            )),
        })
        .collect();
    let tiny_delta = encode_rsop_delta(&tiny_ops);
    assert!(
        peer.import_remote_delta(&mut wb, &tiny_delta, 1_050).is_err(),
        "stream exceeding 4096 chunks must be rejected"
    );
}

#[test]
fn data_bar_exts_survive_collab_sync_snapshot_and_sheet_copy() {
    use rspreadsheet_model::{
        CfValueObject, ConditionalFormatKind, ConditionalFormatRule, DataBarAxisPosition,
        DataBarDirection, DataBarExt, RuleId, StableRange,
    };

    let s0 = SheetId(0);
    let mut wb_a = Workbook::empty();
    let mut sh0 = SheetStore::with_dimensions(s0, "Data", 10, 5);
    let r0 = sh0.rows.id_at(0).unwrap();
    let r4 = sh0.rows.id_at(4).unwrap();
    let c0 = sh0.cols.id_at(0).unwrap();

    let rule_id = RuleId(1);
    sh0.conditional_formats.push(ConditionalFormatRule {
        id: rule_id,
        ranges: vec![StableRange {
            start_row: r0,
            start_col: c0,
            end_row: r4,
            end_col: c0,
        }],
        priority: 1,
        stop_if_true: false,
        kind: ConditionalFormatKind::DataBar {
            min: CfValueObject::Min,
            max: CfValueObject::Max,
            fill_argb: 0xFF63_8EC6,
            border_argb: Some(0xFF1F_4E79),
            negative_fill_argb: Some(0xFFFF_0000),
            show_value: true,
        },
    });
    let orig_ext = DataBarExt {
        x14_id: Some("{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}".to_string()),
        gradient: false,
        border: true,
        negative_border_argb: Some(0xFF99_0000),
        axis_argb: Some(0xFF22_2222),
        axis_position: DataBarAxisPosition::Midpoint,
        direction: DataBarDirection::LeftToRight,
        min_length: 10,
        max_length: 90,
        auto_min: true,
        auto_max: true,
    };
    sh0.data_bar_exts.insert(rule_id, orig_ext.clone());
    wb_a.push_sheet(sh0).unwrap();

    // 1. Bootstrap + delta sync (BaselineSyncChunk::SheetBaseline tag 6) delivers data_bar_exts to joining peer.
    let mut rep_a = CollabReplica::new(1);
    rep_a.bootstrap_from_workbook(&wb_a, 500);
    let delta = rep_a.export_delta_since(&StateVector::new().encode()).unwrap();
    let mut wb_b = Workbook::empty();
    let mut rep_b = CollabReplica::new(2);
    rep_b.import_remote_delta(&mut wb_b, &delta, 1_000).unwrap();
    assert_eq!(wb_b.sheets[0].data_bar_exts.get(&rule_id), Some(&orig_ext));

    // 2. Undo after edit triggers full project_to_workbook and must preserve data_bar_exts.
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::set_cell_value(s0, r0, c0, 42.0),
        1_050,
    );
    assert!(!rep_a.undo(&mut wb_a, 1_060).is_empty());
    assert_eq!(wb_a.sheets[0].data_bar_exts.get(&rule_id), Some(&orig_ext));

    // 3. Compacted RSSN v2 + RSDB trailer round-trips data_bar_exts and stays compatible when empty.
    let snap_bytes = rep_a.export_compacted_snapshot(&wb_a);
    let mut wb_snap = Workbook::empty();
    let mut rep_snap = CollabReplica::new(3);
    rep_snap.import_compacted_snapshot(&mut wb_snap, &snap_bytes).unwrap();
    assert_eq!(wb_snap.sheets[0].data_bar_exts.get(&rule_id), Some(&orig_ext));

    // 4. CopySheetContents copies all visual DataBarExt attributes while clearing x14_id GUID.
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::AddSheet {
            name: "Data (2)".to_string(),
        },
        1_100,
    );
    let s1 = wb_a.sheet_id_by_name("Data (2)").unwrap();
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::CopySheetContents { from: s0, to: s1 },
        1_101,
    );
    let copied_sh = wb_a.sheet(s1).unwrap();
    let copied_ext = copied_sh
        .data_bar_exts
        .get(&rule_id)
        .expect("copied sheet must preserve DataBarExt");
    assert_eq!(copied_ext.x14_id, None, "copied sheet must clear x14_id GUID to prevent collisions");
    assert!(!copied_ext.gradient);
    assert!(copied_ext.border);
    assert_eq!(copied_ext.negative_border_argb, Some(0xFF99_0000));
    assert_eq!(copied_ext.axis_argb, Some(0xFF22_2222));
    assert_eq!(copied_ext.axis_position, DataBarAxisPosition::Midpoint);
    assert_eq!(copied_ext.direction, DataBarDirection::LeftToRight);
    assert_eq!(copied_ext.min_length, 10);
    assert_eq!(copied_ext.max_length, 90);
    assert!(copied_ext.auto_min);
    assert!(copied_ext.auto_max);
}
