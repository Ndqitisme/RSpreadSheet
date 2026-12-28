//! Server security, peer-identity validation, frame-limit consistency, and durability tests.

mod common;

use common::TempDirGuard;
use rspreadsheet_collab::{
    CollabError, CollabReplica, CrdtOp, Hlc, LocalMutation, OpDeltaFrame, OpId, OpPayload,
    RswsCodecOptions, RswsFrame, StateVector, decode_rsop_delta, encode_rsop_delta,
    encode_rsws_frame_with_options,
};
use rspreadsheet_model::{CellStyle, CellValue, SheetId, Workbook};
use rspreadsheet_server::{
    OpDeltaReject, RoomManager, RoomManagerConfig, RoomRole, StorageLimits, WalFile,
    WalRecordKind, unix_now_ms,
};
use rspreadsheet_xlsx::{extract_xf0_style, read_xlsx_bytes, LoadOptions};

#[tokio::test]
async fn rejects_spoofed_peer_ids_and_state_vector_poisoning() {
    let dir = TempDirGuard::must_new("sec-peer-spoof");
    let now = unix_now_ms();
    let rooms = RoomManager::new_async(RoomManagerConfig {
        data_dir: dir.path().to_path_buf(),
        ..Default::default()
    })
    .await
    .unwrap();
    let room = rooms.open_or_create_room("spoof-room").await.unwrap();
    let session = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();

    // Craft a single OP_DELTA containing 300 distinct forged peer IDs unrelated to this session.
    let mut forged_ops = Vec::with_capacity(300);
    for idx in 0..300u32 {
        let forged_peer = 50_000 + idx;
        forged_ops.push(CrdtOp {
            id: OpId::new(forged_peer, 1),
            hlc: Hlc::new(now, 0, forged_peer),
            payload: OpPayload::SetSheetAlive {
                sheet: SheetId(0),
                alive: true,
            },
        });
    }
    let delta = encode_rsop_delta(&forged_ops);
    let reject = room
        .handle_op_delta(
            session.peer_id,
            OpDeltaFrame {
                delta,
                origin_peer_id: None,
                client_seq: Some(1),
            },
            now,
        )
        .await;
    assert!(
        matches!(reject, Err(OpDeltaReject::MalformedDelta(_))),
        "expected spoofed multi-peer OP_DELTA to be rejected, got {reject:?}"
    );

    // Also reject peer_id above MAX_PEER_ID (32-bit boundary).
    let out_of_range_peer = rspreadsheet_model::MAX_PEER_ID + 1;
    let bad_id_ops = vec![CrdtOp {
        id: OpId::new(out_of_range_peer, 1),
        hlc: Hlc::new(now, 0, out_of_range_peer),
        payload: OpPayload::SetSheetAlive {
            sheet: SheetId(0),
            alive: true,
        },
    }];
    let reject_range = room
        .handle_op_delta(
            session.peer_id,
            OpDeltaFrame {
                delta: encode_rsop_delta(&bad_id_ops),
                origin_peer_id: None,
                client_seq: Some(2),
            },
            now,
        )
        .await;
    assert!(
        matches!(reject_range, Err(OpDeltaReject::MalformedDelta(_))),
        "expected peer_id > MAX_PEER_ID to be rejected, got {reject_range:?}"
    );

    // StateVector must remain unpoisoned after rejections.
    let info = room.info_snapshot().await;
    assert_eq!(info.oplog_len, 0);

    rooms.close_all_wals().await;
}

#[tokio::test]
async fn rejects_near_cap_op_delta_when_broadcast_frame_exceeds_limit() {
    let dir = TempDirGuard::must_new("sec-bcast-cap");
    let now = unix_now_ms();
    let max_frame_bytes: usize = 2048;
    let rooms = RoomManager::new_async(RoomManagerConfig {
        data_dir: dir.path().to_path_buf(),
        max_frame_bytes,
        ..Default::default()
    })
    .await
    .unwrap();
    let room = rooms.open_or_create_room("bcast-cap").await.unwrap();

    let mut peer_a = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let mut peer_b = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    // Initialize local replica matching the room baseline (importing any chunked welcome deltas).
    let mut wb_a = Workbook::empty();
    let mut rep_a = CollabReplica::new(peer_a.peer_id);
    rep_a
        .import_remote_delta(&mut wb_a, &peer_a.welcome_frame.missing_delta, now)
        .unwrap();
    while let Ok(raw) = peer_a.outbound_rx.try_recv() {
        if let Ok(RswsFrame::OpDelta(more)) = rspreadsheet_collab::decode_rsws_frame(&raw) {
            rep_a.import_remote_delta(&mut wb_a, &more.delta, now).unwrap();
        }
    }
    while peer_b.outbound_rx.try_recv().is_ok() {}
    let sv_before = rep_a.encode_state_vector();

    // Find a text payload whose client OP_DELTA frame (origin_peer_id: None, client_seq: None)
    // fits within max_frame_bytes, while the server broadcast frame (origin_peer_id: Some(peer_a),
    // +4 bytes) exceeds max_frame_bytes.
    let codec_opts = RswsCodecOptions {
        max_frame_bytes: Some(max_frame_bytes),
    };
    let mut target_delta: Option<Vec<u8>> = None;
    for text_len in (max_frame_bytes - 160)..max_frame_bytes {
        let mut probe_wb = wb_a.clone();
        let mut probe_rep = rep_a.clone();
        let text = "x".repeat(text_len);
        let sheet = probe_wb.sheets[0].id;
        let row = probe_wb.sheets[0].rows.id_at(0).unwrap();
        let col = probe_wb.sheets[0].cols.id_at(0).unwrap();
        probe_rep.apply_local_mutation(
            &mut probe_wb,
            LocalMutation::set_cell_value(sheet, row, col, text),
            now,
        );
        let delta = probe_rep.export_delta_since(&sv_before).unwrap();
        let client_frame = RswsFrame::OpDelta(OpDeltaFrame {
            delta: delta.clone(),
            origin_peer_id: None,
            client_seq: None,
        });
        let bcast_frame = RswsFrame::OpDelta(OpDeltaFrame {
            delta: delta.clone(),
            origin_peer_id: Some(peer_a.peer_id),
            client_seq: None,
        });
        if encode_rsws_frame_with_options(&client_frame, codec_opts).is_ok()
            && encode_rsws_frame_with_options(&bcast_frame, codec_opts).is_err()
        {
            target_delta = Some(delta);
            break;
        }
    }
    let delta = target_delta.expect("should find payload in [cap-3 ..= cap] window");

    let res = room
        .handle_op_delta(
            peer_a.peer_id,
            OpDeltaFrame {
                delta,
                origin_peer_id: None,
                client_seq: None,
            },
            now,
        )
        .await;
    assert!(
        matches!(res, Err(OpDeltaReject::FrameTooLarge(_))),
        "near-cap OP_DELTA whose broadcast frame exceeds max_frame_bytes must be rejected before commit, got {res:?}"
    );

    // Neither RAM nor WAL may have committed the rejected delta, so Peer A and Peer B stay in sync.
    let snap = room.snapshot_workbook().await;
    let r0 = snap.sheets[0].rows.id_at(0).unwrap();
    let c0 = snap.sheets[0].cols.id_at(0).unwrap();
    assert_eq!(snap.sheets[0].get_value(r0, c0), CellValue::Empty);
    assert!(peer_b.outbound_rx.try_recv().is_err());

    rooms.close_all_wals().await;
}

#[tokio::test]
async fn persists_default_style_xf0_on_flush_and_save_xlsx() {
    let dir = TempDirGuard::must_new("sec-xf0-save");
    let now = unix_now_ms();
    let rooms = RoomManager::new_async(RoomManagerConfig {
        data_dir: dir.path().to_path_buf(),
        ..Default::default()
    })
    .await
    .unwrap();
    let room = rooms.open_or_create_room("xf0-room").await.unwrap();
    let peer = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();

    let mut wb = Workbook::empty();
    let mut rep = CollabReplica::new(peer.peer_id);
    rep.import_remote_delta(&mut wb, &peer.welcome_frame.missing_delta, now)
        .unwrap();

    let custom_default = CellStyle {
        font_family: Some("Georgia".to_owned()),
        font_size_pt: 14.0,
        ..CellStyle::default()
    };
    let op = CrdtOp {
        id: OpId::new(peer.peer_id, 1),
        hlc: Hlc::new(now, 0, peer.peer_id),
        payload: OpPayload::SetDefaultStyle {
            style: Some(custom_default.clone()),
        },
    };
    let delta = encode_rsop_delta(&[op]);
    room.handle_op_delta(
        peer.peer_id,
        OpDeltaFrame {
            delta,
            origin_peer_id: None,
            client_seq: Some(1),
        },
        now,
    )
    .await
    .unwrap();

    let report = room
        .flush_and_save_xlsx(true)
        .await
        .unwrap()
        .expect("forced flush must write .xlsx");
    let saved_bytes = std::fs::read(&report.target_path).unwrap();
    let (reloaded_wb, _) = read_xlsx_bytes(&saved_bytes, &LoadOptions::default()).unwrap();
    let saved_xf0 = extract_xf0_style(&reloaded_wb).expect("saved .xlsx must include xf0 style");
    assert_eq!(saved_xf0.font_family.as_deref(), Some("Georgia"));
    assert!((saved_xf0.font_size_pt - 14.0).abs() < 0.01);

    rooms.close_all_wals().await;
}

#[test]
fn rejects_non_finite_font_size_in_cell_style_codec() {
    let valid_style = CellStyle {
        font_family: Some("Calibri".to_owned()),
        font_size_pt: 12.0,
        ..CellStyle::default()
    };
    let op = CrdtOp {
        id: OpId::new(1, 1),
        hlc: Hlc::new(1_700_000_000_000, 0, 1),
        payload: OpPayload::SetDefaultStyle {
            style: Some(valid_style),
        },
    };
    let encoded = encode_rsop_delta(&[op]);
    let needle = 12.0f32.to_bits().to_le_bytes();
    let pos = encoded
        .windows(4)
        .position(|w| w == needle)
        .expect("encoded font_size_pt f32 bytes must exist");

    for bad_val in [f32::NAN, f32::INFINITY, f32::NEG_INFINITY, 0.0, -5.0, 500.0] {
        let mut mutated = encoded.clone();
        mutated[pos..pos + 4].copy_from_slice(&bad_val.to_bits().to_le_bytes());
        let res = decode_rsop_delta(&mutated);
        assert!(
            matches!(res, Err(CollabError::CorruptedPayload { .. })),
            "expected decode_rsop_delta to reject invalid font_size_pt={bad_val:?}, got {res:?}"
        );
    }
}

#[test]
fn corrupt_wal_backup_quota_checks_full_initial_file_len() {
    let dir = TempDirGuard::must_new("sec-corrupt-bak-quota");
    let wal_path = dir.path().join("quota-room.rswal");
    let now = unix_now_ms();

    // Create a valid WAL with a single tiny record, then append a large corrupt tail.
    let initial_limits = StorageLimits::default();
    let (mut wal, _) = WalFile::open_or_recover(&wal_path, initial_limits, now).unwrap();
    let tiny_sv = StateVector::new().encode();
    wal.append_and_sync(WalRecordKind::RsopDelta, &tiny_sv, now)
        .unwrap();
    let valid_len = wal.current_len();
    wal.close().unwrap();

    // Append 10 KiB of torn corrupt tail bytes.
    let corrupt_tail = vec![0xABu8; 10 * 1024];
    {
        use std::io::Write;
        let mut f = std::fs::OpenOptions::new()
            .append(true)
            .open(&wal_path)
            .unwrap();
        f.write_all(&corrupt_tail).unwrap();
        f.sync_all().unwrap();
    }
    let full_len = std::fs::metadata(&wal_path).unwrap().len();
    assert_eq!(full_len, valid_len + corrupt_tail.len() as u64);

    // Choose max_data_dir_bytes strictly between `full_len + valid_len` and `full_len + full_len`:
    // the backup writes the ENTIRE `raw` buffer (`full_len` bytes), so it MUST NOT fit!
    let tight_max_dir_bytes = full_len + valid_len + 512;
    assert!(tight_max_dir_bytes < full_len + full_len);

    let tight_limits = StorageLimits {
        max_data_dir_bytes: tight_max_dir_bytes,
        ..StorageLimits::default()
    };
    let (mut wal2, rec) = WalFile::open_or_recover(&wal_path, tight_limits, now + 1).unwrap();
    assert_eq!(rec.truncated_tail_bytes, corrupt_tail.len() as u64);
    assert!(
        rec.backup_path.is_none(),
        "corrupt backup must be skipped when dir_used + full initial_len exceeds max_data_dir_bytes"
    );
    wal2.close().unwrap();
}

#[tokio::test]
async fn blocks_impersonating_online_peer_via_offline_peer_slot_and_preserves_legit_edits() {
    let dir = TempDirGuard::must_new("sec-online-impersonate");
    let now = unix_now_ms();
    let rooms = RoomManager::new_async(RoomManagerConfig {
        data_dir: dir.path().to_path_buf(),
        ..Default::default()
    })
    .await
    .unwrap();
    let room = rooms.open_or_create_room("impersonate-room").await.unwrap();

    let mut peer1 = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let peer2 = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();

    // Initialize Peer 1's local workbook & replica from the room baseline.
    let mut wb1 = Workbook::empty();
    let mut rep1 = CollabReplica::new(peer1.peer_id);
    rep1.import_remote_delta(&mut wb1, &peer1.welcome_frame.missing_delta, now)
        .unwrap();
    while let Ok(raw) = peer1.outbound_rx.try_recv() {
        if let Ok(RswsFrame::OpDelta(more)) = rspreadsheet_collab::decode_rsws_frame(&raw) {
            rep1.import_remote_delta(&mut wb1, &more.delta, now).unwrap();
        }
    }
    let sheet = wb1.sheets[0].id;
    let r0 = wb1.sheets[0].rows.id_at(0).unwrap();
    let c0 = wb1.sheets[0].cols.id_at(0).unwrap();

    // Peer 2 attempts to forge an operation claiming Peer 1's active peer_id and seq=1.
    let mut forged_wb = wb1.clone();
    let mut forged_rep = CollabReplica::new(peer1.peer_id);
    forged_rep
        .import_remote_delta(&mut forged_wb, &peer1.welcome_frame.missing_delta, now)
        .unwrap();
    let sv_forged_before = forged_rep.encode_state_vector();
    forged_rep.apply_local_mutation(
        &mut forged_wb,
        LocalMutation::set_cell_value(sheet, r0, c0, "POISONED_BY_PEER2"),
        now + 10,
    );
    let forged_delta = forged_rep.export_delta_since(&sv_forged_before).unwrap();
    let reject = room
        .handle_op_delta(
            peer2.peer_id,
            OpDeltaFrame {
                delta: forged_delta,
                origin_peer_id: None,
                client_seq: Some(1),
            },
            now + 10,
        )
        .await;
    assert!(
        matches!(reject, Err(OpDeltaReject::MalformedDelta(_))),
        "Peer 2 must be blocked from impersonating online Peer 1, got {reject:?}"
    );

    // Peer 1 now sends its legitimate seq=1 edit; server MUST accept and converge it cleanly.
    let sv1_before = rep1.encode_state_vector();
    rep1.apply_local_mutation(
        &mut wb1,
        LocalMutation::set_cell_value(sheet, r0, c0, "LEGIT_PEER1_EDIT"),
        now + 20,
    );
    let legit_delta = rep1.export_delta_since(&sv1_before).unwrap();
    room.handle_op_delta(
        peer1.peer_id,
        OpDeltaFrame {
            delta: legit_delta,
            origin_peer_id: None,
            client_seq: Some(1),
        },
        now + 20,
    )
    .await
    .expect("Peer 1 legitimate edit must succeed");

    // Verify a freshly joined Peer 3 sees Peer 1's legitimate edit, never Peer 2's forged value.
    let peer3 = room.join_peer(RoomRole::ReadOnly, &[], None).await.unwrap();
    let mut wb3 = Workbook::empty();
    let mut rep3 = CollabReplica::new(peer3.peer_id);
    rep3.import_remote_delta(&mut wb3, &peer3.welcome_frame.missing_delta, now + 30)
        .unwrap();
    let r0_3 = wb3.sheets[0].rows.id_at(0).unwrap();
    let c0_3 = wb3.sheets[0].cols.id_at(0).unwrap();
    let got = wb3.sheets[0].get_value(r0_3, c0_3);
    assert_eq!(
        got.as_text().map(|id| wb3.strings.get(id)),
        Some("LEGIT_PEER1_EDIT")
    );

    rooms.close_all_wals().await;
}

#[tokio::test]
async fn blocks_sparse_out_of_order_gap_bombing_without_blocking_other_writers() {
    let dir = TempDirGuard::must_new("sec-ooo-gap-bomb");
    let now = unix_now_ms();
    let rooms = RoomManager::new_async(RoomManagerConfig {
        data_dir: dir.path().to_path_buf(),
        ..Default::default()
    })
    .await
    .unwrap();
    let room = rooms.open_or_create_room("ooo-bomb-room").await.unwrap();

    let attacker = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let mut victim = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();

    // Attacker sends sparse even sequence numbers (2, 4, 6, ..., 160) attempting to bloat
    // `StateVector.out_of_order` and deny service to the room.
    let mut rejected_at_seq = None;
    for k in 1..=80u64 {
        let seq = k * 2;
        let op = CrdtOp {
            id: OpId::new(attacker.peer_id, seq),
            hlc: Hlc::new(now + k, 0, attacker.peer_id),
            payload: OpPayload::SetSheetAlive {
                sheet: SheetId(0),
                alive: true,
            },
        };
        let res = room
            .handle_op_delta(
                attacker.peer_id,
                OpDeltaFrame {
                    delta: encode_rsop_delta(&[op]),
                    origin_peer_id: None,
                    client_seq: Some(k),
                },
                now + k,
            )
            .await;
        if res.is_err() {
            rejected_at_seq = Some(seq);
            break;
        }
    }
    assert!(
        rejected_at_seq.is_some(),
        "attacker sending >64 out-of-order sequence gaps must be rejected by per-peer cap"
    );

    // Other healthy writers in the same room must continue committing edits unhindered.
    let mut wb_v = Workbook::empty();
    let mut rep_v = CollabReplica::new(victim.peer_id);
    rep_v
        .import_remote_delta(&mut wb_v, &victim.welcome_frame.missing_delta, now + 200)
        .unwrap();
    while let Ok(raw) = victim.outbound_rx.try_recv() {
        if let Ok(RswsFrame::OpDelta(more)) = rspreadsheet_collab::decode_rsws_frame(&raw) {
            let _ = rep_v.import_remote_delta(&mut wb_v, &more.delta, now + 200);
        }
    }
    let sv_before = rep_v.encode_state_vector();
    let sheet = wb_v.sheets[0].id;
    let r0 = wb_v.sheets[0].rows.id_at(0).unwrap();
    let c0 = wb_v.sheets[0].cols.id_at(0).unwrap();
    rep_v.apply_local_mutation(
        &mut wb_v,
        LocalMutation::set_cell_value(sheet, r0, c0, "HEALTHY_WRITER_OK"),
        now + 210,
    );
    let delta = rep_v.export_delta_since(&sv_before).unwrap();
    room.handle_op_delta(
        victim.peer_id,
        OpDeltaFrame {
            delta,
            origin_peer_id: None,
            client_seq: Some(1),
        },
        now + 210,
    )
    .await
    .expect("healthy writer must not be DoS'd by another peer's out-of-order gap bombing");

    rooms.close_all_wals().await;
}

#[tokio::test]
async fn blocks_offline_peer_adoption_after_own_commit_and_concurrent_claim_race() {
    let dir = TempDirGuard::must_new("sec-offline-peer-hardening");
    let now = unix_now_ms();
    let rooms = RoomManager::new_async(RoomManagerConfig {
        data_dir: dir.path().to_path_buf(),
        ..Default::default()
    })
    .await
    .unwrap();
    let room = rooms.open_or_create_room("offline-hardening").await.unwrap();

    // 1. Peer A joins, commits (peer_a, seq=1), then disconnects.
    let peer_a = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let peer_a_id = peer_a.peer_id;
    let mut wb_a = Workbook::empty();
    let mut rep_a = CollabReplica::new(peer_a_id);
    rep_a
        .import_remote_delta(&mut wb_a, &peer_a.welcome_frame.missing_delta, now)
        .unwrap();
    let s0 = wb_a.sheets[0].id;
    let r0 = wb_a.sheets[0].rows.id_at(0).unwrap();
    let c0 = wb_a.sheets[0].cols.id_at(0).unwrap();
    let sv_a0 = rep_a.encode_state_vector();
    rep_a.apply_local_mutation(
        &mut wb_a,
        LocalMutation::set_cell_value(s0, r0, c0, "PEER_A_INIT"),
        now + 1,
    );
    let delta_a1 = rep_a.export_delta_since(&sv_a0).unwrap();
    room.handle_op_delta(
        peer_a_id,
        OpDeltaFrame {
            delta: delta_a1,
            origin_peer_id: None,
            client_seq: Some(1),
        },
        now + 1,
    )
    .await
    .unwrap();
    room.remove_peer(peer_a_id).await;

    // 2. Peer B joins, commits an op under its own peer_id, then tries to adopt disconnected Peer A.
    let peer_b = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let mut wb_b = Workbook::empty();
    let mut rep_b = CollabReplica::new(peer_b.peer_id);
    rep_b
        .import_remote_delta(&mut wb_b, &peer_b.welcome_frame.missing_delta, now + 2)
        .unwrap();
    let sv_b0 = rep_b.encode_state_vector();
    rep_b.apply_local_mutation(
        &mut wb_b,
        LocalMutation::set_cell_value(s0, r0, c0, "PEER_B_OWN"),
        now + 3,
    );
    let delta_b1 = rep_b.export_delta_since(&sv_b0).unwrap();
    room.handle_op_delta(
        peer_b.peer_id,
        OpDeltaFrame {
            delta: delta_b1,
            origin_peer_id: None,
            client_seq: Some(1),
        },
        now + 3,
    )
    .await
    .unwrap();

    let forged_a = encode_rsop_delta(&[CrdtOp {
        id: OpId::new(peer_a_id, 2),
        hlc: Hlc::new(now + 4, 0, peer_a_id),
        payload: OpPayload::SetCellContent {
            coord: rspreadsheet_model::CellCoord::new(s0, r0, c0),
            content: rspreadsheet_collab::CellContent {
                value: rspreadsheet_collab::CrdtValue::Text("FORGED_BY_B".into()),
                formula: None,
                is_cse_array: false,
            },
        },
    }]);
    let res_b = room
        .handle_op_delta(
            peer_b.peer_id,
            OpDeltaFrame {
                delta: forged_a,
                origin_peer_id: None,
                client_seq: Some(2),
            },
            now + 4,
        )
        .await;
    assert!(
        matches!(res_b, Err(OpDeltaReject::MalformedDelta(_))),
        "peer that already committed ops under its own peer_id must not adopt a foreign offline peer_id: {res_b:?}"
    );

    // 3. Two fresh peers concurrently try to adopt the same disconnected peer_a_id:
    //    at most one may succeed (zero TOCTOU race).
    let peer_c = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let peer_d = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let claim_c = encode_rsop_delta(&[CrdtOp {
        id: OpId::new(peer_a_id, 2),
        hlc: Hlc::new(now + 5, 0, peer_a_id),
        payload: OpPayload::SetCellContent {
            coord: rspreadsheet_model::CellCoord::new(s0, r0, c0),
            content: rspreadsheet_collab::CellContent {
                value: rspreadsheet_collab::CrdtValue::Text("CLAIM_C".into()),
                formula: None,
                is_cse_array: false,
            },
        },
    }]);
    let claim_d = encode_rsop_delta(&[CrdtOp {
        id: OpId::new(peer_a_id, 3),
        hlc: Hlc::new(now + 6, 0, peer_a_id),
        payload: OpPayload::SetCellContent {
            coord: rspreadsheet_model::CellCoord::new(s0, r0, c0),
            content: rspreadsheet_collab::CellContent {
                value: rspreadsheet_collab::CrdtValue::Text("CLAIM_D".into()),
                formula: None,
                is_cse_array: false,
            },
        },
    }]);
    let (res_c, res_d) = tokio::join!(
        room.handle_op_delta(
            peer_c.peer_id,
            OpDeltaFrame {
                delta: claim_c,
                origin_peer_id: None,
                client_seq: Some(1),
            },
            now + 5,
        ),
        room.handle_op_delta(
            peer_d.peer_id,
            OpDeltaFrame {
                delta: claim_d,
                origin_peer_id: None,
                client_seq: Some(1),
            },
            now + 6,
        ),
    );
    let ok_count = usize::from(res_c.is_ok()) + usize::from(res_d.is_ok());
    assert_eq!(
        ok_count, 1,
        "at most one concurrent session may bind the same offline peer_id (res_c={res_c:?}, res_d={res_d:?})"
    );

    rooms.close_all_wals().await;
}
