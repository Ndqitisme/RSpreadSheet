//! Regression tests for:
//! - [Bug A7] Non-idempotent operations (`InsertRows`) must NEVER be replayed/duplicated on server
//!   restart when WAL snapshot compaction fails (or is in backoff) and `.xlsx` is saved.
//! - [Bug B6] `max_data_dir_bytes` (`2 GiB` default) storage quota must count ONLY server/room-managed
//!   workbook and WAL/checkpoint/backup files, ignoring unrelated foreign files in the same folder.

mod common;

use std::fs::{self, OpenOptions};

use common::TempDirGuard;
use rspreadsheet_collab::{CollabReplica, LocalMutation, OpDeltaFrame};
use rspreadsheet_model::{CellValue, SheetId, SheetStore, StyleId, Workbook};
use rspreadsheet_server::{
    FixedRoomConfig, RoomManager, RoomManagerConfig, RoomRole, StorageLimits, unix_now_ms,
};
use rspreadsheet_xlsx::{
    EmptyFormulaSource, LoadOptions, read_xlsx_bytes, write_xlsx_bytes,
};

fn build_seed_workbook() -> Workbook {
    let mut wb = Workbook::empty();
    let mut sheet = SheetStore::with_dimensions(SheetId(0), "Sheet1", 4, 3);
    let labels = ["HEADER", "ROW-A", "ROW-B", "ROW-C"];
    let nums = [0.0, 10.0, 20.0, 30.0];
    for (idx, (&label, &num)) in labels.iter().zip(nums.iter()).enumerate() {
        let rid = sheet.rows.id_at(idx as u32).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        let c1 = sheet.cols.id_at(1).unwrap();
        let sid = wb.strings.intern(label);
        sheet.set_cell(rid, c0, CellValue::Text(sid), None, StyleId::DEFAULT);
        if idx > 0 {
            sheet.set_cell(rid, c1, CellValue::Number(num), None, StyleId::DEFAULT);
        }
    }
    wb.push_sheet(sheet).unwrap();
    wb
}

fn read_col_a_texts(wb: &Workbook) -> Vec<String> {
    let sh = &wb.sheets[0];
    let c0 = sh.cols.id_at(0).unwrap();
    let mut out = Vec::new();
    for (_, rid) in sh.rows.iter() {
        match sh.get_cell(rid, c0).value {
            CellValue::Text(sid) => out.push(wb.strings.get(sid).to_string()),
            CellValue::Number(n) => out.push(n.to_string()),
            CellValue::Empty => {}
            other => out.push(format!("{other:?}")),
        }
    }
    out
}

#[tokio::test]
async fn a7_insert_row_after_failed_wal_compaction_and_restart_is_never_duplicated() {
    let tmp = TempDirGuard::must_new("a7-dup-row");
    let data_dir = tmp.path().join("wal");
    let xlsx_path = tmp.path().join("budget.xlsx");
    let seed = build_seed_workbook();
    fs::write(&xlsx_path, write_xlsx_bytes(&seed, &EmptyFormulaSource).unwrap()).unwrap();

    let make_cfg = || RoomManagerConfig {
        data_dir: data_dir.clone(),
        fixed_room: Some(FixedRoomConfig {
            room_id: "budget".to_string(),
            xlsx_path: xlsx_path.clone(),
            initial_workbook: None,
            initial_formulas: Vec::new(),
        }),
        auto_create_rooms: false,
        // Force WAL snapshot compaction (`RSSN v2`) to fail every time while allowing
        // normal `RsopDelta` WAL appends and `.xlsx` saves!
        storage_limits: StorageLimits {
            max_wal_snapshot_bytes: 64,
            ..StorageLimits::default()
        },
        ..RoomManagerConfig::default()
    };

    let t0 = unix_now_ms();

    // --- Session 1: Peer inserts 1 row at index 1, WAL compaction fails, `.xlsx` saves ---
    {
        let mgr1 = RoomManager::new_async(make_cfg()).await.unwrap();
        let room1 = mgr1.open_existing_room("budget").await.unwrap();
        let joined = room1
            .join_peer(RoomRole::ReadWrite, &[], Some("Editor1".to_string()))
            .await
            .unwrap();

        let mut client_wb = Workbook::empty();
        let mut client_rep = CollabReplica::new(joined.peer_id);
        client_rep
            .import_remote_delta(&mut client_wb, &joined.welcome_frame.missing_delta, t0)
            .unwrap();

        let sv0 = client_rep.encode_state_vector();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::InsertRows {
                    sheet: SheetId(0),
                    at_visual_idx: 1,
                    count: 1,
                },
                t0 + 10,
            )
            .unwrap();
        let inserted_rid = client_wb.sheets[0].rows.id_at(1).unwrap();
        let col_a = client_wb.sheets[0].cols.id_at(0).unwrap();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::set_cell_value(SheetId(0), inserted_rid, col_a, "INSERTED-ROW"),
                t0 + 11,
            )
            .unwrap();

        let delta = client_rep.export_delta_since(&sv0).unwrap();
        room1
            .handle_op_delta(
                joined.peer_id,
                OpDeltaFrame {
                    delta,
                    origin_peer_id: None,
                    client_seq: Some(1),
                },
                t0 + 12,
            )
            .await
            .unwrap();

        // Save `.xlsx` while WAL compaction fails (`max_wal_snapshot_bytes = 64`)!
        let reports = mgr1.flush_and_save_all(false).await.unwrap();
        assert_eq!(reports.len(), 1);
        let (_, compact_failures, _) = room1.compaction_stats().await;
        assert!(
            compact_failures >= 1,
            "expected WAL compaction to fail under 64B snapshot cap"
        );
        mgr1.close_all_wals().await;
    }

    let (disk_after_s1, _) =
        read_xlsx_bytes(&fs::read(&xlsx_path).unwrap(), &LoadOptions::default()).unwrap();
    assert_eq!(
        read_col_a_texts(&disk_after_s1),
        vec!["HEADER", "INSERTED-ROW", "ROW-A", "ROW-B", "ROW-C"],
        "after session 1 save, .xlsx should have exactly 1 inserted row"
    );

    // --- Session 2: Restart server on the exact same `data_dir` + `xlsx_path` ---
    {
        let mgr2 = RoomManager::new_async(make_cfg()).await.unwrap();
        let room2 = mgr2.open_existing_room("budget").await.unwrap();
        let snap_wb2 = room2.snapshot_workbook().await;
        assert_eq!(
            read_col_a_texts(&snap_wb2),
            vec!["HEADER", "INSERTED-ROW", "ROW-A", "ROW-B", "ROW-C"],
            "restarting server after failed WAL compaction MUST NOT duplicate the inserted row!"
        );

        // Force save again during Session 2 and verify `.xlsx` on disk still has only 1 inserted row.
        mgr2.flush_and_save_all(true).await.unwrap();
        mgr2.close_all_wals().await;
    }

    let (disk_after_s2, _) =
        read_xlsx_bytes(&fs::read(&xlsx_path).unwrap(), &LoadOptions::default()).unwrap();
    assert_eq!(
        read_col_a_texts(&disk_after_s2),
        vec!["HEADER", "INSERTED-ROW", "ROW-A", "ROW-B", "ROW-C"],
        "hard-saved .xlsx after restart must still contain INSERTED-ROW exactly once"
    );
}

#[tokio::test]
async fn a7_post_save_trailing_wal_edits_on_inserted_row_recover_cleanly_after_failed_compaction() {
    let tmp = TempDirGuard::must_new("a7-trailing-ops");
    let data_dir = tmp.path().join("wal");
    let xlsx_path = tmp.path().join("schedule.xlsx");
    let seed = build_seed_workbook();
    fs::write(&xlsx_path, write_xlsx_bytes(&seed, &EmptyFormulaSource).unwrap()).unwrap();

    let make_cfg = || RoomManagerConfig {
        data_dir: data_dir.clone(),
        fixed_room: Some(FixedRoomConfig {
            room_id: "schedule".to_string(),
            xlsx_path: xlsx_path.clone(),
            initial_workbook: None,
            initial_formulas: Vec::new(),
        }),
        auto_create_rooms: false,
        storage_limits: StorageLimits {
            max_wal_snapshot_bytes: 64,
            ..StorageLimits::default()
        },
        ..RoomManagerConfig::default()
    };

    let t0 = unix_now_ms();

    // Session 1:
    // 1. Insert Row 1 ("FIRST-INSERT") -> save `.xlsx` (compaction fails!).
    // 2. Edit that same inserted Row 1 -> "FIRST-INSERT-UPDATED" AND insert Row 3 ("SECOND-INSERT")
    //    into `.rswal`, then close WAL WITHOUT saving `.xlsx` (simulating sudden crash!).
    {
        let mgr1 = RoomManager::new_async(make_cfg()).await.unwrap();
        let room1 = mgr1.open_existing_room("schedule").await.unwrap();
        let joined = room1
            .join_peer(RoomRole::ReadWrite, &[], Some("Editor1".to_string()))
            .await
            .unwrap();

        let mut client_wb = Workbook::empty();
        let mut client_rep = CollabReplica::new(joined.peer_id);
        client_rep
            .import_remote_delta(&mut client_wb, &joined.welcome_frame.missing_delta, t0)
            .unwrap();

        // Step 1: Insert row 1 and save `.xlsx` (while compaction fails).
        let sv0 = client_rep.encode_state_vector();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::InsertRows {
                    sheet: SheetId(0),
                    at_visual_idx: 1,
                    count: 1,
                },
                t0 + 10,
            )
            .unwrap();
        let first_inserted_rid = client_wb.sheets[0].rows.id_at(1).unwrap();
        let col_a = client_wb.sheets[0].cols.id_at(0).unwrap();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::set_cell_value(SheetId(0), first_inserted_rid, col_a, "FIRST-INSERT"),
                t0 + 11,
            )
            .unwrap();
        let delta1 = client_rep.export_delta_since(&sv0).unwrap();
        room1
            .handle_op_delta(
                joined.peer_id,
                OpDeltaFrame {
                    delta: delta1,
                    origin_peer_id: None,
                    client_seq: Some(1),
                },
                t0 + 12,
            )
            .await
            .unwrap();
        mgr1.flush_and_save_all(false).await.unwrap();

        // Step 2: Mutate `first_inserted_rid` AND insert a second row AFTER `.xlsx` save, BEFORE crash!
        let sv1 = client_rep.encode_state_vector();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::set_cell_value(
                    SheetId(0),
                    first_inserted_rid,
                    col_a,
                    "FIRST-INSERT-UPDATED",
                ),
                t0 + 20,
            )
            .unwrap();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::InsertRows {
                    sheet: SheetId(0),
                    at_visual_idx: 3,
                    count: 1,
                },
                t0 + 21,
            )
            .unwrap();
        let second_inserted_rid = client_wb.sheets[0].rows.id_at(3).unwrap();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::set_cell_value(
                    SheetId(0),
                    second_inserted_rid,
                    col_a,
                    "SECOND-INSERT",
                ),
                t0 + 22,
            )
            .unwrap();
        let delta2 = client_rep.export_delta_since(&sv1).unwrap();
        room1
            .handle_op_delta(
                joined.peer_id,
                OpDeltaFrame {
                    delta: delta2.clone(),
                    origin_peer_id: None,
                    client_seq: Some(2),
                },
                t0 + 23,
            )
            .await
            .unwrap();

        // Simulate crash before `.xlsx` is saved again (close WAL handle only, no flush_and_save_all).
        mgr1.close_all_wals().await;
    }

    // Session 2: Recover from `.xlsx` (has Step 1) + `.rswal` (has Step 1 + Step 2):
    // Step 1 MUST NOT duplicate, and Step 2 MUST apply onto the exact `first_inserted_rid` & FracKey position!
    {
        let mgr2 = RoomManager::new_async(make_cfg()).await.unwrap();
        let room2 = mgr2.open_existing_room("schedule").await.unwrap();
        let snap_wb2 = room2.snapshot_workbook().await;
        assert_eq!(
            read_col_a_texts(&snap_wb2),
            vec![
                "HEADER",
                "FIRST-INSERT-UPDATED",
                "ROW-A",
                "SECOND-INSERT",
                "ROW-B",
                "ROW-C",
            ]
        );
        assert!(
            room2.info_snapshot().await.dirty_since_save,
            "room with post-save trailing WAL edits must be marked dirty_since_save on recovery"
        );
        mgr2.flush_and_save_all(false).await.unwrap();
        mgr2.close_all_wals().await;
    }
}

#[tokio::test]
async fn b6_foreign_files_over_2gib_in_workbook_dir_and_data_dir_do_not_block_saves_or_wal() {
    let tmp = TempDirGuard::must_new("b6-foreign-2gib");
    let shared_dir = tmp.path().join("shared_downloads");
    fs::create_dir_all(&shared_dir).unwrap();

    // Create 4.7 GiB of unrelated foreign files in `shared_dir` (sparse files take 0 physical SSD bytes):
    // 1. A 2.5 GiB `.mp4` video
    // 2. A 2.2 GiB unrelated `.xlsx` file (`foreign_archive.xlsx`, valid room slug stem, NOT a server room!)
    let foreign_mp4 = shared_dir.join("recording_4k.mp4");
    let f1 = OpenOptions::new()
        .create(true)
        .truncate(true)
        .write(true)
        .open(&foreign_mp4)
        .unwrap();
    f1.set_len(2_684_354_560).unwrap();
    drop(f1);

    let foreign_xlsx = shared_dir.join("foreign_archive.xlsx");
    let f2 = OpenOptions::new()
        .create(true)
        .truncate(true)
        .write(true)
        .open(&foreign_xlsx)
        .unwrap();
    f2.set_len(2_362_232_012).unwrap();
    drop(f2);

    assert!(fs::metadata(&foreign_mp4).unwrap().len() > 2 * 1024 * 1024 * 1024);
    assert!(fs::metadata(&foreign_xlsx).unwrap().len() > 2 * 1024 * 1024 * 1024);

    let target_xlsx = shared_dir.join("active_report.xlsx");
    let seed = build_seed_workbook();
    fs::write(&target_xlsx, write_xlsx_bytes(&seed, &EmptyFormulaSource).unwrap()).unwrap();

    // Put `data_dir` directly inside `shared_dir` too so BOTH `data_dir` AND `target_xlsx.parent()`
    // contain > 4.7 GiB of foreign files while using default `StorageLimits` (`max_data_dir_bytes = 2 GiB`).
    let mgr = RoomManager::new_async(RoomManagerConfig {
        data_dir: shared_dir.clone(),
        fixed_room: Some(FixedRoomConfig {
            room_id: "active_report".to_string(),
            xlsx_path: target_xlsx.clone(),
            initial_workbook: None,
            initial_formulas: Vec::new(),
        }),
        auto_create_rooms: false,
        storage_limits: StorageLimits::default(),
        ..RoomManagerConfig::default()
    })
    .await
    .unwrap();

    let room = mgr.open_existing_room("active_report").await.unwrap();
    let joined = room
        .join_peer(RoomRole::ReadWrite, &[], Some("Author".to_string()))
        .await
        .unwrap();

    let t0 = unix_now_ms();
    let mut wb = Workbook::empty();
    let mut rep = CollabReplica::new(joined.peer_id);
    rep.import_remote_delta(&mut wb, &joined.welcome_frame.missing_delta, t0)
        .unwrap();

    let r1 = wb.sheets[0].rows.id_at(1).unwrap();
    let c0 = wb.sheets[0].cols.id_at(0).unwrap();
    let sv0 = rep.encode_state_vector();
    rep.try_apply_local_mutation(
        &mut wb,
        LocalMutation::set_cell_value(SheetId(0), r1, c0, "SAVED-IN-4.7GB-FOLDER"),
        t0 + 10,
    )
    .unwrap();
    let delta = rep.export_delta_since(&sv0).unwrap();

    // 1. WAL append must succeed ignoring foreign 4.7 GiB files
    room.handle_op_delta(
        joined.peer_id,
        OpDeltaFrame {
            delta,
            origin_peer_id: None,
            client_seq: Some(1),
        },
        t0 + 11,
    )
    .await
    .expect("WAL append must ignore unrelated >2 GiB files in directory");

    // 2. WAL compaction must succeed ignoring foreign 4.7 GiB files
    room.compact_wal(t0 + 20)
        .await
        .expect("WAL compaction must ignore unrelated >2 GiB files in directory");

    // 3. Atomic `.xlsx` save must succeed ignoring foreign 4.7 GiB files
    let saved = mgr
        .flush_and_save_all(true)
        .await
        .expect("atomic .xlsx save must ignore unrelated >2 GiB files in directory");
    assert_eq!(saved.len(), 1);

    mgr.close_all_wals().await;

    let (reloaded, _) =
        read_xlsx_bytes(&fs::read(&target_xlsx).unwrap(), &LoadOptions::default()).unwrap();
    assert_eq!(
        read_col_a_texts(&reloaded),
        vec!["HEADER", "SAVED-IN-4.7GB-FOLDER", "ROW-B", "ROW-C"]
    );
}

#[tokio::test]
async fn a7_simulated_mid_compaction_io_error_two_slot_power_cut_and_client_retry_remain_idempotent()
{
    let tmp = TempDirGuard::must_new("a7-io-fail-2slot");
    let data_dir = tmp.path().join("wal");
    let xlsx_path = tmp.path().join("ledger.xlsx");

    // Seed workbook with formula `=SUM(B2:B4)` (`10 + 20 + 30 = 60`) in C1 (`row 0, col 2`).
    let mut seed = build_seed_workbook();
    let mut formula_map = rspreadsheet_xlsx::MapFormulaSource::new();
    {
        let sh = &mut seed.sheets[0];
        let r0 = sh.rows.id_at(0).unwrap();
        let c2 = sh.cols.id_at(2).unwrap();
        let fid = rspreadsheet_model::FormulaId(1);
        sh.set_cell(r0, c2, CellValue::Number(60.0), Some(fid), StyleId::DEFAULT);
        formula_map.insert_coord(
            rspreadsheet_model::CellCoord::new(SheetId(0), r0, c2),
            rspreadsheet_xlsx::FormulaExport {
                xml_formula: "SUM(B2:B4)".to_string(),
                is_dynamic_array: false,
                spill_ref: None,
            },
        );
    }
    fs::write(&xlsx_path, write_xlsx_bytes(&seed, &formula_map).unwrap()).unwrap();

    let make_cfg = || RoomManagerConfig {
        data_dir: data_dir.clone(),
        fixed_room: Some(FixedRoomConfig {
            room_id: "ledger".to_string(),
            xlsx_path: xlsx_path.clone(),
            initial_workbook: None,
            initial_formulas: Vec::new(),
        }),
        auto_create_rooms: false,
        // Use normal 512 MiB snapshot limits — failure comes purely from simulated disk I/O error!
        storage_limits: StorageLimits::default(),
        ..RoomManagerConfig::default()
    };

    let t0 = unix_now_ms();
    let original_peer_id: u32;
    let first_delta_for_retry: Vec<u8>;
    let save1_xlsx_bytes: Vec<u8>;

    // --- Session 1: Two consecutive saves where mid-compaction disk I/O fails both times ---
    {
        let mgr1 = RoomManager::new_async(make_cfg()).await.unwrap();
        let room1 = mgr1.open_existing_room("ledger").await.unwrap();
        room1.set_simulated_wal_compaction_failures(2).await;

        let joined = room1
            .join_peer(RoomRole::ReadWrite, &[], Some("Accountant".to_string()))
            .await
            .unwrap();
        original_peer_id = joined.peer_id;
        assert_ne!(original_peer_id, 0);

        let mut client_wb = Workbook::empty();
        let mut client_rep = CollabReplica::new(joined.peer_id);
        client_rep
            .import_remote_delta(&mut client_wb, &joined.welcome_frame.missing_delta, t0)
            .unwrap();

        // Save #1: Insert row inside `B2:B4` at visual index 2 (`B3 = 5` -> `SUM` becomes `65`)!
        let sv0 = client_rep.encode_state_vector();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::InsertRows {
                    sheet: SheetId(0),
                    at_visual_idx: 2,
                    count: 1,
                },
                t0 + 10,
            )
            .unwrap();
        let r_ins1 = client_wb.sheets[0].rows.id_at(2).unwrap();
        let c0 = client_wb.sheets[0].cols.id_at(0).unwrap();
        let c1 = client_wb.sheets[0].cols.id_at(1).unwrap();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::set_cell_value(SheetId(0), r_ins1, c0, "MID-IO-ROW-1"),
                t0 + 11,
            )
            .unwrap();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::set_cell_value(SheetId(0), r_ins1, c1, 5.0),
                t0 + 12,
            )
            .unwrap();
        first_delta_for_retry = client_rep.export_delta_since(&sv0).unwrap();
        room1
            .handle_op_delta(
                joined.peer_id,
                OpDeltaFrame {
                    delta: first_delta_for_retry.clone(),
                    origin_peer_id: None,
                    client_seq: Some(1),
                },
                t0 + 13,
            )
            .await
            .unwrap();

        // Compaction #1 fails mid-I/O (leaving `.rswal.compact.tmp`), `.rscp` slot 0 + `.xlsx` save!
        mgr1.flush_and_save_all(false).await.unwrap();
        assert!(data_dir.join("ledger.rswal.compact.tmp").exists());
        assert!(data_dir.join("ledger.rscp").exists());
        save1_xlsx_bytes = fs::read(&xlsx_path).unwrap();

        // Save #2: Insert a second row (`MID-IO-ROW-2`, `B = 7` -> `SUM` becomes `72`)!
        let sv1 = client_rep.encode_state_vector();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::InsertRows {
                    sheet: SheetId(0),
                    at_visual_idx: 3,
                    count: 1,
                },
                t0 + 6_000,
            )
            .unwrap();
        let r_ins2 = client_wb.sheets[0].rows.id_at(3).unwrap();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::set_cell_value(SheetId(0), r_ins2, c0, "MID-IO-ROW-2"),
                t0 + 6_001,
            )
            .unwrap();
        client_rep
            .try_apply_local_mutation(
                &mut client_wb,
                LocalMutation::set_cell_value(SheetId(0), r_ins2, c1, 7.0),
                t0 + 6_002,
            )
            .unwrap();
        let delta2 = client_rep.export_delta_since(&sv1).unwrap();
        room1
            .handle_op_delta(
                joined.peer_id,
                OpDeltaFrame {
                    delta: delta2,
                    origin_peer_id: None,
                    client_seq: Some(2),
                },
                t0 + 6_003,
            )
            .await
            .unwrap();

        // Compaction #2 also fails mid-I/O (at `t0 + 6_004` past 5s initial backoff);
        // `flush_and_save_all` still persists `.xlsx` and `.rscp` now holds `[slot_save2, slot_save1]`!
        assert!(room1.compact_wal(t0 + 6_004).await.is_err());
        mgr1.flush_and_save_all(false).await.unwrap();
        let (_, failures, _) = room1.compaction_stats().await;
        assert_eq!(failures, 2);
        mgr1.close_all_wals().await;
    }

    // --- Simulate power cut RIGHT AFTER `.rscp` rename for Save #2 and BEFORE `.xlsx` rename! ---
    // On disk: `ledger.xlsx` still holds `save1_xlsx_bytes`, `ledger.rscp` holds `[slot_save2, slot_save1]`,
    // and `ledger.rswal` holds both Save #1 and Save #2 operations.
    fs::write(&xlsx_path, &save1_xlsx_bytes).unwrap();

    // --- Session 2: Restart server, verify slot[1] matches Save #1 `.xlsx` AND replays Save #2 once! ---
    {
        let mgr2 = RoomManager::new_async(make_cfg()).await.unwrap();
        let room2 = mgr2.open_existing_room("ledger").await.unwrap();

        let snap_wb2 = room2.snapshot_workbook().await;
        assert_eq!(
            read_col_a_texts(&snap_wb2),
            vec![
                "HEADER",
                "ROW-A",
                "MID-IO-ROW-1",
                "MID-IO-ROW-2",
                "ROW-B",
                "ROW-C",
            ],
            "two-slot .rscp recovery must match previous .xlsx slot without duplicating Save #1 and replay Save #2 once"
        );

        // Reconnecting client gets peer_id != 1 (since peer_id 1 is preserved in `used_peer_ids`)
        // and re-sending `first_delta_for_retry` is 100% idempotent!
        let rejoined = room2
            .join_peer(RoomRole::ReadWrite, &[], Some("AccountantRetry".to_string()))
            .await
            .unwrap();
        assert_ne!(
            rejoined.peer_id, original_peer_id,
            "restarted server must preserve original_peer_id in used_peer_ids from checkpoint state_vector"
        );
        room2
            .handle_op_delta(
                rejoined.peer_id,
                OpDeltaFrame {
                    delta: first_delta_for_retry,
                    origin_peer_id: None,
                    client_seq: Some(99),
                },
                t0 + 10_000,
            )
            .await
            .unwrap();

        assert_eq!(
            read_col_a_texts(&room2.snapshot_workbook().await),
            vec![
                "HEADER",
                "ROW-A",
                "MID-IO-ROW-1",
                "MID-IO-ROW-2",
                "ROW-B",
                "ROW-C",
            ],
            "client retry of pre-restart InsertRows delta must be 100% idempotent"
        );

        // Now transient I/O error is gone -> force save compacts `.rswal` cleanly and removes `.rscp`!
        mgr2.flush_and_save_all(true).await.unwrap();
        assert!(
            !data_dir.join("ledger.rscp").exists(),
            "stale .rscp sidecar should be cleaned up once WAL compaction succeeds"
        );
        mgr2.close_all_wals().await;
    }

    // Verify final saved `.xlsx` formula recalculated to `10 + 5 + 7 + 20 + 30 = 72.0` (`C1`).
    let (final_wb, _) =
        read_xlsx_bytes(&fs::read(&xlsx_path).unwrap(), &LoadOptions::default()).unwrap();
    let sh = &final_wb.sheets[0];
    assert_eq!(
        sh.get_value_at(0, 2),
        CellValue::Number(72.0),
        "SUM formula across inserted rows must evaluate to 72.0 without duplicate rows"
    );
}

#[test]
fn b6_standalone_atomic_save_ignores_foreign_2gib_while_enforcing_managed_room_quota() {
    let tmp = TempDirGuard::must_new("b6-standalone-and-quota");
    let dir = tmp.path().join("mixed_dir");
    fs::create_dir_all(&dir).unwrap();

    // 3 GiB foreign archive in `dir`
    let foreign = dir.join("vm_image.qcow2");
    let f = OpenOptions::new()
        .create(true)
        .truncate(true)
        .write(true)
        .open(&foreign)
        .unwrap();
    f.set_len(3 * 1024 * 1024 * 1024).unwrap();
    drop(f);

    let wb = build_seed_workbook();
    let target = dir.join("standalone.xlsx");

    // 1. Public `atomic_save_xlsx` succeeds despite 3 GiB foreign file in `target.parent()`.
    let rep = rspreadsheet_server::atomic_save_xlsx(
        &target,
        &wb,
        &EmptyFormulaSource,
        &StorageLimits::default(),
    )
    .expect("standalone atomic_save_xlsx must ignore foreign >2 GiB files");
    assert!(rep.bytes_written > 0);

    // 2. Genuine managed room files exceeding a tight `max_data_dir_bytes` ARE still enforced!
    let wal_path = dir.join("managed_room.rswal");
    let tight = StorageLimits {
        max_data_dir_bytes: rep.bytes_written / 2,
        ..StorageLimits::default()
    };
    let (wal, _) =
        rspreadsheet_server::WalFile::open_or_recover(&wal_path, tight, 1_000).unwrap();
    let managed_xlsx = dir.join("managed_room.xlsx");
    let err =
        rspreadsheet_server::atomic_save_xlsx(&managed_xlsx, &wb, &EmptyFormulaSource, &tight)
            .expect_err("genuine target workbook exceeding max_data_dir_bytes must still be rejected");
    assert!(matches!(
        err,
        rspreadsheet_server::StorageError::LimitExceeded {
            resource: "data directory",
            ..
        }
    ));
    drop(wal);
}
