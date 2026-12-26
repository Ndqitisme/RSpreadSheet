//! Rooms that outlive a restart or an upgrade. Licensed under MIT OR Apache-2.0.

use rspreadsheet_collab::{CollabReplica, OpDeltaFrame, RswsFrame, StateVector, decode_rsws_frame};
use rspreadsheet_model::Workbook;
use rspreadsheet_server::{
    RoomHandle, RoomManager, RoomManagerConfig, RoomRole, unix_now_ms,
};
use rspreadsheet_wasm::WorkbookEngine;

fn dir(name: &str) -> std::path::PathBuf {
    let dir = std::env::temp_dir().join(format!("rspreadsheet-{name}-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

async fn open(dir: &std::path::Path) -> (RoomManager, RoomHandle) {
    open_with(RoomManagerConfig { data_dir: dir.to_path_buf(), ..Default::default() }).await
}

async fn open_with(config: RoomManagerConfig) -> (RoomManager, RoomHandle) {
    let rooms = RoomManager::new_async(config).await.unwrap();
    let room = rooms.open_or_create_room("r1").await.unwrap();
    (rooms, room)
}

async fn join(room: &RoomHandle, now: f64) -> (u32, WorkbookEngine) {
    let j = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let delta = &j.welcome_frame.missing_delta;
    (j.peer_id, WorkbookEngine::join_room_native("en-US", j.peer_id, delta, now).unwrap())
}

#[tokio::test]
async fn a_room_saved_by_0_1_0_opens() {
    let dir = dir("v1-room");
    std::fs::write(dir.join("r1.rswal"), include_bytes!("data/room-0.1.0.rswal")).unwrap();
    let (rooms, room) = open(&dir).await;
    let (_, engine) = join(&room, unix_now_ms() as f64).await;
    assert_eq!(engine.get_cell_display(0, 0, 0), "precious");
    rooms.close_all_wals().await;
}

#[tokio::test]
async fn offline_work_survives_a_server_restart_and_a_slow_clock() {
    let dir = dir("restart");
    let now = unix_now_ms();
    let t = now as f64;
    let (rooms, room) = open(&dir).await;
    let (b_id, mut b) = join(&room, t).await;
    room.remove_peer(b_id).await;
    let before = b.collab_state_vector();
    b.set_cell_input_native(0, 1, 0, "offline", t).unwrap();
    rooms.close_all_wals().await;
    drop((rooms, room));

    let (rooms, room) = open(&dir).await;
    let send = |id, engine: &WorkbookEngine, since: &[u8]| {
        let delta = engine.collab_export_delta_native(since).unwrap();
        let frame = OpDeltaFrame { delta, origin_peer_id: None, client_seq: Some(1) };
        room.handle_op_delta(id, frame, now)
    };
    let (a_id, mut a) = join(&room, t).await;
    let since = a.collab_state_vector();
    a.set_cell_input_native(0, 0, 0, "online", t).unwrap();
    assert!(send(a_id, &a, &since).await.is_ok());
    let again = room.join_peer(RoomRole::ReadWrite, &before, None).await.unwrap();
    assert!(send(again.peer_id, &b, &before).await.is_ok());

    let (_, c) = join(&room, t - 3_600_000.0).await;
    assert_eq!([c.get_cell_display(0, 0, 0), c.get_cell_display(0, 1, 0)], ["online", "offline"]);
    rooms.close_all_wals().await;
}

#[tokio::test]
async fn a_workbook_larger_than_one_frame_reaches_a_joiner() {
    let max_frame_bytes = 32 * 1024;
    let data_dir = dir("large");
    let (rooms, room) = open_with(RoomManagerConfig { data_dir, max_frame_bytes, ..Default::default() }).await;
    let now = unix_now_ms();
    let (a_id, mut a) = join(&room, now as f64).await;
    let since = a.collab_state_vector();
    let text: String = (0..3000).map(|r| format!("row {r}\n")).collect();
    a.apply_batch_tsv_native(0, 0, 0, &text, now as f64).unwrap();
    let mut replica = CollabReplica::new(77);
    replica.set_max_clock_drift_ms(u64::MAX);
    let mut wb = Workbook::empty();
    let all = a.collab_export_delta_native(&StateVector::new().encode()).unwrap();
    replica.import_remote_delta(&mut wb, &all, now).unwrap();
    let deltas = replica.export_deltas_since(&since, 10_000).unwrap();
    assert!(deltas.len() > 5 && deltas.iter().all(|d| d.len() <= 10_000));
    for delta in deltas {
        let frame = OpDeltaFrame { delta, origin_peer_id: None, client_seq: None };
        assert!(room.handle_op_delta(a_id, frame, now).await.is_ok());
    }

    let mut b = room.join_peer(RoomRole::ReadWrite, &[], None).await.unwrap();
    let first = &b.welcome_frame.missing_delta;
    let mut engine = WorkbookEngine::join_room_native("en-US", b.peer_id, first, now as f64).unwrap();
    while let Ok(bytes) = b.outbound_rx.try_recv() {
        assert!(bytes.len() <= max_frame_bytes);
        if let RswsFrame::OpDelta(more) = decode_rsws_frame(&bytes).unwrap() {
            engine.collab_import_delta_native(&more.delta, now as f64).unwrap();
        }
    }
    assert_eq!([engine.get_cell_display(0, 0, 0), engine.get_cell_display(0, 2999, 0)], ["row 0", "row 2999"]);
    rooms.close_all_wals().await;
}
