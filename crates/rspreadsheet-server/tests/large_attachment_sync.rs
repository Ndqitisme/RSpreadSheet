//! Integration tests for large attachments (>16 MiB) in collaboration rooms:
//! 1. Oversized preserved ZIP parts and media assets <= 64 MiB sync intact via bounded RSOP chunks
//!    fitting inside `max_frame_bytes` without losing `SheetBaseline` (`tables`, `page_setup`).
//! 2. When a non-chunkable part forces `export_deltas_without_attachments`, `SheetBaseline` metadata
//!    (`tables`, `page_setup`, default row/col sizes) is preserved, server emits `ATTACHMENTS_OMITTED`
//!    (`4002`) without disconnecting, and server's own `.xlsx` export preserves the full attachment.

use std::sync::Arc;
use std::time::Duration;

use rspreadsheet_collab::{
    BaselineSyncChunk, CollabReplica, CrdtOp, Hlc, MAX_CHUNKED_ATTACHMENT_BYTES,
    MAX_RSWS_FRAME_BYTES, OpId, OpPayload, RswsFrame, decode_rsop_delta, decode_rsws_frame,
    decode_rsws_frame_with_options, encode_rsop_delta, rsws_error_code, RswsCodecOptions,
};
use rspreadsheet_model::{
    CellValue, MediaAsset, MediaMime, MediaPayload, PageOrientation, PageSetup, StableRange,
    StyleId, TableColumnDef, TableDef, TableStyleInfo, Workbook,
};
use rspreadsheet_server::{FixedRoomConfig, RoomManager, RoomManagerConfig, RoomRole};

struct TempDirGuard {
    path: std::path::PathBuf,
}

impl TempDirGuard {
    fn new(label: &str) -> Self {
        let mut nonce = [0u8; 4];
        let _ = getrandom::fill(&mut nonce);
        let dir = std::env::temp_dir().join(format!(
            "rspreadsheet-large-att-{label}-{}-{:08x}",
            std::process::id(),
            u32::from_le_bytes(nonce)
        ));
        let _ = std::fs::create_dir_all(&dir);
        Self { path: dir }
    }
}

impl Drop for TempDirGuard {
    fn drop(&mut self) {
        for attempt in 0..8u32 {
            match std::fs::remove_dir_all(&self.path) {
                Ok(()) => return,
                Err(e) if e.kind() == std::io::ErrorKind::NotFound => return,
                Err(_) if attempt < 7 => {
                    std::thread::sleep(Duration::from_millis(25 * u64::from(attempt + 1)));
                }
                Err(_) => return,
            }
        }
    }
}

fn make_workbook_with_table_and_page_setup() -> Workbook {
    let mut wb = Workbook::empty();
    let sid = wb.add_sheet("Data").unwrap();
    let h1 = wb.strings.intern("Item");
    let v1 = wb.strings.intern("Widget");
    {
        let sh = wb.sheet_mut(sid).unwrap();
        sh.rows.set_default_size_px(28);
        sh.cols.set_default_size_px(135);
        sh.page_setup = PageSetup {
            orientation: PageOrientation::Landscape,
            fit_to_width: Some(1),
            fit_to_height: Some(0),
            ..PageSetup::default()
        };
        let (r0, c0) = sh.ensure_cell_ids(0, 0).unwrap();
        let (r1, c1) = sh.ensure_cell_ids(1, 1).unwrap();
        sh.tables.push(TableDef {
            id: 1,
            name: "SalesTable".to_owned(),
            display_name: "SalesTable".to_owned(),
            range: StableRange::new(r0, c0, r1, c1),
            header_row_count: 1,
            totals_row_count: 0,
            columns: vec![
                TableColumnDef {
                    id: 1,
                    col: c0,
                    name: "Item".to_owned(),
                    calculated_column_formula: None,
                    totals_row_label: None,
                    totals_row_function: None,
                    totals_row_formula: None,
                },
                TableColumnDef {
                    id: 2,
                    col: c1,
                    name: "Amount".to_owned(),
                    calculated_column_formula: None,
                    totals_row_label: None,
                    totals_row_function: None,
                    totals_row_formula: None,
                },
            ],
            style_info: TableStyleInfo::default(),
            auto_filter: None,
        });
        sh.set_cell(r0, c0, CellValue::Text(h1), None, StyleId::DEFAULT);
        sh.set_cell(r1, c0, CellValue::Text(v1), None, StyleId::DEFAULT);
        sh.set_cell(r1, c1, CellValue::Number(42.0), None, StyleId::DEFAULT);
    }
    wb
}

#[tokio::test]
async fn large_attachment_over_16mib_syncs_byte_for_byte_via_bounded_chunks() {
    let tmp = TempDirGuard::new("chunk-17m");
    let mut wb = make_workbook_with_table_and_page_setup();

    // Plant a >16 MiB (17 MiB) preserved ZIP part + a 1.5 MiB media image.
    let big_part_len = 17 * 1024 * 1024;
    let big_part: Vec<u8> = (0..big_part_len).map(|i| ((i * 31 + 7) & 0xFF) as u8).collect();
    let expected_big_part = big_part.clone();
    wb.unknown_parts
        .raw_zip_entries
        .insert("xl/custom/big17m.bin".to_owned(), Arc::from(big_part));

    let media_len = 1_500_000usize;
    let mut png_bytes = vec![0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];
    png_bytes.extend((0..(media_len - 8)).map(|i| ((i * 17 + 3) & 0xFF) as u8));
    let expected_png = png_bytes.clone();
    wb.media.insert(MediaAsset {
        path: "xl/media/large_chart.png".to_owned(),
        mime: MediaMime::Png,
        payload: MediaPayload::Raw(Arc::from(png_bytes)),
    });

    let mgr = RoomManager::new(RoomManagerConfig {
        data_dir: tmp.path.clone(),
        fixed_room: Some(FixedRoomConfig {
            room_id: "big-room".to_owned(),
            xlsx_path: tmp.path.join("big-room.xlsx"),
            initial_workbook: Some(wb),
            initial_formulas: Vec::new(),
        }),
        auto_create_rooms: false,
        ..RoomManagerConfig::default()
    })
    .unwrap();

    let handle = mgr.open_existing_room("big-room").await.unwrap();
    let mut joined = handle
        .join_peer(RoomRole::ReadWrite, &[], Some("PeerA".to_owned()))
        .await
        .unwrap();

    assert!(
        joined.welcome_bytes.len() <= MAX_RSWS_FRAME_BYTES,
        "welcome frame must stay <= 16 MiB, got {}",
        joined.welcome_bytes.len()
    );

    let mut peer_wb = Workbook::empty();
    let mut peer_replica = CollabReplica::new(joined.peer_id);
    let now_ms = 1_798_500_000_000u64;
    if !joined.welcome_frame.missing_delta.is_empty() {
        peer_replica
            .import_remote_delta(&mut peer_wb, &joined.welcome_frame.missing_delta, now_ms)
            .unwrap();
    }

    let mut follow_up_count = 0usize;
    while let Ok(frame_bytes) = joined.outbound_rx.try_recv() {
        assert!(
            frame_bytes.len() <= MAX_RSWS_FRAME_BYTES,
            "every catch-up frame must stay <= 16 MiB, got {}",
            frame_bytes.len()
        );
        match decode_rsws_frame(&frame_bytes).unwrap() {
            RswsFrame::OpDelta(op) => {
                follow_up_count += 1;
                peer_replica
                    .import_remote_delta(&mut peer_wb, &op.delta, now_ms)
                    .unwrap();
            }
            RswsFrame::Error(err) => {
                panic!("chunked <= 64 MiB attachment should not emit error frame: {err:?}");
            }
            _ => {}
        }
    }
    assert!(
        follow_up_count >= 2,
        "expected multi-frame chunked catch-up for 17 MiB attachment, got {follow_up_count}"
    );

    let synced_part = peer_wb
        .unknown_parts
        .raw_zip_entries
        .get("xl/custom/big17m.bin")
        .expect("joining peer must reconstruct >16 MiB raw ZIP entry byte-for-byte");
    assert_eq!(synced_part.as_ref(), expected_big_part.as_slice());

    let synced_media = peer_wb
        .media
        .iter()
        .find(|(_, a)| a.path == "xl/media/large_chart.png")
        .map(|(_, a)| a)
        .expect("joining peer must reconstruct large media asset");
    assert_eq!(synced_media.payload.as_raw(), Some(expected_png.as_slice()));

    // SheetBaseline metadata (tables, page_setup, default axis sizes) must remain intact too.
    assert_eq!(peer_wb.sheets[0].tables.len(), 1);
    assert_eq!(peer_wb.sheets[0].tables[0].name, "SalesTable");
    assert_eq!(
        peer_wb.sheets[0].page_setup.orientation,
        PageOrientation::Landscape
    );
    assert_eq!(peer_wb.sheets[0].rows.default_size_px(), 28);
    assert_eq!(peer_wb.sheets[0].cols.default_size_px(), 135);

    mgr.close_all_wals().await;
}

#[tokio::test]
async fn omission_fallback_preserves_sheet_baseline_and_notifies_joining_peer_with_4002() {
    let tmp = TempDirGuard::new("omit-fallback");
    let mut wb = make_workbook_with_table_and_page_setup();

    // Trigger omission fallback cleanly using a non-chunkable `workbook_ext_lst` exceeding a tight
    // server `max_frame_bytes` (256 KiB), plus a raw attachment that server must keep on save.
    wb.unknown_parts.workbook_ext_lst = Some(vec![b'X'; 300 * 1024]);
    wb.unknown_parts
        .raw_zip_entries
        .insert("xl/custom/keep_on_server.bin".to_owned(), Arc::from(vec![0xAB; 4096]));

    let custom_max_frame = 256 * 1024;
    let mgr = RoomManager::new(RoomManagerConfig {
        data_dir: tmp.path.clone(),
        fixed_room: Some(FixedRoomConfig {
            room_id: "fallback-room".to_owned(),
            xlsx_path: tmp.path.join("fallback-room.xlsx"),
            initial_workbook: Some(wb),
            initial_formulas: Vec::new(),
        }),
        auto_create_rooms: false,
        max_frame_bytes: custom_max_frame,
        ..RoomManagerConfig::default()
    })
    .unwrap();

    let handle = mgr.open_existing_room("fallback-room").await.unwrap();
    let mut joined = handle
        .join_peer(RoomRole::ReadWrite, &[], Some("PeerB".to_owned()))
        .await
        .unwrap();

    let codec_opts = RswsCodecOptions {
        max_frame_bytes: Some(custom_max_frame),
    };

    let mut peer_wb = Workbook::empty();
    let mut peer_replica = CollabReplica::new(joined.peer_id);
    let now_ms = 1_798_500_000_000u64;
    if !joined.welcome_frame.missing_delta.is_empty() {
        peer_replica
            .import_remote_delta(&mut peer_wb, &joined.welcome_frame.missing_delta, now_ms)
            .unwrap();
    }

    let mut saw_omitted_notice = false;
    while let Ok(frame_bytes) = joined.outbound_rx.try_recv() {
        match decode_rsws_frame_with_options(&frame_bytes, codec_opts).unwrap() {
            RswsFrame::OpDelta(op) => {
                peer_replica
                    .import_remote_delta(&mut peer_wb, &op.delta, now_ms)
                    .unwrap();
            }
            RswsFrame::Error(err) if err.error_code == rsws_error_code::ATTACHMENTS_OMITTED => {
                saw_omitted_notice = true;
            }
            _ => {}
        }
    }

    assert!(
        saw_omitted_notice,
        "joining peer must receive explicit ATTACHMENTS_OMITTED (4002) notice when fallback strips attachments"
    );
    // SheetBaseline metadata MUST survive `export_deltas_without_attachments`!
    assert_eq!(peer_wb.sheets[0].tables.len(), 1);
    assert_eq!(peer_wb.sheets[0].tables[0].name, "SalesTable");
    assert_eq!(
        peer_wb.sheets[0].page_setup.orientation,
        PageOrientation::Landscape
    );
    assert_eq!(peer_wb.sheets[0].rows.default_size_px(), 28);
    assert_eq!(peer_wb.sheets[0].cols.default_size_px(), 135);
    assert_eq!(peer_wb.sheets[0].get_value_at(1, 1), CellValue::Number(42.0));

    // Server's own workbook still preserves the omitted attachment intact.
    let server_wb = handle.snapshot_workbook().await;
    assert_eq!(
        server_wb
            .unknown_parts
            .raw_zip_entries
            .get("xl/custom/keep_on_server.bin")
            .map(|b| b.len()),
        Some(4096)
    );

    mgr.close_all_wals().await;
}

#[test]
fn chunk_decoder_rejects_oversized_or_out_of_bounds_chunk_headers() {
    let bad_op = CrdtOp {
        id: OpId::new(0, 1),
        hlc: Hlc::ZERO,
        payload: OpPayload::WorkbookBaselineSync(Box::new(
            BaselineSyncChunk::RawZipEntryChunk {
                path: "xl/custom/bomb.bin".to_owned(),
                total_len: (MAX_CHUNKED_ATTACHMENT_BYTES + 1) as u32,
                offset: 0,
                bytes: Arc::from(vec![1u8; 16]),
            },
        )),
    };
    let encoded = encode_rsop_delta(&[bad_op]);
    assert!(
        decode_rsop_delta(&encoded).is_err(),
        "decoder must reject RawZipEntryChunk declaring total_len > MAX_CHUNKED_ATTACHMENT_BYTES"
    );

    // Non-contiguous offset without initial chunk must be rejected cleanly by CollabReplica.
    let gap_op = CrdtOp {
        id: OpId::new(0, 1),
        hlc: Hlc::ZERO,
        payload: OpPayload::WorkbookBaselineSync(Box::new(
            BaselineSyncChunk::RawZipEntryChunk {
                path: "xl/custom/gap.bin".to_owned(),
                total_len: 100,
                offset: 50,
                bytes: Arc::from(vec![1u8; 10]),
            },
        )),
    };
    let gap_encoded = encode_rsop_delta(&[gap_op]);
    let mut wb = Workbook::empty();
    let mut replica = CollabReplica::new(2);
    assert!(
        replica
            .import_remote_delta(&mut wb, &gap_encoded, 1_798_500_000_000)
            .is_err(),
        "replica must reject non-contiguous attachment chunk"
    );
}
