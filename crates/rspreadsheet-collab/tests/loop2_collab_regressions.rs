//! Loop 2 regressions for `rspreadsheet-collab`:
//! - `L2-3`: `RSSN v2` compacted snapshots preserve `wb.media` (`MediaPayload::Raw` + `MediaPayload::Deflated`)
//!   and `sheet.drawings` while remaining 100% backwards-compatible with plain `RSSN v2` snapshots.
//! - `L2-5`: Initial `RSOP v1` delta (`remote_sv` empty) delivers `WorkbookBaseline` (`date_system_1904`,
//!   `unknown_parts`, `media`) + `SheetBaselineMeta` (`drawings`, `page_setup`), and `CopySheetContents`
//!   replicates `<sheetProtection>` entries inside `__rspreadsheet_internal__/roundtrip_meta.xml` across peers.

use std::sync::Arc;

use rspreadsheet_collab::{CollabReplica, LocalMutation};
use rspreadsheet_model::{
    AnchorPoint, DrawingAnchor, DrawingEditAs, DrawingHAlign, DrawingKind, DrawingVAlign,
    InitialAnchorCoords, MediaId, MediaMime, MediaPayload, PageOrientation, SheetDrawing, SheetId,
    Workbook,
};

#[test]
fn l2_3_rssn_v2_preserves_media_raw_and_deflated_and_sheet_drawings_with_backwards_compat() {
    let mut wb = Workbook::new();
    wb.sheets[0].name = "MediaSheet".to_string();
    let media_id = wb.media.insert_raw(
        "xl/media/image1.png",
        b"\x89PNG\r\n\x1a\nraw-bytes".as_slice(),
    );
    wb.media.insert_deflated(
        "xl/media/image2.jpeg",
        MediaMime::Jpeg,
        [0x78u8, 0x9c, 0x03, 0x00, 0x00, 0x00, 0x00, 0x01].as_slice(),
        128,
        0x1234_5678,
    );

    let (r1, c1) = wb.sheets[0].ensure_cell_ids(1, 2).unwrap();
    let (r2, c2) = wb.sheets[0].ensure_cell_ids(5, 4).unwrap();
    let drawing_two = SheetDrawing {
        id: 101,
        z_order: 0,
        anchor: DrawingAnchor::TwoCell {
            from: AnchorPoint::new(c1, 9525, r1, 19050),
            to: AnchorPoint::new(c2, 28575, r2, 38100),
            edit_as: DrawingEditAs::OneCell,
        },
        kind: DrawingKind::Picture {
            media_id,
            crop_ltrb: Some([0.05, 0.10, 0.15, 0.20]),
            rot_deg: 15.0,
            flip_h: true,
            flip_v: false,
            name: "Logo".to_string(),
            descr: "Company Logo".to_string(),
        },
        hidden: false,
        group_sub_rect: Some([0.1, 0.2, 0.5, 0.6]),
        source_part: Some("xl/drawings/drawing1.xml".to_string()),
        source_anchor_index: Some(0),
        initial_anchor_coords: Some(InitialAnchorCoords {
            from_row: 1,
            from_col: 2,
            to_row: Some(5),
            to_col: Some(4),
        }),
        edit: Default::default(),
        chart: None,
    };
    let drawing_one = SheetDrawing {
        id: 102,
        z_order: 1,
        anchor: DrawingAnchor::OneCell {
            from: AnchorPoint::new(c1, 0, r1, 0),
            ext_cx_emu: 914_400,
            ext_cy_emu: 457_200,
        },
        kind: DrawingKind::Shape {
            prst_geom: "roundRect".to_string(),
            text: "Hello Shape".to_string(),
            fill_argb: Some(0xFFEE_CC00),
            stroke_argb: Some(0xFF11_2233),
            stroke_width_px: 1.5,
            font_argb: Some(0xFF00_0000),
            font_size_pt: 11.0,
            bold: true,
            h_align: DrawingHAlign::Center,
            v_align: DrawingVAlign::Middle,
            rot_deg: 0.0,
            flip_h: false,
            flip_v: false,
        },
        hidden: false,
        group_sub_rect: None,
        source_part: None,
        source_anchor_index: None,
        initial_anchor_coords: None,
        edit: Default::default(),
        chart: None,
    };
    wb.sheets[0].drawings = vec![drawing_two.clone(), drawing_one.clone()];
    let _ = MediaId(0);

    // Plain workbook without media/drawings must produce plain RSSN v2 and decode identically:
    let mut plain_wb = Workbook::new();
    plain_wb.sheets[0].name = "Plain".to_string();
    let mut plain_rep = CollabReplica::new(1);
    plain_rep.bootstrap_from_workbook(&plain_wb, 1000);
    let plain_snap = plain_rep.export_compacted_snapshot(&plain_wb);
    let mut plain_dst_wb = Workbook::empty();
    let mut plain_dst_rep = CollabReplica::new(2);
    plain_dst_rep
        .import_compacted_snapshot(&mut plain_dst_wb, &plain_snap)
        .unwrap();
    assert_eq!(plain_dst_wb.sheets[0].name, "Plain");

    // Rich workbook with media + drawings must preserve 100% of media & drawings across RSSN v2!
    let mut rep = CollabReplica::new(1);
    rep.bootstrap_from_workbook(&wb, 1000);
    let snap = rep.export_compacted_snapshot(&wb);

    let mut restored_wb = Workbook::empty();
    let mut restored_rep = CollabReplica::new(2);
    restored_rep
        .import_compacted_snapshot(&mut restored_wb, &snap)
        .unwrap();

    assert_eq!(restored_wb.media.len(), 2);
    assert_eq!(restored_wb.media, wb.media);
    assert_eq!(restored_wb.sheets[0].drawings.len(), 2);
    assert_eq!(restored_wb.sheets[0].drawings[0], drawing_two);
    assert_eq!(restored_wb.sheets[0].drawings[1], drawing_one);
    let _ = MediaPayload::Raw;
}

#[test]
fn l2_5_initial_delta_delivers_workbook_and_sheet_baselines_and_replicates_copy_sheet_protection() {
    let mut wb = Workbook::new();
    wb.sheets[0].name = "Protected1904".to_string();
    wb.date_system_1904 = true;
    wb.unknown_parts.raw_zip_entries.insert(
        "xl/externalLinks/externalLink1.xml".to_string(),
        Arc::from(&b"<externalLink/>"[..]),
    );
    let sidecar_xml = r#"<roundtripMeta><sheetProt modelId="0">&lt;sheetProtection sheet="1" objects="1" scenarios="1"/&gt;</sheetProt></roundtripMeta>"#;
    wb.unknown_parts.raw_zip_entries.insert(
        "__rspreadsheet_internal__/roundtrip_meta.xml".to_string(),
        Arc::from(sidecar_xml.as_bytes()),
    );
    wb.media.insert_raw(
        "xl/media/image1.png",
        b"\x89PNG\r\n\x1a\ntest".as_slice(),
    );
    wb.sheets[0].page_setup.orientation = PageOrientation::Landscape;

    let mut server_rep = CollabReplica::new(1).without_drift_limit();
    server_rep.bootstrap_from_workbook(&wb, 1000);

    // Join fresh peer A from empty state vector:
    let empty_sv = b"RSSV\x01\x00";
    let init_delta = server_rep.export_delta_since(empty_sv).unwrap();

    let mut peer_a_wb = Workbook::empty();
    let mut peer_a_rep = CollabReplica::new(2).without_drift_limit();
    peer_a_rep
        .import_remote_delta(&mut peer_a_wb, &init_delta, 1000)
        .unwrap();

    assert!(peer_a_wb.date_system_1904);
    assert!(
        peer_a_wb
            .unknown_parts
            .raw_zip_entries
            .contains_key("xl/externalLinks/externalLink1.xml")
    );
    assert_eq!(peer_a_wb.media.len(), 1);
    assert_eq!(
        peer_a_wb.sheets[0].page_setup.orientation,
        PageOrientation::Landscape
    );

    // Peer A duplicates sheet 0 (`SheetId(0)`):
    let server_sv_before = server_rep.encode_state_vector();
    peer_a_rep.apply_local_mutation(
        &mut peer_a_wb,
        LocalMutation::AddSheet {
            name: "Protected1904 (2)".to_string(),
        },
        2000,
    );
    let new_sid: SheetId = peer_a_wb.sheets[1].id;
    peer_a_rep.apply_local_mutation(
        &mut peer_a_wb,
        LocalMutation::CopySheetContents {
            from: SheetId(0),
            to: new_sid,
        },
        2001,
    );

    let dup_delta = peer_a_rep.export_delta_since(&server_sv_before).unwrap();
    server_rep
        .import_remote_delta(&mut wb, &dup_delta, 2002)
        .unwrap();

    let expected_attr = format!("modelId=\"{}\"", new_sid.0);
    for (label, target_wb) in [("peer_a", &peer_a_wb), ("server", &wb)] {
        let meta_bytes = target_wb
            .unknown_parts
            .raw_zip_entries
            .get("__rspreadsheet_internal__/roundtrip_meta.xml")
            .unwrap();
        let meta_str = std::str::from_utf8(meta_bytes).unwrap();
        assert!(
            meta_str.contains(&expected_attr),
            "{label} roundtrip_meta.xml missing duplicated <sheetProt {expected_attr}>: {meta_str}"
        );
        assert_eq!(
            target_wb.sheets[1].page_setup.orientation,
            PageOrientation::Landscape,
            "{label} duplicated sheet lost page_setup.orientation"
        );
    }
}
