//! Moving, resizing and deleting pictures: undo, sharing with others, and what the saved file holds.
//! Licensed under MIT OR Apache-2.0.

use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{OpcArchive, OpcWriter};

const T: f64 = 1_798_000_000_000.0;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

/// Drawing 0: `B2:C3` on `one.png`. Drawing 1: 200x100 from `C6` on `two.png`. Drawings 2 and 3: a
/// group over `A11:B14`, each half of it, on `one.png`.
fn workbook() -> Vec<u8> {
    workbook_with(&[])
}

fn workbook_with(more: &[(&str, &str)]) -> Vec<u8> {
    let rels = |items: &[(&str, &str, &str)]| {
        let items: String = items
            .iter()
            .map(|(id, kind, to)| format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{to}"/>"#))
            .collect();
        format!(r#"<Relationships xmlns="{RELS}">{items}</Relationships>"#)
    };
    let at = |tag: &str, col: u32, row: u32| {
        format!("<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>")
    };
    let pic = |id: u32, rel: &str, xfrm: &str| {
        format!(r#"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{id}" name="P{id}"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="{rel}"/></xdr:blipFill><xdr:spPr>{xfrm}</xdr:spPr></xdr:pic>"#)
    };
    let half = |x: u32| format!(r#"<a:xfrm><a:off x="{x}" y="0"/><a:ext cx="1000" cy="1000"/></a:xfrm>"#);
    let drawing = format!(
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{REL}"><xdr:twoCellAnchor>{}{}{}<xdr:clientData/></xdr:twoCellAnchor><xdr:oneCellAnchor>{}<xdr:ext cx="1905000" cy="952500"/>{}<xdr:clientData/></xdr:oneCellAnchor><xdr:twoCellAnchor>{}{}<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="9" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000" cy="1000"/><a:chOff x="0" y="0"/><a:chExt cx="2000" cy="1000"/></a:xfrm></xdr:grpSpPr>{}{}</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#,
        at("from", 1, 1),
        at("to", 3, 3),
        pic(2, "rId1", ""),
        at("from", 2, 5),
        pic(3, "rId2", ""),
        at("from", 0, 10),
        at("to", 2, 14),
        pic(4, "rId1", &half(0)),
        pic(5, "rId1", &half(1000)),
    );
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>"#.to_string()),
        ("_rels/.rels", rels(&[("rId1", "officeDocument", "xl/workbook.xml")])),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{main}" xmlns:r="{REL}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", rels(&[("rId1", "worksheet", "worksheets/sheet1.xml")])),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{main}" xmlns:r="{REL}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><drawing r:id="rId1"/></worksheet>"#)),
        ("xl/worksheets/_rels/sheet1.xml.rels", rels(&[("rId1", "drawing", "../drawings/drawing1.xml")])),
        ("xl/drawings/drawing1.xml", drawing),
        ("xl/drawings/_rels/drawing1.xml.rels", rels(&[("rId1", "image", "../media/one.png"), ("rId2", "image", "../media/two.png")])),
    ];
    let mut opc = OpcWriter::new();
    for (path, xml) in parts.iter().map(|(p, x)| (*p, x.as_str())).chain(more.iter().copied()) {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    opc.add_auto("xl/media/one.png", b"\x89PNG\r\n\x1a\nONE").unwrap();
    opc.add_auto("xl/media/two.png", b"\x89PNG\r\n\x1a\nTWO").unwrap();
    opc.finish()
}

fn opened() -> WorkbookEngine {
    WorkbookEngine::load_bytes_native(&workbook(), false).unwrap()
}

fn reopened(eng: &WorkbookEngine) -> WorkbookEngine {
    WorkbookEngine::load_bytes_native(&eng.save_xlsx_native().unwrap(), false).unwrap()
}

/// Drawings of a sheet in document order: id, `[x, y, w, h]` and whether it is hidden.
fn drawings(eng: &WorkbookEngine, sheet: u32) -> Vec<(u32, [f64; 4], bool)> {
    let json = eng.get_sheet_drawings_json(sheet);
    let value = |item: &str, key: &str| {
        let rest = item.split_once(&format!("\"{key}\":")).unwrap().1;
        rest.split([',', '}']).next().unwrap().to_string()
    };
    json.split("{\"id\":")
        .skip(1)
        .map(|item| {
            let id = item.split(',').next().unwrap().parse().unwrap();
            let rect = ["xPx", "yPx", "wPx", "hPx"].map(|k| value(item, k).parse().unwrap());
            (id, rect, value(item, "hidden") == "true")
        })
        .collect()
}

fn shown(eng: &WorkbookEngine) -> Vec<[f64; 4]> {
    drawings(eng, 0).into_iter().filter(|d| !d.2).map(|d| d.1).collect()
}

fn place(eng: &mut WorkbookEngine, nth: usize, rect: &[f64], t: f64) {
    let id = drawings(eng, 0)[nth].0;
    eng.place_drawing(0, id, rect.to_vec(), t).unwrap();
}

#[test]
fn a_picture_moves_and_resizes_and_undo_puts_it_back() {
    let mut eng = opened();
    let before = shown(&eng);
    assert_eq!(before[..2], [[120.0, 30.0, 240.0, 60.0], [240.0, 150.0, 200.0, 100.0]]);

    place(&mut eng, 0, &[133.0, 47.0, 301.0, 95.0], T);
    place(&mut eng, 1, &[7.0, 305.0, 50.0, 25.0], T + 1.0);
    let after = shown(&eng);
    assert_eq!(after[..2], [[133.0, 47.0, 301.0, 95.0], [7.0, 305.0, 50.0, 25.0]]);
    assert_eq!(after[2..], before[2..]);
    assert_eq!(shown(&reopened(&eng)), after);

    assert!(eng.undo(T + 2.0));
    assert_eq!(shown(&eng), [after[0], before[1], before[2], before[3]]);
    assert!(eng.undo(T + 3.0));
    assert_eq!(shown(&eng), before);
    assert!(eng.redo(T + 4.0));
    assert!(eng.redo(T + 5.0));
    assert_eq!(shown(&eng), after);
}

#[test]
fn a_moved_picture_follows_the_cells_under_it() {
    let mut eng = opened();
    place(&mut eng, 0, &[120.0, 90.0, 240.0, 60.0], T);
    eng.insert_rows(0, 1, 2, T + 1.0);
    assert_eq!(shown(&eng)[0], [120.0, 150.0, 240.0, 60.0]);
    assert_eq!(shown(&reopened(&eng))[0], [120.0, 150.0, 240.0, 60.0]);
}

#[test]
fn a_picture_can_go_past_the_last_row_and_column() {
    let mut eng = opened();
    place(&mut eng, 1, &[9000.0, 60_000.0, 200.0, 100.0], T);
    assert_eq!(shown(&eng)[1], [9000.0, 60_000.0, 200.0, 100.0]);
    assert_eq!(shown(&reopened(&eng))[1], [9000.0, 60_000.0, 200.0, 100.0]);
}

#[test]
fn a_group_moves_and_is_deleted_as_one() {
    let mut eng = opened();
    assert_eq!(shown(&eng)[2..], [[0.0, 300.0, 120.0, 120.0], [120.0, 300.0, 120.0, 120.0]]);
    place(&mut eng, 3, &[60.0, 330.0, 480.0, 60.0], T);
    let moved = [[60.0, 330.0, 240.0, 60.0], [300.0, 330.0, 240.0, 60.0]];
    assert_eq!(shown(&eng)[2..], moved);
    assert_eq!(shown(&reopened(&eng))[2..], moved);
    place(&mut eng, 2, &[], T + 1.0);
    assert_eq!(shown(&eng).len(), 2);
    assert_eq!(shown(&reopened(&eng)).len(), 2);
    assert!(eng.undo(T + 2.0));
    assert_eq!(shown(&eng)[2..], moved);
}

#[test]
fn a_deleted_picture_is_gone_from_the_saved_file() {
    let mut eng = opened();
    let before = shown(&eng);
    place(&mut eng, 1, &[], T);
    assert_eq!(shown(&eng), [before[0], before[2], before[3]]);

    let saved = eng.save_xlsx_native().unwrap();
    let zip = OpcArchive::read(&saved).unwrap();
    let part = |path| String::from_utf8(zip.get(path).unwrap().to_vec()).unwrap();
    assert!(!part("xl/drawings/drawing1.xml").contains("oneCellAnchor"));
    assert!(!part("xl/drawings/_rels/drawing1.xml.rels").contains("two.png"));
    assert!(zip.get("xl/media/two.png").is_none());
    assert!(zip.get("xl/media/one.png").is_some());
    assert_eq!(shown(&reopened(&eng)), [before[0], before[2], before[3]]);

    assert!(eng.undo(T + 1.0));
    assert_eq!(shown(&eng), before);
    let zip = OpcArchive::read(&eng.save_xlsx_native().unwrap()).unwrap();
    assert!(zip.get("xl/media/two.png").is_some());
}

#[test]
fn a_copied_sheet_keeps_its_own_pictures() {
    let mut eng = opened();
    place(&mut eng, 0, &[133.0, 47.0, 301.0, 95.0], T);
    place(&mut eng, 1, &[], T + 1.0);
    let kept = shown(&eng);
    eng.duplicate_sheet_native(0, T + 2.0).unwrap();
    place(&mut eng, 0, &[0.0, 0.0, 10.0, 10.0], T + 3.0);
    let saved = reopened(&eng);
    let xs: Vec<_> = drawings(&saved, 1).iter().map(|d| d.1[0]).collect();
    assert_eq!(xs, kept.iter().map(|r| r[0]).collect::<Vec<_>>());
    assert_eq!(shown(&saved)[0], [0.0, 0.0, 10.0, 10.0]);
}

#[test]
fn a_moved_picture_loses_only_the_rows_and_columns_deleted_under_it() {
    let mut eng = opened();
    place(&mut eng, 0, &[1200.0, 1500.0, 240.0, 60.0], T);
    eng.delete_rows(0, 50, 1, T + 1.0);
    assert_eq!(shown(&eng)[0], [1200.0, 1500.0, 240.0, 30.0]);
    eng.delete_cols(0, 10, 1, T + 2.0);
    assert_eq!(shown(&eng)[0], [1200.0, 1500.0, 120.0, 30.0]);
    assert_eq!(shown(&reopened(&eng))[0], [1200.0, 1500.0, 120.0, 30.0]);
}

#[test]
fn a_picture_with_its_own_size_stays_when_its_row_is_deleted() {
    for (to, row) in [([240.0, 150.0, 200.0, 100.0], 5), ([240.0, 1500.0, 200.0, 100.0], 50)] {
        let mut eng = opened();
        if row != 5 {
            place(&mut eng, 1, &to, T);
        }
        eng.delete_rows(0, row, 1, T + 1.0);
        assert_eq!(shown(&eng)[1], to);
        assert_eq!(shown(&reopened(&eng))[1], to);
    }
}

#[test]
fn inserting_never_pushes_a_picture_off_the_sheet() {
    let mut eng = opened();
    place(&mut eng, 1, &[16_383.0 * 120.0, 0.0, 200.0, 100.0], T);
    assert!(eng.end_can_give_way(0, true, 0, 1).is_err());
    let before = shown(&eng);
    eng.insert_cols(0, 0, 1, T + 1.0);
    assert_eq!(shown(&eng).len(), before.len());
}

#[test]
fn deleting_a_picture_copes_with_a_broken_part_elsewhere() {
    let broken = [("customXml/_rels/item1.xml.rels", "<Relationships><Relationship")];
    let mut eng = WorkbookEngine::load_bytes_native(&workbook_with(&broken), false).unwrap();
    place(&mut eng, 1, &[], T);
    let zip = OpcArchive::read(&eng.save_xlsx_native().unwrap()).unwrap();
    // What the broken part refers to is unknown, so no media may go.
    assert!(zip.get("xl/media/two.png").is_some());
}

#[test]
fn a_picture_deleted_from_a_copy_leaves_the_file_with_the_original_sheet() {
    let mut eng = opened();
    eng.duplicate_sheet_native(0, T).unwrap();
    assert!(eng.delete_sheet(0));
    place(&mut eng, 1, &[], T + 2.0);
    let left = shown(&eng);
    let zip = OpcArchive::read(&eng.save_xlsx_native().unwrap()).unwrap();
    assert!(zip.get("xl/media/two.png").is_none());
    assert!(zip.get("xl/media/one.png").is_some());
    assert_eq!(shown(&reopened(&eng)), left);
}

#[cfg(feature = "collab")]
mod room {
    use super::*;
    use rspreadsheet_collab::StateVector;

    fn room() -> (WorkbookEngine, WorkbookEngine) {
        let seed = WorkbookEngine::load_bytes_native(&workbook(), true).unwrap();
        let all = seed.collab_export_delta_native(&StateVector::new().encode()).unwrap();
        (join(11, &all), join(12, &all))
    }

    fn join(id: u32, all: &[u8]) -> WorkbookEngine {
        WorkbookEngine::join_room_native("en-US", id, all, T).unwrap()
    }

    fn sync(a: &mut WorkbookEngine, b: &mut WorkbookEngine, t: f64) {
        let from_a = a.collab_export_delta_native(&b.collab_state_vector()).unwrap();
        let from_b = b.collab_export_delta_native(&a.collab_state_vector()).unwrap();
        b.collab_import_delta_native(&from_a, t).unwrap();
        a.collab_import_delta_native(&from_b, t).unwrap();
    }

    #[test]
    fn everyone_sees_the_picture_where_it_was_put_last() {
        let (mut a, mut b) = room();
        let before = shown(&a);
        place(&mut a, 0, &[133.0, 47.0, 301.0, 95.0], T + 1.0);
        place(&mut b, 1, &[], T + 2.0);
        sync(&mut a, &mut b, T + 3.0);
        let both = vec![[133.0, 47.0, 301.0, 95.0], before[2], before[3]];
        assert_eq!((shown(&a), shown(&b)), (both.clone(), both.clone()));

        let late = a.collab_export_delta_native(&StateVector::new().encode()).unwrap();
        assert_eq!(shown(&join(13, &late)), both);

        assert!(a.undo(T + 4.0));
        sync(&mut a, &mut b, T + 5.0);
        let undone = vec![before[0], before[2], before[3]];
        assert_eq!((shown(&a), shown(&b)), (undone.clone(), undone));
    }

    #[test]
    fn everyone_sees_what_is_left_of_a_moved_picture() {
        let (mut a, mut b) = room();
        place(&mut a, 0, &[120.0, 1500.0, 240.0, 60.0], T + 1.0);
        sync(&mut a, &mut b, T + 2.0);
        b.delete_rows(0, 50, 1, T + 3.0);
        sync(&mut a, &mut b, T + 4.0);
        let left = [120.0, 1500.0, 240.0, 30.0];
        assert_eq!((shown(&a)[0], shown(&b)[0]), (left, left));
    }

    #[test]
    fn a_copy_made_while_someone_edits_the_original_is_the_same_for_everyone() {
        let (mut a, mut b) = room();
        place(&mut a, 2, &[60.0, 330.0, 480.0, 60.0], T + 1.0);
        sync(&mut a, &mut b, T + 2.0);
        let copied = drawings(&a, 0);
        a.duplicate_sheet_native(0, T + 3.0).unwrap();
        place(&mut b, 0, &[133.0, 47.0, 301.0, 95.0], T + 4.0);
        place(&mut b, 1, &[], T + 5.0);
        sync(&mut a, &mut b, T + 6.0);
        sync(&mut a, &mut b, T + 7.0);
        assert_eq!(drawings(&a, 1), copied);
        assert_eq!(drawings(&b, 1), copied);
        assert_eq!(drawings(&a, 0), drawings(&b, 0));
    }

    #[test]
    fn copies_made_at_once_can_be_edited_by_everyone() {
        let (mut a, mut b) = room();
        a.duplicate_sheet_native(0, T + 1.0).unwrap();
        b.duplicate_sheet_native(0, T + 2.0).unwrap();
        sync(&mut a, &mut b, T + 3.0);
        for sheet in [1, 2] {
            let id = drawings(&a, sheet)[0].0;
            a.place_drawing(sheet as u16, id, vec![133.0, 47.0, 301.0, 95.0], T + 4.0).unwrap();
        }
        sync(&mut a, &mut b, T + 5.0);
        for sheet in [1, 2] {
            assert_eq!(drawings(&a, sheet)[0].1, [133.0, 47.0, 301.0, 95.0]);
            assert_eq!(drawings(&a, sheet), drawings(&b, sheet));
        }
    }

    #[test]
    fn an_undo_reaches_someone_who_joined_again() {
        let (mut a, mut b) = room();
        let before = shown(&a);
        place(&mut b, 0, &[133.0, 47.0, 301.0, 95.0], T + 1.0);
        place(&mut b, 1, &[], T + 2.0);
        sync(&mut a, &mut b, T + 3.0);
        a.set_collab_peer_id(21);
        assert_eq!(shown(&a), shown(&b));
        assert!(b.undo(T + 4.0) && b.undo(T + 5.0));
        sync(&mut a, &mut b, T + 6.0);
        assert_eq!((shown(&a), shown(&b)), (before.clone(), before));
    }
}
