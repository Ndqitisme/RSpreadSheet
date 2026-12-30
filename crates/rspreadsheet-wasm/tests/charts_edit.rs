//! Charts: their formulas follow the cells, undo, sharing with others, and what the saved file holds.
//! Licensed under MIT OR Apache-2.0.

#![cfg(feature = "collab")]

use rspreadsheet_wasm::WorkbookEngine;
use rspreadsheet_xlsx::{OpcArchive, OpcWriter};

const T: f64 = 1_798_000_000_000.0;
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

fn chart_xml(name: &str, cats: &str, vals: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:tx><c:strRef><c:f>{name}</c:f></c:strRef></c:tx><c:cat><c:strRef><c:f>{cats}</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>{vals}</c:f><c:numCache><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart><!-- kept --></c:chartSpace>"#
    )
}

fn loaded_xml() -> String {
    chart_xml("'My Data'!$B$1", "'My Data'!A2:A4", "'My Data'!$B$2:$B$4")
}

/// `My Data` holds `A1:B4` and `Other` shows it in a chart.
fn workbook() -> Vec<u8> {
    let rels = |items: &[(&str, &str, &str)]| {
        let items: String = items
            .iter()
            .map(|(id, kind, to)| format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{to}"/>"#))
            .collect();
        format!(r#"<Relationships xmlns="{RELS}">{items}</Relationships>"#)
    };
    let cell = |at: &str, value: &str| match value.parse::<f64>() {
        Ok(_) => format!(r#"<c r="{at}"><v>{value}</v></c>"#),
        Err(_) => format!(r#"<c r="{at}" t="inlineStr"><is><t>{value}</t></is></c>"#),
    };
    let rows: String = [("", "Sales"), ("Jan", "1"), ("Feb", "2.5"), ("Mar", "-3")]
        .iter()
        .enumerate()
        .map(|(i, (a, b))| {
            let n = i + 1;
            format!(r#"<row r="{n}">{}{}</row>"#, cell(&format!("A{n}"), a), cell(&format!("B{n}"), b))
        })
        .collect();
    let drawing = format!(
        r#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="{REL}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#
    );
    let over = |part: &str, kind: &str| {
        format!(r#"<Override PartName="/xl/{part}" ContentType="application/vnd.openxmlformats-officedocument.{kind}+xml"/>"#)
    };
    let types = [
        over("workbook.xml", "spreadsheetml.sheet.main"),
        over("worksheets/sheet1.xml", "spreadsheetml.worksheet"),
        over("worksheets/sheet2.xml", "spreadsheetml.worksheet"),
        over("drawings/drawing1.xml", "drawing"),
        over("charts/chart1.xml", "drawingml.chart"),
    ]
    .concat();
    let parts = [
        ("[Content_Types].xml", format!(r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>{types}</Types>"#)),
        ("_rels/.rels", rels(&[("rId1", "officeDocument", "xl/workbook.xml")])),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="My Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", rels(&[("rId1", "worksheet", "worksheets/sheet1.xml"), ("rId2", "worksheet", "worksheets/sheet2.xml")])),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{MAIN}"><sheetData>{rows}</sheetData></worksheet>"#)),
        ("xl/worksheets/sheet2.xml", format!(r#"<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><sheetData/><drawing r:id="rId1"/></worksheet>"#)),
        ("xl/worksheets/_rels/sheet2.xml.rels", rels(&[("rId1", "drawing", "../drawings/drawing1.xml")])),
        ("xl/drawings/drawing1.xml", drawing),
        ("xl/drawings/_rels/drawing1.xml.rels", rels(&[("rId1", "chart", "../charts/chart1.xml")])),
        ("xl/charts/chart1.xml", loaded_xml()),
        ("xl/charts/_rels/chart1.xml.rels", rels(&[("rId1", "chartStyle", "style1.xml")])),
        ("xl/charts/style1.xml", "<style/>".to_string()),
    ];
    let mut opc = OpcWriter::new();
    for (path, xml) in &parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    opc.finish()
}

fn opened() -> WorkbookEngine {
    WorkbookEngine::load_bytes_native(&workbook(), false).unwrap()
}

fn reopened(eng: &WorkbookEngine) -> WorkbookEngine {
    WorkbookEngine::load_bytes_native(&eng.save_xlsx_native().unwrap(), false).unwrap()
}

/// Ids of the charts of a sheet that show.
fn charts(eng: &WorkbookEngine, sheet: u32) -> Vec<u32> {
    let json = eng.get_sheet_drawings_json(sheet);
    json.split("{\"id\":")
        .skip(1)
        .filter(|item| item.contains("\"chart\":true") && item.contains("\"hidden\":false"))
        .map(|item| item.split(',').next().unwrap().parse().unwrap())
        .collect()
}

/// The formulas of the first chart of a sheet as they read now.
fn formulas(eng: &WorkbookEngine, sheet: u16) -> Vec<String> {
    let json = eng.chart_json(sheet, charts(eng, u32::from(sheet))[0]);
    let refs = json.split_once("\"refs\":").unwrap().1;
    refs.split("\"f\":\"").skip(1).map(|r| r.split('"').next().unwrap().to_string()).collect()
}

fn part(saved: &[u8], path: &str) -> Option<String> {
    let zip = OpcArchive::read(saved).unwrap();
    zip.get(path).map(|raw| String::from_utf8(raw.to_vec()).unwrap())
}

const BEFORE: [&str; 3] = ["'My Data'!$B$1", "'My Data'!A2:A4", "'My Data'!$B$2:$B$4"];

#[test]
fn a_chart_reads_the_cells_as_they_are_now() {
    let mut eng = opened();
    let id = charts(&eng, 1)[0];
    let json = eng.chart_json(1, id);
    assert!(json.contains(r#""f":"'My Data'!$B$2:$B$4","at":[0,1,1,3,1],"rows":3,"cols":1,"fmt":"General","v":[1,2.5,-3]"#), "{json}");
    assert!(json.contains(r#""v":["Jan","Feb","Mar"]"#), "{json}");
    eng.set_cell_input_native(0, 2, 1, "7", T).unwrap();
    eng.set_cell_input_native(0, 3, 1, "=1/0", T).unwrap();
    eng.set_hidden_native(0, false, &[1, 1], true, T).unwrap();
    let json = eng.chart_json(1, id);
    assert!(json.contains(r##""hidden":[0,0],"v":[1,7,["#DIV/0!"]]"##), "{json}");
    assert_eq!(eng.chart_json(1, 99), "");
    assert_eq!(eng.chart_json(9, id), "");
}

#[test]
fn values_come_from_names_unions_whole_columns_and_not_from_outside() {
    let eng = opened();
    let ask = |f: &str| eng.chart_values(0, vec![f.to_string()]);
    assert!(ask("('My Data'!$B$2,'My Data'!$B$4)").contains(r#""rows":2,"cols":1,"fmt":"General","v":[1,-3]"#));
    assert!(ask("'My Data'!$B:$B").contains(r#""at":[0,0,1,3,1]"#));
    assert!(ask("OFFSET('My Data'!$B$2,0,0,2,1)").contains(r#""v":[1,2.5]"#));
    assert!(ask("{1,2}").contains(r#""rows":1,"cols":2,"v":[1,2]"#));
    for nowhere in ["[3]Sheet1!$A$1", "Gone!$A$1", "#REF!", ""] {
        assert!(!ask(nowhere).contains("\"v\""), "{nowhere}");
    }
}

#[test]
fn an_untouched_chart_is_saved_byte_for_byte() {
    let mut eng = opened();
    eng.set_cell_input_native(0, 2, 1, "7", T).unwrap();
    eng.insert_rows(0, 40, 1, T + 1.0);
    let saved = eng.save_xlsx_native().unwrap();
    assert_eq!(part(&saved, "xl/charts/chart1.xml").unwrap(), loaded_xml());
}

#[test]
fn formulas_follow_the_cells_and_undo_puts_them_back() {
    let mut eng = opened();
    assert_eq!(formulas(&eng, 1), BEFORE);
    eng.insert_rows(0, 2, 3, T);
    eng.insert_cols(0, 0, 1, T + 1.0);
    let moved = ["'My Data'!$C$1", "'My Data'!$B$2:$B$7", "'My Data'!$C$2:$C$7"];
    assert_eq!(formulas(&eng, 1), moved);
    eng.rename_sheet_native(0, "Data").unwrap();
    let renamed = moved.map(|f| f.replace("'My Data'", "Data"));
    assert_eq!(formulas(&eng, 1), renamed);
    assert_eq!(formulas(&reopened(&eng), 1), renamed);
    let saved = eng.save_xlsx_native().unwrap();
    let expected = chart_xml("Data!$C$1", "Data!$B$2:$B$7", "Data!$C$2:$C$7");
    assert_eq!(part(&saved, "xl/charts/chart1.xml").unwrap(), expected);

    for t in 2..5 {
        assert!(eng.undo(T + f64::from(t)));
    }
    assert_eq!(formulas(&eng, 1), BEFORE);
    let saved = eng.save_xlsx_native().unwrap();
    assert_eq!(part(&saved, "xl/charts/chart1.xml").unwrap(), loaded_xml());
    for t in 5..8 {
        assert!(eng.redo(T + f64::from(t)));
    }
    assert_eq!(formulas(&eng, 1), renamed);
}

#[test]
fn deleted_cells_shorten_a_range_and_a_deleted_sheet_breaks_it() {
    let mut eng = opened();
    eng.delete_rows(0, 3, 1, T);
    assert_eq!(formulas(&eng, 1), ["'My Data'!$B$1", "'My Data'!$A$2:$A$3", "'My Data'!$B$2:$B$3"]);
    assert!(eng.undo(T + 1.0));
    assert_eq!(formulas(&eng, 1), BEFORE);
    eng.delete_rows(0, 1, 3, T + 2.0);
    assert_eq!(formulas(&eng, 1), ["'My Data'!$B$1", "#REF!", "#REF!"]);
    assert!(eng.undo(T + 3.0));
    assert!(eng.delete_sheet(0));
    assert_eq!(formulas(&eng, 0), ["#REF!", "#REF!", "#REF!"]);
    assert!(eng.undo(T + 4.0));
    assert_eq!(formulas(&eng, 1), BEFORE);
}

#[test]
fn a_copied_sheet_charts_its_own_cells() {
    let mut eng = opened();
    let xml = chart_xml("'My Data'!$B$1", "Other!$A$1", "'My Data'!$B$2:$B$4");
    eng.set_chart_native(0, 0, &[300.0, 30.0, 480.0, 300.0], &xml, T).unwrap();
    let copy = eng.duplicate_sheet_native(0, T + 1.0).unwrap();
    let own = ["'My Data (2)'!$B$1", "Other!$A$1", "'My Data (2)'!$B$2:$B$4"];
    assert_eq!(formulas(&eng, copy), own);
    eng.duplicate_sheet_native(2, T + 2.0).unwrap();
    eng.insert_rows(0, 1, 1, T + 3.0);
    let saved = reopened(&eng);
    assert_eq!(formulas(&saved, copy), own);
    assert_eq!(formulas(&saved, 0)[2], "'My Data'!$B$3:$B$5");
    // Both the original and the copy of the chart sheet show the cells moved by the insert.
    assert_eq!(formulas(&saved, 2)[2], "'My Data'!$B$3:$B$5");
    assert_eq!(formulas(&saved, 3)[2], "'My Data'!$B$3:$B$5");
}

#[test]
fn a_new_chart_is_saved_with_and_without_a_drawing_on_the_sheet() {
    for sheet in [0u16, 1] {
        let mut eng = opened();
        let there = charts(&eng, u32::from(sheet)).len();
        let xml = chart_xml("'My Data'!$B$1", "'My Data'!$A$2:$A$4", "'My Data'!$B$2:$B$4");
        let first = eng.set_chart_native(sheet, 0, &[300.0, 30.0, 480.0, 300.0], &xml, T).unwrap();
        let second = eng.set_chart_native(sheet, 0, &[0.0, 600.0, 480.0, 300.0], &xml, T + 1.0).unwrap();
        assert_ne!(first, second);
        eng.place_drawing(sheet, first, vec![130.0, 45.0, 240.0, 90.0], T + 2.0).unwrap();
        eng.insert_rows(0, 2, 1, T + 3.0);
        assert_eq!(charts(&eng, u32::from(sheet)).len(), there + 2);

        let saved = eng.save_xlsx_native().unwrap();
        let types = part(&saved, "[Content_Types].xml").unwrap();
        for new in ["chart2", "chart3"] {
            assert!(types.contains(&format!("/xl/charts/{new}.xml")), "{types}");
            let xml = part(&saved, &format!("xl/charts/{new}.xml")).unwrap();
            assert!(xml.contains("'My Data'!$B$2:$B$5"), "{xml}");
        }
        let again = reopened(&eng);
        assert_eq!(charts(&again, u32::from(sheet)).len(), there + 2);
        let rects = |eng: &WorkbookEngine| -> Vec<String> {
            let json = eng.get_sheet_drawings_json(u32::from(sheet));
            json.split("\"xPx\"").skip(1).map(|d| d.split(",\"hidden\"").next().unwrap().to_string()).collect()
        };
        assert_eq!(rects(&again), rects(&eng));

        for t in 4..8 {
            assert!(eng.undo(T + f64::from(t)));
        }
        assert_eq!(charts(&eng, u32::from(sheet)).len(), there);
        assert!(part(&eng.save_xlsx_native().unwrap(), "xl/charts/chart2.xml").is_none());
        assert!(eng.redo(T + 9.0));
        assert_eq!(charts(&eng, u32::from(sheet)).len(), there + 1);
    }
}

#[test]
fn an_edited_chart_keeps_its_part_and_a_deleted_one_leaves_nothing_behind() {
    let mut eng = opened();
    let id = charts(&eng, 1)[0];
    let edited = chart_xml("'My Data'!$B$1", "'My Data'!$A$2:$A$3", "'My Data'!$B$2:$B$3").replace("bar", "line");
    assert_eq!(eng.set_chart_native(1, id, &[], &edited, T).unwrap(), id);
    let saved = eng.save_xlsx_native().unwrap();
    assert_eq!(part(&saved, "xl/charts/chart1.xml").unwrap(), edited);
    assert!(part(&saved, "xl/charts/_rels/chart1.xml.rels").is_some());
    assert!(eng.undo(T + 1.0));
    assert_eq!(formulas(&eng, 1), BEFORE);

    eng.place_drawing(1, id, Vec::new(), T + 2.0).unwrap();
    assert!(charts(&eng, 1).is_empty());
    let saved = eng.save_xlsx_native().unwrap();
    for gone in ["xl/charts/chart1.xml", "xl/charts/_rels/chart1.xml.rels", "xl/charts/style1.xml"] {
        assert!(part(&saved, gone).is_none(), "{gone}");
    }
    assert!(!part(&saved, "[Content_Types].xml").unwrap().contains("chart1.xml"));
    assert!(!part(&saved, "xl/drawings/_rels/drawing1.xml.rels").unwrap().contains("chart"));
    assert!(charts(&reopened(&eng), 1).is_empty());
}

#[test]
fn a_new_chart_also_travels_in_the_flat_bundle_of_the_desktop() {
    let mut eng = opened();
    let xml = chart_xml("'My Data'!$B$1", "'My Data'!$A$2:$A$4", "'My Data'!$B$2:$B$4");
    eng.set_chart_native(0, 0, &[300.0, 30.0, 480.0, 300.0], &xml, T).unwrap();
    eng.insert_rows(0, 1, 1, T + 1.0);
    let other = WorkbookEngine::load_bytes_native(&eng.export_rswb_native(), false).unwrap();
    for sheet in [0, 1] {
        assert_eq!(formulas(&other, sheet), formulas(&eng, sheet));
    }
    assert_eq!(formulas(&reopened(&other), 0), formulas(&eng, 0));
}

mod room {
    use super::*;
    use rspreadsheet_collab::StateVector;

    fn everything(eng: &WorkbookEngine) -> Vec<u8> {
        eng.collab_export_delta_native(&StateVector::new().encode()).unwrap()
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
    fn everyone_sees_the_same_charts() {
        let all = everything(&opened());
        let (mut a, mut b) = (join(11, &all), join(12, &all));
        assert_eq!(part(&a.save_xlsx_native().unwrap(), "xl/charts/chart1.xml").unwrap(), loaded_xml());
        assert_eq!(formulas(&a, 1), ["'My Data'!$B$1", "'My Data'!$A$2:$A$4", "'My Data'!$B$2:$B$4"]);
        let xml = chart_xml("'My Data'!$B$1", "'My Data'!$A$2:$A$4", "'My Data'!$B$2:$B$4");
        let id = a.set_chart_native(0, 0, &[300.0, 30.0, 480.0, 300.0], &xml, T + 1.0).unwrap();
        assert_ne!(id, b.set_chart_native(0, 0, &[0.0, 600.0, 480.0, 300.0], &xml, T + 1.5).unwrap());
        b.insert_rows(0, 2, 2, T + 2.0);
        sync(&mut a, &mut b, T + 3.0);
        assert_eq!(charts(&a, 0).len(), 2);
        for sheet in [0, 1] {
            assert_eq!(formulas(&a, sheet)[2], "'My Data'!$B$2:$B$6");
            assert_eq!(formulas(&a, sheet), formulas(&b, sheet));
        }
        a.place_drawing(0, id, vec![130.0, 45.0, 240.0, 90.0], T + 4.0).unwrap();
        b.rename_sheet_native(0, "Data").unwrap();
        sync(&mut a, &mut b, T + 5.0);
        assert_eq!(a.get_sheet_drawings_json(0), b.get_sheet_drawings_json(0));
        assert_eq!(formulas(&a, 1)[2], "Data!$B$2:$B$6");

        let late = join(13, &everything(&b));
        assert_eq!(late.get_sheet_drawings_json(0), b.get_sheet_drawings_json(0));
        assert_eq!(formulas(&reopened(&late), 1), formulas(&b, 1));

        // The move, then the chart itself.
        assert!(a.undo(T + 6.0) && a.undo(T + 7.0));
        sync(&mut a, &mut b, T + 8.0);
        assert_eq!((charts(&a, 0).len(), charts(&b, 0).len()), (1, 1));
        assert!(a.redo(T + 9.0));
        assert_eq!(charts(&a, 0).len(), 2);
        a.set_collab_peer_id(21);
        assert_eq!(charts(&a, 0).len(), 2);
    }

    #[test]
    fn edits_made_alone_are_shared_step_by_step() {
        let mut a = opened();
        let id = charts(&a, 1)[0];
        a.insert_rows(0, 2, 1, T);
        let xml = chart_xml("'My Data'!$B$1", "'My Data'!$A$2:$A$5", "'My Data'!$B$2:$B$5");
        a.set_chart_native(0, 0, &[300.0, 30.0, 480.0, 300.0], &xml, T + 1.0).unwrap();
        a.set_chart_native(1, id, &[], &xml.replace("bar", "line"), T + 2.0).unwrap();
        a.insert_rows(0, 2, 1, T + 3.0);
        let before = [formulas(&a, 0), formulas(&a, 1)];
        let mut b = join(12, &everything(&a));
        assert_eq!([formulas(&b, 0), formulas(&b, 1)], before);
        assert!(b.chart_json(1, id).contains("lineChart"));
        for t in 4..8 {
            assert!(a.undo(T + f64::from(t)));
        }
        sync(&mut a, &mut b, T + 9.0);
        assert!(charts(&b, 0).is_empty());
        assert_eq!(formulas(&b, 1)[2], "'My Data'!$B$2:$B$4");
        assert!(b.chart_json(1, id).contains("barChart"));
    }

    #[test]
    fn a_copy_made_together_charts_its_own_cells() {
        let mut a = opened();
        let xml = chart_xml("'My Data'!$B$1", "Other!$A$1", "'My Data'!$B$2:$B$4");
        a.set_chart_native(0, 0, &[300.0, 30.0, 480.0, 300.0], &xml, T).unwrap();
        let mut b = join(12, &everything(&a));
        let copy = b.duplicate_sheet_native(0, T + 1.0).unwrap();
        sync(&mut a, &mut b, T + 2.0);
        assert_eq!(formulas(&a, copy), ["'My Data (2)'!$B$1", "Other!$A$1", "'My Data (2)'!$B$2:$B$4"]);
        assert_eq!(formulas(&reopened(&a), copy), formulas(&a, copy));
    }
}
