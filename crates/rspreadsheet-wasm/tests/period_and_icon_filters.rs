//! AutoFilter by period (`<dynamicFilter>`) and by icon (`<iconFilter>`): which rows stay, what the
//! file holds, and what happens when the day changes.

use rspreadsheet_model::{ColumnFilterKind, FilterPeriod, IconSetKind};
use rspreadsheet_wasm::WorkbookEngine;

use rspreadsheet_xlsx::{
    decode_hydrated_xlsx_bundle, read_xlsx_bytes, LoadOptions, OpcArchive, OpcWriter,
};

/// Wednesday 30 December 2026, 05:00 UTC.
const NOW: f64 = 1_798_606_800_000.0;
const DAY: f64 = 86_400_000.0;
const DATES: [&str; 16] = [
    "15/01/2025", "31/12/2025", "01/01/2026", "30/06/2026", "30/09/2026", "01/10/2026", "30/11/2026",
    "19/12/2026", "20/12/2026", "27/12/2026", "29/12/2026", "30/12/2026", "31/12/2026", "02/01/2027",
    "03/01/2027", "01/04/2027",
];

fn dated() -> WorkbookEngine {
    let mut e = WorkbookEngine::new("vi-VN");
    let rows = DATES.join("\n");
    e.apply_batch_tsv_native(0, 0, 0, &format!("Ngày\n{rows}\nchữ"), NOW).unwrap();
    e.set_auto_filter_native(0, &[0, 0, 18, 0], NOW).unwrap();
    e
}

fn by(e: &mut WorkbookEngine, period: &str, now: f64) {
    e.set_filter_condition_native(0, 0, &[period.to_string()], false, now).unwrap();
}

/// Indexes in `DATES` of the rows shown; the text and the blank row below them are 16 and 17.
fn shown(e: &WorkbookEngine) -> Vec<u32> {
    (0..18).filter(|r| !e.is_row_hidden(0, r + 1)).collect()
}

fn reload(e: &WorkbookEngine) -> WorkbookEngine {
    let mut again = WorkbookEngine::load_bytes_native(&e.save_xlsx_native().unwrap(), false).unwrap();
    again.set_locale("vi-VN");
    again
}

fn sheet_xml(e: &WorkbookEngine) -> String {
    let bytes = e.save_xlsx_native().unwrap();
    let archive = OpcArchive::read(&bytes).unwrap();
    String::from_utf8(archive.get("xl/worksheets/sheet1.xml").unwrap().to_vec()).unwrap()
}

/// `xlsx` with `from` replaced by `to` in its first sheet.
fn edited(xlsx: &[u8], from: &str, to: &str) -> Vec<u8> {
    let archive = OpcArchive::read(xlsx).unwrap();
    let mut out = OpcWriter::with_deflate_level(1);
    let names: Vec<String> = archive.entries().keys().cloned().collect();
    for name in names {
        let body = archive.get(&name).unwrap().to_vec();
        if name == "xl/worksheets/sheet1.xml" {
            let xml = String::from_utf8(body).unwrap();
            assert!(xml.contains(from), "{from} not in {xml}");
            out.add_auto(&name, xml.replace(from, to).as_bytes()).unwrap();
        } else {
            out.add_auto(&name, &body).unwrap();
        }
    }
    out.finish()
}

#[test]
fn every_period_shows_its_dates_and_survives_the_file() {
    let cases: [(&str, &[u32], &str); 24] = [
        ("yesterday", &[10], r#" val="46385" maxVal="46386""#),
        ("today", &[11], r#" val="46386" maxVal="46387""#),
        ("tomorrow", &[12], r#" val="46387" maxVal="46388""#),
        // Weeks run from Sunday to Saturday: 27 December to 2 January.
        ("lastWeek", &[8], r#" val="46376" maxVal="46383""#),
        ("thisWeek", &[9, 10, 11, 12, 13], r#" val="46383" maxVal="46390""#),
        ("nextWeek", &[14], r#" val="46390" maxVal="46397""#),
        ("lastMonth", &[6], r#" val="46327" maxVal="46357""#),
        ("thisMonth", &[7, 8, 9, 10, 11, 12], r#" val="46357" maxVal="46388""#),
        ("nextMonth", &[13, 14], r#" val="46388" maxVal="46419""#),
        ("lastQuarter", &[4], r#" val="46204" maxVal="46296""#),
        ("thisQuarter", &[5, 6, 7, 8, 9, 10, 11, 12], r#" val="46296" maxVal="46388""#),
        ("nextQuarter", &[13, 14], r#" val="46388" maxVal="46478""#),
        ("lastYear", &[0, 1], r#" val="45658" maxVal="46023""#),
        ("thisYear", &[2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12], r#" val="46023" maxVal="46388""#),
        ("nextYear", &[13, 14, 15], r#" val="46388" maxVal="46753""#),
        ("yearToDate", &[2, 3, 4, 5, 6, 7, 8, 9, 10, 11], r#" val="46023" maxVal="46387""#),
        ("Q1", &[0, 2, 13, 14], ""),
        ("Q2", &[3, 15], ""),
        ("Q3", &[4], ""),
        ("Q4", &[1, 5, 6, 7, 8, 9, 10, 11, 12], ""),
        ("M1", &[0, 2, 13, 14], ""),
        ("M6", &[3], ""),
        ("M10", &[5], ""),
        ("M12", &[1, 7, 8, 9, 10, 11, 12], ""),
    ];
    let mut e = dated();
    for (period, expected, window) in cases {
        by(&mut e, period, NOW);
        assert_eq!(shown(&e), expected, "{period}");
        assert_eq!(ticked(&e), expected.len(), "{period}");
        assert!(e.filter_condition(0, 0).contains(&format!(r#"[{{"op":"{period}","value":""}}]"#)));
        let element = format!(r#"<filterColumn colId="0"><dynamicFilter type="{period}"{window}/>"#);
        assert!(sheet_xml(&e).contains(&element), "{element} in {}", sheet_xml(&e));

        let again = reload(&e);
        assert_eq!(shown(&again), expected, "{period} after reopening");
        assert_eq!(again.filter_condition(0, 0), e.filter_condition(0, 0));
        assert_eq!(sheet_xml(&again), sheet_xml(&reload(&again)));

        let (wb, ..) = decode_hydrated_xlsx_bundle(&e.export_rswb_native()).unwrap();
        let kind = &wb.sheets[0].auto_filter.as_ref().unwrap().column_filters[0].kind;
        let ColumnFilterKind::Period { period: read, window: dates } = kind else {
            panic!("{kind:?}")
        };
        assert_eq!((read.name(), dates.is_some()), (period, !window.is_empty()));
    }
    assert!(e.set_filter_condition_native(0, 0, &["someday".to_string()], false, NOW).is_err());
}

#[test]
fn the_dates_move_only_when_the_filter_is_applied() {
    let mut e = dated();
    by(&mut e, "today", NOW);
    assert_eq!(shown(&e), [11]);
    let later = NOW + 3.0 * DAY;

    // Opened three days later: the rows stay as saved, until the filter is applied again.
    let mut again = reload(&e);
    again.set_clock_unix_ms(later);
    assert_eq!(shown(&again), [11]);
    assert!(sheet_xml(&again).contains(r#"val="46386""#));
    // Another edit does not apply it, and showing the rows again is left to the filter in force.
    again.set_cell_input_native(0, 0, 2, "x", later).unwrap();
    again.set_hidden_native(0, false, &[1, 17], false, later).unwrap();
    assert_eq!(shown(&again), [11]);
    again.refresh_filter_native(0, false, later).unwrap();
    assert_eq!(shown(&again), [13]);
    assert!(sheet_xml(&again).contains(r#"val="46389""#));
    // Nothing was taken for a row hidden by hand.
    again.refresh_filter_native(0, true, later).unwrap();
    assert_eq!(shown(&again).len(), 18);
    assert!(again.undo(later));
    assert_eq!(shown(&again), [13]);
    assert!(again.undo(later));
    assert_eq!(shown(&again), [11]);
    assert!(sheet_xml(&again).contains(r#"val="46386""#));
}

#[test]
fn today_follows_the_time_zone_and_the_date_system() {
    let mut e = dated();
    // 20:00 UTC is already the next day in Hanoi.
    let evening = NOW + 15.0 * 3_600_000.0;
    by(&mut e, "today", evening);
    assert_eq!(shown(&e), [11]);
    e.set_timezone_offset_minutes(420);
    by(&mut e, "today", evening);
    assert_eq!(shown(&e), [12]);

    let from_1904 = edited_workbook_1904(&dated());
    let mut e = WorkbookEngine::load_bytes_native(&from_1904, false).unwrap();
    for (period, expected) in [("thisWeek", &[9, 10, 11, 12, 13][..]), ("M4", &[15]), ("thisQuarter", &[5, 6, 7, 8, 9, 10, 11, 12])] {
        by(&mut e, period, NOW);
        assert_eq!(shown(&e), expected, "{period}");
    }
    assert!(sheet_xml(&e).contains(r#"type="thisQuarter" val="44834" maxVal="44926""#));
}

/// The same dates counted from 1904.
fn edited_workbook_1904(e: &WorkbookEngine) -> Vec<u8> {
    let bytes = e.save_xlsx_native().unwrap();
    let archive = OpcArchive::read(&bytes).unwrap();
    let mut out = OpcWriter::with_deflate_level(1);
    let names: Vec<String> = archive.entries().keys().cloned().collect();
    for name in names {
        let mut xml = String::from_utf8(archive.get(&name).unwrap().to_vec()).unwrap();
        if name == "xl/workbook.xml" {
            let at = xml.find("<sheets>").unwrap();
            xml = xml.replace("<workbookPr/>", "");
            assert!(!xml.contains("<workbookPr"), "{xml}");
            let at = at.min(xml.find("<sheets>").unwrap()).min(xml.find("<bookViews").unwrap_or(at));
            xml.insert_str(at, r#"<workbookPr date1904="1"/>"#);
        } else if name == "xl/worksheets/sheet1.xml" {
            for serial in 45_000..47_000 {
                xml = xml.replace(&format!("<v>{serial}</v>"), &format!("<v>{}</v>", serial - 1462));
            }
        }
        out.add_auto(&name, xml.as_bytes()).unwrap();
    }
    out.finish()
}

#[test]
fn a_file_without_the_dates_keeps_its_hidden_rows_for_the_filter() {
    let mut e = dated();
    by(&mut e, "thisMonth", NOW);
    let bytes = edited(
        &e.save_xlsx_native().unwrap(),
        r#" val="46357" maxVal="46388""#,
        "",
    );
    let mut again = WorkbookEngine::load_bytes_native(&bytes, false).unwrap();
    assert_eq!(shown(&again), [7, 8, 9, 10, 11, 12]);
    again.refresh_filter_native(0, false, NOW + 31.0 * DAY).unwrap();
    assert_eq!(shown(&again), [13, 14]);
    again.refresh_filter_native(0, true, NOW).unwrap();
    assert_eq!(shown(&again).len(), 18);
}

#[test]
fn rows_hidden_by_hand_stay_hidden_next_to_a_period() {
    let mut e = dated();
    e.set_hidden_native(0, false, &[12, 12], true, NOW).unwrap();
    by(&mut e, "thisWeek", NOW);
    let mut again = reload(&e);
    again.refresh_filter_native(0, true, NOW).unwrap();
    assert!(again.is_row_hidden(0, 12));
    assert_eq!(shown(&again).len(), 17);
}

#[test]
fn filter_views_know_the_periods() {
    let mut e = dated();
    e.set_clock_unix_ms(NOW);
    let saved = e.save_local_filter_view(0, "tuần", 0, 0, 18, 0, r#"[{"col":0,"op":"thisWeek"}]"#);
    assert!(saved.contains(r#""criteriaCount":1,"hiddenCount":13"#), "{saved}");
    assert!(e.apply_local_filter_view(0, "fv-1"));
    let list = e.list_filter_views(0);
    assert!(list.contains(r#""hiddenCount":13"#), "{list}");
    // A view follows the day, since it is worked out again whenever it is shown.
    e.set_clock_unix_ms(NOW + 7.0 * DAY);
    assert!(e.apply_local_filter_view(0, "fv-1"));
    let list = e.list_filter_views(0);
    assert!(list.contains(r#""hiddenCount":17"#), "{list}");
}

fn fields(pairs: &[(&str, &str)]) -> Vec<String> {
    pairs.iter().flat_map(|(k, v)| [k.to_string(), v.to_string()]).collect()
}

/// Numbers 1 to 6, a text and a blank cell, with an icon set in A2:A7 whose upper limits are 3 and D1.
fn with_icons() -> WorkbookEngine {
    let mut e = WorkbookEngine::new("en-US");
    e.apply_batch_tsv_native(0, 0, 0, "N\n1\n2\n3\n4\n5\n6\nword", NOW).unwrap();
    e.set_cell_input_native(0, 0, 3, "=2+3", NOW).unwrap();
    e.set_auto_filter_native(0, &[0, 0, 8, 0], NOW).unwrap();
    let rule = fields(&[
        ("kind", "iconSet"), ("icons", "3Flags"), ("showValue", "true"),
        ("points.0.type", "percent"), ("points.0.value", "0"), ("points.0.orEqual", "true"),
        ("points.1.type", "number"), ("points.1.value", "3"), ("points.1.orEqual", "true"),
        ("points.2.type", "formula"), ("points.2.value", "=$D$1"), ("points.2.orEqual", "true"),
    ]);
    e.set_conditional_format_native(0, "", &[1, 0, 6, 0], rule, (1, 0), NOW).unwrap();
    e
}

/// How many values of the column are ticked in the popup.
fn ticked(e: &WorkbookEngine) -> usize {
    e.column_values(0, 0).matches(r#""selected":true"#).count()
}

fn numbers(e: &WorkbookEngine) -> Vec<u32> {
    (1..9).filter(|r| !e.is_row_hidden(0, *r)).collect()
}

#[test]
fn icon_filters_apply_and_survive_the_file() {
    let mut e = with_icons();
    assert_eq!(e.column_icons(0, 0), "3Flags:0,3Flags:1,3Flags:2,3Flags:");
    assert_eq!(e.column_icons(0, 3), "");
    let cases: [(Option<u8>, &[u32], &str); 4] = [
        (Some(0), &[1, 2], r#"<iconFilter iconSet="3Flags" iconId="0"/>"#),
        (Some(1), &[3, 4], r#"<iconFilter iconSet="3Flags" iconId="1"/>"#),
        (Some(2), &[5, 6], r#"<iconFilter iconSet="3Flags" iconId="2"/>"#),
        (None, &[7, 8], r#"<iconFilter iconSet="3Flags"/>"#),
    ];
    for (icon, expected, element) in cases {
        e.set_filter_icon_native(0, 0, "3Flags", icon, NOW).unwrap();
        assert_eq!(numbers(&e), expected, "{icon:?}");
        assert!(sheet_xml(&e).contains(element), "{element}");
        let first = icon.map_or(String::new(), |i| i.to_string());
        assert!(e.column_icons(0, 0).starts_with(&format!("!3Flags:{first},3Flags:0")));
        assert_eq!(ticked(&e), expected.len(), "{icon:?}");
        let mut again = reload(&e);
        assert_eq!(numbers(&again), expected);
        assert_eq!(again.column_icons(0, 0), e.column_icons(0, 0));
        again.refresh_filter_native(0, false, NOW).unwrap();
        assert_eq!(numbers(&again), expected);
        let (wb, ..) = decode_hydrated_xlsx_bundle(&e.export_rswb_native()).unwrap();
        let kind = &wb.sheets[0].auto_filter.as_ref().unwrap().column_filters[0].kind;
        assert_eq!(*kind, ColumnFilterKind::Icon { set: IconSetKind::Flags3, icon });
        again.refresh_filter_native(0, true, NOW).unwrap();
        assert_eq!(numbers(&again).len(), 8);
    }
    assert!(e.set_filter_icon_native(0, 0, "3Suns", None, NOW).is_err());

    // The icons of today's values count, once the filter is applied again.
    e.set_filter_icon_native(0, 0, "3Flags", Some(2), NOW).unwrap();
    e.set_cell_input_native(0, 0, 3, "4", NOW).unwrap();
    assert_eq!(numbers(&e), [5, 6]);
    e.refresh_filter_native(0, false, NOW).unwrap();
    assert_eq!(numbers(&e), [4, 5, 6]);
    assert!(e.undo(NOW));
    assert_eq!(numbers(&e), [5, 6]);
}

#[test]
fn icon_filters_as_newer_excel_wraps_them_are_read() {
    let mut e = with_icons();
    e.set_filter_icon_native(0, 0, "3Flags", Some(1), NOW).unwrap();
    let bytes = e.save_xlsx_native().unwrap();
    let plain = r#"<iconFilter iconSet="3Flags" iconId="1"/>"#;
    for wrapped in [
        r#"<mc:AlternateContent xmlns:mc="urn:mc" xmlns:x14="urn:x"><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Flags" iconId="1"/></mc:Choice></mc:AlternateContent>"#,
        r#"<iconFilter iconSet="3Flags" iconId="1"></iconFilter>"#,
    ] {
        let again = WorkbookEngine::load_bytes_native(&edited(&bytes, plain, wrapped), false).unwrap();
        assert!(sheet_xml(&again).contains(plain), "{wrapped}");
    }
    // Icons of Excel 2010 are not shown here, so the rows stay as saved until the filter goes.
    let stars = r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><mc:Choice Requires="x14"><x14:iconFilter iconSet="3Stars" iconId="1"/></mc:Choice>"#;
    let fallback = format!(r#"{stars}<mc:Fallback><customFilters><customFilter val="x"/></customFilters></mc:Fallback></mc:AlternateContent>"#);
    let mut again = WorkbookEngine::load_bytes_native(&edited(&bytes, plain, &fallback), false).unwrap();
    assert_eq!(numbers(&again), [3, 4]);
    again.refresh_filter_native(0, false, NOW).unwrap();
    assert_eq!(numbers(&again), [3, 4]);
    assert!(sheet_xml(&reload(&again)).contains(&format!("{stars}</mc:AlternateContent>")));
    let (wb, ..) = decode_hydrated_xlsx_bundle(&again.export_rswb_native()).unwrap();
    let kind = &wb.sheets[0].auto_filter.as_ref().unwrap().column_filters[0].kind;
    assert_eq!(*kind, ColumnFilterKind::ForeignIcon { set: "3Stars".into(), icon: Some(1) });
    again.refresh_filter_native(0, true, NOW).unwrap();
    assert_eq!(numbers(&again).len(), 8);
}

#[test]
fn the_filter_of_a_table_keeps_its_period_and_icon() {
    const NS: &str = "http://schemas.openxmlformats.org";
    let table = format!(
        r#"<table xmlns="{NS}/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:B3" totalsRowShown="0"><autoFilter ref="A1:B3"><filterColumn colId="0"><dynamicFilter type="thisMonth" val="46357" maxVal="46388"/></filterColumn><filterColumn colId="1"><iconFilter iconSet="3TrafficLights1" iconId="1"/></filterColumn></autoFilter><tableColumns count="2"><tableColumn id="1" name="D"/><tableColumn id="2" name="N"/></tableColumns></table>"#
    );
    let rel = format!("{NS}/officeDocument/2006/relationships");
    let parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>"#.to_string()),
        ("_rels/.rels", format!(r#"<Relationships xmlns="{NS}/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)),
        ("xl/workbook.xml", format!(r#"<workbook xmlns="{NS}/spreadsheetml/2006/main" xmlns:r="{rel}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"#)),
        ("xl/_rels/workbook.xml.rels", format!(r#"<Relationships xmlns="{NS}/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#)),
        ("xl/worksheets/_rels/sheet1.xml.rels", format!(r#"<Relationships xmlns="{NS}/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/table" Target="../tables/table1.xml"/></Relationships>"#)),
        ("xl/worksheets/sheet1.xml", format!(r#"<worksheet xmlns="{NS}/spreadsheetml/2006/main" xmlns:r="{rel}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>D</t></is></c><c r="B1" t="inlineStr"><is><t>N</t></is></c></row><row r="2" hidden="1"><c r="A2"><v>1</v></c><c r="B2"><v>1</v></c></row><row r="3"><c r="A3"><v>46360</v></c><c r="B3"><v>2</v></c></row></sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>"#)),
        ("xl/tables/table1.xml", table),
    ];
    let mut opc = OpcWriter::with_deflate_level(1);
    for (path, xml) in &parts {
        opc.add_auto(path, xml.as_bytes()).unwrap();
    }
    let mut e = WorkbookEngine::load_bytes_native(&opc.finish(), false).unwrap();
    e.set_cell_input_native(0, 5, 0, "7", NOW).unwrap();
    let saved = e.save_xlsx_native().unwrap();
    let archive = OpcArchive::read(&saved).unwrap();
    let xml = String::from_utf8(archive.get("xl/tables/table1.xml").unwrap().to_vec()).unwrap();
    assert!(xml.contains(r#"<dynamicFilter type="thisMonth" val="46357" maxVal="46388"/>"#), "{xml}");
    assert!(xml.contains(r#"<iconFilter iconSet="3TrafficLights1" iconId="1"/>"#), "{xml}");
    let (wb, _) = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap();
    assert!(wb.sheets[0].auto_filter.is_none());
    assert!(e.is_row_hidden(0, 1));
}

#[test]
fn period_names_and_codes_agree() {
    let mut names = Vec::new();
    for code in 0..=u8::MAX {
        let Some(period) = FilterPeriod::from_code(code) else { continue };
        assert_eq!(FilterPeriod::from_name(period.name()), Some(period));
        assert_eq!(period.code(), code);
        let ways = [period.relative().is_some(), period.months().is_some(), period == FilterPeriod::YEAR_TO_DATE];
        assert_eq!(ways.iter().filter(|w| **w).count(), 1, "{}", period.name());
        names.push(period.name());
    }
    assert_eq!(names.len(), 32);
    for (code, name) in (0..10).map(|c| (c, IconSetKind::from_code(c).unwrap().name())) {
        assert_eq!(IconSetKind::from_name(name).map(|k| k as u8), Some(code));
    }
}

#[cfg(feature = "collab")]
#[test]
fn people_working_together_share_the_filter_and_its_dates() {
    let mut a = dated();
    a.set_collab_peer_id(11);
    let everything = a.collab_export_delta_native(&[]).unwrap();
    let mut b = WorkbookEngine::join_room_native("vi-VN", 12, &everything, NOW).unwrap();
    let sync = |from: &mut WorkbookEngine, to: &mut WorkbookEngine| {
        let delta = from.collab_export_delta_native(&to.collab_state_vector()).unwrap();
        to.collab_import_delta_native(&delta, NOW + 30.0 * DAY).unwrap();
    };
    by(&mut a, "lastMonth", NOW);
    sync(&mut a, &mut b);
    for e in [&a, &b] {
        assert_eq!(shown(e), [6]);
        assert!(e.filter_condition(0, 0).contains("lastMonth"));
        assert!(sheet_xml(e).contains(r#"type="lastMonth" val="46327" maxVal="46357""#));
    }
    // The other person applies it again a month later.
    b.refresh_filter_native(0, false, NOW + 30.0 * DAY).unwrap();
    sync(&mut b, &mut a);
    assert_eq!((shown(&a), shown(&b)), (vec![7, 8, 9, 10, 11, 12], vec![7, 8, 9, 10, 11, 12]));
    assert!(b.undo(NOW + 30.0 * DAY));
    sync(&mut b, &mut a);
    assert_eq!((shown(&a), shown(&b)), (vec![6], vec![6]));
    assert!(sheet_xml(&a).contains(r#"val="46327""#));
    assert!(b.redo(NOW + 30.0 * DAY));
    assert_eq!(shown(&b), [7, 8, 9, 10, 11, 12]);
}
