//! Data validation, conditional formatting, hyperlinks and names as the UI uses them.

use rspreadsheet_wasm::{WasmEngineError, WorkbookEngine};

const NOW: f64 = 1_800_000_000_000.0; // 15/01/2027
const A1: (u32, u32) = (0, 0);

fn engine() -> WorkbookEngine {
    WorkbookEngine::new("vi-VN")
}

fn put(e: &mut WorkbookEngine, cells: &[(u32, u32, &str)]) {
    for &(r, c, v) in cells {
        e.set_cell_input_native(0, r, c, v, NOW).unwrap();
    }
}

fn reload(e: &WorkbookEngine) -> WorkbookEngine {
    let mut next = WorkbookEngine::load_bytes_native(&e.save_xlsx_native().unwrap(), false).unwrap();
    next.set_locale("vi-VN");
    next
}

fn fields(pairs: &[(&str, &str)]) -> Vec<String> {
    pairs.iter().flat_map(|&(k, v)| [k.to_string(), v.to_string()]).collect()
}

fn validation(kind: &str, more: &[(&str, &str)]) -> Vec<String> {
    let mut all = fields(&[
        ("kind", kind),
        ("operator", "between"),
        ("dropdown", "true"),
        ("showError", "true"),
        ("errorStyle", "stop"),
    ]);
    all.extend(fields(more));
    all
}

fn validate(e: &mut WorkbookEngine, ranges: &[u32], rule: Vec<String>, at: (u32, u32)) {
    e.set_data_validation_native(0, ranges, rule, at, NOW).unwrap();
}

fn accepts(e: &WorkbookEngine, row: u32, col: u32, input: &str) -> bool {
    e.validate_input(0, row, col, input).is_none()
}

#[track_caller]
fn has(json: &str, parts: &[&str]) {
    for part in parts {
        assert!(json.contains(part), "{part} missing in {json}");
    }
}

/// Fill colour of a cell in the frame the grid draws.
fn drawn_fill(e: &mut WorkbookEngine, row: u32, col: u32) -> u32 {
    let len = e.render_viewport(0, 0.0, 0.0, 1200.0, 800.0, 1.0);
    let frame = unsafe { std::slice::from_raw_parts(e.render_buffer_ptr(), len) }.to_vec();
    let frame = rspreadsheet_layout::decode_rsf1_frame(&frame).unwrap();
    // The row and column headers take 44 × 28 px.
    let (x, y) = (e.col_offset_px(0, col) as f32 + 44.0, e.row_offset_px(0, row) as f32 + 28.0);
    frame
        .cells
        .iter()
        .find(|c| c.cmd.x_px == x && c.cmd.y_px == y)
        .map_or(0, |c| c.cmd.bg_argb)
}

const WHITE: u32 = 0xFFFF_FFFF;

#[test]
fn a_rule_reads_in_the_language_of_the_user_and_is_stored_in_openxml() {
    let mut e = engine();
    validate(
        &mut e,
        &[0, 0, 9, 0],
        validation("decimal", &[("formula1", "1,5"), ("formula2", "=SUM(B1;2,5)")]),
        A1,
    );
    validate(
        &mut e,
        &[0, 2, 9, 2],
        validation("date", &[("formula1", "31/12/2026"), ("formula2", "=TODAY()")]),
        (0, 2),
    );
    for e in [&e, &reload(&e)] {
        has(
            &e.data_validations(0, 1, 0),
            // Written for the active cell A2, one row below the first cell of the rule.
            &["\"formula1\":\"1,5\"", "\"formula2\":\"=SUM(B2;2,5)\"", "\"formula1\":\"31/12/2026\""],
        );
    }
    let mut english = reload(&e);
    english.set_locale("en-US");
    has(
        &english.data_validations(0, 0, 0),
        &["\"formula1\":\"1.5\"", "\"formula2\":\"=SUM(B1,2.5)\"", "\"formula1\":\"12/31/2026\""],
    );
    let wrong = validation("whole", &[("formula1", "abc"), ("formula2", "1")]);
    assert_eq!(
        e.set_data_validation_native(0, &[0, 0, 0, 0], wrong, A1, NOW),
        Err(WasmEngineError::InvalidRuleValue("abc".into()))
    );
}

#[test]
fn typed_values_are_checked_as_excel_does() {
    let mut e = engine();
    put(&mut e, &[(0, 5, "10"), (1, 5, "mã-1"), (2, 5, "MÃ-1")]);
    let whole = |more: &[(&str, &str)]| {
        let mut rule = validation("whole", &[("formula1", "1"), ("formula2", "=$F$1"), ("allowBlank", "true")]);
        rule.extend(fields(more));
        rule
    };
    validate(&mut e, &[0, 0, 4, 0], whole(&[("errorTitle", "Sai"), ("errorStyle", "warning")]), A1);
    for (input, ok) in [
        ("1", true), ("10", true), ("11", false), ("1,5", false), ("abc", false), ("", true),
        ("=2*4", true), ("=2*8", false), ("TRUE", false), ("'5", false), ("=1+", true),
    ] {
        assert_eq!(accepts(&e, 2, 0, input), ok, "{input}");
    }
    assert_eq!(
        e.validate_input(0, 0, 0, "11").unwrap(),
        "{\"style\":\"warning\",\"title\":\"Sai\",\"message\":\"\"}"
    );
    // The upper limit is taken from a blank cell.
    put(&mut e, &[(0, 5, "")]);
    assert!(accepts(&e, 2, 0, "11"));
    validate(&mut e, &[0, 0, 4, 0], whole(&[("allowBlank", "false")]), A1);
    assert!(!accepts(&e, 2, 0, "") && !accepts(&e, 2, 0, "11"));

    validate(&mut e, &[0, 1, 4, 1], validation("textLength", &[("operator", "lessThanOrEqual"), ("formula1", "3")]), (0, 1));
    assert!(accepts(&e, 0, 1, "Ngà") && accepts(&e, 0, 1, "123") && !accepts(&e, 0, 1, "1234"));

    // No repeated value in the column: the formula sees the typed value.
    validate(&mut e, &[0, 5, 9, 5], validation("custom", &[("formula1", "=COUNTIF($F$1:$F$10;F1)=1")]), (0, 5));
    assert!(accepts(&e, 4, 5, "mã-2") && !accepts(&e, 4, 5, "Mã-1"));

    validate(&mut e, &[0, 6, 0, 6], validation("time", &[("formula1", "8:30"), ("formula2", "17:00")]), (0, 6));
    assert!(accepts(&e, 0, 6, "8:30") && !accepts(&e, 0, 6, "17:01"));
    has(&e.data_validations(0, 0, 6), &["\"formula1\":\"08:30\"", "\"formula2\":\"17:00\""]);
}

#[test]
fn lists_offer_their_entries() {
    let mut e = engine();
    put(&mut e, &[(0, 3, "Hà Nội"), (2, 3, "0012"), (3, 3, "1,5"), (4, 3, "01/02/2026")]);
    validate(&mut e, &[0, 0, 4, 0], validation("list", &[("formula1", "Có; Không;1,5")]), A1);
    assert_eq!(
        e.validation_list(0, 0, 0).unwrap(),
        "[{\"label\":\"Có\",\"input\":\"Có\"},{\"label\":\"Không\",\"input\":\"Không\"},{\"label\":\"1,5\",\"input\":\"1,5\"}]"
    );
    // A typed list tells upper from lower case, a list in cells does not.
    assert!(accepts(&e, 0, 0, "Có") && accepts(&e, 0, 0, "1,5") && !accepts(&e, 0, 0, "có"));
    has(&reload(&e).data_validations(0, 0, 0), &["\"formula1\":\"Có; Không; 1,5\""]);

    validate(&mut e, &[0, 1, 4, 1], validation("list", &[("formula1", "=$D:$D")]), (0, 1));
    let list = e.validation_list(0, 1, 1).unwrap();
    has(&list, &["Hà Nội", "\"0012\"", "\"1,5\"", "01/02/2026"]);
    assert_eq!(list.matches("label").count(), 4);
    assert!(accepts(&e, 0, 1, "hà nội") && accepts(&e, 0, 1, "0012") && accepts(&e, 0, 1, "1/2/2026"));
    assert!(!accepts(&e, 0, 1, "Huế"));

    // Through a name, and with a list that depends on the row.
    e.set_defined_name_native(None, "Thành_phố", "=$D$1:$D$3", "", NOW).unwrap();
    validate(&mut e, &[0, 1, 4, 1], validation("list", &[("formula1", "=Thành_phố")]), (0, 1));
    assert_eq!(e.validation_list(0, 1, 1).unwrap().matches("label").count(), 2);
    validate(&mut e, &[0, 1, 4, 1], validation("list", &[("formula1", "=D1")]), (0, 1));
    has(&e.validation_list(0, 2, 1).unwrap(), &["0012"]);

    let set = |e: &mut WorkbookEngine, text: &str| {
        e.set_data_validation_native(0, &[0, 0, 0, 0], validation("list", &[("formula1", text)]), A1, NOW)
    };
    assert_eq!(set(&mut e, "a,b"), Err(WasmEngineError::ListItemWithComma("a,b".into())));
    assert_eq!(set(&mut e, &"x".repeat(256)), Err(WasmEngineError::ListTooLong));
}

#[test]
fn a_new_validation_takes_the_place_of_the_old_one() {
    let mut e = engine();
    let custom = |formula| validation("custom", &[("formula1", formula)]);
    validate(&mut e, &[0, 0, 9, 1], custom("=A1>0"), A1);
    let before = e.data_validations(0, 0, 0);
    // Cutting off the first row moves the first cell of the old rule.
    validate(&mut e, &[0, 0, 0, 1], custom("=A1<0"), A1);
    let after = e.data_validations(0, 5, 0);
    has(&after, &["\"startRow\":1,\"startCol\":0,\"endRow\":9", "\"=A6>0\"", "\"=A1<0\""]);
    assert!(accepts(&e, 1, 0, "5") && !accepts(&e, 0, 0, "5"));
    assert!(e.undo(NOW));
    assert_eq!(e.data_validations(0, 0, 0), before);
    assert!(e.redo(NOW));
    assert_eq!(e.data_validations(0, 5, 0), after);

    validate(&mut e, &[0, 0, 1_048_575, 0], vec![], A1);
    has(&e.data_validations(0, 0, 0), &["\"startRow\":1,\"startCol\":1,\"endRow\":9,\"endCol\":1"]);
    validate(&mut e, &[0, 0, 1_048_575, 1], vec![], A1);
    assert_eq!(e.data_validations(0, 0, 0), "[]");
    assert!(e.sheet_metrics(0)[0] < 10_000.0, "a whole column must not fill the grid");
}

#[test]
fn conditional_formats_are_drawn_ordered_and_saved() {
    let mut e = engine();
    put(&mut e, &[(0, 0, "1"), (1, 0, "5"), (2, 0, "9"), (0, 1, "4"), (1, 1, "4"), (2, 1, "10")]);
    let fill = |kind, color, more: &[(&str, &str)]| {
        let mut all = fields(&[("kind", kind), ("style.bgColor", color)]);
        all.extend(fields(more));
        all
    };
    let add = |e: &mut WorkbookEngine, ranges: &[u32], rule, at| {
        e.set_conditional_format_native(0, "", ranges, rule, at, NOW).unwrap()
    };
    // Typed with A2 active: compares each cell with its neighbour.
    let first = add(
        &mut e,
        &[0, 0, 2, 0],
        fill("cellValue", "#FF0000", &[("operator", "greaterThan"), ("formula1", "=B2")]),
        (1, 0),
    );
    assert_eq!([0, 1, 2].map(|r| drawn_fill(&mut e, r, 0)), [WHITE, 0xFFFF_0000, WHITE]);
    let second = add(&mut e, &[0, 0, 1_048_575, 0], fill("formula", "#00FF00", &[("formula1", "=AND(A1>1;$A1<9)")]), A1);
    assert_eq!([0, 1, 2].map(|r| drawn_fill(&mut e, r, 0)), [WHITE, 0xFF00_FF00, WHITE], "the new rule is on top");
    // A changed cell is drawn anew.
    put(&mut e, &[(2, 0, "8"), (2, 1, "7")]);
    assert_eq!(drawn_fill(&mut e, 2, 0), 0xFF00_FF00);

    e.order_conditional_formats_native(0, &[first.clone(), second.clone()], NOW).unwrap();
    assert_eq!(drawn_fill(&mut e, 2, 0), 0xFFFF_0000);
    let ids = |json: String| json.split("\"id\":\"").skip(1).map(|p| p.split('"').next().unwrap().to_string()).collect::<Vec<_>>();
    assert_eq!(ids(e.conditional_formats(0, 0, 0)), [first.clone(), second.clone()]);
    let mut opened = reload(&e);
    has(
        &opened.conditional_formats(0, 0, 0),
        &["\"formula1\":\"=B1\"", "\"formula1\":\"=AND(A1>1;$A1<9)\"", "\"endRow\":1048575", "\"bgColor\":\"#FF0000\""],
    );
    assert_eq!(drawn_fill(&mut opened, 2, 0), 0xFFFF_0000);

    e.clear_conditional_formats_native(0, &[0, 0, 1, 0], NOW).unwrap();
    assert_eq!([1, 2].map(|r| drawn_fill(&mut e, r, 0)), [WHITE, 0xFFFF_0000]);
    e.remove_conditional_format_native(0, &first, NOW).unwrap();
    assert_eq!(drawn_fill(&mut e, 2, 0), 0xFF00_FF00);
    assert!(e.undo(NOW) && e.undo(NOW));
    assert_eq!(drawn_fill(&mut e, 1, 0), 0xFFFF_0000);
}

#[test]
fn every_kind_of_conditional_format_survives_the_file() {
    let kinds: [&[(&str, &str)]; 14] = [
        &[("kind", "text"), ("operator", "beginsWith"), ("text", "Đơn \"A\"")],
        &[("kind", "blanks")],
        &[("kind", "noBlanks")],
        &[("kind", "errors")],
        &[("kind", "noErrors")],
        &[("kind", "duplicates")],
        &[("kind", "unique")],
        &[("kind", "top"), ("rank", "15"), ("percent", "true"), ("bottom", "true")],
        &[("kind", "average"), ("below", "true"), ("orEqual", "false"), ("stdDev", "1")],
        &[("kind", "timePeriod"), ("period", "lastMonth")],
        &[("kind", "cellValue"), ("operator", "between"), ("formula1", "Hà Nội"), ("formula2", "1,5")],
        &[
            ("kind", "colorScale"), ("points.0.type", "min"), ("points.0.color", "#F8696B"),
            ("points.1.type", "percentile"), ("points.1.value", "50"), ("points.1.color", "#FFEB84"),
            ("points.2.type", "formula"), ("points.2.value", "=$A$3*1,5"), ("points.2.color", "#63BE7B"),
        ],
        &[
            ("kind", "dataBar"), ("points.0.type", "min"), ("points.1.type", "number"),
            ("points.1.value", "2,5"), ("color", "#638EC6"), ("showValue", "false"),
        ],
        &[
            ("kind", "iconSet"), ("icons", "3TrafficLights1"), ("reverse", "true"), ("showValue", "true"),
            ("points.0.type", "percent"), ("points.0.value", "0"), ("points.0.orEqual", "true"),
            ("points.1.type", "number"), ("points.1.value", "2"), ("points.1.orEqual", "false"),
            ("points.2.type", "number"), ("points.2.value", "3"), ("points.2.orEqual", "true"),
        ],
    ];
    for kind in kinds {
        let mut e = engine();
        put(&mut e, &[(0, 0, "1"), (1, 0, "2"), (2, 0, "3")]);
        let mut rule = fields(kind);
        rule.extend(fields(&[("style.bold", "true"), ("style.fgColor", "#9C0006"), ("stopIfTrue", "true")]));
        let id = e.set_conditional_format_native(0, "", &[0, 0, 9, 0], rule, A1, NOW).unwrap();
        let strip = |json: String| {
            json[json.find("\"ranges\"").unwrap()..].to_string()
        };
        let shown = strip(e.conditional_formats(0, 0, 0));
        assert_eq!(strip(reload(&e).conditional_formats(0, 0, 0)), shown, "{kind:?}");
        for (name, value) in kind {
            if !name.contains('.') && !["true", "false", "15", "1"].contains(value) {
                has(&shown, &[&value.replace('"', "\\\"")]);
            }
        }
        assert!(!id.is_empty());
    }
}

#[test]
fn links_and_names() {
    let mut e = engine();
    e.set_hyperlink_native(0, 1, 1, fields(&[("target", "https://example.com"), ("tooltip", "Mở")]), NOW).unwrap();
    has(&reload(&e).hyperlinks(0), &["\"row\":1,\"col\":1", "https://example.com", "Mở"]);
    e.set_hyperlink_native(0, 1, 1, vec![], NOW).unwrap();
    assert_eq!(e.hyperlinks(0), "[]");
    assert!(e.undo(NOW));
    has(&e.hyperlinks(0), &["example.com"]);

    put(&mut e, &[(0, 0, "2"), (1, 0, "3"), (0, 2, "=SUM(Doanh_thu)"), (1, 2, "=Thuế*100")]);
    e.set_defined_name_native(None, "Doanh_thu", "=$A$1:$A$2", "Tháng 1", NOW).unwrap();
    e.set_defined_name_native(None, "Thuế", "=0,08", "", NOW).unwrap();
    assert_eq!([e.get_cell_display(0, 0, 2), e.get_cell_display(0, 1, 2)], ["5", "8"]);
    put(&mut e, &[(0, 0, "10")]);
    assert_eq!(e.get_cell_display(0, 0, 2), "13", "a cell inside the name was changed");
    // Names ignore case.
    e.set_defined_name_native(None, "THUẾ", "=0,1", "", NOW).unwrap();
    assert_eq!(e.get_cell_display(0, 1, 2), "10");
    has(&reload(&e).defined_names(), &["\"name\":\"THUẾ\",\"sheet\":null,\"formula\":\"=0,1\"", "Tháng 1"]);
    e.set_defined_name_native(None, "Thuế", "", "", NOW).unwrap();
    assert_eq!(e.get_cell_display(0, 1, 2), "#NAME?");
    assert!(e.undo(NOW));
    assert_eq!(e.get_cell_display(0, 1, 2), "10");

    for name in ["A1", "R1C1", "R", "c", "1a", "a b", "", "TRUE", "a-b"] {
        let result = e.set_defined_name_native(None, name, "=1", "", NOW);
        assert_eq!(result, Err(WasmEngineError::InvalidName(name.into())));
    }
    for name in ["Rẻ", "_x", "Số.1", "Race", "ABCDE1"] {
        e.set_defined_name_native(None, name, "=1", "", NOW).unwrap();
    }
}

#[cfg(feature = "collab")]
#[test]
fn two_users_edit_the_rules_of_one_room() {
    let mut a = engine();
    put(&mut a, &[(0, 0, "1")]);
    let room = a.collab_export_delta_native(&[]).unwrap();
    // Engines of one process number themselves from 1: far from those the other tests take.
    let mut b = WorkbookEngine::join_room_native("vi-VN", 7_000, &room, NOW).unwrap();
    let sync = |from: &WorkbookEngine, to: &mut WorkbookEngine| {
        let delta = from.collab_export_delta_native(&to.collab_state_vector()).unwrap();
        to.collab_import_delta_native(&delta, NOW + 5.0).unwrap();
    };
    validate(&mut a, &[0, 0, 9, 0], validation("list", &[("formula1", "a;b")]), A1);
    sync(&a, &mut b);
    has(&b.validation_list(0, 3, 0).unwrap(), &["\"a\"", "\"b\""]);

    // Both change the same rule and add a format of their own; one inserts a row meanwhile.
    validate(&mut a, &[0, 0, 9, 0], validation("list", &[("formula1", "a;b;c")]), A1);
    b.insert_rows(0, 0, 1, NOW + 1.0);
    b.set_data_validation_native(0, &[1, 0, 10, 0], validation("list", &[("formula1", "d")]), (1, 0), NOW + 2.0).unwrap();
    let highlight = |text| fields(&[("kind", "text"), ("operator", "contains"), ("text", text), ("style.bold", "true")]);
    a.set_conditional_format_native(0, "", &[0, 0, 4, 0], highlight("của A"), A1, NOW).unwrap();
    b.set_conditional_format_native(0, "", &[1, 0, 5, 0], highlight("của B"), (1, 0), NOW).unwrap();
    sync(&a, &mut b);
    sync(&b, &mut a);
    assert_eq!(a.data_validations(0, 0, 0), b.data_validations(0, 0, 0));
    assert_eq!(a.data_validations(0, 0, 0).matches("\"id\"").count(), 1);
    has(&a.validation_list(0, 1, 0).unwrap(), &["\"d\""]);
    assert_eq!(a.conditional_formats(0, 0, 0), b.conditional_formats(0, 0, 0));
    has(&a.conditional_formats(0, 0, 0), &["của A", "của B", "\"startRow\":1,\"startCol\":0,\"endRow\":5"]);

    // Undo takes back only the user's own change, and nothing that was changed since.
    assert!(a.undo(NOW + 9.0));
    sync(&a, &mut b);
    assert!(!b.conditional_formats(0, 0, 0).contains("của A"));
    has(&b.conditional_formats(0, 0, 0), &["của B"]);
}

#[test]
fn x14_data_bar_metadata_survives_duplicate_sheet_and_roundtrip() {
    use rspreadsheet_model::{
        CfValueObject, ConditionalFormatKind, ConditionalFormatRule, DataBarAxisPosition,
        DataBarDirection, DataBarExt, RuleId, SheetId, SheetStore, StableRange, Workbook,
    };
    use rspreadsheet_xlsx::{EmptyFormulaSource, LoadOptions, read_xlsx_bytes, write_xlsx_bytes};

    let mut wb = Workbook::empty();
    let mut sh = SheetStore::with_dimensions(SheetId(0), "Bars", 5, 3);
    for (r, val) in [-20.0, 10.0, 50.0, 80.0].iter().enumerate() {
        let (rid, cid) = sh.cell_ids_at(r as u32, 0).unwrap();
        sh.set_value(rid, cid, rspreadsheet_model::CellValue::Number(*val));
    }
    let r0 = sh.rows.id_at(0).unwrap();
    let r3 = sh.rows.id_at(3).unwrap();
    let c0 = sh.cols.id_at(0).unwrap();
    let rule_id = RuleId(1);
    sh.conditional_formats.push(ConditionalFormatRule {
        id: rule_id,
        ranges: vec![StableRange {
            start_row: r0,
            start_col: c0,
            end_row: r3,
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
    let expected_guid = "{11111111-2222-3333-4444-555555555555}".to_string();
    sh.data_bar_exts.insert(
        rule_id,
        DataBarExt {
            x14_id: Some(expected_guid.clone()),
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
        },
    );
    wb.push_sheet(sh).unwrap();

    let seed_xlsx = write_xlsx_bytes(&wb, &EmptyFormulaSource).unwrap();
    let mut eng = WorkbookEngine::load_bytes_native(&seed_xlsx, true).unwrap();
    // Duplicate sheet triggers CRDT project_to_workbook (with collab) or direct sheet clone (--no-default-features).
    let dup_idx = eng.duplicate_sheet_native(0, NOW).unwrap();
    assert_eq!(dup_idx, 1);

    let saved = eng.save_xlsx_native().unwrap();
    let reloaded = read_xlsx_bytes(&saved, &LoadOptions::default()).unwrap().0;
    assert_eq!(reloaded.sheets.len(), 2);

    let s0_rule = reloaded.sheets[0].conditional_formats[0].id;
    let s0_ext = reloaded.sheets[0]
        .data_bar_exts
        .get(&s0_rule)
        .expect("sheet 0 must preserve x14:dataBar extension");
    assert_eq!(s0_ext.x14_id.as_deref(), Some(expected_guid.as_str()));
    assert!(!s0_ext.gradient);
    assert!(s0_ext.border);
    assert_eq!(s0_ext.negative_border_argb, Some(0xFF99_0000));
    assert_eq!(s0_ext.axis_argb, Some(0xFF22_2222));
    assert_eq!(s0_ext.axis_position, DataBarAxisPosition::Midpoint);
    assert_eq!(s0_ext.direction, DataBarDirection::LeftToRight);
    assert_eq!(s0_ext.min_length, 10);
    assert_eq!(s0_ext.max_length, 90);
    assert!(s0_ext.auto_min && s0_ext.auto_max);

    let s1_rule = reloaded.sheets[1].conditional_formats[0].id;
    let s1_ext = reloaded.sheets[1]
        .data_bar_exts
        .get(&s1_rule)
        .expect("duplicated sheet must preserve x14:dataBar extension");
    assert!(s1_ext.x14_id.is_some());
    assert_ne!(
        s1_ext.x14_id, s0_ext.x14_id,
        "duplicated sheet must receive a fresh unique x14 GUID"
    );
    assert!(!s1_ext.gradient);
    assert!(s1_ext.border);
    assert_eq!(s1_ext.negative_border_argb, Some(0xFF99_0000));
    assert_eq!(s1_ext.axis_argb, Some(0xFF22_2222));
    assert_eq!(s1_ext.axis_position, DataBarAxisPosition::Midpoint);
    assert_eq!(s1_ext.direction, DataBarDirection::LeftToRight);
    assert_eq!(s1_ext.min_length, 10);
    assert_eq!(s1_ext.max_length, 90);
    assert!(s1_ext.auto_min && s1_ext.auto_max);

    // Under collab, also verify join_room preserves x14:dataBar end-to-end.
    #[cfg(feature = "collab")]
    {
        let room_delta = eng.collab_export_delta_native(&[]).unwrap();
        let peer = WorkbookEngine::join_room_native("vi-VN", 7_100, &room_delta, NOW + 5.0).unwrap();
        let peer_saved = peer.save_xlsx_native().unwrap();
        let peer_wb = read_xlsx_bytes(&peer_saved, &LoadOptions::default()).unwrap().0;
        let peer_s0_rule = peer_wb.sheets[0].conditional_formats[0].id;
        let peer_s0_ext = peer_wb.sheets[0]
            .data_bar_exts
            .get(&peer_s0_rule)
            .expect("join_room peer must preserve x14:dataBar");
        assert_eq!(peer_s0_ext, s0_ext);
    }
}
