use std::env;
use std::fs;
use std::time::{SystemTime, UNIX_EPOCH};

use rspreadsheet::{
    BorderArea, BorderEdge, BorderStyle, CellData, CellError, DefinedName, HorizontalAlign,
    LocaleId, OpenOptions, Spreadsheet, SpreadsheetError, StylePatch, UnderlineStyle,
    VerticalAlign, VisualRect, WorkbookSession, format_hex_rgb, parse_cell_address,
    parse_hex_color, parse_range_address,
};

fn unique_temp_path(filename: &str) -> std::path::PathBuf {
    let nanos = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .map_or(0, |d| d.as_nanos());
    env::temp_dir().join(format!(
        "rspreadsheet_test_{}_{}_{}",
        std::process::id(),
        nanos,
        filename
    ))
}

#[test]
fn a1_address_parsing_and_formatting() {
    let c1 = parse_cell_address("Sheet1!B2").expect("valid cell address");
    assert_eq!(c1.sheet.as_deref(), Some("Sheet1"));
    assert_eq!((c1.row, c1.col), (1, 1));
    assert_eq!(c1.to_a1(), "Sheet1!B2");

    let c2 = parse_cell_address("'Kho hàng'!$C$10").expect("quoted Vietnamese sheet");
    assert_eq!(c2.sheet.as_deref(), Some("Kho hàng"));
    assert_eq!((c2.row, c2.col), (9, 2));
    assert_eq!(c2.to_a1(), "'Kho hàng'!C10");

    let c3 = parse_cell_address("'A''s!Book'!A1").expect("escaped apostrophe and bang");
    assert_eq!(c3.sheet.as_deref(), Some("A's!Book"));
    assert_eq!((c3.row, c3.col), (0, 0));

    let r1 = parse_range_address("Sheet1!D5:B2").expect("reversed range normalizes");
    assert_eq!(r1.sheet.as_deref(), Some("Sheet1"));
    assert_eq!(r1.rect, VisualRect::normalized(1, 1, 4, 3));
    assert_eq!(r1.to_a1(), "Sheet1!B2:D5");

    let r2 = parse_range_address("C3").expect("single cell as range");
    assert_eq!(r2.sheet, None);
    assert!(r2.rect.is_single_cell());
    assert_eq!(r2.to_a1(), "C3");

    for bad in ["", "!", "Sheet1!", "A0", "XFE1", "'unterminated!A1", "A1:"] {
        assert!(
            parse_cell_address(bad).is_err(),
            "expected invalid cell address for {bad:?}"
        );
    }
    assert!(parse_range_address("A1:Z0").is_err());
}

#[test]
fn typed_values_input_classification_and_locales() {
    let mut wb: WorkbookSession = Spreadsheet::with_locale(LocaleId::ViVn);

    wb.set_input_a1("Sheet1!A1", "1.234,5").expect("vi-VN number");
    wb.set_input_a1("Sheet1!A2", "12,5%").expect("vi-VN percent");
    wb.set_input_a1("Sheet1!A3", "0518431563")
        .expect("leading zero preserved as text");
    wb.set_input_a1("Sheet1!A4", "'=SUM(A1:A2)")
        .expect("leading apostrophe forces literal text");
    wb.set_input_a1("Sheet1!A5", "TRUE").expect("bool");
    wb.set_input_a1("Sheet1!A6", "#N/A").expect("error literal");
    wb.set_input_a1("Sheet1!A7", "25/12/2026").expect("vi-VN date");

    assert_eq!(wb.get_value_a1("Sheet1!A1").expect("A1"), CellData::Number(1234.5));
    assert_eq!(wb.get_formatted_a1("Sheet1!A1").expect("A1 fmt"), "1234,5");
    assert_eq!(wb.get_value_a1("Sheet1!A2").expect("A2"), CellData::Number(0.125));
    assert_eq!(wb.get_formatted_a1("Sheet1!A2").expect("A2 fmt"), "12,50%");
    assert_eq!(
        wb.get_value_a1("Sheet1!A3").expect("A3"),
        CellData::Text("0518431563".to_string())
    );
    assert_eq!(
        wb.get_value_a1("Sheet1!A4").expect("A4"),
        CellData::Text("=SUM(A1:A2)".to_string())
    );
    assert_eq!(wb.get_value_a1("Sheet1!A5").expect("A5"), CellData::Bool(true));
    assert_eq!(
        wb.get_value_a1("Sheet1!A6").expect("A6"),
        CellData::Error(CellError::NA)
    );
    assert_eq!(wb.get_formatted_a1("Sheet1!A7").expect("A7 fmt"), "25/12/2026");

    // Non-finite f64 converts cleanly to #NUM! without panicking.
    wb.set_value_a1("Sheet1!B1", f64::NAN).expect("NaN to #NUM!");
    assert_eq!(
        wb.get_value_a1("Sheet1!B1").expect("B1"),
        CellData::Error(CellError::Num)
    );

    // Localized formula `;` and invariant `,` both work in vi-VN.
    wb.set_formula_a1("Sheet1!C1", "=SUM(A1;10,5)")
        .expect("vi-VN semicolon formula");
    wb.set_formula_a1("Sheet1!C2", "=SUM(A1,10.5)")
        .expect("invariant comma fallback formula");
    assert_eq!(wb.get_value_a1("Sheet1!C1").expect("C1"), CellData::Number(1245.0));
    assert_eq!(wb.get_value_a1("Sheet1!C2").expect("C2"), CellData::Number(1245.0));

    // Switching to en-US updates formatted output cleanly.
    wb.set_locale(LocaleId::EnUs);
    assert_eq!(wb.get_formatted_a1("Sheet1!A1").expect("en-US fmt"), "1234.5");
}

#[test]
fn pause_and_resume_recalc_batch_matches_auto_recalc() {
    let mut batch = Spreadsheet::with_locale(LocaleId::EnUs);
    batch.pause_recalc();
    assert!(batch.is_recalc_paused());

    let n: u32 = 2_000;
    for r in 0..n {
        batch.set_value(0, r, 0, f64::from(r + 1)).expect("set A");
        batch
            .set_formula(0, r, 1, &format!("=A{}*2", r + 1))
            .expect("set B formula");
    }
    batch
        .set_formula(0, n, 1, &format!("=SUM(B1:B{n})"))
        .expect("set total");

    // While paused, formula cells have not yet evaluated.
    assert_eq!(batch.get_value(0, n, 1).expect("paused total"), CellData::Empty);

    let report = batch.resume_recalc();
    assert!(!batch.is_recalc_paused());
    assert!(report.evaluated_count > (n as usize));

    let expected_sum = f64::from(n) * f64::from(n + 1);
    assert_eq!(
        batch.get_value(0, n, 1).expect("computed total"),
        CellData::Number(expected_sum)
    );

    // Closure helper `with_paused_recalc` also evaluates on exit.
    let ((), report2) = batch.with_paused_recalc(|s| {
        s.set_value(0, 0, 0, 100.0).expect("update A1");
    });
    assert!(report2.evaluated_count >= 2);
    assert_eq!(
        batch.get_value(0, n, 1).expect("updated total"),
        CellData::Number(expected_sum + 198.0)
    );
}

#[test]
fn styles_and_all_ten_border_areas() {
    let mut wb = Spreadsheet::with_locale(LocaleId::EnUs);

    let patch = StylePatch::new()
        .with_font_family("Inter")
        .with_font_size(14.0)
        .with_bold(true)
        .with_italic(true)
        .with_underline(UnderlineStyle::Single)
        .with_strike(true)
        .with_fg_hex("#FFF")
        .expect("3-digit hex")
        .with_bg_hex("#1F4E79")
        .expect("6-digit hex")
        .with_h_align(HorizontalAlign::Center)
        .with_v_align(VerticalAlign::Top)
        .with_wrap_text(true)
        .with_indent(2)
        .with_number_format("#,##0.00");

    wb.set_value_a1("Sheet1!A1", 12345.6).expect("value");
    wb.set_range_style_a1("Sheet1!A1:B2", &patch).expect("style");

    let st = wb.get_style_a1("Sheet1!A1").expect("get style");
    assert_eq!(st.font_family.as_deref(), Some("Inter"));
    assert_eq!(st.font_size_pt, 14.0);
    assert!(st.bold && st.italic && st.strike && st.wrap_text);
    assert_eq!(st.underline, UnderlineStyle::Single);
    assert_eq!(st.fg_argb, Some(0xFFFF_FFFF));
    assert_eq!(st.bg_argb, Some(0xFF1F_4E79));
    assert_eq!(format_hex_rgb(0xFF1F_4E79), "#1F4E79");
    assert_eq!(st.h_align, HorizontalAlign::Center);
    assert_eq!(st.v_align, VerticalAlign::Top);
    assert_eq!(st.indent, 2);
    assert_eq!(wb.get_formatted_a1("Sheet1!A1").expect("fmt"), "12,345.60");

    let thin = BorderEdge::new(BorderStyle::Thin, Some(parse_hex_color("#000000").expect("hex")));
    let thick = BorderEdge::new(BorderStyle::Thick, Some(0xFFAA_0000));

    // Outer on 3x3 A1:C3: center B2 must have no edges, corners have 2 edges.
    wb.set_range_border_a1("Sheet1!A1:C3", BorderArea::Outer, thick)
        .expect("outer");
    assert_eq!(wb.get_style_a1("A1").expect("A1").borders.top, thick);
    assert_eq!(wb.get_style_a1("A1").expect("A1").borders.left, thick);
    assert!(wb.get_style_a1("A1").expect("A1").borders.bottom.is_none());
    assert!(wb.get_style_a1("B2").expect("B2").borders.is_empty());
    assert_eq!(wb.get_style_a1("C3").expect("C3").borders.bottom, thick);
    assert_eq!(wb.get_style_a1("C3").expect("C3").borders.right, thick);

    // Inner on A1:C3 sets all 4 edges on B2, preserves Outer on A1 top/left.
    wb.set_range_border_a1("Sheet1!A1:C3", BorderArea::Inner, thin)
        .expect("inner");
    let b2 = wb.get_style_a1("B2").expect("B2").borders;
    assert_eq!((b2.top, b2.right, b2.bottom, b2.left), (thin, thin, thin, thin));
    assert_eq!(wb.get_style_a1("A1").expect("A1").borders.top, thick);
    assert_eq!(wb.get_style_a1("A1").expect("A1").borders.bottom, thin);

    // None clears everything on A1:C3.
    wb.set_range_border_a1("Sheet1!A1:C3", BorderArea::None, thin)
        .expect("none");
    assert!(wb.get_style_a1("A1").expect("A1").borders.is_empty());
    assert!(wb.get_style_a1("B2").expect("B2").borders.is_empty());

    // CenterH, CenterV, Top, Bottom, Left, Right, All
    wb.set_range_border_a1("Sheet1!A1:B2", BorderArea::CenterH, thin)
        .expect("centerH");
    assert_eq!(wb.get_style_a1("A1").expect("A1").borders.bottom, thin);
    assert_eq!(wb.get_style_a1("A2").expect("A2").borders.top, thin);
    assert!(wb.get_style_a1("A1").expect("A1").borders.right.is_none());

    wb.set_range_border_a1("Sheet1!A1:B2", BorderArea::CenterV, thick)
        .expect("centerV");
    assert_eq!(wb.get_style_a1("A1").expect("A1").borders.right, thick);
    assert_eq!(wb.get_style_a1("B1").expect("B1").borders.left, thick);

    wb.set_range_border_a1("Sheet1!D1:E2", BorderArea::Top, thin).expect("top");
    wb.set_range_border_a1("Sheet1!D1:E2", BorderArea::Bottom, thin).expect("bottom");
    wb.set_range_border_a1("Sheet1!D1:E2", BorderArea::Left, thin).expect("left");
    wb.set_range_border_a1("Sheet1!D1:E2", BorderArea::Right, thin).expect("right");
    assert_eq!(wb.get_style_a1("D1").expect("D1").borders.top, thin);
    assert_eq!(wb.get_style_a1("D1").expect("D1").borders.left, thin);
    assert_eq!(wb.get_style_a1("E2").expect("E2").borders.bottom, thin);
    assert_eq!(wb.get_style_a1("E2").expect("E2").borders.right, thin);

    wb.set_range_border_a1("Sheet1!F1:F2", BorderArea::All, thin).expect("all");
    assert_eq!(wb.get_style_a1("F1").expect("F1").borders.bottom, thin);
    assert_eq!(wb.get_style_a1("F2").expect("F2").borders.top, thin);

    // Invalid hex and oversized ranges fail gracefully with typed errors.
    assert!(matches!(
        parse_hex_color("not-a-color"),
        Err(SpreadsheetError::InvalidColor(_))
    ));
    assert!(matches!(
        wb.set_range_style_a1("Sheet1!A1:XFD1048576", &StylePatch::new().with_bold(true)),
        Err(SpreadsheetError::RangeTooLarge { .. })
    ));
}

#[test]
fn sheet_management_structural_edits_and_errors() {
    let mut wb = Spreadsheet::with_locale(LocaleId::EnUs);
    assert_eq!(wb.sheet_names(), vec!["Sheet1"]);

    // Cannot delete last visible sheet.
    assert!(wb.delete_sheet(0).is_err());

    let idx = wb.add_sheet("Kho hàng").expect("add sheet");
    assert_eq!(idx, 1);
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "Kho hàng"]);

    // Duplicate sheet name (case-insensitive) fails.
    assert!(wb.add_sheet("KHO HÀNG").is_err());

    wb.set_value_a1("'Kho hàng'!A1", 40.0).expect("set data");
    wb.set_value_a1("'Kho hàng'!A2", 60.0).expect("set data");
    wb.set_formula_a1("Sheet1!A1", "=SUM('Kho hàng'!A1:A2)")
        .expect("cross-sheet formula");
    assert_eq!(wb.get_value_a1("Sheet1!A1").expect("sum"), CellData::Number(100.0));

    // Rename keeps formula intact and live!
    wb.rename_sheet(1, "Bán hàng").expect("rename");
    assert_eq!(wb.sheet_names(), vec!["Sheet1", "Bán hàng"]);
    wb.set_value_a1("'Bán hàng'!A2", 80.0).expect("edit after rename");
    assert_eq!(wb.get_value_a1("Sheet1!A1").expect("updated sum"), CellData::Number(120.0));

    // Insert row above A2 shifts A1:A2 to A1:A3!
    wb.insert_rows(1, 1, 1).expect("insert row");
    wb.set_value_a1("'Bán hàng'!A2", 30.0).expect("fill inserted row");
    assert_eq!(wb.get_value_a1("Sheet1!A1").expect("shifted sum"), CellData::Number(150.0));

    // Delete referenced sheet causes formula to evaluate to #REF! and appear in find_errors().
    wb.delete_sheet(1).expect("delete sheet");
    assert_eq!(wb.sheet_names(), vec!["Sheet1"]);
    assert_eq!(
        wb.get_value_a1("Sheet1!A1").expect("ref error"),
        CellData::Error(CellError::Ref)
    );
    let errors = wb.find_errors();
    assert_eq!(errors.len(), 1);
    assert_eq!(errors[0].address, "Sheet1!A1");
    assert_eq!(errors[0].error, CellError::Ref);
}

#[test]
fn xlsx_and_csv_round_trip_with_formulas_styles_and_spills() {
    let mut wb = Spreadsheet::with_locale(LocaleId::ViVn);
    wb.add_sheet("Báo cáo").expect("add sheet");
    wb.set_defined_name(DefinedName::new("VAT_RATE", None, "0.1"));

    wb.set_value_a1("'Báo cáo'!A1", "Sản phẩm").expect("header");
    wb.set_value_a1("'Báo cáo'!B1", "Thành tiền").expect("header");
    wb.set_value_a1("'Báo cáo'!A2", "Máy in").expect("item");
    wb.set_value_a1("'Báo cáo'!B2", 2_500_000.0).expect("price");
    wb.set_value_a1("'Báo cáo'!A3", "Màn hình").expect("item");
    wb.set_value_a1("'Báo cáo'!B3", 4_500_000.0).expect("price");
    wb.set_formula_a1("'Báo cáo'!B4", "=SUM(B2:B3)*(1+VAT_RATE)")
        .expect("vat formula");
    wb.set_formula_a1("Sheet1!A1", "=SEQUENCE(3,1,10,5)")
        .expect("dynamic array spill");

    let money_style = StylePatch::new()
        .with_bold(true)
        .with_number_format_preset("currency", LocaleId::ViVn);
    wb.set_range_style_a1("'Báo cáo'!B4", &money_style).expect("style");
    wb.set_range_border_a1(
        "'Báo cáo'!A1:B4",
        BorderArea::All,
        BorderEdge::new(BorderStyle::Thin, Some(0xFF33_3333)),
    )
    .expect("border");
    wb.merge_cells_a1("Sheet1!C1:D1").expect("merge");
    wb.set_row_height(1, 0, 36).expect("row height");
    wb.set_col_width(1, 1, 160).expect("col width");

    let total_val = wb
        .get_value_a1("'Báo cáo'!B4")
        .expect("total")
        .as_number()
        .expect("numeric total");
    assert!((total_val - 7_700_000.0).abs() < 1e-6);
    assert_eq!(wb.get_formatted_a1("'Báo cáo'!B4").expect("fmt"), "7.700.000 ₫");
    assert_eq!(wb.get_value_a1("Sheet1!A3").expect("spill A3"), CellData::Number(20.0));

    // File path round-trip via temp file
    let tmp_xlsx = unique_temp_path("roundtrip.xlsx");
    wb.save_xlsx(&tmp_xlsx).expect("save xlsx");

    let mut reloaded = Spreadsheet::open_file_with_options(
        &tmp_xlsx,
        &OpenOptions::with_locale(LocaleId::ViVn).with_recalculate_on_load(false),
    )
    .expect("open xlsx");
    let _ = fs::remove_file(&tmp_xlsx);

    assert_eq!(reloaded.sheet_names(), vec!["Sheet1", "Báo cáo"]);
    let reloaded_total = reloaded
        .get_value_a1("'Báo cáo'!B4")
        .expect("cached total")
        .as_number()
        .expect("numeric cached total");
    assert!((reloaded_total - 7_700_000.0).abs() < 1e-6);
    assert!(reloaded.get_style_a1("'Báo cáo'!B4").expect("bold").bold);
    assert_eq!(
        reloaded.get_style_a1("'Báo cáo'!A1").expect("border").borders.top.style,
        BorderStyle::Thin
    );
    assert_eq!(
        reloaded.get_value_a1("Sheet1!A3").expect("cached spill"),
        CellData::Number(20.0)
    );

    // Mutate input after reload -> dynamic array and VAT formula both recalculate cleanly!
    reloaded
        .set_value_a1("'Báo cáo'!B2", 3_500_000.0)
        .expect("update B2");
    let recalc_total = reloaded
        .get_value_a1("'Báo cáo'!B4")
        .expect("recalc total")
        .as_number()
        .expect("numeric recalc total");
    assert!((recalc_total - 8_800_000.0).abs() < 1e-6);
    assert!(!reloaded.save_warnings().has_warnings());

    let summary = reloaded.summary();
    assert_eq!(summary.sheet_count, 2);
    assert_eq!(summary.total_error_cells, 0);
    assert_eq!(summary.total_formula_cells, 2);

    // CSV export & reload round-trip
    let csv_bytes = reloaded.to_csv_bytes(1, b',', true).expect("csv bytes");
    let from_csv = Spreadsheet::from_csv_bytes(&csv_bytes).expect("load csv");
    assert_eq!(
        from_csv.get_value(0, 0, 0).expect("csv A1"),
        CellData::Text("Sản phẩm".to_string())
    );
}

#[test]
fn b10_atomic_save_xlsx_and_csv_preserve_existing_file_on_lock_and_support_hidden_and_long_names() {
    let dir = unique_temp_path("b10_atomic_dir");
    fs::create_dir_all(&dir).expect("create temp dir");

    let mut wb1 = Spreadsheet::with_locale(LocaleId::EnUs);
    wb1.set_value_a1("Sheet1!A1", "INITIAL-SAFE-VERSION")
        .expect("set A1");
    let initial_xlsx_bytes = wb1.to_xlsx_bytes().expect("to_xlsx_bytes");

    let mut wb2 = Spreadsheet::with_locale(LocaleId::EnUs);
    wb2.set_value_a1("Sheet1!A1", "UPDATED-ATOMIC-VERSION")
        .expect("set updated A1");

    // 1. Long filename near NTFS 255-char component ceiling + missing nested parent dir auto-created
    let long_name = format!("{}_report.xlsx", "a".repeat(200));
    let long_target = dir.join("nested").join(&long_name);
    wb1.save_xlsx(&long_target).expect("save long target");
    wb2.save_xlsx(&long_target).expect("overwrite long target");
    let reloaded_long = Spreadsheet::from_xlsx_file(&long_target).expect("reload long target");
    assert_eq!(
        reloaded_long.get_value_a1("Sheet1!A1").expect("A1"),
        CellData::Text("UPDATED-ATOMIC-VERSION".to_string())
    );

    // 2. Hidden destination file on Windows: direct `fs::write` fails with ERROR_ACCESS_DENIED (5),
    //    whereas atomic sibling write + rename succeeds AND preserves FILE_ATTRIBUTE_HIDDEN.
    let hidden_xlsx = dir.join("hidden_budget.xlsx");
    let hidden_csv = dir.join("hidden_budget.csv");
    fs::write(&hidden_xlsx, &initial_xlsx_bytes).expect("seed hidden xlsx");
    fs::write(&hidden_csv, b"col\nold\n").expect("seed hidden csv");

    let obs_xlsx = dir.join("observer_old.xlsx");
    let obs_csv = dir.join("observer_old.csv");
    fs::hard_link(&hidden_xlsx, &obs_xlsx).expect("hard_link xlsx");
    fs::hard_link(&hidden_csv, &obs_csv).expect("hard_link csv");

    #[cfg(windows)]
    {
        use std::os::windows::fs::MetadataExt;
        use std::process::Command;
        const FILE_ATTRIBUTE_HIDDEN: u32 = 0x2;

        let st1 = Command::new("attrib")
            .args(["+H", hidden_xlsx.to_str().expect("utf8 path")])
            .status()
            .expect("attrib +H xlsx");
        assert!(st1.success());
        let st2 = Command::new("attrib")
            .args(["+H", hidden_csv.to_str().expect("utf8 path")])
            .status()
            .expect("attrib +H csv");
        assert!(st2.success());

        wb2.save_xlsx(&hidden_xlsx)
            .expect("atomic save_xlsx over hidden target must succeed");
        wb2.save_csv(0, &hidden_csv, b',', false)
            .expect("atomic save_csv over hidden target must succeed");

        let xlsx_attrs = fs::metadata(&hidden_xlsx)
            .expect("stat hidden xlsx")
            .file_attributes();
        assert_ne!(
            xlsx_attrs & FILE_ATTRIBUTE_HIDDEN,
            0,
            "atomic save_xlsx must preserve FILE_ATTRIBUTE_HIDDEN (attrs={xlsx_attrs:#x})"
        );
        let csv_attrs = fs::metadata(&hidden_csv)
            .expect("stat hidden csv")
            .file_attributes();
        assert_ne!(
            csv_attrs & FILE_ATTRIBUTE_HIDDEN,
            0,
            "atomic save_csv must preserve FILE_ATTRIBUTE_HIDDEN (attrs={csv_attrs:#x})"
        );

        // Normal (non-hidden) target must NOT become hidden!
        let normal_attrs = fs::metadata(&long_target)
            .expect("stat normal xlsx")
            .file_attributes();
        assert_eq!(
            normal_attrs & FILE_ATTRIBUTE_HIDDEN,
            0,
            "normal target file must NOT become hidden after atomic save"
        );
    }
    #[cfg(not(windows))]
    {
        wb2.save_xlsx(&hidden_xlsx).expect("atomic save_xlsx");
        wb2.save_csv(0, &hidden_csv, b',', false)
            .expect("atomic save_csv");
    }

    let reloaded_hidden = Spreadsheet::from_xlsx_file(&hidden_xlsx).expect("reload hidden xlsx");
    assert_eq!(
        reloaded_hidden.get_value_a1("Sheet1!A1").expect("A1"),
        CellData::Text("UPDATED-ATOMIC-VERSION".to_string())
    );
    assert!(
        fs::read_to_string(&hidden_csv)
            .expect("read hidden csv")
            .contains("UPDATED-ATOMIC-VERSION")
    );
    assert_eq!(
        fs::read(&obs_xlsx).expect("read obs_xlsx"),
        initial_xlsx_bytes,
        "save_xlsx must replace via new sibling inode instead of truncating existing file in-place"
    );
    assert_eq!(
        fs::read(&obs_csv).expect("read obs_csv"),
        b"col\nold\n",
        "save_csv must replace via new sibling inode instead of truncating existing file in-place"
    );

    // 3. Exclusive lock on existing destination file on Windows: save fails cleanly, original
    //    bytes stay 100% intact, and zero temporary sibling files leak in `dir`!
    #[cfg(windows)]
    {
        use std::os::windows::fs::OpenOptionsExt;
        let locked_dir = dir.join("locked");
        fs::create_dir_all(&locked_dir).expect("create locked_dir");
        let locked_xlsx = locked_dir.join("locked.xlsx");
        fs::write(&locked_xlsx, &initial_xlsx_bytes).expect("seed locked xlsx");

        {
            let _exclusive_guard = fs::OpenOptions::new()
                .read(true)
                .write(true)
                .share_mode(0)
                .open(&locked_xlsx)
                .expect("acquire exclusive lock");
            let err = wb2.save_xlsx(&locked_xlsx);
            assert!(err.is_err(), "save_xlsx onto exclusively locked target must fail");
        }

        assert_eq!(
            fs::read(&locked_xlsx).expect("read locked xlsx after failed save"),
            initial_xlsx_bytes,
            "original file bytes must remain 100% intact when atomic replace fails"
        );
        let entries: Vec<_> = fs::read_dir(&locked_dir)
            .expect("read locked_dir")
            .filter_map(Result::ok)
            .map(|e| e.file_name().to_string_lossy().into_owned())
            .collect();
        assert_eq!(
            entries,
            vec!["locked.xlsx".to_string()],
            "failed atomic save must remove temporary sibling file: {entries:?}"
        );
    }

    let _ = fs::remove_dir_all(&dir);
}
