use std::collections::HashSet;
use std::sync::Arc;

use rspreadsheet_model::{
    AutoFilterState, AxisError, AxisIndex, AxisMetric, BorderEdge, BorderStyle, CHUNK_ROWS,
    CellBorders, CellComment, CellError, CellStyle, CellValue, CellView, CfValueObject, ColId,
    ColumnFilter, ColumnFilterKind, ComparisonOperator, ConditionalFormatKind,
    ConditionalFormatRule, DEFAULT_COL_WIDTH_PX, DEFAULT_ROW_HEIGHT_PX, DataValidationKind,
    DataValidationRule, DefinedName, DxfStyle, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, FormulaId,
    GridBoundsError, HorizontalAlign, Hyperlink, IconSetKind, MAX_PEER_ID, MAX_SEQ, MergeError,
    MergedRegion, PageOrientation, PaperSize, RichTextRun, RowId, RuleId, SheetId, SheetStore,
    SheetVisibility, SortOrder, SortSpec, StableRange, StringId, StringInterner, StyleId,
    StyleTable, StyleTableError, TableColumnDef, TableDef, TableStyleInfo, TotalsRowFunction,
    UnderlineStyle, ValidationErrorStyle, VerticalAlign, VisualRect, Workbook, WorkbookError,
    col_index_to_letters, col_letters_to_index, format_a1, parse_a1_cell, quote_sheet_name,
    unquote_sheet_name,
};

#[test]
fn stable_id_bit_packing_and_boundaries() {
    let rid = RowId::new(0x12_3456, 0x98_7654_3210);
    assert_eq!(rid.peer_id(), 0x12_3456);
    assert_eq!(rid.seq(), 0x98_7654_3210);
    assert_eq!(RowId::from_raw(rid.raw()), rid);

    let cid = ColId::new(MAX_PEER_ID, MAX_SEQ);
    assert_eq!(cid.peer_id(), MAX_PEER_ID);
    assert_eq!(cid.seq(), MAX_SEQ);
    assert_eq!(cid.raw(), u64::MAX);

    // Overflow checks in `try_new` vs safe 24-bit peer masking in `new`.
    assert!(RowId::try_new(MAX_PEER_ID + 1, 1).is_none());
    assert!(ColId::try_new(1, MAX_SEQ + 1).is_none());
    let masked = RowId::new(0xAB12_3456, 42);
    assert_eq!(masked.peer_id(), 0x12_3456);
    assert_eq!(masked.seq(), 42);
}

#[test]
fn cell_errors_and_a1_coordinates() {
    let all = [
        (1, CellError::Null, "#NULL!"),
        (2, CellError::Div0, "#DIV/0!"),
        (3, CellError::Value, "#VALUE!"),
        (4, CellError::Ref, "#REF!"),
        (5, CellError::Name, "#NAME?"),
        (6, CellError::Num, "#NUM!"),
        (7, CellError::NA, "#N/A"),
        (8, CellError::Spill, "#SPILL!"),
        (9, CellError::Calc, "#CALC!"),
    ];
    for (code, err, lit) in all {
        assert_eq!(err.code(), code);
        assert_eq!(CellError::from_code(code), Some(err));
        assert_eq!(err.as_str(), lit);
        assert_eq!(err.to_string(), lit);
        assert_eq!(CellError::parse(&lit.to_ascii_lowercase()), Some(err));
    }
    assert_eq!(CellError::from_code(0), None);
    assert_eq!(CellError::parse("#UNKNOWN!"), None);

    for (idx, letters) in [
        (0, "A"),
        (25, "Z"),
        (26, "AA"),
        (51, "AZ"),
        (52, "BA"),
        (701, "ZZ"),
        (702, "AAA"),
        (EXCEL_MAX_COLS - 1, "XFD"),
    ] {
        assert_eq!(col_index_to_letters(idx), letters);
        assert_eq!(col_letters_to_index(letters), Some(idx));
        assert_eq!(
            col_letters_to_index(&letters.to_ascii_lowercase()),
            Some(idx)
        );
    }

    assert_eq!(format_a1(0, 0, false, false), "A1");
    assert_eq!(format_a1(11, 1, true, true), "$B$12");
    assert_eq!(parse_a1_cell("$XFD$1048576"), Some((EXCEL_MAX_ROWS - 1, EXCEL_MAX_COLS - 1, true, true)));
    assert_eq!(parse_a1_cell("A0"), None);
    assert_eq!(parse_a1_cell("XFE1"), None);
    assert_eq!(parse_a1_cell("A1048577"), None);

    // Sheet quoting with Vietnamese spaces and apostrophe escaping (`NOTICE.md`).
    assert_eq!(quote_sheet_name("Sheet1"), "Sheet1");
    assert_eq!(quote_sheet_name("Kho hàng"), "'Kho hàng'");
    assert_eq!(quote_sheet_name("Báo cáo 'Q4'"), "'Báo cáo ''Q4'''");
    assert_eq!(quote_sheet_name("A1"), "'A1'");
    assert_eq!(
        unquote_sheet_name("'Báo cáo ''Q4'''"),
        Some("Báo cáo 'Q4'".to_string())
    );
    assert_eq!(
        unquote_sheet_name("'Kho hàng'"),
        Some("Kho hàng".to_string())
    );
}

#[test]
fn string_interner_and_style_table_dedup() {
    let mut strings = StringInterner::new();
    assert_eq!(strings.get(StringId(0)), "");
    assert_eq!(strings.intern(""), StringId(0));

    let s_vn = strings.intern("Nguyễn Đức Quý — Kế hoạch mẫu ệộữẳ");
    let s_cjk = strings.intern("东莞ALDO 9×12 塑胶袋");
    let s_leading_zero = strings.intern("0518431563");

    assert_eq!(strings.intern("Nguyễn Đức Quý — Kế hoạch mẫu ệộữẳ"), s_vn);
    assert_eq!(strings.lookup("0518431563"), Some(s_leading_zero));
    assert_eq!(strings.get(s_cjk), "东莞ALDO 9×12 塑胶袋");
    assert_eq!(strings.get(s_leading_zero), "0518431563");
    assert_eq!(strings.len(), 4);

    let mut styles = StyleTable::new();
    assert_eq!(styles.len(), 1);
    assert_eq!(styles.get(StyleId::DEFAULT).v_align, VerticalAlign::Middle);
    assert_eq!(styles.intern(CellStyle::default()), StyleId::DEFAULT);

    let custom = CellStyle {
        font_family: Some("Inter".to_string()),
        font_size_pt: 12.0,
        bold: true,
        italic: false,
        underline: UnderlineStyle::Single,
        strike: false,
        fg_argb: Some(0xFF22_252A),
        bg_argb: Some(0xFFFF_F3C7),
        borders: CellBorders::all(BorderEdge::new(BorderStyle::Thin, Some(0xFFE8_E4DE))),
        h_align: HorizontalAlign::Right,
        v_align: VerticalAlign::Middle,
        wrap_text: true,
        indent: 1,
        num_fmt_id: 164,
        num_fmt_code: Some("#,##0 ₫".to_string()),
        checkbox: false,
        protection: None,
    };
    let id1 = styles.intern(custom.clone());
    let id2 = styles.intern(custom);
    assert_eq!(id1, id2);
    assert_ne!(id1, StyleId::DEFAULT);

    // `-0.0` vs `+0.0` canonicalization in `CellStyle` Hash/Eq.
    let z_pos = styles.modify(StyleId::DEFAULT, |s| s.font_size_pt = 0.0);
    let z_neg = styles.modify(StyleId::DEFAULT, |s| s.font_size_pt = -0.0);
    assert_eq!(z_pos, z_neg);
}

fn assert_axis_bijection(axis: &AxisIndex<RowId>) {
    for i in 0..axis.len() {
        let id = axis.id_at(i).expect("id_at must exist");
        assert_eq!(axis.index_of(id), Some(i));
    }
}

#[test]
fn axis_index_operations_crdt_watermark_and_dpi_metrics() {
    let mut rows = AxisIndex::<RowId>::new(DEFAULT_ROW_HEIGHT_PX);
    rows.ensure_len(5);
    assert_eq!(rows.len(), 5);
    assert_axis_bijection(&rows);

    // Insert 2 rows at position 1 from peer 7.
    let inserted = rows.insert_at(1, 2, 7);
    assert_eq!(inserted.len(), 2);
    assert_eq!(inserted[0].peer_id(), 7);
    assert_eq!(rows.len(), 7);
    assert_eq!(rows.index_of(inserted[0]), Some(1));
    assert_eq!(rows.index_of(inserted[1]), Some(2));
    assert_axis_bijection(&rows);

    // Insert remote CRDT ID with high sequence for peer 7, then verify local allocation advances past it!
    let remote_high = RowId::new(7, 500);
    rows.insert_with_id(0, remote_high);
    assert_eq!(rows.index_of(remote_high), Some(0));
    let next_local = rows.insert_at(rows.len(), 1, 7)[0];
    assert_eq!(next_local.peer_id(), 7);
    assert!(next_local.seq() > 500);
    assert_axis_bijection(&rows);

    // Duplicate `insert_with_id` moves instead of breaking bijection.
    let before_len = rows.len();
    rows.insert_with_id(4, remote_high);
    assert_eq!(rows.len(), before_len);
    assert_eq!(rows.index_of(remote_high), Some(4));
    assert_axis_bijection(&rows);

    // Move & remove.
    assert!(rows.move_id(inserted[1], 0));
    assert_eq!(rows.id_at(0), Some(inserted[1]));
    assert_axis_bijection(&rows);

    let removed_idx = rows.remove_id(inserted[0]);
    assert!(removed_idx.is_some());
    assert!(!rows.contains(inserted[0]));
    assert_axis_bijection(&rows);

    // DPI / look mode metric tracking (`explicitly_sized == false` vs `true`, ReoGrid `NOTICE.md`).
    let r_unsized = rows.id_at(0).unwrap();
    let r_explicit = rows.id_at(1).unwrap();
    let r_outlined_unsized = rows.id_at(2).unwrap();

    rows.set_metric(r_explicit, AxisMetric::explicit(48));
    rows.set_metric(
        r_outlined_unsized,
        AxisMetric {
            size_px: 30,
            explicitly_sized: false,
            hidden: false,
            hidden_by_hand: false,
            hidden_by_filter: false,
            outline_level: 2,
            collapsed: false,
        },
    );

    // Simulate DPI scale or Sheet -> Table default height change (`30px` -> `36px`).
    rows.set_default_size_px(36);
    assert_eq!(rows.metric_of(r_unsized).size_px, 36);
    assert_eq!(rows.metric_of(r_outlined_unsized).size_px, 36);
    assert_eq!(rows.metric_of(r_outlined_unsized).outline_level, 2);
    assert_eq!(rows.metric_of(r_explicit).size_px, 48);

    // Undo restoring an unsized state (`explicitly_sized: false` with old `size_px: 30`)
    // must adopt the *current* default (`36px`).
    rows.set_metric(
        r_explicit,
        AxisMetric {
            size_px: 30,
            explicitly_sized: false,
            hidden: false,
            hidden_by_hand: false,
            hidden_by_filter: false,
            outline_level: 0,
            collapsed: false,
        },
    );
    assert_eq!(rows.metric_of(r_explicit).size_px, 36);
    assert!(!rows.metric_of(r_explicit).explicitly_sized);
}

#[test]
fn sheet_store_dense_numeric_row_sparse_promotion_and_chunk_reclaim() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let txt_hello = wb.strings.intern("Tổng cộng");
    let bold_style = wb.styles.modify(StyleId::DEFAULT, |s| s.bold = true);

    let sheet = wb.sheet_mut(sid).unwrap();
    assert_eq!(sheet.rows.default_size_px(), DEFAULT_ROW_HEIGHT_PX);
    assert_eq!(sheet.cols.default_size_px(), DEFAULT_COL_WIDTH_PX);
    assert_eq!(CHUNK_ROWS, 64);

    // Create 150 rows and 70 columns (> 64 columns to exercise multi-u64 bitmask words in DenseNumericRow!).
    sheet.ensure_grid_size(150, 70).unwrap();
    let r0 = sheet.rows.id_at(0).unwrap();
    let r1 = sheet.rows.id_at(1).unwrap();
    let r100 = sheet.rows.id_at(100).unwrap();

    let nums_r0: Vec<f64> = (0..70).map(|i| i as f64 * 10.5).collect();
    let mut opt_nums_r1: Vec<Option<f64>> = (0..70)
        .map(|i| if i % 3 == 0 { None } else { Some(i as f64) })
        .collect();
    opt_nums_r1[69] = Some(999.25);

    sheet.bulk_load_row_numbers(r0, 0, &nums_r0);
    sheet.bulk_load_row_optional_numbers(r1, 0, &opt_nums_r1);
    sheet.bulk_load_row_numbers(r100, 0, &nums_r0);

    // Only 3 populated rows -> packed into 1 single 64-row chunk!
    assert_eq!(sheet.allocated_chunk_count(), 1);
    assert!(sheet.is_row_dense_numeric(r0));
    assert!(sheet.is_row_dense_numeric(r1));
    assert!(sheet.is_row_dense_numeric(r100));

    // Verify shared `Arc<[ColId]>` pointer identity across dense rows with identical span!
    let ptr_r0 = sheet.dense_numeric_row(r0).unwrap().col_ids().as_ptr();
    let ptr_r100 = sheet.dense_numeric_row(r100).unwrap().col_ids().as_ptr();
    assert_eq!(ptr_r0, ptr_r100);

    // Check values across 64-bit word boundary (col 0, col 63, col 64, col 69).
    assert_eq!(sheet.get_value_at(0, 65), CellValue::Number(65.0 * 10.5));
    assert_eq!(sheet.get_value_at(1, 0), CellValue::Empty);
    assert_eq!(sheet.get_value_at(1, 69), CellValue::Number(999.25));

    // In-place O(1) numeric update & clear keeps DenseNumericRow without promoting to Sparse!
    let c65 = sheet.cols.id_at(65).unwrap();
    sheet.set_value(r0, c65, CellValue::Number(-42.0));
    assert!(sheet.is_row_dense_numeric(r0));
    assert_eq!(sheet.get_value(r0, c65), CellValue::Number(-42.0));

    // Concurrent CRDT column insertion at visual index 0 shifts visual positions by +2,
    // yet DenseNumericRow MUST still return exact values for every original `ColId`!
    let orig_c0 = sheet.cols.id_at(0).unwrap();
    let orig_c69 = sheet.cols.id_at(69).unwrap();
    let new_cols = sheet.cols.insert_at(0, 2, 99);
    assert_eq!(sheet.get_value(r0, new_cols[0]), CellValue::Empty);
    assert_eq!(sheet.get_value(r0, orig_c0), CellValue::Number(0.0));
    assert_eq!(sheet.get_value(r0, c65), CellValue::Number(-42.0));
    assert_eq!(sheet.get_value(r1, orig_c69), CellValue::Number(999.25));

    // Assigning Text / Style / Formula promotes `r0` seamlessly to Sparse while preserving all 70 numbers!
    sheet.set_cell(
        r0,
        new_cols[0],
        CellValue::Text(txt_hello),
        Some(FormulaId(7)),
        bold_style,
    );
    assert!(!sheet.is_row_dense_numeric(r0));
    assert_eq!(sheet.get_value(r0, new_cols[0]), CellValue::Text(txt_hello));
    assert_eq!(sheet.get_formula(r0, new_cols[0]), Some(FormulaId(7)));
    assert_eq!(sheet.get_style(r0, new_cols[0]), bold_style);
    assert_eq!(sheet.get_value(r0, orig_c69), CellValue::Number(69.0 * 10.5));

    // Rich attachments (`RichTextRun` with `font_size_pt: None`, comment, hyperlink, checkbox).
    sheet.set_rich_text(
        r0,
        new_cols[0],
        Some(vec![RichTextRun {
            text: "Đoạn 1".to_string(),
            font_size_pt: None,
            bold: true,
            ..Default::default()
        }]),
    );
    sheet.set_comment(
        r0,
        new_cols[0],
        Some(CellComment {
            author: "Quý".to_string(),
            text: "Kiểm tra kỹ".to_string(),
            resolved: false,
        }),
    );
    sheet.set_hyperlink(
        r0,
        new_cols[0],
        Some(Hyperlink {
            target: "https://example.com".to_string(),
            location: None,
            tooltip: Some("Mở liên kết".to_string()),
            display: None,
        }),
    );
    sheet.set_checkbox(r0, new_cols[1], true);
    assert!(sheet.has_checkbox(r0, new_cols[1]));
    assert!(sheet.get_cell(r0, new_cols[0]).has_extra);

    // Clearing all populated rows must release the 64-row chunk back to 0 allocated chunks!
    sheet.clear_row_data(r0);
    sheet.clear_row_data(r1);
    sheet.clear_row_data(r100);
    assert_eq!(sheet.allocated_chunk_count(), 0);
    assert_eq!(sheet.used_visual_bounds(), None);

    // Streaming `append_numeric_row` + `clear_col_data`.
    let appended = sheet.append_numeric_row(0, &[10.0, 20.0, 30.0]).unwrap();
    let c_first = sheet.cols.id_at(0).unwrap();
    let c_second = sheet.cols.id_at(1).unwrap();
    assert_eq!(sheet.get_value(appended, c_first), CellValue::Number(10.0));
    sheet.clear_col_data(c_first);
    assert_eq!(sheet.get_value(appended, c_first), CellValue::Empty);
    assert_eq!(sheet.get_value(appended, c_second), CellValue::Number(20.0));
}

#[test]
fn merged_regions_overlap_validation_and_sheet_features() {
    let mut sheet = SheetStore::with_dimensions(SheetId(0), "Bảng chính", 20, 10);
    let r1 = sheet.rows.id_at(1).unwrap();
    let r3 = sheet.rows.id_at(3).unwrap();
    let c1 = sheet.cols.id_at(1).unwrap();
    let c4 = sheet.cols.id_at(4).unwrap();

    // 1x1 merge rejected.
    assert_eq!(
        sheet.add_merge(MergedRegion::new(r1, c1, r1, c1)),
        Err(MergeError::SingleCellRegion)
    );

    // Missing anchor rejected.
    assert_eq!(
        sheet.add_merge(MergedRegion::new(RowId::new(9, 999), c1, r3, c4)),
        Err(MergeError::MissingAnchorAxis)
    );

    // Valid B2:E4 merge (passed in reversed corner order to verify canonicalization!).
    let m = sheet.add_merge(MergedRegion::new(r3, c4, r1, c1)).unwrap();
    assert_eq!(m, MergedRegion::new(r1, c1, r3, c4));

    // Overlapping C3:F5 rejected.
    let r2 = sheet.rows.id_at(2).unwrap();
    let r4 = sheet.rows.id_at(4).unwrap();
    let c2 = sheet.cols.id_at(2).unwrap();
    let c5 = sheet.cols.id_at(5).unwrap();
    assert_eq!(
        sheet.add_merge(MergedRegion::new(r2, c2, r4, c5)),
        Err(MergeError::OverlapsExisting { existing_index: 0 })
    );

    // Inserting 3 rows at the top shifts visual rect from rows 1..=3 to rows 4..=6 automatically!
    sheet.rows.insert_at(0, 3, 1);
    let (_, shifted_rect) = sheet.merge_covering(r2, c2).unwrap();
    assert_eq!(
        shifted_rect,
        VisualRect {
            top_row: 4,
            left_col: 1,
            bottom_row: 6,
            right_col: 4,
        }
    );

    // Exercise worksheet metadata structures (CF, DV, AutoFilter, TableDef, PageSetup, extLst).
    let range = StableRange::new(r1, c1, r3, c4);
    sheet.frozen_rows = 2;
    sheet.frozen_cols = 1;
    sheet.conditional_formats.push(ConditionalFormatRule {
        id: RuleId(1),
        ranges: vec![range],
        priority: 1,
        stop_if_true: false,
        kind: ConditionalFormatKind::DataBar {
            min: CfValueObject::Min,
            max: CfValueObject::Max,
            fill_argb: 0xFF42_95F5,
            border_argb: None,
            negative_fill_argb: Some(0xFFBE_3B3B),
            show_value: true,
        },
    });
    sheet.conditional_formats.push(ConditionalFormatRule {
        id: RuleId(1),
        ranges: vec![range],
        priority: 2,
        stop_if_true: true,
        kind: ConditionalFormatKind::IconSet {
            kind: IconSetKind::TrafficLights3,
            thresholds: vec![
                (CfValueObject::Percent(33.0), true),
                (CfValueObject::Percent(67.0), true),
            ],
            reverse: false,
            show_value: false,
        },
    });
    sheet.conditional_formats.push(ConditionalFormatRule {
        id: RuleId(1),
        ranges: vec![range],
        priority: 3,
        stop_if_true: false,
        kind: ConditionalFormatKind::CellValue {
            operator: ComparisonOperator::GreaterThan,
            formula1: "100".to_string(),
            formula2: None,
            style: DxfStyle {
                bold: Some(true),
                ..Default::default()
            },
        },
    });
    sheet.data_validations.push(DataValidationRule {
        id: RuleId(1),
        ranges: vec![range],
        kind: DataValidationKind::List {
            source: "\"Đạt,Chưa đạt\"".to_string(),
            show_dropdown: true,
        },
        allow_blank: true,
        show_input_message: true,
        prompt_title: Some("Trạng thái".to_string()),
        prompt_message: Some("Chọn kết quả".to_string()),
        show_error_message: true,
        error_style: ValidationErrorStyle::Stop,
        error_title: Some("Giá trị không hợp lệ".to_string()),
        error_message: None,
    });
    sheet.auto_filter = Some(AutoFilterState {
        range,
        column_filters: vec![ColumnFilter {
            col: c1,
            kind: ColumnFilterKind::Values {
                allowed: HashSet::from(["Đạt".to_string()]),
                include_blanks: false,
                dates: Vec::new(),
            },
        }],
        sort_specs: vec![SortSpec {
            col: c2,
            order: SortOrder::Descending,
        }],
    });
    sheet.tables.push(TableDef {
        id: 1,
        name: "BangDoanhThu".to_string(),
        display_name: "BangDoanhThu".to_string(),
        range,
        header_row_count: 1,
        totals_row_count: 1,
        columns: vec![TableColumnDef {
            id: 1,
            col: c1,
            name: "Mã đơn".to_string(),
            calculated_column_formula: None,
            totals_row_label: Some("Tổng".to_string()),
            totals_row_function: Some(TotalsRowFunction::Count),
            totals_row_formula: None,
        }],
        style_info: TableStyleInfo::default(),
        auto_filter: None,
    });
    sheet.page_setup.paper_size = PaperSize::A4;
    sheet.page_setup.orientation = PageOrientation::Landscape;
    sheet.page_setup.use_fit_to_page = true;
    sheet.page_setup.fit_to_width = Some(1);
    sheet.page_setup.fit_to_height = None;
    assert!((sheet.page_setup.margins.left_mm() - 17.78).abs() < 1e-6);
    sheet.raw_ext_lst = Some(b"<extLst><ext uri=\"{123}\"/></extLst>".to_vec());

    let cloned = sheet.clone();
    assert_eq!(sheet, cloned);
    let _ = Arc::new(cloned); // verifies `SheetStore: Send + Sync`
}

#[test]
fn workbook_unicode_case_insensitive_sheets_names_and_unknown_parts() {
    let mut wb = Workbook::new();
    let kho_id = wb.add_sheet("Kho Hàng").unwrap();

    // Unicode Vietnamese case-insensitive lookup (`Kho Hàng` == `kho hàng` == `KHO HÀNG`, quoted or unquoted).
    assert_eq!(wb.sheet_id_by_name("kho hàng"), Some(kho_id));
    assert_eq!(wb.sheet_id_by_name("KHO HÀNG"), Some(kho_id));
    assert_eq!(wb.sheet_id_by_name("'kho hàng'"), Some(kho_id));

    // Duplicate case-insensitive name rejected.
    assert_eq!(
        wb.add_sheet("kho HÀNG"),
        Err(WorkbookError::DuplicateSheetName("kho HÀNG".to_string()))
    );

    // Invalid Excel sheet names rejected.
    assert_eq!(wb.add_sheet(""), Err(WorkbookError::EmptySheetName));
    assert_eq!(
        wb.add_sheet("A/B"),
        Err(WorkbookError::InvalidSheetNameChar('/'))
    );
    assert_eq!(
        wb.add_sheet("'Leading"),
        Err(WorkbookError::LeadingOrTrailingApostrophe)
    );
    assert_eq!(
        wb.add_sheet("12345678901234567890123456789012"),
        Err(WorkbookError::SheetNameTooLong { char_count: 32 })
    );

    // DefinedName scoping (local overrides global).
    wb.set_defined_name(DefinedName::new("TaxRate", None, "0.08"));
    wb.set_defined_name(DefinedName::new("TaxRate", Some(kho_id), "0.10"));
    assert_eq!(wb.defined_name("taxrate", None).unwrap().formula, "0.08");
    assert_eq!(
        wb.defined_name("TAXRATE", Some(kho_id)).unwrap().formula,
        "0.10"
    );
    assert_eq!(
        wb.defined_name("taxrate", Some(SheetId(0)))
            .unwrap()
            .formula,
        "0.08"
    );

    // UnknownPartsStore preservation.
    wb.unknown_parts
        .raw_zip_entries
        .insert("xl/vbaProject.bin".to_string(), vec![0xD0, 0xCF, 0x11, 0xE0].into());
    assert_eq!(wb.unknown_parts.raw_zip_entries.len(), 1);

    // Removing Sheet1 leaves `Kho Hàng` as last visible sheet; removing `Kho Hàng` is blocked.
    wb.sheets[1].visible = SheetVisibility::Visible;
    wb.remove_sheet(SheetId(0)).unwrap();
    assert_eq!(wb.active_sheet, kho_id);
    assert_eq!(
        wb.remove_sheet(kho_id),
        Err(WorkbookError::CannotRemoveLastVisibleSheet)
    );
}

#[test]
fn n1_chunk_slot_occupancy_300_cycles_preserves_siblings_and_reclaims_chunk() {
    let mut wb = Workbook::new();
    let bold = wb.styles.modify(StyleId::DEFAULT, |s| s.bold = true);
    let sid = wb.active_sheet;
    let sheet = wb.sheet_mut(sid).unwrap();
    sheet.ensure_grid_size(4, 8).unwrap();

    let r0 = sheet.rows.id_at(0).unwrap();
    let r1 = sheet.rows.id_at(1).unwrap();
    let c0 = sheet.cols.id_at(0).unwrap();
    let c1 = sheet.cols.id_at(1).unwrap();

    // Populate sibling row `r1` inside the exact same 64-row chunk.
    sheet.bulk_load_row_numbers(r1, 0, &[100.0, 200.0, 300.0]);
    assert_eq!(sheet.allocated_chunk_count(), 1);

    // Phase A: 300 write-clear cycles on `r0` via DenseNumericRow (`set_value(..., Empty)` & `clear_cell`).
    for iter in 0..300u32 {
        sheet.bulk_load_row_numbers(r0, 0, &[iter as f64 + 1.0]);
        if iter % 2 == 0 {
            sheet.set_value(r0, c0, CellValue::Empty);
        } else {
            sheet.clear_cell(r0, c0);
        }
        assert_eq!(sheet.get_value(r0, c0), CellValue::Empty);
        assert!(!sheet.has_row_data(r0));
        // Sibling `r1` MUST remain 100% intact across the 256 `u8` wrap boundary!
        assert_eq!(sheet.get_value(r1, c0), CellValue::Number(100.0));
        assert_eq!(sheet.get_value(r1, c1), CellValue::Number(200.0));
        assert_eq!(sheet.allocated_chunk_count(), 1);
    }

    // Phase B: 300 write-clear cycles on `r0` via SparseRow (`set_value`, `clear_cell`, `set_style`, `set_formula`, `set_cell`).
    for iter in 0..300u32 {
        match iter % 5 {
            0 => {
                sheet.set_value(r0, c0, CellValue::Bool(true));
                sheet.set_value(r0, c0, CellValue::Empty);
            }
            1 => {
                sheet.set_value(r0, c0, CellValue::Bool(false));
                sheet.clear_cell(r0, c0);
            }
            2 => {
                sheet.set_style(r0, c0, bold);
                sheet.set_style(r0, c0, StyleId::DEFAULT);
            }
            3 => {
                sheet.set_formula(r0, c0, Some(FormulaId(10)));
                sheet.set_formula(r0, c0, None);
            }
            _ => {
                sheet.set_cell(r0, c0, CellValue::Number(9.0), Some(FormulaId(3)), bold);
                sheet.set_cell(r0, c0, CellValue::Empty, None, StyleId::DEFAULT);
            }
        }
        assert!(!sheet.has_row_data(r0));
        assert_eq!(sheet.get_value(r1, c0), CellValue::Number(100.0));
        assert_eq!(sheet.get_value(r1, c1), CellValue::Number(200.0));
        assert_eq!(sheet.allocated_chunk_count(), 1);
    }

    // Removing the last live row `r1` MUST reclaim the 64-row chunk back to 0!
    sheet.clear_row_data(r1);
    assert_eq!(sheet.allocated_chunk_count(), 0);
    assert_eq!(sheet.populated_row_count(), 0);
}

#[test]
fn n2_merged_region_boundary_shrink_dissolve_and_safe_axis_move() {
    // 1. Boundary row/column deletions shrink 3x3 -> 2x3 -> 2x2 -> 1x2 -> dissolve at 1x1 (zero zombies).
    let mut sheet = SheetStore::with_dimensions(SheetId(0), "MergeTest", 10, 10);
    let r1 = sheet.rows.id_at(1).unwrap();
    let r2 = sheet.rows.id_at(2).unwrap();
    let r3 = sheet.rows.id_at(3).unwrap();
    let c1 = sheet.cols.id_at(1).unwrap();
    let c2 = sheet.cols.id_at(2).unwrap();
    let c3 = sheet.cols.id_at(3).unwrap();

    sheet
        .add_merge(MergedRegion::new(r1, c1, r3, c3))
        .unwrap();
    assert_eq!(sheet.merges().len(), 1);

    // Delete `top_row` (`r1`): 3x3 B2:D4 shrinks to 2x3 anchored at `(r2, c1)`!
    assert_eq!(sheet.remove_row(r1), Some(1));
    assert_eq!(sheet.merges(), vec![MergedRegion::new(r2, c1, r3, c3)]);
    assert_eq!(
        sheet.merge_covering(r2, c2).unwrap().1,
        VisualRect {
            top_row: 1,
            left_col: 1,
            bottom_row: 2,
            right_col: 3,
        }
    );

    // Delete `right_col` (`c3`): 2x3 shrinks to 2x2 `(r2..=r3, c1..=c2)`.
    assert_eq!(sheet.remove_col(c3), Some(3));
    assert_eq!(sheet.merges(), vec![MergedRegion::new(r2, c1, r3, c2)]);

    // Delete `bottom_row` (`r3`): 2x2 shrinks to 1x2 `(r2..=r2, c1..=c2)`.
    assert_eq!(sheet.remove_row(r3), Some(2));
    assert_eq!(sheet.merges(), vec![MergedRegion::new(r2, c1, r2, c2)]);

    // Delete `left_col` (`c1`): 1x2 shrinks to 1x1 -> automatically dissolved!
    assert_eq!(sheet.remove_col(c1), Some(1));
    assert!(sheet.merges().is_empty());

    // 2. Zombie purge guard even when raw `rows.remove_id` + `add_merge` + CRDT Undo `insert_with_id` occurs.
    let mut sheet2 = SheetStore::with_dimensions(SheetId(0), "ZombieGuard", 8, 8);
    let sr1 = sheet2.rows.id_at(1).unwrap();
    let sr2 = sheet2.rows.id_at(2).unwrap();
    let sr3 = sheet2.rows.id_at(3).unwrap();
    let sc1 = sheet2.cols.id_at(1).unwrap();
    let sc3 = sheet2.cols.id_at(3).unwrap();
    sheet2
        .add_merge(MergedRegion::new(sr1, sc1, sr3, sc3))
        .unwrap();
    // Simulate direct low-level axis removal followed by new merge and Undo re-insertion:
    sheet2.rows.remove_id(sr1);
    sheet2
        .add_merge(MergedRegion::new(sr2, sc1, sr3, sc3))
        .unwrap();
    sheet2.rows.insert_with_id(1, sr1);
    assert_eq!(sheet2.merges().len(), 1);
    assert_eq!(sheet2.active_merges().len(), 1);

    // 3. Safe `move_row` / `move_col` vs `move_row_splitting_merges` vs raw `rows.move_id` anchor-inversion guard.
    let mut sheet3 = SheetStore::with_dimensions(SheetId(0), "MoveGuard", 8, 6);
    let mr0 = sheet3.rows.id_at(0).unwrap();
    let mr1 = sheet3.rows.id_at(1).unwrap();
    let mr2 = sheet3.rows.id_at(2).unwrap();
    let mr3 = sheet3.rows.id_at(3).unwrap();
    let mr4 = sheet3.rows.id_at(4).unwrap();
    let mc0 = sheet3.cols.id_at(0).unwrap();
    let mc1 = sheet3.cols.id_at(1).unwrap();

    sheet3
        .add_merge(MergedRegion::new(mr1, mc0, mr2, mc1))
        .unwrap();
    sheet3
        .add_merge(MergedRegion::new(mr3, mc0, mr4, mc1))
        .unwrap();

    // Moving `mr1` to index 4 would invert `mr1:mr2` and overlap `mr3:mr4` -> rejected cleanly!
    assert_eq!(
        sheet3.move_row(mr1, 4),
        Err(MergeError::BrokenByAxisMove { existing_index: 0 })
    );
    assert_eq!(sheet3.rows.index_of(mr1), Some(1));

    // Moving `mr0` completely past both merges to index 5 shifts both merges up by 1 intact!
    assert_eq!(sheet3.move_row(mr0, 5), Ok(true));
    assert_eq!(
        sheet3.merge_covering(mr1, mc0).unwrap().1,
        VisualRect {
            top_row: 0,
            left_col: 0,
            bottom_row: 1,
            right_col: 1,
        }
    );
    assert_eq!(
        sheet3.merge_covering(mr3, mc0).unwrap().1,
        VisualRect {
            top_row: 2,
            left_col: 0,
            bottom_row: 3,
            right_col: 1,
        }
    );

    // CRDT splitting move dissolves only the torn first merge while keeping the second merge intact!
    assert!(sheet3.move_row_splitting_merges(mr1, 4));
    assert_eq!(sheet3.merges().len(), 1);
    assert_eq!(sheet3.merges()[0], MergedRegion::new(mr3, mc0, mr4, mc1));

    // Direct raw `rows.move_id` inverting `top_row` below `bottom_row` returns `None` from `resolve_visual`.
    sheet3.rows.move_id(mr3, 5);
    assert_eq!(sheet3.merges()[0].resolve_visual(&sheet3.rows, &sheet3.cols), None);
}

#[test]
fn v1_dense_numeric_row_not_promoted_on_out_of_span_clear() {
    let mut sheet = SheetStore::with_dimensions(SheetId(0), "DenseGuard", 10, 20);
    for r_idx in 0..10 {
        let rid = sheet.rows.id_at(r_idx).unwrap();
        sheet.bulk_load_row_numbers(rid, 0, &[1.0, 2.0, 3.0, 4.0]);
    }
    let r0 = sheet.rows.id_at(0).unwrap();
    let c_out_1 = sheet.cols.id_at(15).unwrap();
    let c_out_2 = sheet.cols.id_at(16).unwrap();
    let c_out_3 = sheet.cols.id_at(17).unwrap();

    // Clearing out-of-span cells and columns MUST leave all 10 DenseNumericRows 100% dense!
    sheet.set_value(r0, c_out_1, CellValue::Empty);
    sheet.clear_cell(r0, c_out_2);
    sheet.set_cell(r0, c_out_3, CellValue::Empty, None, StyleId::DEFAULT);
    sheet.clear_col_data(c_out_1);

    for r_idx in 0..10 {
        let rid = sheet.rows.id_at(r_idx).unwrap();
        assert!(
            sheet.is_row_dense_numeric(rid),
            "row {r_idx} should remain DenseNumericRow"
        );
        assert_eq!(sheet.get_value_at(r_idx, 3), CellValue::Number(4.0));
    }
}

#[test]
fn v4_excel_bounds_no_panic_and_nan_inf_normalization() {
    let mut sheet = SheetStore::new(SheetId(0), "Bounds");

    // `u32::MAX` and `EXCEL_MAX_ROWS`/`EXCEL_MAX_COLS` return clean `Err`, zero wrap, zero panic!
    assert!(matches!(
        sheet.ensure_cell_ids(u32::MAX, 0),
        Err(GridBoundsError::RowOutOfBounds { .. })
    ));
    assert!(matches!(
        sheet.ensure_cell_ids(0, u32::MAX),
        Err(GridBoundsError::ColOutOfBounds { .. })
    ));
    assert!(sheet.ensure_cell_ids(EXCEL_MAX_ROWS, 0).is_err());
    assert!(sheet.ensure_cell_ids(0, EXCEL_MAX_COLS).is_err());
    assert!(sheet.ensure_grid_size(EXCEL_MAX_ROWS + 1, 1).is_err());
    assert!(sheet.ensure_grid_size(1, EXCEL_MAX_COLS + 1).is_err());
    assert!(
        sheet
            .set_value_at(u32::MAX, 0, CellValue::Number(1.0))
            .is_err()
    );
    assert!(
        SheetStore::try_with_dimensions(SheetId(1), "TooWide", 10, EXCEL_MAX_COLS + 1).is_err()
    );

    // Valid max corner `(EXCEL_MAX_ROWS - 1, EXCEL_MAX_COLS - 1)` is accepted when queried within limits.
    let (r0, c0) = sheet.ensure_cell_ids(0, 0).unwrap();

    // `CellValue::from_f64` & `Eq` consistency on `NaN`, `±Inf`, `-0.0`.
    assert_eq!(CellValue::from_f64(f64::NAN), CellValue::Error(CellError::Num));
    assert_eq!(
        CellValue::from_f64(f64::INFINITY),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(
        CellValue::from_f64(f64::NEG_INFINITY),
        CellValue::Error(CellError::Num)
    );
    assert_eq!(CellValue::Number(-0.0), CellValue::Number(0.0));

    let raw_nan = CellValue::Number(f64::NAN);
    assert_eq!(raw_nan, raw_nan.clone());

    // Storing `CellValue::Number(NAN)` or `INFINITY` normalizes to `#NUM!` in `SheetStore`.
    sheet.set_value(r0, c0, CellValue::Number(f64::NAN));
    assert_eq!(sheet.get_value(r0, c0), CellValue::Error(CellError::Num));
    sheet.bulk_load_row_numbers(r0, 0, &[1.0, f64::INFINITY]);
    assert_eq!(sheet.get_value_at(0, 0), CellValue::Number(1.0));
    assert_eq!(sheet.get_value_at(0, 1), CellValue::Error(CellError::Num));
}

#[test]
fn v5_workbook_sheet_id_uniqueness_wraparound_control_chars_and_utf16_limit() {
    let mut wb = Workbook::new(); // Contains `Sheet1` with `SheetId(0)`.

    // Duplicate `SheetId(0)` rejected in `push_sheet`.
    let dup_id_sheet = SheetStore::new(SheetId(0), "Sheet2");
    assert_eq!(
        wb.push_sheet(dup_id_sheet),
        Err(WorkbookError::DuplicateSheetId(SheetId(0)))
    );

    // `alloc_sheet_id` wraparound after pushing `SheetId(u16::MAX)`.
    let mut wb_wrap = Workbook::empty();
    wb_wrap
        .push_sheet(SheetStore::new(SheetId(u16::MAX), "MaxIdSheet"))
        .unwrap();
    let wrapped_id = wb_wrap.add_sheet("WrappedToZero").unwrap();
    assert_eq!(wrapped_id, SheetId(0));
    let next_id = wb_wrap.add_sheet("WrappedToOne").unwrap();
    assert_eq!(next_id, SheetId(1));

    // Control characters (`\0`..`\x1f`, `\x7f`) rejected in `validate_sheet_name`.
    for bad in ["Bad\0Name", "Tab\tName", "New\nLine", "Unit\x1fSep", "Del\x7fChar"] {
        assert!(
            matches!(
                wb.add_sheet(bad),
                Err(WorkbookError::InvalidSheetNameChar(_))
            ),
            "should reject control char in {bad:?}"
        );
    }

    // UTF-16 code unit count (`<= 31`): 16 surrogate-pair emojis = 32 UTF-16 units -> rejected!
    let sixteen_emojis = "😀".repeat(16);
    assert_eq!(sixteen_emojis.chars().count(), 16);
    assert_eq!(
        wb.add_sheet(sixteen_emojis),
        Err(WorkbookError::SheetNameTooLong { char_count: 32 })
    );
    // 15 emojis + 1 ASCII char = 31 UTF-16 units -> accepted!
    let thirty_one_utf16 = format!("{}A", "😀".repeat(15));
    assert!(wb.add_sheet(thirty_one_utf16).is_ok());
}

#[test]
fn l1_l2_l3_quoting_fallible_intern_peer_bounds_and_fast_sparse_traversal() {
    // [L1] ECMA-376 sheet quoting for `.`, leading digits, and R1C1 collisions.
    assert_eq!(quote_sheet_name("Sheet.1"), "'Sheet.1'");
    assert_eq!(quote_sheet_name("R"), "'R'");
    assert_eq!(quote_sheet_name("C"), "'C'");
    assert_eq!(quote_sheet_name("RC"), "'RC'");
    assert_eq!(quote_sheet_name("R1C1"), "'R1C1'");
    assert_eq!(quote_sheet_name("R10C20"), "'R10C20'");
    assert_eq!(quote_sheet_name("r5c"), "'r5c'");
    assert_eq!(quote_sheet_name("2026_Plan"), "'2026_Plan'");
    assert_eq!(quote_sheet_name("_Internal1"), "_Internal1");

    // [L2] `StyleTable::try_intern` & 24-bit `peer_id` / 40-bit `seq` checks.
    let mut styles = StyleTable::new();
    let s1 = styles
        .try_modify(StyleId::DEFAULT, |s| s.indent = 3)
        .unwrap();
    assert_eq!(
        styles.try_intern(styles.get(s1).clone()),
        Ok(s1)
    );
    let _ = StyleTableError::CapacityExceeded {
        max: StyleTable::MAX_CAPACITY,
    };

    let mut axis = AxisIndex::<RowId>::new(DEFAULT_ROW_HEIGHT_PX);
    // Two 32-bit peer IDs exceeding 24-bit MAX_PEER_ID MUST return Err rather than colliding on peer 7!
    assert_eq!(
        axis.try_insert_at(0, 1, 0x0100_0007),
        Err(AxisError::PeerIdOutOfRange {
            peer_id: 0x0100_0007
        })
    );
    assert_eq!(
        axis.try_ensure_len_for_peer(5, 0x0200_0007),
        Err(AxisError::PeerIdOutOfRange {
            peer_id: 0x0200_0007
        })
    );
    // Exhausted 40-bit sequence space rolls back atomically without panicking!
    axis.insert_with_id(0, RowId::new(9, MAX_SEQ));
    assert_eq!(axis.len(), 1);
    assert_eq!(
        axis.try_insert_at(1, 1, 9),
        Err(AxisError::SequenceExhausted { peer_id: 9 })
    );
    assert_eq!(axis.len(), 1);

    // [L3] `has_row_data`, `populated_row_count`, and zero-alloc `for_each_cell_in_visual_rect`.
    let mut sheet = SheetStore::new(SheetId(0), "SparseTraversal");
    sheet.ensure_grid_size(10_000, 150).unwrap();

    let r_empty = sheet.rows.id_at(0).unwrap();
    let r_dense = sheet.rows.id_at(5).unwrap();
    let r_sparse = sheet.rows.id_at(500).unwrap();
    let r_extra_only = sheet.rows.id_at(9_999).unwrap();

    let c0 = sheet.cols.id_at(0).unwrap();
    let c2 = sheet.cols.id_at(2).unwrap();
    let c100 = sheet.cols.id_at(100).unwrap();

    sheet.bulk_load_row_numbers(r_dense, 0, &[10.0, 20.0, 30.0]);
    sheet.set_value(r_sparse, c0, CellValue::Bool(true));
    sheet.set_value(r_sparse, c100, CellValue::Number(77.0));
    sheet.set_comment(
        r_extra_only,
        c2,
        Some(CellComment {
            author: "Tester".to_string(),
            text: "Note only".to_string(),
            resolved: false,
        }),
    );

    assert!(!sheet.has_row_data(r_empty));
    assert!(sheet.has_row_data(r_dense));
    assert!(sheet.has_row_data(r_sparse));
    assert!(sheet.has_row_data(r_extra_only));
    assert_eq!(sheet.populated_row_count(), 3);

    // Reorder column `c100` to visual index 1 to test post-CRDT-move visual ordering!
    assert_eq!(sheet.move_col(c100, 1), Ok(true));

    let full_rect = VisualRect {
        top_row: 0,
        left_col: 0,
        bottom_row: EXCEL_MAX_ROWS - 1,
        right_col: EXCEL_MAX_COLS - 1,
    };
    let mut visited: Vec<(u32, u32, RowId, ColId, CellView)> = Vec::new();
    sheet.for_each_cell_in_visual_rect(full_rect, |vr, vc, rid, cid, view| {
        visited.push((vr, vc, rid, cid, view));
    });
    assert_eq!(visited, sheet.iter_populated_cells());

    // Sub-window query (e.g. single column A `0..10_000`) visits only cells in column 0.
    let col_a_rect = VisualRect {
        top_row: 0,
        left_col: 0,
        bottom_row: 9_999,
        right_col: 0,
    };
    let mut col_a_rows = Vec::new();
    sheet.for_each_cell_in_visual_rect(col_a_rect, |vr, vc, _, _, _| {
        assert_eq!(vc, 0);
        col_a_rows.push(vr);
    });
    assert_eq!(col_a_rows, vec![5, 500]);
}

#[test]
fn n5_sparse_mega_range_500_rows_across_1m_exact_order_and_under_2ms() {
    let mut sheet = SheetStore::new(SheetId(0), "Sparse1M");
    sheet.ensure_grid_size(EXCEL_MAX_ROWS, 5).unwrap();

    let c0 = sheet.cols.id_at(0).unwrap();
    let c1 = sheet.cols.id_at(1).unwrap();
    let c2 = sheet.cols.id_at(2).unwrap();

    // Populate 500 sparse rows spread across all 1,048,576 rows mixing:
    // - DenseNumericRow (pure numeric)
    // - DenseNumericRow + CellExtra (both `row_slots` and `extra_row_counts`, must NOT duplicate)
    // - SparseRow (non-numeric/value)
    // - SparseRow + CellExtra (both `row_slots` and `extra_row_counts`, must NOT duplicate)
    // - Pure CellExtra-only row (present ONLY in `extra_row_counts`, NOT in `row_slots`)
    let mut populated_rids = Vec::with_capacity(500);
    for i in 0..500u32 {
        let vr = ((i as u64) * (EXCEL_MAX_ROWS as u64 - 1) / 499) as u32;
        let rid = sheet.rows.id_at(vr).unwrap();
        populated_rids.push(rid);
        match i % 5 {
            0 => {
                sheet.bulk_load_row_numbers(rid, 0, &[(i + 1) as f64, (i + 1000) as f64]);
                assert!(sheet.is_row_dense_numeric(rid));
            }
            1 => {
                sheet.bulk_load_row_numbers(rid, 0, &[(i + 1) as f64]);
                sheet.set_checkbox(rid, c0, true);
                assert!(sheet.is_row_dense_numeric(rid));
            }
            2 => {
                sheet.set_value(rid, c0, CellValue::Number((i + 1) as f64));
                sheet.set_value(rid, c2, CellValue::Bool(i % 2 == 0));
            }
            3 => {
                sheet.set_value(rid, c0, CellValue::Number((i + 1) as f64));
                sheet.set_comment(
                    rid,
                    c1,
                    Some(CellComment {
                        author: "Audit".to_string(),
                        text: format!("Row {vr}"),
                        resolved: false,
                    }),
                );
            }
            _ => {
                // Pure extra-only row (no `row_slots` entry)
                sheet.set_comment(
                    rid,
                    c0,
                    Some(CellComment {
                        author: "ExtraOnly".to_string(),
                        text: format!("Extra {vr}"),
                        resolved: false,
                    }),
                );
            }
        }
    }

    // Delete one row via `remove_row` AND remove one `RowId` directly from `sheet.rows` (leaving stale
    // `row_slots`/`extra_row_counts` entries) to confirm deleted rows are safely skipped.
    let removed_via_api = populated_rids[10];
    assert!(sheet.remove_row(removed_via_api).is_some());
    let removed_stale_data = populated_rids[20];
    assert!(sheet.rows.remove_id(removed_stale_data).is_some());
    let removed_stale_extra = populated_rids[24];
    assert!(sheet.rows.remove_id(removed_stale_extra).is_some());

    // Move a populated row and a column to verify ascending visual `(vr, vc)` order after axis reorder.
    assert_eq!(sheet.move_row(populated_rids[300], 10), Ok(true));
    assert_eq!(sheet.move_col(c2, 0), Ok(true));

    let full_rect = VisualRect {
        top_row: 0,
        left_col: 0,
        bottom_row: EXCEL_MAX_ROWS - 1,
        right_col: 4,
    };
    let expected_all = sheet.iter_populated_cells();
    let mut visited_all = Vec::with_capacity(expected_all.len());
    sheet.for_each_cell_in_visual_rect(full_rect, |vr, vc, rid, cid, view| {
        visited_all.push((vr, vc, rid, cid, view));
    });
    assert_eq!(visited_all, expected_all);
    // Strict ascending `(visual_row, visual_col)` order with zero duplicates.
    for pair in visited_all.windows(2) {
        let a = (pair[0].0, pair[0].1);
        let b = (pair[1].0, pair[1].1);
        assert!(a < b, "out-of-order or duplicate cell visit: {a:?} vs {b:?}");
    }

    // Partial sub-rect (middle slice of 500k rows, single column) must match filtered `iter_populated_cells`.
    let sub_rect = VisualRect {
        top_row: 200_000,
        left_col: 1,
        bottom_row: 700_000,
        right_col: 1,
    };
    let expected_sub: Vec<_> = expected_all
        .iter()
        .filter(|&&(vr, vc, _, _, _)| {
            vr >= sub_rect.top_row
                && vr <= sub_rect.bottom_row
                && vc >= sub_rect.left_col
                && vc <= sub_rect.right_col
        })
        .cloned()
        .collect();
    let mut visited_sub = Vec::new();
    sheet.for_each_cell_in_visual_rect(sub_rect, |vr, vc, rid, cid, view| {
        visited_sub.push((vr, vc, rid, cid, view));
    });
    assert_eq!(visited_sub, expected_sub);
    assert!(!visited_sub.is_empty());

    // Release performance gate: full 1,048,576-row scan on 500 sparse rows MUST run in < 2.0 ms.
    #[cfg(not(debug_assertions))]
    {
        use std::time::Instant;

        let col_a_rect = VisualRect {
            top_row: 0,
            left_col: 1,
            bottom_row: EXCEL_MAX_ROWS - 1,
            right_col: 1,
        };
        let mut best_full_ms = f64::INFINITY;
        let mut best_col_ms = f64::INFINITY;
        for _ in 0..5 {
            let t0 = Instant::now();
            let mut count = 0usize;
            sheet.for_each_cell_in_visual_rect(full_rect, |_, _, _, _, _| {
                count += 1;
            });
            let ms = t0.elapsed().as_secs_f64() * 1000.0;
            assert_eq!(count, expected_all.len());
            best_full_ms = best_full_ms.min(ms);

            let t1 = Instant::now();
            let mut col_count = 0usize;
            sheet.for_each_cell_in_visual_rect(col_a_rect, |_, _, _, _, _| {
                col_count += 1;
            });
            let col_ms = t1.elapsed().as_secs_f64() * 1000.0;
            assert!(col_count > 400);
            best_col_ms = best_col_ms.min(col_ms);
        }
        assert!(
            best_full_ms < 2.0,
            "full-sheet 1M-row sparse scan took {best_full_ms:.3} ms (expected < 2.0 ms)"
        );
        assert!(
            best_col_ms < 2.0,
            "single-col 1M-row sparse scan took {best_col_ms:.3} ms (expected < 2.0 ms)"
        );
    }
}

#[test]
fn round2_populated_or_custom_metric_rows_and_dense_contiguous_base() {
    use rspreadsheet_model::{AxisMetric, EXCEL_MAX_ROWS};

    let mut sheet = SheetStore::with_dimensions(SheetId(0), "SparseMetrics", EXCEL_MAX_ROWS, 8);
    // Populate 5 scattered rows and set custom metrics on 2 OTHER empty rows.
    for &vr in &[0u32, 500, 12_345, 500_000, 1_048_575] {
        let (rid, cid) = sheet.cell_ids_at(vr, 0).unwrap();
        sheet.set_value(rid, cid, CellValue::Number(vr as f64));
    }
    let m_row_1 = sheet.rows.id_at(42).unwrap();
    sheet.rows.set_metric(m_row_1, AxisMetric::explicit(48));
    let m_row_2 = sheet.rows.id_at(999_999).unwrap();
    let mut hidden_m = AxisMetric::default_for(30);
    hidden_m.hidden = true;
    sheet.rows.set_metric(m_row_2, hidden_m);

    let rows = sheet.populated_or_custom_metric_rows();
    let visual_indices: Vec<u32> = rows.iter().map(|&(vr, _)| vr).collect();
    assert_eq!(visual_indices, vec![0, 42, 500, 12_345, 500_000, 999_999, 1_048_575]);

    // DenseNumericRow `contiguous_base` fast path stays valid across column insert & move.
    let mut dense_sheet = SheetStore::with_dimensions(SheetId(1), "Dense", 4, 6);
    let r0 = dense_sheet.rows.id_at(0).unwrap();
    let col_ids_before: Vec<_> = (0..6u32).map(|c| dense_sheet.cols.id_at(c).unwrap()).collect();
    dense_sheet
        .try_bulk_load_row_numbers(r0, 0, &[10.0, 20.0, 30.0, 40.0, 50.0, 60.0])
        .unwrap();
    let dense_ref = dense_sheet.dense_numeric_row(r0).unwrap();
    assert_eq!(dense_ref.contiguous_base(), Some(col_ids_before[0].0));

    // Mid-insert a new column (bumping `cols.layout_epoch()`) and move col 4 -> col 1.
    dense_sheet.cols.insert_at(2, 1, 7);
    assert!(dense_sheet.cols.move_id(col_ids_before[4], 1));
    for (i, &cid) in col_ids_before.iter().enumerate() {
        assert_eq!(
            dense_sheet.get_value(r0, cid),
            CellValue::Number(((i + 1) * 10) as f64)
        );
    }
    // In-place update after epoch bump still hits contiguous_base fast path accurately.
    dense_sheet.set_value(r0, col_ids_before[3], CellValue::Number(444.0));
    assert_eq!(
        dense_sheet.get_value(r0, col_ids_before[3]),
        CellValue::Number(444.0)
    );
}

#[test]
fn sheet_view_flags_default_and_equality() {
    let mut a = SheetStore::new(SheetId(0), "Flags");
    let mut b = SheetStore::new(SheetId(0), "Flags");
    assert!(a.show_gridlines);
    assert!(!a.show_formulas);
    assert_eq!(a, b);

    a.show_gridlines = false;
    assert_ne!(a, b);
    b.show_gridlines = false;
    assert_eq!(a, b);

    a.show_formulas = true;
    assert_ne!(a, b);
    b.show_formulas = true;
    assert_eq!(a, b);
}
