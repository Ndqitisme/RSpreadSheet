//! Comprehensive test suite for `rspreadsheet-layout`:
//! - `CellInkMap` WCAG 2.1 contrast & HSL lifting (1:1 port of `CellInkMap.cs`)
//! - `CellLook` & `SheetConditionalLookEvaluator` (`ColorScale`, `DataBar`, `IconSet`, `CellValue`)
//! - `ViewportSpatialIndex` Fenwick tree on `1,048,576` rows × `16,384` cols & 4-pane Freeze Panes hit-test
//! - `FrameEncoder` & `decode_rsf1_frame` Little-Endian `RSF1` exact byte offsets, zero-realloc buffer reuse,
//!   string deduplication, merged cells, frozen shadows, Dark Mode immutability, overlays, and malformed guards
//! - `paginate_for_print` on 15 cols × 120 rows with `fit_to_width = 1`, repeat header rows `0..=1`,
//!   merge/staggered-merge non-splitting, manual breaks, and strict Light-Mode paper output.

use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{
    AutoFilterState, AxisMetric, BorderEdge, BorderStyle, CellBorders, CellComment, CellError,
    CellStyle, CellValue, CfValueObject, ColumnFilter, ColumnFilterKind, ComparisonOperator,
    ConditionalFormatKind, ConditionalFormatRule, DxfStyle, HeaderFooterSetup, HorizontalAlign,
    IconSetKind, MergedRegion, PageOrientation, PaperSize, RuleId, SheetId, SheetStore, SortOrder,
    SortSpec, StableRange, UnderlineStyle, VerticalAlign, VisualRect, Workbook, EXCEL_MAX_COLS,
    EXCEL_MAX_ROWS,
};

use rspreadsheet_layout::{
    decode_rsf1_frame, lerp_argb, paginate_for_print, paginate_for_print_with_culture,
    peer_presence_color, to_hsl, unpack_argb, AddedFontStyles, BorderSegCmd, CanvasHit, CellInkMap,
    CellLook, CellLookProvider, FindMatchInput, FrameEncoder, OverlayKind, PaneHit, PaneId,
    PeerOverlayInput, RenderFrameInput, Rsf1BorderLineStyle, Rsf1DecodeError, Rsf1HAlign,
    Rsf1VAlign, SheetConditionalLookEvaluator, SpillOverlayInput, ThemePalette,
    ViewportSpatialIndex, OVERLAY_CHECKBOX_CHECKED, OVERLAY_DATABAR_HAS_BORDER,
    OVERLAY_DATABAR_IS_NEGATIVE, OVERLAY_FILTER_ACTIVE, OVERLAY_FILTER_SORT_ASC,
    OVERLAY_FIND_CURRENT_MATCH, OVERLAY_MARCHING_ANTS_DARK_GAP, OVERLAY_MARCHING_ANTS_IS_CUT,
    OVERLAY_PEER_HAS_MULTI_CELL_FILL, OVERLAY_PEER_SHOW_NAME_TAG,
    OVERLAY_SELECTION_HAS_FILL_HANDLE, PEER_PRESENCE_PALETTE, RSF1_BORDER_STRIDE, RSF1_CELL_STRIDE,
    RSF1_HEADER_BYTES, RSF1_MAGIC, RSF1_OVERLAY_STRIDE, VIEWPORT_FLAG_DARK_MODE,
    VIEWPORT_FLAG_SHOW_FROZEN_COL_SHADOW, VIEWPORT_FLAG_SHOW_FROZEN_ROW_SHADOW,
};

/* ============================================================================
 * 1. CellInkMap & WCAG 2.1 Theme Tests
 * ============================================================================ */

#[test]
fn cell_ink_map_light_theme_never_modifies_colors() {
    let mut light = CellInkMap::light_default();
    assert!(!light.is_dark_background());

    // Default cell without fill or explicit ink
    assert_eq!(
        light.resolve_text_argb(0x0000_0000, false, 0),
        ThemePalette::LIGHT.cell_text
    );

    // Explicit inks without fill stay bit-identical in Light Mode
    for ink in [
        0xFF00_0000,
        0xFF1A_237E,
        0xFF9C_0006,
        0xFF00_6100,
        0xFFED_E9E4,
    ] {
        assert_eq!(light.resolve_text_argb(0, true, ink), ink);
    }

    // Fills without explicit ink keep `cell_text` in Light Mode (matching CellInkMap.cs)
    for fill in [0xFFFF_C7CE, 0xFF1A_237E, 0xFFFF_EB9C] {
        assert_eq!(
            light.resolve_text_argb(fill, false, 0),
            ThemePalette::LIGHT.cell_text
        );
    }

    // Borders stay untouched in Light Mode
    for border in [0xFF00_0000, 0xFF1A_237E, ThemePalette::LIGHT.grid_line] {
        assert_eq!(light.resolve_border_argb(border), border);
    }
}

#[test]
fn cell_ink_map_dark_theme_lifts_text_and_borders_to_wcag_and_skips_gridline() {
    let mut dark = CellInkMap::dark_default();
    assert!(dark.is_dark_background());
    let dark_bg = dark.cell_back(); // 0xFF2B2724

    // 1. Neutral low-saturation (< 0.12) dark inks map directly to theme cell_text (#EDE9E4)
    for neutral_dark in [0xFF00_0000, 0xFF11_1111, 0xFF22_252A, 0xFF33_3333] {
        let lifted = dark.resolve_text_argb(0, true, neutral_dark);
        assert_eq!(lifted, ThemePalette::DARK.cell_text);
        assert!(CellInkMap::contrast(lifted, dark_bg) >= 12.0);
    }

    // 2. Chromatic dark inks lift HSL lightness to >= 4.5:1 while preserving Hue & Alpha!
    let chromatic_dark_inks = [
        0xFF00_2060, // Excel Dark Navy
        0xFF00_00FF, // SSF [Blue] (1.69:1 on #2B2724 before lift)
        0xFF7F_0000, // Dark Maroon
        0xFF00_4D00, // Dark Forest Green
        0xFF4A_148C, // Deep Violet
        0xCC3E_2723, // Translucent Dark Brown (alpha 0xCC preserved)
    ];
    for orig in chromatic_dark_inks {
        assert!(
            CellInkMap::contrast(orig, dark_bg) < CellInkMap::LIFT_BELOW_CONTRAST,
            "test input {orig:#010x} must start below 3.0:1"
        );
        let lifted = dark.resolve_text_argb(0, true, orig);
        let ratio = CellInkMap::contrast(lifted, dark_bg);
        assert!(
            ratio >= CellInkMap::LIFTED_TEXT_CONTRAST,
            "lifted text {lifted:#010x} from {orig:#010x} achieved only {ratio:.3}:1 (< 4.5:1)"
        );
        // Alpha preserved
        assert_eq!(unpack_argb(lifted).0, unpack_argb(orig).0);
        // Hue preserved within byte-quantization tolerance
        let (h0, s0, _) = to_hsl(orig);
        let (h1, _, _) = to_hsl(lifted);
        if s0 >= 0.2 {
            let hue_diff = (h0 - h1).abs().min(1.0 - (h0 - h1).abs());
            assert!(
                hue_diff < 0.025,
                "hue drifted too far for {orig:#010x} -> {lifted:#010x}: {h0:.4} vs {h1:.4}"
            );
        }
    }

    // 3. AutoInk on light pastel fill (#FFC7CE) in Dark Mode chooses crisp dark ink (#22252A)
    let pink_fill = 0xFFFF_C7CE;
    let auto_on_pink = dark.resolve_text_argb(pink_fill, false, 0);
    assert_eq!(auto_on_pink, ThemePalette::DARK.ink_on_light_fill);
    assert!(CellInkMap::contrast(auto_on_pink, pink_fill) >= 8.0);

    // Explicit dark red ink (#9C0006) ON explicit light pink fill (#FFC7CE) is NOT lifted!
    assert_eq!(
        dark.resolve_text_argb(pink_fill, true, 0xFF9C_0006),
        0xFF9C_0006
    );

    // 4. Borders below 3.0:1 lift to >= 3.0:1, EXCEPT `grid_line` (#3B362F) and transparent `0`!
    assert_eq!(
        dark.resolve_border_argb(ThemePalette::DARK.grid_line),
        ThemePalette::DARK.grid_line,
        "gridline border must never be lifted"
    );
    assert_eq!(dark.resolve_border_argb(0x0012_3456), 0x0012_3456);

    for dark_border in [0xFF00_0000, 0xFF1A_237E, 0xFF3E_2723, 0xFF4A_148C] {
        let lifted_b = dark.resolve_border_argb(dark_border);
        let ratio = CellInkMap::contrast(lifted_b, dark_bg);
        assert!(
            ratio >= CellInkMap::LIFTED_BORDER_CONTRAST,
            "lifted border {lifted_b:#010x} from {dark_border:#010x} got {ratio:.3}:1 (< 3.0:1)"
        );
    }

    // 5. Cache hit stability
    let count_before = dark.cached_entry_count();
    assert!(count_before > 0);
    let _ = dark.resolve_text_argb(0, true, 0xFF00_2060);
    let _ = dark.resolve_border_argb(0xFF00_0000);
    let _ = dark.resolve_text_argb(pink_fill, false, 0);
    assert_eq!(dark.cached_entry_count(), count_before);
    dark.clear_caches();
    assert_eq!(dark.cached_entry_count(), 0);
}

#[test]
fn peer_presence_12_colors_all_satisfy_wcag_thresholds() {
    for (idx, p) in PEER_PRESENCE_PALETTE.iter().enumerate() {
        assert_eq!(p.slot as usize, idx);
        let light_border_c =
            CellInkMap::contrast(p.border_light_argb, ThemePalette::LIGHT.cell_back);
        let dark_border_c = CellInkMap::contrast(p.border_dark_argb, ThemePalette::DARK.cell_back);
        let tag_c = CellInkMap::contrast(p.tag_text_argb, p.tag_fill_argb);

        assert!(
            light_border_c >= 3.0,
            "slot {idx} ({}) light border contrast {light_border_c:.2} < 3.0",
            p.name
        );
        assert!(
            dark_border_c >= 3.45,
            "slot {idx} ({}) dark border contrast {dark_border_c:.2} < 3.45",
            p.name
        );
        assert!(
            tag_c >= 4.5,
            "slot {idx} ({}) tag text contrast {tag_c:.2} < 4.5",
            p.name
        );
    }
    assert_eq!(peer_presence_color(12), PEER_PRESENCE_PALETTE[0]);
}

/* ============================================================================
 * 2. CellLook & Built-in Conditional Formatting Evaluator Tests
 * ============================================================================ */

#[test]
fn conditional_look_evaluator_supports_color_scale_databar_iconset_and_cell_value_without_mutating_workbook(
) {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(10, 5).unwrap();

        // Column 0: Numbers 0, 25, 50, 75, 100 for ColorScale + DataBar + IconSet
        for (r, v) in [0.0, 25.0, 50.0, 75.0, 100.0].into_iter().enumerate() {
            sheet
                .set_value_at(r as u32, 0, CellValue::Number(v))
                .unwrap();
        }
        // Column 1: Numbers for CellValue highlight with priority + stop_if_true (row 4 stays Empty)
        sheet.set_value_at(0, 1, CellValue::Number(150.0)).unwrap();
        sheet.set_value_at(1, 1, CellValue::Number(80.0)).unwrap();
        sheet.set_value_at(2, 1, CellValue::Number(10.0)).unwrap();

        let r0 = sheet.rows.id_at(0).unwrap();
        let r4 = sheet.rows.id_at(4).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        let c1 = sheet.cols.id_at(1).unwrap();

        let col0_range = StableRange::new(r0, c0, r4, c0);
        let col1_range = StableRange::new(r0, c1, r4, c1);

        // Rule A on Col 0: 2-stop ColorScale (#FF0000 -> #00FF00) + DataBar + 3-Arrows IconSet (hide text = false)
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![col0_range],
            priority: 2,
            stop_if_true: false,
            kind: ConditionalFormatKind::ColorScale {
                min: (CfValueObject::Min, 0xFFFF_0000),
                mid: None,
                max: (CfValueObject::Max, 0xFF00_FF00),
            },
        });
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![col0_range],
            priority: 3,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Min,
                max: CfValueObject::Max,
                fill_argb: 0xFF42_95F5,
                border_argb: Some(0xFF1D_6AD0),
                negative_fill_argb: Some(0xFFE5_3935),
                show_value: false,
            },
        });
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![col0_range],
            priority: 4,
            stop_if_true: false,
            kind: ConditionalFormatKind::IconSet {
                kind: IconSetKind::Arrows3,
                thresholds: Vec::new(),
                reverse: false,
                show_value: true,
            },
        });

        // Rule B1 (priority 1, stop_if_true = true): > 100 -> bold + green fill
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![col1_range],
            priority: 1,
            stop_if_true: true,
            kind: ConditionalFormatKind::CellValue {
                operator: ComparisonOperator::GreaterThan,
                formula1: "100".to_string(),
                formula2: None,
                style: DxfStyle {
                    bold: Some(true),
                    bg_argb: Some(0xFFE3_F3E9),
                    fg_argb: Some(0xFF1F_7A48),
                    ..DxfStyle::default()
                },
            },
        });
        // Rule B2 (priority 5): < 200 -> italic + yellow fill (skipped on row 0 because B1 had stop_if_true!)
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![col1_range],
            priority: 5,
            stop_if_true: false,
            kind: ConditionalFormatKind::CellValue {
                operator: ComparisonOperator::LessThan,
                formula1: "200".to_string(),
                formula2: None,
                style: DxfStyle {
                    italic: Some(true),
                    bg_argb: Some(0xFFF9_F0DB),
                    ..DxfStyle::default()
                },
            },
        });
    }

    let snapshot_before = wb.clone();
    let sheet_ref = wb.sheet(sid).unwrap();
    let eval = SheetConditionalLookEvaluator::new(&wb, sheet_ref, None);

    // Col 0 midpoint (50.0 -> 50% between red & green, DataBar ratio 0.5, IconSet middle arrow = 1, hide_text = true)
    let mid_look = eval.try_get_look(2, 0).expect("row 2 col 0 must have look");
    assert_eq!(mid_look.back_argb, 0xFF80_8000);
    assert!(mid_look.has_decoration);
    assert!(mid_look.hide_text);
    assert_eq!(
        mid_look.text_indent_left_px,
        CellLook::DEFAULT_ICON_INDENT_PX
    );
    let bar = mid_look.data_bar.unwrap();
    assert!((bar.ratio - 0.5).abs() < 1e-5);
    assert_eq!(bar.fill_argb, 0xFF42_95F5);
    assert_eq!(mid_look.icon.unwrap().icon_index, 1);

    // Row 0 (0.0 -> min red, ratio 0.0, icon 0) & Row 4 (100.0 -> max green, ratio 1.0, icon 2)
    assert_eq!(eval.try_get_look(0, 0).unwrap().back_argb, 0xFFFF_0000);
    assert_eq!(eval.try_get_look(0, 0).unwrap().icon.unwrap().icon_index, 0);
    assert_eq!(eval.try_get_look(4, 0).unwrap().back_argb, 0xFF00_FF00);
    assert_eq!(eval.try_get_look(4, 0).unwrap().icon.unwrap().icon_index, 2);

    // Col 1 Row 0 (150.0): matches B1 with stop_if_true -> bold=true, italic=false!
    let hi_look = eval.try_get_look(0, 1).unwrap();
    assert_eq!(hi_look.back_argb, 0xFFE3_F3E9);
    assert!(hi_look.add_styles.bold());
    assert!(!hi_look.add_styles.italic());

    // Col 1 Row 1 (80.0): misses B1, matches B2 -> italic=true!
    let mid_b = eval.try_get_look(1, 1).unwrap();
    assert_eq!(mid_b.back_argb, 0xFFF9_F0DB);
    assert!(mid_b.add_styles.italic());

    // Col 1 Row 4 (Empty cell): counts as 0 in Excel, so it matches `< 200` as well.
    assert!(eval.try_get_look(4, 1).unwrap().add_styles.italic());

    // Workbook strictly untouched
    assert_eq!(wb, snapshot_before);
}

/* ============================================================================
 * 3. ViewportSpatialIndex Fenwick Tree (1,048,576 Rows × 16,384 Cols & 4-Pane Hit-Test)
 * ============================================================================ */

#[test]
fn fenwick_spatial_index_1_048_576_rows_hidden_chasm_u64_overflow_and_4_pane_hit_test() {
    let mut sheet = SheetStore::with_dimensions(SheetId(0), "Mega", EXCEL_MAX_ROWS, EXCEL_MAX_COLS);
    sheet.frozen_rows = 2;
    sheet.frozen_cols = 2;

    // Hide a contiguous 100,000-row block (rows 100,000 .. 200,000) via SheetStore metrics before build
    for r in [0u32, 500_000, EXCEL_MAX_ROWS - 1] {
        let rid = sheet.rows.id_at(r).unwrap();
        sheet.rows.set_metric(
            rid,
            AxisMetric {
                size_px: 45,
                explicitly_sized: true,
                hidden: false,
                hidden_by_hand: false,
                hidden_by_filter: false,
                outline_level: 0,
                collapsed: false,
            },
        );
    }

    let mut spatial = ViewportSpatialIndex::from_sheet(&sheet);
    assert_eq!(spatial.row_count(), EXCEL_MAX_ROWS);
    assert_eq!(spatial.col_count(), EXCEL_MAX_COLS);
    // 3 rows changed from 30 -> 45 (+15 each = +45)
    let expected_initial_h: u64 = (EXCEL_MAX_ROWS as u64) * 30 + 45;
    assert_eq!(spatial.total_height_px(), expected_initial_h);
    assert_eq!(spatial.total_width_px(), (EXCEL_MAX_COLS as u64) * 120);

    // Hide 1,000 contiguous rows [10_000 .. 11_000) in O(log N) each
    for r in 10_000..11_000 {
        spatial.set_row_hidden(r, true);
    }
    assert_eq!(spatial.total_height_px(), expected_initial_h - 1_000 * 30);

    // Exact boundary at top of row 10_000 must skip all 1,000 hidden rows and land on row 11_000!
    let chasm_y = spatial.row_offset_px(10_000) as f64;
    assert_eq!(spatial.row_offset_px(11_000) as f64, chasm_y);
    let (hit_row, hit_off) = spatial.row_at_y(chasm_y);
    assert_eq!(hit_row, 11_000);
    assert_eq!(hit_off, 0.0);
    assert!(!spatial.is_row_hidden(hit_row));

    // Unhiding row 500_000 after hiding restores its custom 45px height (not 30px!)
    spatial.set_row_hidden(500_000, true);
    assert_eq!(spatial.row_height_px(500_000), 0);
    spatial.set_row_hidden(500_000, false);
    assert_eq!(spatial.row_height_px(500_000), 45);

    // Verify u64 prefix sum safety beyond u32::MAX (80,000 rows × 60,000 px = 4,800,000,000 px > u32::MAX)
    for r in 20_000..100_000 {
        spatial.update_row_height(r, 60_000);
    }
    assert!(spatial.total_height_px() > u32::MAX as u64);

    // Clamp & edge inputs: negative, NaN, +Infinity
    assert_eq!(spatial.row_at_y(-50.0), (0, 0.0));
    assert_eq!(spatial.row_at_y(f64::NAN), (0, 0.0));
    let (last_r, _) = spatial.row_at_y(f64::INFINITY);
    assert_eq!(last_r, EXCEL_MAX_ROWS - 1);

    // 4-Pane Freeze Panes Hit-Testing:
    // Frozen rows: row 0 (45px) + row 1 (30px) = 75px frozen height.
    // Frozen cols: col 0 (120px) + col 1 (120px) = 240px frozen width.
    assert_eq!(spatial.frozen_height_px(), 75);
    assert_eq!(spatial.frozen_width_px(), 240);

    let scroll_x = 360.0; // Skips cols 2, 3, 4 (3 × 120px) -> scrollable starts at col 5!
    let scroll_y = 300.0; // Skips 10 rows × 30px (rows 2..12) -> scrollable starts at row 12!

    // 1) TopLeft pane (x=50 < 240, y=50 < 75 -> row 1, col 0)
    assert_eq!(
        spatial.hit_test(50.0, 50.0, scroll_x, scroll_y, 1200.0, 800.0),
        Some(PaneHit {
            pane: PaneId::TopLeft,
            row: 1,
            col: 0,
            offset_in_col_px: 50.0,
            offset_in_row_px: 5.0,
        })
    );

    // 2) TopRight pane (x=250 >= 240 -> sheet_x = 250 + 360 = 610 -> col 5 [600..720], y=20 < 45 -> row 0)
    assert_eq!(
        spatial.hit_test(250.0, 20.0, scroll_x, scroll_y, 1200.0, 800.0),
        Some(PaneHit {
            pane: PaneId::TopRight,
            row: 0,
            col: 5,
            offset_in_col_px: 10.0,
            offset_in_row_px: 20.0,
        })
    );

    // 3) BottomLeft pane (x=130 < 240 -> col 1, y=80 >= 75 -> sheet_y = 80 + 300 = 380 -> 75 + 10*30 = 375 -> row 12, off 5)
    assert_eq!(
        spatial.hit_test(130.0, 80.0, scroll_x, scroll_y, 1200.0, 800.0),
        Some(PaneHit {
            pane: PaneId::BottomLeft,
            row: 12,
            col: 1,
            offset_in_col_px: 10.0,
            offset_in_row_px: 5.0,
        })
    );

    // 4) Main (BottomRight) pane (x=250 -> col 5, y=80 -> row 12)
    assert_eq!(
        spatial.hit_test(250.0, 80.0, scroll_x, scroll_y, 1200.0, 800.0),
        Some(PaneHit {
            pane: PaneId::Main,
            row: 12,
            col: 5,
            offset_in_col_px: 10.0,
            offset_in_row_px: 5.0,
        })
    );

    // Canvas header hit-test
    assert_eq!(
        spatial.hit_test_canvas(10.0, 10.0, scroll_x, scroll_y, 1200.0, 800.0, 58.0, 28.0),
        Some(CanvasHit::LeadCorner)
    );
    assert_eq!(
        spatial.hit_test_canvas(308.0, 10.0, scroll_x, scroll_y, 1200.0, 800.0, 58.0, 28.0),
        Some(CanvasHit::ColHeader {
            col: 5,
            in_frozen_cols: false,
            offset_in_col_px: 10.0,
        })
    );
}

#[test]
fn fenwick_spatial_index_matches_linear_oracle_across_500_mutations() {
    let n = 128usize;
    let mut raw_heights = vec![30u16; n];
    let mut hidden = vec![false; n];
    let mut spatial = ViewportSpatialIndex::from_dimensions(&raw_heights, &[120; 16], 0, 0);

    let mut seed: u64 = 0x9E37_79B9_7F4A_7C15;
    let mut next_u32 = || -> u32 {
        seed ^= seed << 13;
        seed ^= seed >> 7;
        seed ^= seed << 17;
        (seed & 0xFFFF_FFFF) as u32
    };

    for _step in 0..500 {
        let idx = (next_u32() as usize) % n;
        if next_u32() % 3 == 0 {
            let h = (next_u32() % 2) == 0;
            hidden[idx] = h;
            spatial.set_row_hidden(idx as u32, h);
        } else {
            let sz = ((next_u32() % 90) + 15) as u16;
            raw_heights[idx] = sz;
            hidden[idx] = false;
            spatial.update_row_height(idx as u32, sz);
        }

        let eff: Vec<u64> = (0..n)
            .map(|i| if hidden[i] { 0 } else { raw_heights[i] as u64 })
            .collect();
        let total: u64 = eff.iter().sum();
        assert_eq!(spatial.total_height_px(), total);

        if total > 0 {
            let probe_y = (next_u32() as u64) % total;
            let (got_r, got_off) = spatial.row_at_y(probe_y as f64);
            let mut acc = 0u64;
            let mut exp_r = 0u32;
            let mut exp_off = 0.0f32;
            for (i, &sz) in eff.iter().enumerate() {
                if sz > 0 && probe_y >= acc && probe_y < acc + sz {
                    exp_r = i as u32;
                    exp_off = (probe_y - acc) as f32;
                    break;
                }
                acc += sz;
            }
            assert_eq!((got_r, got_off), (exp_r, exp_off));
        }
    }
}

/* ============================================================================
 * 4. FrameEncoder & RSF1 Binary Wire Layout Tests
 * ============================================================================ */

#[test]
fn rsf1_encoder_exact_byte_offsets_merges_frozen_shadows_dark_mode_immutability_and_zero_realloc() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;

    let dark_navy_border_style = wb.styles.intern(CellStyle {
        bold: true,
        italic: true,
        underline: UnderlineStyle::Single,
        fg_argb: Some(0xFF00_2060), // Dark navy text -> lifted >= 4.5:1 in Dark Mode!
        num_fmt_id: 4,              // "#,##0.00" -> "1.234.567,89" in vi-VN
        indent: 2,
        borders: CellBorders::all(BorderEdge::new(BorderStyle::Medium, Some(0xFF1A_237E))),
        ..CellStyle::default()
    });
    let checkbox_style = wb.styles.intern(CellStyle {
        checkbox: true,
        ..CellStyle::default()
    });

    let s_vi = wb.strings.intern("Nguyễn Đức Quý — Kế hoạch mẫu ệộữẳ");
    let s_cjk = wb.strings.intern("东莞ALDO 9×12 塑胶袋");
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(20, 10).unwrap();
        sheet.frozen_rows = 1;
        sheet.frozen_cols = 1;

        // A1 (frozen TopLeft): repeated Vietnamese string for string-pool deduplication check
        sheet.set_value_at(0, 0, CellValue::Text(s_vi)).unwrap();
        sheet.set_value_at(0, 1, CellValue::Text(s_vi)).unwrap(); // Same string -> deduplicated!
        sheet.set_value_at(1, 0, CellValue::Text(s_cjk)).unwrap();

        // Merged region B2:D4 (visual rows 1..=3, cols 1..=3 -> 3x3 = 9 cells)
        let r1 = sheet.rows.id_at(1).unwrap();
        let r3 = sheet.rows.id_at(3).unwrap();
        let c1 = sheet.cols.id_at(1).unwrap();
        let c3 = sheet.cols.id_at(3).unwrap();
        sheet.add_merge(MergedRegion::new(r1, c1, r3, c3)).unwrap();
        sheet.set_cell(
            r1,
            c1,
            CellValue::Number(1_234_567.89),
            None,
            dark_navy_border_style,
        );
        sheet.set_comment(
            r1,
            c1,
            Some(CellComment {
                author: "Quý".to_string(),
                text: "Kiểm tra vùng gộp".to_string(),
                resolved: false,
            }),
        );

        // Checkbox cell at E2 (row 1, col 4)
        let (r_cb, c_cb) = sheet.cell_ids_at(1, 4).unwrap();
        sheet.set_cell(r_cb, c_cb, CellValue::Bool(true), None, checkbox_style);

        // Error cell at F2 (row 1, col 5)
        sheet
            .set_value_at(1, 5, CellValue::Error(CellError::Spill))
            .unwrap();

        // AutoFilter on A1:F10 with active filter & ascending sort on B1 (col 1)
        let r0 = sheet.rows.id_at(0).unwrap();
        let r9 = sheet.rows.id_at(9).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        let c5 = sheet.cols.id_at(5).unwrap();
        sheet.auto_filter = Some(AutoFilterState {
            range: StableRange::new(r0, c0, r9, c5),
            column_filters: vec![ColumnFilter {
                col: c1,
                kind: ColumnFilterKind::Custom {
                    conditions: vec![rspreadsheet_model::FilterCondition {
                        operator: rspreadsheet_model::ComparisonOperator::Equal,
                        value: "*Kế hoạch*".to_owned(),
                    }],
                    any: false,
                },
            }],
            sort_specs: vec![SortSpec {
                col: c1,
                order: SortOrder::Ascending,
            }],
        });
    }

    let wb_immutable_snapshot = wb.clone();
    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut encoder = FrameEncoder::new();

    // --- Pass 1: Scroll = (0, 0) in Light Mode -> NO frozen shadows! ---
    let mut ctx0 = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 900.0, 500.0);
    let extra_sels = [VisualRect::normalized(5, 2, 6, 3)];
    ctx0.active_cell = Some((1, 1)); // Inside merge B2:D4 -> ActiveCell expands to 360x90!
    ctx0.primary_selection = Some(VisualRect::normalized(1, 1, 3, 3));
    ctx0.extra_selections = &extra_sels;
    ctx0.marching_ants = Some((VisualRect::normalized(0, 0, 0, 1), true));
    let peers = [PeerOverlayInput {
        peer_id: 0x1234,
        color_slot: 3, // Amber
        display_name: "Trần Minh",
        range: VisualRect::normalized(0, 0, 2, 2), // Crosses 4 freeze panes -> tag only in TopLeft!
        show_name_tag: true,
    }];
    ctx0.peers = &peers;
    let spills = [
        SpillOverlayInput {
            range: VisualRect::normalized(4, 1, 5, 2),
            blocked: false,
        },
        SpillOverlayInput {
            range: VisualRect::normalized(1, 5, 2, 5),
            blocked: true,
        },
    ];
    ctx0.spills = &spills;
    let finds = [FindMatchInput {
        row: 0,
        col: 0,
        is_current: true,
    }];
    ctx0.find_matches = &finds;

    let bytes_light = encoder.encode_viewport_frame(&ctx0).to_vec();
    if let Ok(dump4) = std::env::var("RSF1_FULL_4PANE_DUMP_PATH") {
        if !dump4.is_empty() {
            std::fs::write(dump4, &bytes_light).unwrap();
        }
    }

    // Verify raw Little-Endian Header byte offsets [0..32] directly!
    assert_eq!(&bytes_light[0..4], b"RSF1");
    assert_eq!(
        u32::from_le_bytes(bytes_light[0..4].try_into().unwrap()),
        RSF1_MAGIC
    );
    let flags_light = u16::from_le_bytes(bytes_light[4..6].try_into().unwrap());
    assert_eq!(flags_light & VIEWPORT_FLAG_SHOW_FROZEN_ROW_SHADOW, 0);
    assert_eq!(flags_light & VIEWPORT_FLAG_SHOW_FROZEN_COL_SHADOW, 0);
    assert_eq!(flags_light & VIEWPORT_FLAG_DARK_MODE, 0);
    assert_eq!(u16::from_le_bytes(bytes_light[6..8].try_into().unwrap()), 4); // 4 freeze panes!
    assert_eq!(
        f32::from_le_bytes(bytes_light[8..12].try_into().unwrap()),
        44.0 + 120.0
    );
    assert_eq!(
        f32::from_le_bytes(bytes_light[12..16].try_into().unwrap()),
        28.0 + 30.0
    );

    let decoded_light = decode_rsf1_frame(&bytes_light).expect("valid Light RSF1 frame");
    assert_eq!(
        decoded_light.header.string_pool_off as usize,
        RSF1_HEADER_BYTES
            + (decoded_light.cells.len() * RSF1_CELL_STRIDE)
            + (decoded_light.borders.len() * RSF1_BORDER_STRIDE)
            + (decoded_light.overlays.len() * RSF1_OVERLAY_STRIDE)
    );

    // Merged cell B2:D4 (`"1.234.567,89"`) must appear EXACTLY ONCE (not 9 times!) with 360x90 px
    let merged_hits: Vec<_> = decoded_light
        .cells
        .iter()
        .filter(|c| c.text == "1.234.567,89")
        .collect();
    assert_eq!(
        merged_hits.len(),
        1,
        "MergedRegion must be drawn exactly once"
    );
    let mc = &merged_hits[0].cmd;
    assert_eq!((mc.w_px, mc.h_px), (360.0, 90.0));
    assert_eq!(mc.fg_argb, 0xFF00_2060); // Unchanged in Light Mode!
    assert_eq!(mc.h_align(), Rsf1HAlign::Right);
    assert_eq!(mc.v_align(), Rsf1VAlign::Middle);
    assert!(mc.bold() && mc.italic() && mc.underline() && mc.has_comment_dot());
    assert_eq!(mc.indent_level(), 2);

    // String pool deduplication: A1 and B1 carry identical Vietnamese text -> identical `str_offset`!
    let vi_cells: Vec<_> = decoded_light
        .cells
        .iter()
        .filter(|c| c.text == "Nguyễn Đức Quý — Kế hoạch mẫu ệộữẳ")
        .collect();
    assert_eq!(vi_cells.len(), 2);
    assert_eq!(vi_cells[0].cmd.str_offset, vi_cells[1].cmd.str_offset);
    assert!(vi_cells[1].cmd.has_filter_btn());

    // Verify PeerPresence name tag appears ONLY in TopLeft pane (pane 0), not duplicated across all 4 panes!
    let peer_ovs: Vec<_> = decoded_light
        .overlays
        .iter()
        .filter(|o| o.cmd.kind == OverlayKind::PeerPresence)
        .collect();
    assert_eq!(peer_ovs.len(), 4);
    let tagged_peer_ovs: Vec<_> = peer_ovs
        .iter()
        .filter(|o| (o.cmd.flags & OVERLAY_PEER_SHOW_NAME_TAG) != 0)
        .collect();
    assert_eq!(tagged_peer_ovs.len(), 1);
    assert_eq!(tagged_peer_ovs[0].cmd.pane, PaneId::TopLeft.as_u8());
    assert_eq!(tagged_peer_ovs[0].label, "Trần Minh");
    assert_ne!(
        tagged_peer_ovs[0].cmd.flags & OVERLAY_PEER_HAS_MULTI_CELL_FILL,
        0
    );

    // Verify Checkbox, FilterButton, Selection+FillHandle, ActiveCell (360x90), MarchingAnts, Spill, FindMatch
    assert!(decoded_light.overlays.iter().any(|o| {
        o.cmd.kind == OverlayKind::Checkbox && (o.cmd.flags & OVERLAY_CHECKBOX_CHECKED) != 0
    }));
    assert!(decoded_light.overlays.iter().any(|o| {
        o.cmd.kind == OverlayKind::FilterButton
            && (o.cmd.flags & (OVERLAY_FILTER_ACTIVE | OVERLAY_FILTER_SORT_ASC))
                == (OVERLAY_FILTER_ACTIVE | OVERLAY_FILTER_SORT_ASC)
    }));
    assert!(decoded_light.overlays.iter().any(|o| {
        o.cmd.kind == OverlayKind::Selection
            && (o.cmd.flags & OVERLAY_SELECTION_HAS_FILL_HANDLE) != 0
    }));
    assert!(decoded_light.overlays.iter().any(|o| {
        o.cmd.kind == OverlayKind::ActiveCell && o.cmd.w_px == 360.0 && o.cmd.h_px == 90.0
    }));
    assert!(decoded_light.overlays.iter().any(|o| {
        o.cmd.kind == OverlayKind::MarchingAnts
            && (o.cmd.flags & OVERLAY_MARCHING_ANTS_IS_CUT) != 0
            && o.cmd.marching_ants_gap_argb() == ThemePalette::LIGHT.marching_ants_gap
    }));
    assert!(decoded_light
        .overlays
        .iter()
        .any(|o| o.cmd.kind == OverlayKind::SpillBorder));
    assert!(decoded_light
        .overlays
        .iter()
        .any(|o| o.cmd.kind == OverlayKind::SpillBlocked));
    assert!(decoded_light.overlays.iter().any(|o| {
        o.cmd.kind == OverlayKind::FindMatch && (o.cmd.flags & OVERLAY_FIND_CURRENT_MATCH) != 0
    }));

    // Verify BorderSegCmd packing (`Medium` = style 2, width 2.0px -> width_q8 = 512)
    assert_eq!(decoded_light.borders.len(), 4);
    for b in &decoded_light.borders {
        assert_eq!(b.line_style(), Some(Rsf1BorderLineStyle::Medium));
        assert_eq!(b.width_q8(), 512);
        assert_eq!(b.width_px(), 2.0);
        assert_eq!(b.color_argb, 0xFF1A_237E);
    }

    // --- Pass 2: Scroll = (25.0, 15.0) in Dark Mode -> frozen shadows ON + WCAG lifted colors + 0 Workbook mutation! ---
    encoder.set_theme_palette(ThemePalette::DARK);
    let mut ctx_dark =
        RenderFrameInput::new(&wb, sid, &spatial, 25.0, 15.0, 900.0, 500.0).with_dark_mode(true);
    ctx_dark.marching_ants = Some((VisualRect::normalized(0, 0, 0, 1), false));

    // Warm up once, then verify 50 consecutive frames reuse the exact same allocation (0 reallocations!)
    let _ = encoder.encode_viewport_frame(&ctx_dark);
    let warmed_ptr = encoder.buffer_ptr();
    let warmed_cap = encoder.buffer_capacity();
    for _ in 0..50 {
        let _ = encoder.encode_viewport_frame(&ctx_dark);
        assert_eq!(
            encoder.buffer_ptr(),
            warmed_ptr,
            "0 reallocations per frame"
        );
        assert_eq!(encoder.buffer_capacity(), warmed_cap);
    }

    let decoded_dark = decode_rsf1_frame(encoder.buffer()).expect("valid Dark RSF1 frame");
    assert!(decoded_dark.header.show_frozen_row_shadow());
    assert!(decoded_dark.header.show_frozen_col_shadow());
    assert!(decoded_dark.header.dark_mode());

    let mc_dark = decoded_dark
        .cells
        .iter()
        .find(|c| c.text == "1.234.567,89")
        .unwrap();
    assert_ne!(mc_dark.cmd.fg_argb, 0xFF00_2060);
    assert!(
        CellInkMap::contrast(mc_dark.cmd.fg_argb, ThemePalette::DARK.cell_back) >= 4.5,
        "Dark Mode cell text must be lifted to >= 4.5:1"
    );
    for b in &decoded_dark.borders {
        assert_ne!(b.color_argb, 0xFF1A_237E);
        assert!(
            CellInkMap::contrast(b.color_argb, ThemePalette::DARK.cell_back) >= 3.0,
            "Dark Mode border must be lifted to >= 3.0:1"
        );
    }
    assert!(decoded_dark.overlays.iter().any(|o| {
        o.cmd.kind == OverlayKind::MarchingAnts
            && (o.cmd.flags & OVERLAY_MARCHING_ANTS_DARK_GAP) != 0
            && o.cmd.marching_ants_gap_argb() == ThemePalette::DARK.marching_ants_gap
    }));

    // CRITICAL: Workbook data & styles remain 100% identical after Dark Mode rendering!
    assert_eq!(wb, wb_immutable_snapshot);
}

#[test]
fn rsf1_decoder_rejects_corrupted_truncated_and_overflow_buffers_and_truncates_64kb_utf8_safely() {
    // 1. > 65,535-byte multi-byte Vietnamese + 4-byte UTF-8 string must back up cleanly to char boundary!
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let huge_vi = "ệ🔥".repeat(10_000); // 7 bytes * 10,000 = 70,000 bytes; 65,535 lands mid-4-byte char -> 65,534!
    let str_id = wb.strings.intern(&huge_vi);
    wb.sheet_mut(sid)
        .unwrap()
        .set_value_at(0, 0, CellValue::Text(str_id))
        .unwrap();
    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut enc = FrameEncoder::new();
    let ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 400.0, 200.0);
    let valid_frame = enc.encode_viewport_frame(&ctx).to_vec();
    let decoded = decode_rsf1_frame(&valid_frame).expect("64KB-clamped UTF-8 must decode cleanly");
    assert_eq!(decoded.cells[0].cmd.str_byte_len, 65_534);
    assert_eq!(decoded.cells[0].text.len(), 65_534);
    assert!(decoded.cells[0].text.starts_with("ệ🔥"));

    // 2. Intentional corruption tests (proves decoder guards every error class!)
    // (a) Short buffer
    assert!(matches!(
        decode_rsf1_frame(&valid_frame[..31]),
        Err(Rsf1DecodeError::BufferTooShort { len: 31 })
    ));

    // (b) Bad magic
    let mut bad_magic = valid_frame.clone();
    bad_magic[0] = b'X';
    assert!(matches!(
        decode_rsf1_frame(&bad_magic),
        Err(Rsf1DecodeError::InvalidMagic(_))
    ));

    // (c) Reserved viewport_flags bit
    let mut bad_flags = valid_frame.clone();
    bad_flags[5] = 0x80;
    assert!(matches!(
        decode_rsf1_frame(&bad_flags),
        Err(Rsf1DecodeError::ReservedViewportFlags(_))
    ));

    // (d) Invalid pane_count = 0 and 5
    for bad_p in [0u16, 5u16] {
        let mut buf = valid_frame.clone();
        buf[6..8].copy_from_slice(&bad_p.to_le_bytes());
        assert!(matches!(
            decode_rsf1_frame(&buf),
            Err(Rsf1DecodeError::InvalidPaneCount(_))
        ));
    }

    // (e) Negative / NaN frozen_x_px
    for bad_fx in [-1.0_f32, f32::NAN] {
        let mut buf = valid_frame.clone();
        buf[8..12].copy_from_slice(&bad_fx.to_le_bytes());
        assert!(matches!(
            decode_rsf1_frame(&buf),
            Err(Rsf1DecodeError::InvalidFrozenBounds)
        ));
    }

    // (f) Overflowing u32::MAX cell_count
    let mut overflow_cells = valid_frame.clone();
    overflow_cells[16..20].copy_from_slice(&u32::MAX.to_le_bytes());
    assert!(matches!(
        decode_rsf1_frame(&overflow_cells),
        Err(Rsf1DecodeError::SectionOutOfBounds { .. })
    ));

    // (g) Invalid UTF-8 byte 0xFF inside string pool
    let pool_off = decoded.header.string_pool_off as usize;
    let mut bad_utf8 = valid_frame.clone();
    bad_utf8[pool_off] = 0xFF;
    assert!(matches!(
        decode_rsf1_frame(&bad_utf8),
        Err(Rsf1DecodeError::InvalidUtf8 { .. })
    ));

    // (h) Negative cell width
    let mut neg_w = valid_frame.clone();
    neg_w[32 + 8..32 + 12].copy_from_slice(&(-5.0_f32).to_le_bytes());
    assert!(matches!(
        decode_rsf1_frame(&neg_w),
        Err(Rsf1DecodeError::InvalidGeometry {
            section: "CellDrawCmd",
            index: 0
        })
    ));

    // (i) Unknown OverlayKind = 99
    let ov_off = RSF1_HEADER_BYTES + (decoded.header.cell_count as usize) * RSF1_CELL_STRIDE;
    let mut bad_ov = valid_frame.clone();
    bad_ov[ov_off] = 99;
    assert!(matches!(
        decode_rsf1_frame(&bad_ov),
        Err(Rsf1DecodeError::InvalidOverlayKind {
            raw_kind: 99,
            index: 0
        })
    ));
}

#[test]
fn border_seg_cmd_wire_layout_matches_js_rsf1_codec_byte_for_byte() {
    let b = BorderSegCmd::new(
        10.5,
        20.25,
        130.5,
        20.25,
        0xFF1D_6AD0,
        Rsf1BorderLineStyle::Double, // 6
        PaneId::BottomLeft.as_u8(),  // 2
        768,                         // 3.0px * 256 = 0x0300
    );
    let mut raw = Vec::with_capacity(24);
    raw.extend_from_slice(&b.x1_px.to_le_bytes());
    raw.extend_from_slice(&b.y1_px.to_le_bytes());
    raw.extend_from_slice(&b.x2_px.to_le_bytes());
    raw.extend_from_slice(&b.y2_px.to_le_bytes());
    raw.extend_from_slice(&b.color_argb.to_le_bytes());
    raw.extend_from_slice(&b.style_and_pane.to_le_bytes());

    assert_eq!(raw.len(), 24);
    assert_eq!(raw[20], 6); // lineStyle at byte 20
    assert_eq!(raw[21], 2); // pane at byte 21
    assert_eq!(u16::from_le_bytes([raw[22], raw[23]]), 768); // widthQ8 at bytes 22..24
}

/* ============================================================================
 * 5. Print Pagination Engine (`paginate_for_print`) — 15 Cols × 120 Rows + Merges + Light-Only
 * ============================================================================ */

#[test]
fn paginate_15x120_fit_to_width_1_repeat_rows_0_1_never_splits_cells_or_staggered_merges_and_ignores_dark_mode(
) {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;

    // Explicit dark navy style to verify Print output NEVER runs Dark Mode CellInkMap lifting!
    let dark_ink_style = wb.styles.intern(CellStyle {
        fg_argb: Some(0xFF00_2060),
        h_align: HorizontalAlign::Center,
        v_align: VerticalAlign::Middle,
        ..CellStyle::default()
    });

    let mut registered_merges: Vec<VisualRect> = Vec::new();
    {
        let title_str = wb.strings.intern("BÁO CÁO TỒN KHO 2026");
        let col_hdr_str = wb.strings.intern("Cột dữ liệu");
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(120, 15).unwrap();

        // Populate 15 cols × 120 rows (rows 0..=1 are title header rows)
        for c in 0..15u32 {
            let (r0, cid) = sheet.cell_ids_at(0, c).unwrap();
            sheet.set_cell(r0, cid, CellValue::Text(title_str), None, dark_ink_style);
            let (r1, _) = sheet.cell_ids_at(1, c).unwrap();
            sheet.set_cell(r1, cid, CellValue::Text(col_hdr_str), None, dark_ink_style);
        }
        for r in 2..120u32 {
            for c in 0..15u32 {
                sheet
                    .set_value_at(r, c, CellValue::Number(((r * 100) + c) as f64))
                    .unwrap();
            }
        }

        // Hide row 15 and col 7 to ensure hidden axes are excluded cleanly
        let hidden_rid = sheet.rows.id_at(15).unwrap();
        sheet.rows.set_metric(
            hidden_rid,
            AxisMetric {
                size_px: 30,
                explicitly_sized: false,
                hidden: true,
                hidden_by_hand: false,
                hidden_by_filter: false,
                outline_level: 0,
                collapsed: false,
            },
        );
        let hidden_cid = sheet.cols.id_at(7).unwrap();
        sheet.cols.set_metric(
            hidden_cid,
            AxisMetric {
                size_px: 120,
                explicitly_sized: false,
                hidden: true,
                hidden_by_hand: false,
                hidden_by_filter: false,
                outline_level: 0,
                collapsed: false,
            },
        );

        // Add multi-row & staggered merges right near natural vertical page boundaries (~55–65 rows)
        // Staggered pair: A54:B57 (rows 53..=56) and C56:D60 (rows 55..=59) -> transitive cluster 53..=59!
        let merge_specs = [
            (20u32, 1u32, 23u32, 3u32),
            (53u32, 0u32, 56u32, 1u32),
            (55u32, 2u32, 59u32, 3u32),
            (85u32, 4u32, 88u32, 6u32),
            (110u32, 10u32, 113u32, 12u32),
        ];
        for (r1, c1, r2, c2) in merge_specs {
            let m = MergedRegion::new(
                sheet.rows.id_at(r1).unwrap(),
                sheet.cols.id_at(c1).unwrap(),
                sheet.rows.id_at(r2).unwrap(),
                sheet.cols.id_at(c2).unwrap(),
            );
            sheet.add_merge(m).unwrap();
            registered_merges.push(VisualRect::normalized(r1, c1, r2, c2));
        }

        // Configure PageSetup: A4 Portrait, `fit_to_width = 1` (Fit All Columns on One Page), repeat rows `0..=1`
        let r0_id = sheet.rows.id_at(0).unwrap();
        let r1_id = sheet.rows.id_at(1).unwrap();
        sheet.page_setup.paper_size = PaperSize::A4;
        sheet.page_setup.orientation = PageOrientation::Portrait;
        sheet.page_setup.use_fit_to_page = true;
        sheet.page_setup.fit_to_width = Some(1);
        sheet.page_setup.fit_to_height = None;
        sheet.page_setup.print_title_rows = Some((r0_id, r1_id));
        sheet.page_setup.print_gridlines = true;
        sheet.page_setup.header_footer = HeaderFooterSetup {
            odd_header: Some("Sổ kho — &A".to_string()),
            odd_footer: Some("Trang &P / &N".to_string()),
            ..HeaderFooterSetup::default()
        };
    }

    // Put an encoder in Dark Mode and call `encoder.paginate_for_print(&wb, sid)` to verify Dark Mode is ignored!
    let mut dark_encoder = FrameEncoder::with_palette(ThemePalette::DARK);
    let pages = dark_encoder.paginate_for_print(&wb, sid);

    assert!(
        pages.len() >= 2,
        "120 rows at scaled A4 portrait must span multiple vertical pages (got {})",
        pages.len()
    );

    let mut collected_body_rows = Vec::new();
    for (idx, page) in pages.iter().enumerate() {
        assert_eq!(page.page_number, (idx as u32) + 1);
        assert_eq!(page.total_pages, pages.len() as u32);
        assert_eq!(
            page.col_band_index, 0,
            "fit_to_width=1 must fit all 14 visible columns on 1 horizontal band"
        );
        assert!(
            page.scale < 1.0 && page.scale > 0.25,
            "14 visible cols * 120px = 1680px must scale down to A4 printable width (scale={})",
            page.scale
        );
        assert!(
            page.content_width_px <= page.printable_width_px + 0.5,
            "scaled content width {} exceeds printable width {}",
            page.content_width_px,
            page.printable_width_px
        );
        assert!(
            page.content_height_px <= page.printable_height_px + 0.5,
            "page {} scaled content height {} exceeds printable height {}",
            page.page_number,
            page.content_height_px,
            page.printable_height_px
        );

        // Repeat header rows `0..=1` present at top of EVERY page!
        assert_eq!(page.repeated_rows, vec![0, 1]);
        assert!(!page.body_rows.contains(&0) && !page.body_rows.contains(&1));
        assert!(
            !page.body_rows.contains(&15),
            "hidden row 15 must be skipped"
        );
        assert!(!page.body_cols.contains(&7), "hidden col 7 must be skipped");
        assert_eq!(page.body_cols.len(), 14); // 15 cols minus 1 hidden col

        assert_eq!(
            page.footer_text,
            format!("Trang {} / {}", page.page_number, page.total_pages)
        );

        // Verify Light-Mode colors on every printed cell (NEVER Dark Mode `#2B2724` or lifted ink!)
        for cell in &page.cells {
            assert_eq!(
                cell.bg_argb, 0xFFFF_FFFF,
                "print paper background must be #FFFFFF"
            );
            if cell.visual_row <= 1 {
                assert_eq!(
                    cell.fg_argb, 0xFF00_2060,
                    "dark navy ink must NOT be lifted by Dark Mode CellInkMap on print!"
                );
            } else {
                assert_eq!(cell.fg_argb, ThemePalette::LIGHT.cell_text);
            }
        }

        // Also test encoding this print page into RSF1 commands via `dark_encoder` -> must clear DARK_MODE bit!
        let print_rsf1 = decode_rsf1_frame(dark_encoder.encode_print_page_frame(page)).unwrap();
        assert!(!print_rsf1.header.dark_mode());

        collected_body_rows.extend_from_slice(&page.body_rows);
    }

    // Verify `body_rows` across all pages forms an exact partition of visible rows `2..120` (excluding hidden 15)
    let expected_body_rows: Vec<u32> = (2..120).filter(|&r| r != 15).collect();
    assert_eq!(collected_body_rows, expected_body_rows);

    // Verify NO merged region (including staggered pair 53..=56 & 55..=59) is split across pages!
    for m in &registered_merges {
        let mut containing_pages = 0usize;
        for page in &pages {
            let all_r = page.all_rows();
            let all_c = page.all_cols();
            let has_any_r = all_r.iter().any(|&r| r >= m.top_row && r <= m.bottom_row);
            let has_all_r = (m.top_row..=m.bottom_row)
                .filter(|&r| r != 15)
                .all(|r| all_r.contains(&r));
            let has_all_c = (m.left_col..=m.right_col)
                .filter(|&c| c != 7)
                .all(|c| all_c.contains(&c));
            if has_any_r {
                assert!(
                    has_all_r && has_all_c,
                    "merge {m:?} was torn across page {} (page rows: {:?})",
                    page.page_number,
                    page.body_rows
                );
                containing_pages += 1;
            }
        }
        assert_eq!(
            containing_pages, 1,
            "merge {m:?} must appear intact on exactly 1 page"
        );
    }
}

#[test]
fn paginate_fit_sheet_on_one_page_manual_break_cutting_a_merge_and_oversized_single_cell() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(22, 6).unwrap();
        for r in 0..22u32 {
            sheet
                .set_value_at(r, 0, CellValue::Number(r as f64))
                .unwrap();
            sheet
                .set_value_at(r, 5, CellValue::Number((r * 10) as f64))
                .unwrap();
        }
        // Merge rows 10..=13 on col 0..=1
        let m = MergedRegion::new(
            sheet.rows.id_at(10).unwrap(),
            sheet.cols.id_at(0).unwrap(),
            sheet.rows.id_at(13).unwrap(),
            sheet.cols.id_at(1).unwrap(),
        );
        sheet.add_merge(m).unwrap();

        // A manual break inside the merge stays where the user put it, as in Excel.
        sheet
            .page_setup
            .manual_row_breaks
            .push(sheet.rows.id_at(12).unwrap());
        sheet.page_setup.paper_size = PaperSize::Letter;
        sheet.page_setup.orientation = PageOrientation::Landscape;
        sheet.page_setup.use_fit_to_page = false;
        sheet.page_setup.scale_percent = 100;
    }

    let manual_pages = paginate_for_print(&wb, sid);
    assert_eq!(manual_pages.len(), 2);
    assert_eq!(manual_pages[0].paper_width_mm, 279.4);
    assert_eq!(manual_pages[0].paper_height_mm, 215.9);
    assert_eq!(manual_pages[0].body_rows, (0..12).collect::<Vec<u32>>());
    assert_eq!(manual_pages[1].body_rows, (12..22).collect::<Vec<u32>>());

    // Fit Sheet on One Page (`fit_to_width = 1, fit_to_height = 1`) on larger 60x12 table -> exactly 1 page!
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(60, 12).unwrap();
        sheet
            .set_value_at(59, 11, CellValue::Number(999.0))
            .unwrap();
        sheet.page_setup.use_fit_to_page = true;
        sheet.page_setup.fit_to_width = Some(1);
        sheet.page_setup.fit_to_height = Some(1);
    }
    let one_page = paginate_for_print(&wb, sid);
    assert_eq!(one_page.len(), 1);
    assert_eq!(one_page[0].body_rows.len(), 60);
    assert_eq!(one_page[0].body_cols.len(), 12);

    // Oversized single cell (row 5 height = 3,000px > entire A4 page) must still advance without hanging!
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.page_setup.use_fit_to_page = false;
        sheet.page_setup.manual_row_breaks.clear();
        let tall_id = sheet.rows.id_at(5).unwrap();
        sheet.rows.set_metric(tall_id, AxisMetric::explicit(3_000));
    }
    let oversized_pages = paginate_for_print_with_culture(&wb, sid, &NumberCulture::EN_US);
    assert!(oversized_pages.iter().any(|p| p.body_rows == vec![5]));
}

struct MockHighlightProvider;

impl CellLookProvider for MockHighlightProvider {
    fn try_get_look(&self, visual_row: u32, visual_col: u32) -> Option<CellLook> {
        if visual_row == 0 && visual_col == 0 {
            Some(CellLook {
                back_argb: 0xFFFE_F3C7,
                text_argb: 0xFF92_400E,
                add_styles: AddedFontStyles::new(true, false, false, true),
                text_indent_left_px: 20.0,
                ..CellLook::default()
            })
        } else {
            None
        }
    }
}

#[test]
fn custom_cell_look_provider_and_databar_overlay_round_trip_through_rsf1() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(3, 2).unwrap();
        sheet.set_value_at(0, 0, CellValue::Number(25.0)).unwrap();
        sheet.set_value_at(1, 0, CellValue::Number(100.0)).unwrap();
        let r0 = sheet.rows.id_at(0).unwrap();
        let r1 = sheet.rows.id_at(1).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r0, c0, r1, c0)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Number(0.0),
                max: CfValueObject::Number(100.0),
                fill_argb: 0xFF42_95F5,
                border_argb: None,
                negative_fill_argb: None,
                show_value: true,
            },
        });
    }

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut enc = FrameEncoder::new();
    let provider = MockHighlightProvider;
    let mut ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 400.0, 200.0)
        .without_headers()
        .with_data_bar_overlays(true);
    ctx.look_provider = Some(&provider);

    let decoded = decode_rsf1_frame(enc.encode_viewport_frame(&ctx)).unwrap();
    let a1 = &decoded.cells[0];
    assert_eq!(a1.cmd.bg_argb, 0xFFFE_F3C7);
    assert_eq!(a1.cmd.fg_argb, 0xFF92_400E);
    assert!(a1.cmd.bold() && a1.cmd.strike());
    assert_eq!(a1.cmd.indent_level(), 2);

    let bars: Vec<_> = decoded
        .overlays
        .iter()
        .filter(|o| o.cmd.kind == OverlayKind::DataBar)
        .collect();
    assert_eq!(bars.len(), 2);
    assert!((bars[0].cmd.data_bar_ratio() - 0.25).abs() < 1e-4);
    assert!((bars[1].cmd.data_bar_ratio() - 1.0).abs() < 1e-4);
}

#[test]
fn icon_sets_are_drawn_at_the_left_of_their_cells() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let sheet = wb.sheet_mut(sid).unwrap();
    for (row, value) in [1.0, 5.0, 9.0].into_iter().enumerate() {
        sheet
            .set_value_at(row as u32, 0, CellValue::Number(value))
            .unwrap();
    }
    let ranges = vec![sheet
        .stable_range(VisualRect {
            top_row: 0,
            left_col: 0,
            bottom_row: 2,
            right_col: 0,
        })
        .unwrap()];
    let threshold = |percent| (CfValueObject::Percent(percent), true);
    sheet.conditional_formats.push(ConditionalFormatRule {
        id: RuleId(1),
        ranges,
        priority: 1,
        stop_if_true: false,
        kind: ConditionalFormatKind::IconSet {
            kind: IconSetKind::Flags3,
            thresholds: vec![threshold(0.0), threshold(33.0), threshold(67.0)],
            reverse: false,
            show_value: true,
        },
    });

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 400.0, 200.0).without_headers();
    let mut enc = FrameEncoder::new();
    let decoded = decode_rsf1_frame(enc.encode_viewport_frame(&ctx)).unwrap();
    let icons: Vec<_> = decoded
        .overlays
        .iter()
        .filter(|o| o.cmd.kind == OverlayKind::CellIcon)
        .map(|o| (o.cmd.aux >> 8, o.cmd.aux & 0xFF, o.cmd.x_px, o.cmd.w_px))
        .collect();
    let flags = IconSetKind::Flags3 as u16;
    assert_eq!(
        icons,
        [
            (flags, 0, 3.0, 16.0),
            (flags, 1, 3.0, 16.0),
            (flags, 2, 3.0, 16.0)
        ]
    );
}

#[test]
fn round2_adversarial_empty_sheets_all_hidden_axes_hidden_freeze_panes_and_js_wire_dump() {
    // 1. Missing SheetId & completely empty Workbook -> 0 panic, valid empty RSF1 & empty print pages
    let empty_wb = Workbook::empty();
    let empty_spatial = ViewportSpatialIndex::new();
    let mut enc = FrameEncoder::new();
    let empty_ctx = RenderFrameInput::new(
        &empty_wb,
        SheetId(99),
        &empty_spatial,
        0.0,
        0.0,
        800.0,
        600.0,
    );
    let empty_dec = decode_rsf1_frame(enc.encode_viewport_frame(&empty_ctx)).unwrap();
    assert_eq!(empty_dec.header.cell_count, 0);
    assert_eq!(empty_dec.header.pane_count, 1);
    assert!(paginate_for_print(&empty_wb, SheetId(99)).is_empty());

    // 2. Sheet with 100% hidden rows -> 0 panic on row_at_y, visible_range, hit_test, encode, paginate
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(5, 4).unwrap();
        sheet.set_value_at(0, 0, CellValue::Number(42.0)).unwrap();
        for r in 0..5 {
            let rid = sheet.rows.id_at(r).unwrap();
            sheet.rows.set_metric(
                rid,
                AxisMetric {
                    size_px: 30,
                    explicitly_sized: false,
                    hidden: true,
                    hidden_by_hand: false,
                    hidden_by_filter: false,
                    outline_level: 0,
                    collapsed: false,
                },
            );
        }
    }
    let all_hidden_spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    assert_eq!(all_hidden_spatial.total_height_px(), 0);
    assert_eq!(all_hidden_spatial.row_at_y(100.0), (0, 0.0));
    assert_eq!(
        all_hidden_spatial.visible_range(0.0, 0.0, 500.0, 300.0).0,
        None
    );
    assert_eq!(
        all_hidden_spatial.hit_test(50.0, 50.0, 0.0, 0.0, 500.0, 300.0),
        None
    );
    let hidden_ctx = RenderFrameInput::new(&wb, sid, &all_hidden_spatial, 0.0, 0.0, 500.0, 300.0);
    let hidden_dec = decode_rsf1_frame(enc.encode_viewport_frame(&hidden_ctx)).unwrap();
    assert_eq!(hidden_dec.header.cell_count, 0);
    assert!(paginate_for_print(&wb, sid).is_empty());

    // 3. Frozen rows 0..2 are ALL hidden while rows 2..6 are visible -> overlays still emit cleanly on Main!
    for r in 2..5 {
        let rid = wb.sheet(sid).unwrap().rows.id_at(r).unwrap();
        wb.sheet_mut(sid).unwrap().rows.reset_metric(rid);
    }
    wb.sheet_mut(sid).unwrap().frozen_rows = 2;
    let partial_spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    assert_eq!(partial_spatial.frozen_height_px(), 0);
    let mut partial_ctx =
        RenderFrameInput::new(&wb, sid, &partial_spatial, 0.0, 10.0, 600.0, 400.0);
    partial_ctx.table_mode = true;
    partial_ctx.hide_gridlines = true;
    partial_ctx.emit_cell_coord_tags = true;
    partial_ctx.active_cell = Some((2, 1));
    partial_ctx.primary_selection = Some(VisualRect::normalized(2, 1, 3, 2));
    partial_ctx.page_break_rows = &[3];
    partial_ctx.page_break_cols = &[2];
    let partial_bytes = enc.encode_viewport_frame(&partial_ctx).to_vec();
    let partial_dec = decode_rsf1_frame(&partial_bytes).unwrap();
    assert_eq!(partial_dec.header.pane_count, 1);
    assert!(!partial_dec.header.show_frozen_row_shadow());
    assert!(partial_dec.header.table_mode());
    assert!(partial_dec.header.hide_gridlines());
    assert!(partial_dec
        .overlays
        .iter()
        .any(|o| o.cmd.kind == OverlayKind::ActiveCell));
    assert!(partial_dec
        .overlays
        .iter()
        .any(|o| o.cmd.kind == OverlayKind::CellCoordTag));
    assert_eq!(
        partial_dec
            .overlays
            .iter()
            .filter(|o| o.cmd.kind == OverlayKind::PageBreak)
            .count(),
        2
    );

    // Optional live wire dump for cross-language Node.js `@rspreadsheet/core` `Rsf1FrameView` check
    if let Ok(dump_path) = std::env::var("RSF1_WIRE_DUMP_PATH") {
        if !dump_path.is_empty() {
            std::fs::write(dump_path, &partial_bytes).unwrap();
        }
    }
}

#[test]
fn round2_three_stop_color_scale_negative_databar_cross_sheet_cf_and_multipage_fit() {
    let mut wb = Workbook::new();
    let sid1 = wb.active_sheet;
    let sid2 = wb.add_sheet("Kho hàng").unwrap();
    wb.sheet_mut(sid2)
        .unwrap()
        .set_value_at(1, 1, CellValue::Number(50.0))
        .unwrap(); // 'Kho hàng'!B2 = 50.0

    {
        let sheet = wb.sheet_mut(sid1).unwrap();
        sheet.ensure_grid_size(30, 10).unwrap();
        for (r, v) in [-50.0, -25.0, 0.0, 50.0, 100.0].into_iter().enumerate() {
            sheet
                .set_value_at(r as u32, 0, CellValue::Number(v))
                .unwrap();
        }
        for r in 0..30u32 {
            for c in 1..10u32 {
                sheet
                    .set_value_at(r, c, CellValue::Number((r + c) as f64))
                    .unwrap();
            }
        }

        let r0 = sheet.rows.id_at(0).unwrap();
        let r4 = sheet.rows.id_at(4).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        let rng = StableRange::new(r0, c0, r4, c0);

        // 3-stop ColorScale + Negative DataBar + Reversed Quarters5 + Cross-sheet CellValue `='Kho hàng'!B2`
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![rng],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::CellValue {
                operator: ComparisonOperator::Equal,
                formula1: "='Kho hàng'!B2".to_string(),
                formula2: None,
                style: DxfStyle {
                    strike: Some(true),
                    ..DxfStyle::default()
                },
            },
        });
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![rng],
            priority: 2,
            stop_if_true: false,
            kind: ConditionalFormatKind::ColorScale {
                min: (CfValueObject::Min, 0xFFFF_0000),
                mid: Some((CfValueObject::Percentile(50.0), 0xFFFF_FF00)),
                max: (CfValueObject::Max, 0xFF00_FF00),
            },
        });
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![rng],
            priority: 3,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Min,
                max: CfValueObject::Max,
                fill_argb: 0xFF42_95F5,
                border_argb: None,
                negative_fill_argb: Some(0xFFE5_3935),
                show_value: true,
            },
        });
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![rng],
            priority: 4,
            stop_if_true: false,
            kind: ConditionalFormatKind::IconSet {
                kind: IconSetKind::Quarters5,
                thresholds: Vec::new(),
                reverse: true,
                show_value: true,
            },
        });

        // Multi-page fit: fit_to_width = 2, fit_to_height = 2, black_and_white = true, OverThenDown
        sheet.page_setup.paper_size = PaperSize::CustomMm {
            width_mm: -5.0, // Invalid -> safely falls back to A4 210x297mm!
            height_mm: f32::NAN,
        };
        sheet.page_setup.use_fit_to_page = true;
        sheet.page_setup.fit_to_width = Some(2);
        sheet.page_setup.fit_to_height = Some(2);
        sheet.page_setup.black_and_white = true;
        sheet.page_setup.page_order = rspreadsheet_model::PageOrder::OverThenDown;
        sheet.page_setup.print_headings = true;
        sheet.page_setup.header_footer.different_first = true;
        sheet.page_setup.header_footer.different_odd_even = true;
        sheet.page_setup.header_footer.first_header = Some("Trang đầu &P".to_string());
        sheet.page_setup.header_footer.even_header = Some("Trang chẵn &P".to_string());
        sheet.page_setup.header_footer.odd_header = Some("Trang lẻ &P".to_string());
    }

    let eval = SheetConditionalLookEvaluator::new(&wb, wb.sheet(sid1).unwrap(), None);
    // Row 1 (-25.0): negative DataBar in #E53935!
    let neg_look = eval.try_get_look(1, 0).unwrap();
    let neg_bar = neg_look.data_bar.unwrap();
    assert!(neg_bar.is_negative);
    assert_eq!(neg_bar.fill_argb, 0xFFE5_3935);
    // Row 0 (-50.0, minimum) with `reverse: true` on `Quarters5` gets highest reversed icon index 4!
    assert_eq!(eval.try_get_look(0, 0).unwrap().icon.unwrap().icon_index, 4);
    // Row 3 (50.0 == 'Kho hàng'!B2) gets strike = true!
    assert!(eval.try_get_look(3, 0).unwrap().add_styles.strike());

    let pages = paginate_for_print(&wb, sid1);
    assert!(!pages.is_empty() && pages.len() <= 4);
    assert_eq!(pages[0].paper_width_mm, 210.0);
    assert_eq!(pages[0].paper_height_mm, 297.0);
    assert_eq!(pages[0].header_text, "Trang đầu 1");
    if pages.len() >= 2 {
        assert_eq!(pages[1].header_text, "Trang chẵn 2");
    }
    for p in &pages {
        for c in &p.cells {
            assert_eq!(c.bg_argb, 0xFFFF_FFFF);
            assert_eq!(c.fg_argb, 0xFF00_0000); // black_and_white = true!
        }
    }
}

/* ============================================================================
 * 6. Round 1 Verifier (#64) Regression Suite — N1..N4, V1..V6, L1..L3
 * ============================================================================ */

#[test]
fn regression_n1_databar_overlay_kind_13_exact_32b_wire_layout() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(2, 1).unwrap();
        sheet.set_value_at(0, 0, CellValue::Number(-50.0)).unwrap();
        sheet.set_value_at(1, 0, CellValue::Number(100.0)).unwrap();
        let r0 = sheet.rows.id_at(0).unwrap();
        let r1 = sheet.rows.id_at(1).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r0, c0, r1, c0)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Min,
                max: CfValueObject::Max,
                fill_argb: 0xFF42_95F5,
                border_argb: Some(0xFF1D_6AD0),
                negative_fill_argb: Some(0xFFE5_3935),
                show_value: true,
            },
        });
    }

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut enc = FrameEncoder::new();
    let ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 400.0, 200.0);
    let raw = enc.encode_viewport_frame(&ctx).to_vec();
    if let Ok(dump_path) = std::env::var("RSF1_DATABAR_DUMP_PATH") {
        if !dump_path.is_empty() {
            std::fs::write(dump_path, &raw).unwrap();
        }
    }
    let dec = decode_rsf1_frame(&raw).expect("valid RSF1 with DataBar=13");

    let overlays_off = RSF1_HEADER_BYTES
        + (dec.header.cell_count as usize) * RSF1_CELL_STRIDE
        + (dec.header.border_count as usize) * RSF1_BORDER_STRIDE;

    let mut found_databar_records = 0usize;
    for i in 0..(dec.header.overlay_count as usize) {
        let base = overlays_off + i * RSF1_OVERLAY_STRIDE;
        if raw[base] == OverlayKind::DataBar as u8 {
            assert_eq!(raw[base], 13);
            assert_eq!(raw[base + 1], PaneId::Main.as_u8());
            let flags = u16::from_le_bytes([raw[base + 2], raw[base + 3]]);
            let x_px = f32::from_le_bytes(raw[base + 4..base + 8].try_into().unwrap());
            let y_px = f32::from_le_bytes(raw[base + 8..base + 12].try_into().unwrap());
            let w_px = f32::from_le_bytes(raw[base + 12..base + 16].try_into().unwrap());
            let h_px = f32::from_le_bytes(raw[base + 16..base + 20].try_into().unwrap());
            let color_argb = u32::from_le_bytes(raw[base + 20..base + 24].try_into().unwrap());
            let str_off = u32::from_le_bytes(raw[base + 24..base + 28].try_into().unwrap());
            let str_len = u16::from_le_bytes([raw[base + 28], raw[base + 29]]);
            let aux = u16::from_le_bytes([raw[base + 30], raw[base + 31]]);

            assert!(x_px.is_finite() && y_px.is_finite() && w_px > 0.0 && h_px > 0.0);
            assert_ne!(flags & OVERLAY_DATABAR_HAS_BORDER, 0);
            assert_eq!(str_off, 0);
            assert_eq!(str_len, 0);
            assert!(aux > 0 && aux <= 1000);
            if found_databar_records == 0 {
                assert_ne!(flags & OVERLAY_DATABAR_IS_NEGATIVE, 0);
                assert_eq!(color_argb, 0xFFE5_3935);
                assert_eq!(aux, 333);
            } else {
                assert_eq!(flags & OVERLAY_DATABAR_IS_NEGATIVE, 0);
                assert_eq!(color_argb, 0xFF42_95F5);
                assert_eq!(aux, 667);
            }
            found_databar_records += 1;
        }
    }
    assert_eq!(found_databar_records, 2);
}

#[test]
fn regression_n2_f64_coordinate_projection_prevents_f32_cancellation_at_1m_rows_and_4_8e9_px() {
    // 1) 1,048,576-row grid (30px rows) scrolled 1px at a time across 30_000_000..=30_000_003 (> 2^24)
    let mut wb = Workbook::empty();
    let sid = SheetId(1);
    let mut mega = SheetStore::with_dimensions(sid, "Mega1M", EXCEL_MAX_ROWS, 4);
    for r in 1_000_000..1_000_005u32 {
        mega.set_value_at(r, 0, CellValue::Number(r as f64))
            .unwrap();
    }
    wb.sheets.push(mega);
    wb.active_sheet = sid;

    let mut spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut enc = FrameEncoder::new();

    // Row 1_000_000 starts at content Y = 30_000_000 px; col header height = 28 px.
    let expected_first_three = [
        [28.0_f32, 58.0, 88.0],
        [27.0_f32, 57.0, 87.0],
        [26.0_f32, 56.0, 86.0],
        [25.0_f32, 55.0, 85.0],
    ];
    for (step, exp_ys) in expected_first_three.iter().enumerate() {
        let sy = 30_000_000.0 + (step as f64);
        let ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, sy, 400.0, 120.0);
        let dec = decode_rsf1_frame(enc.encode_viewport_frame(&ctx)).unwrap();
        let ys: Vec<f32> = dec
            .cells
            .iter()
            .filter(|c| !c.text.is_empty())
            .take(3)
            .map(|c| c.cmd.y_px)
            .collect();
        assert_eq!(
            ys, *exp_ys,
            "1px scroll at sy={sy} must shift y_px smoothly by -1px without f32 quantization jump"
        );
    }

    // 2) 4.8e9 px (> u32::MAX) scenario: 80,000 rows × 60,000 px = 4,800,000,000 px, then 30 px rows
    for r in 0..80_000u32 {
        spatial.update_row_height(r, 60_000);
    }
    for r in 80_010..80_016u32 {
        wb.sheet_mut(sid)
            .unwrap()
            .set_value_at(r, 0, CellValue::Number(r as f64))
            .unwrap();
    }
    let base_y = spatial.row_offset_px(80_010);
    assert_eq!(base_y, 4_800_000_300);

    let mut ctx_u64 = RenderFrameInput::new(&wb, sid, &spatial, 0.0, base_y as f64, 300.0, 180.0)
        .without_headers();
    ctx_u64.active_cell = Some((80_012, 0));
    ctx_u64.page_break_rows = &[80_013];

    let dec_u64 = decode_rsf1_frame(enc.encode_viewport_frame(&ctx_u64)).unwrap();
    let got_ys: Vec<f32> = dec_u64
        .cells
        .iter()
        .filter(|c| !c.text.is_empty())
        .take(6)
        .map(|c| c.cmd.y_px)
        .collect();
    assert_eq!(
        got_ys,
        vec![0.0, 30.0, 60.0, 90.0, 120.0, 150.0],
        "6 consecutive 30px rows at 4.8e9 px must NEVER stack onto [0, 0, 0, 0, 0, 0]"
    );

    let active_ov = dec_u64
        .overlays
        .iter()
        .find(|o| o.cmd.kind == OverlayKind::ActiveCell)
        .unwrap();
    assert_eq!(active_ov.cmd.y_px, 60.0);
    let pb_ov = dec_u64
        .overlays
        .iter()
        .find(|o| o.cmd.kind == OverlayKind::PageBreak)
        .unwrap();
    assert_eq!(pb_ov.cmd.y_px, 90.0);
}

#[test]
fn regression_n3_empty_sheet_prints_zero_pages_and_fit_to_width_1_clamped_scale_never_overflows_paper(
) {
    // (a) Empty initialized 1000×26 grid & cleared grid must produce 0 blank pages (not 192!)
    let mut wb_empty = Workbook::empty();
    let sid_empty = SheetId(1);
    wb_empty.sheets.push(SheetStore::with_dimensions(
        sid_empty,
        "Blank1000x26",
        1000,
        26,
    ));
    wb_empty.active_sheet = sid_empty;
    assert!(
        paginate_for_print(&wb_empty, sid_empty).is_empty(),
        "empty 1000x26 sheet with no print_area must emit 0 pages"
    );

    // Populate one cell -> 1 page; delete value back to Empty -> 0 pages again!
    wb_empty
        .sheet_mut(sid_empty)
        .unwrap()
        .set_value_at(5, 2, CellValue::Number(1.0))
        .unwrap();
    assert_eq!(paginate_for_print(&wb_empty, sid_empty).len(), 1);
    wb_empty
        .sheet_mut(sid_empty)
        .unwrap()
        .set_value_at(5, 2, CellValue::Empty)
        .unwrap();
    assert!(paginate_for_print(&wb_empty, sid_empty).is_empty());

    // (b) 200 cols × 120px (24,000 px) with `fit_to_width = Some(1)` on A4 Portrait (printable_w ≈ 659.3 px):
    // scale hits 0.05 floor -> MUST wrap remaining columns onto page 2 instead of overflowing 1200px > 659.3px!
    let mut wb_wide = Workbook::new();
    let sid_wide = wb_wide.active_sheet;
    {
        let sheet = wb_wide.sheet_mut(sid_wide).unwrap();
        sheet.ensure_grid_size(4, 200).unwrap();
        for c in 0..200u32 {
            sheet
                .set_value_at(0, c, CellValue::Number(c as f64))
                .unwrap();
        }
        sheet.page_setup.paper_size = PaperSize::A4;
        sheet.page_setup.orientation = PageOrientation::Portrait;
        sheet.page_setup.use_fit_to_page = true;
        sheet.page_setup.fit_to_width = Some(1);
        sheet.page_setup.fit_to_height = None;
    }

    let wide_pages = paginate_for_print(&wb_wide, sid_wide);
    assert!(
        wide_pages.len() >= 2,
        "24,000px at 5% minimum scale (1,200px) must split across >= 2 A4 pages (got {})",
        wide_pages.len()
    );
    let mut all_printed_cols = Vec::new();
    for p in &wide_pages {
        assert!((p.scale - 0.05).abs() < 1e-6);
        assert!(
            p.content_width_px <= p.printable_width_px + 0.5,
            "page {} content_width_px ({}) overflowed printable_width_px ({})",
            p.page_number,
            p.content_width_px,
            p.printable_width_px
        );
        all_printed_cols.extend_from_slice(&p.body_cols);
    }
    assert_eq!(all_printed_cols, (0..200).collect::<Vec<u32>>());
}

#[test]
fn regression_n4_print_titles_preserve_page1_preamble_order_paginate_all_title_sheets_and_keep_detached_title_merges(
) {
    // (a1) Preamble rows 0..=2 above `print_title_rows = (3, 4)` + preamble cols 0..=1 left of `print_title_cols = (2, 3)`
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(60, 12).unwrap();
        for r in 0..60u32 {
            for c in 0..12u32 {
                sheet
                    .set_value_at(r, c, CellValue::Number((r * 100 + c) as f64))
                    .unwrap();
            }
        }
        let r3 = sheet.rows.id_at(3).unwrap();
        let r4 = sheet.rows.id_at(4).unwrap();
        let c2 = sheet.cols.id_at(2).unwrap();
        let c3 = sheet.cols.id_at(3).unwrap();
        sheet.page_setup.print_title_rows = Some((r3, r4));
        sheet.page_setup.print_title_cols = Some((c2, c3));
    }

    let pages = paginate_for_print(&wb, sid);
    assert!(pages.len() >= 4);
    for p in &pages {
        let rows = p.all_rows();
        let cols = p.all_cols();
        if p.row_band_index == 0 {
            assert!(p.repeated_rows.is_empty());
            assert_eq!(
                &rows[..8],
                &[0, 1, 2, 3, 4, 5, 6, 7],
                "Page 1 must preserve natural row order [0,1,2,3,4,5,6,7], never [3,4,0,1,2,5,6,7]"
            );
        } else {
            assert_eq!(p.repeated_rows, vec![3, 4]);
            assert!(p.body_rows.iter().all(|&r| r > 4));
        }

        if p.col_band_index == 0 {
            assert!(p.repeated_cols.is_empty());
            assert_eq!(
                &cols[..5],
                &[0, 1, 2, 3, 4],
                "Col band 0 must preserve natural col order [0,1,2,3,4], never [2,3,0,1,4]"
            );
        } else {
            assert_eq!(p.repeated_cols, vec![2, 3]);
            assert!(p.body_cols.iter().all(|&c| c > 3));
        }
    }

    // (a2) All 100 rows belong to `print_title_rows = (0, 99)` -> must paginate across pages without overflowing!
    let mut wb_all_title = Workbook::new();
    let sid_at = wb_all_title.active_sheet;
    {
        let sheet = wb_all_title.sheet_mut(sid_at).unwrap();
        sheet.ensure_grid_size(100, 2).unwrap();
        for r in 0..100u32 {
            sheet
                .set_value_at(r, 0, CellValue::Number(r as f64))
                .unwrap();
        }
        let r0 = sheet.rows.id_at(0).unwrap();
        let r99 = sheet.rows.id_at(99).unwrap();
        sheet.page_setup.print_title_rows = Some((r0, r99));
    }
    let at_pages = paginate_for_print(&wb_all_title, sid_at);
    assert!(
        at_pages.len() >= 3,
        "100 all-title rows (3,000px) must paginate into >= 3 pages (got {})",
        at_pages.len()
    );
    for p in &at_pages {
        assert!(p.content_height_px <= p.printable_height_px + 0.5);
    }

    // (b) Merged title banner `A1:D1` on `print_title_rows = (0, 0)` with detached `print_area = A11:D25`
    let mut wb_det = Workbook::new();
    let sid_det = wb_det.active_sheet;
    {
        let title_sid = wb_det.strings.intern("BẢNG KÊ CHI TIẾT HÀNG HÓA");
        let sheet = wb_det.sheet_mut(sid_det).unwrap();
        sheet.ensure_grid_size(30, 4).unwrap();
        sheet
            .set_value_at(0, 0, CellValue::Text(title_sid))
            .unwrap();
        for r in 10..25u32 {
            for c in 0..4u32 {
                sheet
                    .set_value_at(r, c, CellValue::Number((r * 10 + c) as f64))
                    .unwrap();
            }
        }
        let r0 = sheet.rows.id_at(0).unwrap();
        let r10 = sheet.rows.id_at(10).unwrap();
        let r24 = sheet.rows.id_at(24).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        let c3 = sheet.cols.id_at(3).unwrap();

        sheet.add_merge(MergedRegion::new(r0, c0, r0, c3)).unwrap();
        sheet.page_setup.print_title_rows = Some((r0, r0));
        sheet.page_setup.print_area = Some(StableRange::new(r10, c0, r24, c3));
    }
    let det_pages = paginate_for_print(&wb_det, sid_det);
    assert_eq!(det_pages.len(), 1);
    let banner = det_pages[0]
        .cells
        .iter()
        .find(|c| c.visual_row == 0 && c.visual_col == 0)
        .expect("merged title banner A1:D1 must be laid out");
    assert_eq!(
        banner.col_span, 4,
        "A1:D1 merge must keep col_span=4 even when print_area is A11:D25"
    );
    assert!((banner.w_px - 480.0 * det_pages[0].scale).abs() < 0.01);
}

#[test]
fn regression_v1_databar_mixed_negative_positive_grows_both_directions_from_zero_axis() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(5, 1).unwrap();
        for (r, v) in [-50.0, -25.0, 0.0, 50.0, 100.0].into_iter().enumerate() {
            sheet
                .set_value_at(r as u32, 0, CellValue::Number(v))
                .unwrap();
        }
        let r0 = sheet.rows.id_at(0).unwrap();
        let r4 = sheet.rows.id_at(4).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r0, c0, r4, c0)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Min,
                max: CfValueObject::Max,
                fill_argb: 0xFF42_95F5,
                border_argb: None,
                negative_fill_argb: Some(0xFFE5_3935),
                show_value: true,
            },
        });
    }

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut enc = FrameEncoder::new();
    let ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 400.0, 300.0);
    let dec = decode_rsf1_frame(enc.encode_viewport_frame(&ctx)).unwrap();

    let bars: Vec<_> = dec
        .overlays
        .iter()
        .filter(|o| o.cmd.kind == OverlayKind::DataBar)
        .map(|o| o.cmd)
        .collect();
    assert_eq!(bars.len(), 5);

    // Cell is x = 44..164 (w = 120, inset = 2 -> usable 46..162, usable_w = 116).
    // lo = -50, hi = 100, span = 150 -> zero_x = 46 + 116 * (50 / 150) = 84.666664.
    let zero_x = 46.0_f32 + 116.0_f32 * (50.0_f32 / 150.0_f32);

    // -50: 46.0 .. 84.67 (left of zero_x)
    assert!((bars[0].x_px - 46.0).abs() < 0.02);
    assert!(((bars[0].x_px + bars[0].w_px) - zero_x).abs() < 0.02);
    assert_ne!(bars[0].flags & OVERLAY_DATABAR_IS_NEGATIVE, 0);

    // -25: 65.33 .. 84.67 (left of zero_x)
    assert!(((bars[1].x_px + bars[1].w_px) - zero_x).abs() < 0.02);
    assert!(bars[1].x_px > bars[0].x_px);

    // 0: 0-width at zero_x
    assert_eq!(bars[2].w_px, 0.0);
    assert!((bars[2].x_px - zero_x).abs() < 0.02);

    // +50: 84.67 .. 123.33 (right of zero_x)
    assert!((bars[3].x_px - zero_x).abs() < 0.02);
    assert!(((bars[3].x_px + bars[3].w_px) - (zero_x + 116.0 / 3.0)).abs() < 0.02);

    // +100: 84.67 .. 162.0 (right of zero_x)
    assert!((bars[4].x_px - zero_x).abs() < 0.02);
    assert!(((bars[4].x_px + bars[4].w_px) - 162.0).abs() < 0.02);

    // Negative bar (-50) ends strictly at or before positive bar (+100) starts!
    assert!(bars[0].x_px + bars[0].w_px <= bars[4].x_px + 1e-4);
}

#[test]
fn regression_v2_print_merged_perimeter_borders_partial_cf_borders_and_encode_print_page_borders() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;

    let edge_thin = BorderEdge::new(BorderStyle::Thin, Some(0xFF1A_237E));
    let tl_style = wb.styles.intern(CellStyle {
        borders: CellBorders {
            top: edge_thin,
            left: edge_thin,
            ..CellBorders::default()
        },
        ..CellStyle::default()
    });
    let tr_style = wb.styles.intern(CellStyle {
        borders: CellBorders {
            top: edge_thin,
            right: edge_thin,
            ..CellBorders::default()
        },
        ..CellStyle::default()
    });
    let bl_style = wb.styles.intern(CellStyle {
        borders: CellBorders {
            bottom: edge_thin,
            left: edge_thin,
            ..CellBorders::default()
        },
        ..CellStyle::default()
    });
    let br_style = wb.styles.intern(CellStyle {
        borders: CellBorders {
            bottom: edge_thin,
            right: edge_thin,
            ..CellBorders::default()
        },
        ..CellStyle::default()
    });

    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(15, 4).unwrap();
        // Merged box A11:B12 (rows 10..=11, cols 0..=1) with perimeter edges on each corner cell
        let r10 = sheet.rows.id_at(10).unwrap();
        let r11 = sheet.rows.id_at(11).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        let c1 = sheet.cols.id_at(1).unwrap();
        sheet
            .add_merge(MergedRegion::new(r10, c0, r11, c1))
            .unwrap();

        sheet.set_cell(r10, c0, CellValue::Number(500.0), None, tl_style);
        sheet.set_cell(r10, c1, CellValue::Empty, None, tr_style);
        sheet.set_cell(r11, c0, CellValue::Empty, None, bl_style);
        sheet.set_cell(r11, c1, CellValue::Empty, None, br_style);

        // CF rule overriding ONLY `top` border -> must NOT wipe `right`, `bottom`, `left`!
        let cf_top_only = CellBorders {
            top: BorderEdge::new(BorderStyle::Thick, Some(0xFFE5_3935)),
            ..CellBorders::default()
        };
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r10, c0, r10, c0)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::CellValue {
                operator: ComparisonOperator::GreaterThan,
                formula1: "100".to_string(),
                formula2: None,
                style: DxfStyle {
                    borders: Some(cf_top_only),
                    ..DxfStyle::default()
                },
            },
        });
    }

    let pages = paginate_for_print(&wb, sid);
    assert_eq!(pages.len(), 1);
    let merged_cell = pages[0]
        .cells
        .iter()
        .find(|c| c.visual_row == 10 && c.visual_col == 0)
        .expect("merged cell A11:B12");

    assert_eq!(merged_cell.borders.top.style, BorderStyle::Thick);
    assert_eq!(merged_cell.borders.top.color_argb, Some(0xFFE5_3935));
    assert_eq!(merged_cell.borders.right.style, BorderStyle::Thin);
    assert_eq!(merged_cell.borders.bottom.style, BorderStyle::Thin);
    assert_eq!(merged_cell.borders.left.style, BorderStyle::Thin);

    // Encode print page through a Dark-Mode encoder -> must emit all 4 borders in pure Light Mode!
    let mut dark_enc = FrameEncoder::with_palette(ThemePalette::DARK);
    let print_rsf1 = decode_rsf1_frame(dark_enc.encode_print_page_frame(&pages[0])).unwrap();
    assert!(!print_rsf1.header.dark_mode());
    assert_eq!(print_rsf1.borders.len(), 4);
    assert!(print_rsf1
        .borders
        .iter()
        .any(|b| b.color_argb == 0xFFE5_3935));
    assert_eq!(
        print_rsf1
            .borders
            .iter()
            .filter(|b| b.color_argb == 0xFF1A_237E)
            .count(),
        3,
        "print borders must keep raw Light-Mode colors without Dark Mode lifting"
    );
}

#[test]
fn regression_v3_cf_error_formulas_never_false_match_not_equal_and_nan_cfvo_stays_valid() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(4, 3).unwrap();
        sheet.set_value_at(0, 0, CellValue::Number(100.0)).unwrap();
        sheet.set_value_at(1, 0, CellValue::Number(200.0)).unwrap();
        sheet
            .set_value_at(0, 1, CellValue::Error(CellError::Div0))
            .unwrap();

        let r0 = sheet.rows.id_at(0).unwrap();
        let r1 = sheet.rows.id_at(1).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        let target = StableRange::new(r0, c0, r0, c0);

        for (prio, bad_expr) in [
            "=MissingSheet!A1",
            "MissingSheet!A1",
            "=#REF!",
            "#REF!",
            "=B1",
            "=SUM(A1:A2)",
        ]
        .into_iter()
        .enumerate()
        {
            sheet.conditional_formats.push(ConditionalFormatRule {
                id: RuleId(1),
                ranges: vec![target],
                priority: (prio as i32) + 1,
                stop_if_true: false,
                kind: ConditionalFormatKind::CellValue {
                    operator: ComparisonOperator::NotEqual,
                    formula1: bad_expr.to_string(),
                    formula2: None,
                    style: DxfStyle {
                        bg_argb: Some(0xFFFF_0000),
                        ..DxfStyle::default()
                    },
                },
            });
        }

        // NaN / Inf CfValueObjects on rows 0..=1 col 2
        sheet.set_value_at(0, 2, CellValue::Number(10.0)).unwrap();
        sheet.set_value_at(1, 2, CellValue::Number(90.0)).unwrap();
        let c2 = sheet.cols.id_at(2).unwrap();
        let nan_range = StableRange::new(r0, c2, r1, c2);
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![nan_range],
            priority: 10,
            stop_if_true: false,
            kind: ConditionalFormatKind::ColorScale {
                min: (CfValueObject::Number(f64::NAN), 0xFFFF_0000),
                mid: Some((CfValueObject::Percent(f64::NAN), 0xFFFF_FF00)),
                max: (CfValueObject::Percentile(f64::NAN), 0xFF00_FF00),
            },
        });
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![nan_range],
            priority: 11,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Number(f64::NAN),
                max: CfValueObject::Percent(f64::INFINITY),
                fill_argb: 0xFF42_95F5,
                border_argb: None,
                negative_fill_argb: None,
                show_value: true,
            },
        });
    }

    let eval = SheetConditionalLookEvaluator::new(&wb, wb.sheet(sid).unwrap(), None);
    assert!(
        eval.try_get_look(0, 0).is_none(),
        "NotEqual against #REF! / missing sheet / error cell must NEVER match Number(100.0)"
    );

    let look_lo = eval
        .try_get_look(0, 2)
        .expect("NaN cfvo must fall back to finite bounds");
    let look_hi = eval
        .try_get_look(1, 2)
        .expect("NaN cfvo must fall back to finite bounds");
    assert_eq!(look_lo.back_argb >> 24, 0xFF);
    assert_eq!(look_hi.back_argb >> 24, 0xFF);
    assert!(look_lo.data_bar.unwrap().ratio.is_finite());
    assert!(look_hi.data_bar.unwrap().ratio.is_finite());
    assert_eq!(lerp_argb(0xFFFF_0000, 0xFF00_FF00, f64::NAN), 0xFFFF_0000);
}

#[test]
fn regression_v4_all_frozen_axes_emit_no_phantom_panes_and_no_false_scroll_shadows() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(5, 4).unwrap();
        sheet.frozen_rows = 5;
        sheet.frozen_cols = 4;
        sheet.set_value_at(1, 1, CellValue::Number(99.0)).unwrap();
    }

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let layout = spatial.visible_panes(200.0, 150.0, 800.0, 600.0, 44.0, 28.0);
    assert_eq!(
        layout.pane_count, 1,
        "100% frozen grid must not emit 3 phantom None panes"
    );
    assert_eq!(layout.panes.len(), 1);
    assert_eq!(layout.panes[0].pane, PaneId::Main);
    assert_eq!(layout.panes[0].rows, Some((0, 4)));
    assert_eq!(layout.panes[0].cols, Some((0, 3)));
    assert!(!layout.show_frozen_row_shadow);
    assert!(!layout.show_frozen_col_shadow);

    // Hit-testing with nonzero scroll_x / scroll_y still hits the stationary frozen cell!
    let hit = spatial
        .hit_test(130.0, 40.0, 200.0, 150.0, 800.0, 600.0)
        .unwrap();
    assert_eq!((hit.pane, hit.row, hit.col), (PaneId::Main, 1, 1));

    let mut enc = FrameEncoder::new();
    let mut ctx = RenderFrameInput::new(&wb, sid, &spatial, 200.0, 150.0, 800.0, 600.0);
    ctx.active_cell = Some((1, 1));
    let dec = decode_rsf1_frame(enc.encode_viewport_frame(&ctx)).unwrap();
    assert_eq!(dec.header.pane_count, 1);
    assert!(!dec.header.show_frozen_row_shadow());
    assert!(!dec.header.show_frozen_col_shadow());
    assert!(dec
        .overlays
        .iter()
        .any(|o| o.cmd.kind == OverlayKind::ActiveCell));
}

#[test]
fn regression_v5_hit_test_canvas_rejects_non_finite_viewport_and_header_dimensions() {
    let spatial = ViewportSpatialIndex::from_dimensions(&[30; 10], &[120; 6], 1, 1);

    assert_eq!(
        spatial.hit_test_canvas(10.0, 10.0, 0.0, 0.0, f32::NAN, f32::NAN, 44.0, 28.0),
        None
    );
    assert_eq!(
        spatial.hit_test_canvas(100.0, 10.0, 0.0, 0.0, f32::NAN, 600.0, 44.0, 28.0),
        None
    );
    assert_eq!(
        spatial.hit_test_canvas(100.0, 100.0, 0.0, 0.0, f32::INFINITY, 600.0, 44.0, 28.0),
        None
    );
    assert_eq!(
        spatial.hit_test_canvas(500.0, 500.0, 0.0, 0.0, 800.0, 600.0, f32::INFINITY, 28.0),
        None
    );
    assert_eq!(
        spatial.hit_test_canvas(500.0, 500.0, 0.0, 0.0, 800.0, 600.0, 44.0, f32::INFINITY),
        None
    );
    assert_eq!(
        spatial.hit_test_canvas(100.0, 100.0, 0.0, 0.0, 800.0, 600.0, f32::NAN, 28.0),
        None
    );
}

#[test]
fn regression_v6_non_finite_header_overrides_produce_valid_rsf1_frozen_bounds() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    wb.sheet_mut(sid).unwrap().ensure_grid_size(5, 5).unwrap();
    wb.sheet_mut(sid).unwrap().frozen_rows = 1;
    wb.sheet_mut(sid).unwrap().frozen_cols = 1;

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut enc = FrameEncoder::new();

    for bad_hdr in [f32::INFINITY, f32::NEG_INFINITY, f32::NAN, f32::MAX] {
        let mut ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 800.0, 600.0);
        ctx.header_x_override_px = Some(bad_hdr);
        ctx.header_y_override_px = Some(bad_hdr);
        let dec = decode_rsf1_frame(enc.encode_viewport_frame(&ctx))
            .expect("non-finite/overflow header override must fall back cleanly to valid RSF1");
        assert!(dec.header.frozen_x_px.is_finite() && dec.header.frozen_x_px >= 0.0);
        assert!(dec.header.frozen_y_px.is_finite() && dec.header.frozen_y_px >= 0.0);
    }
}

#[test]
fn regression_l1_error_cell_maintains_wcag_contrast_on_red_background_fill() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;

    let light_red_fill = wb.styles.intern(CellStyle {
        bg_argb: Some(ThemePalette::LIGHT.error_ink), // 0xFFBE3B3B
        ..CellStyle::default()
    });
    let dark_red_fill = wb.styles.intern(CellStyle {
        bg_argb: Some(ThemePalette::DARK.error_ink), // 0xFFE5766B
        ..CellStyle::default()
    });
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(2, 1).unwrap();
        let (r0, c0) = sheet.cell_ids_at(0, 0).unwrap();
        let (r1, _) = sheet.cell_ids_at(1, 0).unwrap();
        sheet.set_cell(
            r0,
            c0,
            CellValue::Error(CellError::Ref),
            None,
            light_red_fill,
        );
        sheet.set_cell(
            r1,
            c0,
            CellValue::Error(CellError::Ref),
            None,
            dark_red_fill,
        );
    }

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut enc = FrameEncoder::new();

    for dark_mode in [false, true] {
        let ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 400.0, 200.0)
            .with_dark_mode(dark_mode);
        let dec = decode_rsf1_frame(enc.encode_viewport_frame(&ctx)).unwrap();
        for c in &dec.cells {
            if c.text == "#REF!" {
                let ratio = CellInkMap::contrast(c.cmd.fg_argb, c.cmd.bg_argb);
                assert!(
                    ratio >= 4.5,
                    "error cell on fill {:#010x} (dark={dark_mode}) got contrast {ratio:.2}:1 (< 4.5:1)",
                    c.cmd.bg_argb
                );
            }
        }
    }

    let pages = paginate_for_print(&wb, sid);
    for c in &pages[0].cells {
        let ratio = CellInkMap::contrast(c.fg_argb, c.bg_argb);
        assert!(
            ratio >= 4.5,
            "printed error cell contrast {ratio:.2}:1 < 4.5:1"
        );
    }
}

#[test]
fn regression_l2_spatial_infinity_scroll_and_zero_size_hidden_invariants() {
    // 1) size_px = 0 in from_dimensions and SheetStore AxisMetric marks axis hidden consistently
    let mut sp = ViewportSpatialIndex::from_dimensions(&[0, 30, 0], &[0, 120], 0, 0);
    assert!(sp.is_row_hidden(0));
    assert!(!sp.is_row_hidden(1));
    assert!(sp.is_row_hidden(2));
    assert!(sp.is_col_hidden(0));
    assert!(!sp.is_col_hidden(1));
    sp.set_row_hidden(0, false); // raw size is 0 -> remains 0px & hidden
    assert!(sp.is_row_hidden(0));
    sp.update_row_height(1, 0);
    assert!(sp.is_row_hidden(1));

    // 2) +INFINITY scroll is consistently past-end-of-sheet across row_at_y, visible_range, visible_panes, hit_test
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(10, 6).unwrap();
        sheet.frozen_rows = 1;
        sheet.set_value_at(0, 0, CellValue::Number(1.0)).unwrap();
        sheet.set_value_at(9, 0, CellValue::Number(9.0)).unwrap();
    }
    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    assert_eq!(spatial.row_at_y(f64::INFINITY).0, 9);
    assert_eq!(
        spatial.visible_range(0.0, f64::INFINITY, 800.0, 600.0).0,
        None,
        "+INF scroll_y must be past end of sheet, never reset to row 0"
    );
    let panes_inf = spatial.visible_panes(0.0, f64::INFINITY, 800.0, 600.0, 0.0, 0.0);
    assert!(panes_inf.show_frozen_row_shadow);
    assert_eq!(panes_inf.panes[0].rows, Some((0, 0))); // frozen top row still visible
    assert_eq!(panes_inf.panes[1].rows, None); // scrollable rows past bottom -> None!

    // Hit-testing scrollable region at scroll_y = +INF returns None (while frozen row 0 at y=10 hits row 0)
    assert!(spatial
        .hit_test(50.0, 10.0, 0.0, f64::INFINITY, 800.0, 600.0)
        .is_some());
    assert_eq!(
        spatial.hit_test(50.0, 100.0, 0.0, f64::INFINITY, 800.0, 600.0),
        None
    );
    assert_eq!(
        spatial.hit_test_canvas(10.0, 100.0, 0.0, f64::INFINITY, 800.0, 600.0, 44.0, 28.0),
        None
    );

    // FrameEncoder at scroll_y = +INFINITY with active overlays still produces valid RSF1!
    let mut enc = FrameEncoder::new();
    let mut ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, f64::INFINITY, 800.0, 600.0);
    ctx.active_cell = Some((5, 0));
    ctx.primary_selection = Some(VisualRect::normalized(5, 0, 6, 1));
    ctx.page_break_rows = &[5];
    let dec = decode_rsf1_frame(enc.encode_viewport_frame(&ctx)).unwrap();
    assert!(dec.header.show_frozen_row_shadow());
}

#[test]
fn regression_l3_merge_lower_priority_per_edge_borders_and_all_zero_databar_zero_ratio() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(3, 2).unwrap();
        // Col 0: all zeros [0.0, 0.0, 0.0] -> DataBar must have ratio == 0.0 (not 1.0!)
        for r in 0..3u32 {
            sheet.set_value_at(r, 0, CellValue::Number(0.0)).unwrap();
        }
        // Col 1 Row 0: two matching CF rules with complementary border edges
        sheet.set_value_at(0, 1, CellValue::Number(50.0)).unwrap();

        let r0 = sheet.rows.id_at(0).unwrap();
        let r2 = sheet.rows.id_at(2).unwrap();
        let c0 = sheet.cols.id_at(0).unwrap();
        let c1 = sheet.cols.id_at(1).unwrap();

        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r0, c0, r2, c0)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Min,
                max: CfValueObject::Max,
                fill_argb: 0xFF42_95F5,
                border_argb: None,
                negative_fill_argb: None,
                show_value: true,
            },
        });

        // Priority 1 sets `top` (Thin Red); Priority 2 sets `top` (Thick Green, ignored) + `bottom` (Medium Blue, kept!)
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r0, c1, r0, c1)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::CellValue {
                operator: ComparisonOperator::GreaterThan,
                formula1: "10".to_string(),
                formula2: None,
                style: DxfStyle {
                    borders: Some(CellBorders {
                        top: BorderEdge::new(BorderStyle::Thin, Some(0xFFFF_0000)),
                        ..CellBorders::default()
                    }),
                    ..DxfStyle::default()
                },
            },
        });
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r0, c1, r0, c1)],
            priority: 2,
            stop_if_true: false,
            kind: ConditionalFormatKind::CellValue {
                operator: ComparisonOperator::LessThan,
                formula1: "100".to_string(),
                formula2: None,
                style: DxfStyle {
                    borders: Some(CellBorders {
                        top: BorderEdge::new(BorderStyle::Thick, Some(0xFF00_FF00)),
                        bottom: BorderEdge::new(BorderStyle::Medium, Some(0xFF00_00FF)),
                        ..CellBorders::default()
                    }),
                    ..DxfStyle::default()
                },
            },
        });
    }

    let eval = SheetConditionalLookEvaluator::new(&wb, wb.sheet(sid).unwrap(), None);
    for r in 0..3u32 {
        let zero_look = eval.try_get_look(r, 0).unwrap();
        assert_eq!(
            zero_look.data_bar.unwrap().ratio,
            0.0,
            "all-zero DataBar column must emit ratio=0.0, never 1.0"
        );
    }

    let merged_cf = eval.try_get_look(0, 1).unwrap();
    let b = merged_cf.borders.expect("merged CF borders");
    assert_eq!(b.top.style, BorderStyle::Thin);
    assert_eq!(b.top.color_argb, Some(0xFFFF_0000));
    assert_eq!(b.bottom.style, BorderStyle::Medium);
    assert_eq!(b.bottom.color_argb, Some(0xFF00_00FF));
    assert!(b.left.is_none() && b.right.is_none());
}

#[test]
fn regression_r2_l1_print_skips_zero_size_unhidden_rows_and_cols() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(3, 3).unwrap();
        for r in 0..3u32 {
            for c in 0..3u32 {
                sheet
                    .set_value_at(r, c, CellValue::Number((r * 10 + c) as f64))
                    .unwrap();
            }
        }

        // Row 1 and Col 1 have `size_px == 0` with `hidden == false` (e.g. XLSX `<row ht="0" customHeight="1"/>`).
        let zero_metric = AxisMetric {
            size_px: 0,
            explicitly_sized: true,
            hidden: false,
            hidden_by_hand: false,
            hidden_by_filter: false,
            outline_level: 0,
            collapsed: false,
        };
        let r1 = sheet.rows.id_at(1).unwrap();
        let c1 = sheet.cols.id_at(1).unwrap();
        sheet.rows.set_metric(r1, zero_metric);
        sheet.cols.set_metric(c1, zero_metric);
        sheet.page_setup.use_fit_to_page = false;
        sheet.page_setup.scale_percent = 100;
    }

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    assert!(spatial.is_row_hidden(1));
    assert!(spatial.is_col_hidden(1));

    let pages = paginate_for_print(&wb, sid);
    assert_eq!(pages.len(), 1);
    let page = &pages[0];
    assert_eq!(page.all_rows(), vec![0, 2]);
    assert_eq!(page.all_cols(), vec![0, 2]);
    assert!((page.content_height_px - 60.0).abs() < 1e-4);
    assert!((page.content_width_px - 240.0).abs() < 1e-4);

    let coords: Vec<(u32, u32)> = page
        .cells
        .iter()
        .map(|c| (c.visual_row, c.visual_col))
        .collect();
    assert_eq!(coords, vec![(0, 0), (0, 2), (2, 0), (2, 2)]);
    for cell in &page.cells {
        assert!((cell.h_px - 30.0).abs() < 1e-4);
        assert!((cell.w_px - 120.0).abs() < 1e-4);
    }

    // All rows zero-sized (`hidden == false`) -> prints 0 pages, consistent with `hidden == true`.
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        let zero_metric = AxisMetric {
            size_px: 0,
            explicitly_sized: true,
            hidden: false,
            hidden_by_hand: false,
            hidden_by_filter: false,
            outline_level: 0,
            collapsed: false,
        };
        for r in [0u32, 2u32] {
            let rid = sheet.rows.id_at(r).unwrap();
            sheet.rows.set_metric(rid, zero_metric);
        }
    }
    assert!(paginate_for_print(&wb, sid).is_empty());
}

#[test]
fn rules_that_compare_cells_with_the_whole_range() {
    let mut wb = Workbook::empty();
    let sid = SheetId(0);
    wb.sheets
        .push(SheetStore::with_dimensions(sid, "Bảng", 10, 1));
    let texts = [wb.strings.intern("Hà Nội"), wb.strings.intern("HÀ NỘI")];
    let sheet = &mut wb.sheets[0];
    // 10, 10, 30, 40, "Hà Nội", "HÀ NỘI", blank, #N/A, -0, 0
    let values = [
        CellValue::Number(10.0),
        CellValue::Number(10.0),
        CellValue::Number(30.0),
        CellValue::Number(40.0),
        CellValue::Text(texts[0]),
        CellValue::Text(texts[1]),
        CellValue::Empty,
        CellValue::Error(CellError::NA),
        CellValue::Number(-0.0),
        CellValue::Number(0.0),
    ];
    let col = sheet.cols.id_at(0).unwrap();
    for (row, value) in values.into_iter().enumerate() {
        let row = sheet.rows.id_at(row as u32).unwrap();
        sheet.set_value(row, col, value);
    }
    let range = sheet
        .stable_range(VisualRect::normalized(0, 0, 9, 0))
        .unwrap();

    let mut highlighted = |kind| {
        wb.sheets[0].conditional_formats = vec![ConditionalFormatRule {
            id: RuleId(1),
            // The second range overlaps the first: its cells count once.
            ranges: vec![range, range],
            priority: 1,
            stop_if_true: false,
            kind,
        }];
        let eval = SheetConditionalLookEvaluator::new(&wb, &wb.sheets[0], None);
        (0..10)
            .filter(|&row| eval.try_get_look(row, 0).is_some())
            .collect::<Vec<u32>>()
    };
    let style = DxfStyle {
        bg_argb: Some(0xFFFF_C7CE),
        ..DxfStyle::default()
    };

    let duplicates = |unique| ConditionalFormatKind::Duplicates {
        unique,
        style: style.clone(),
    };
    assert_eq!(highlighted(duplicates(false)), [0, 1, 4, 5, 8, 9]);
    assert_eq!(highlighted(duplicates(true)), [2, 3]);

    let top = |rank, percent, bottom| ConditionalFormatKind::Top {
        rank,
        percent,
        bottom,
        style: style.clone(),
    };
    assert_eq!(highlighted(top(2, false, false)), [2, 3]);
    // The third largest is 10, and so is the fourth: both are shown.
    assert_eq!(highlighted(top(3, false, false)), [0, 1, 2, 3]);
    assert_eq!(highlighted(top(1, false, true)), [8, 9]);
    // Ten percent of six numbers is less than one cell.
    assert_eq!(highlighted(top(10, true, false)), [3]);
    assert_eq!(highlighted(top(50, true, true)), [0, 1, 8, 9]);
    assert_eq!(highlighted(top(100, false, false)), [0, 1, 2, 3, 8, 9]);

    // The mean of the six numbers is 15.
    let average = |below, or_equal, std_dev| ConditionalFormatKind::Average {
        below,
        or_equal,
        std_dev,
        style: style.clone(),
    };
    assert_eq!(highlighted(average(false, false, 0)), [2, 3]);
    assert_eq!(highlighted(average(true, false, 0)), [0, 1, 8, 9]);
    assert_eq!(highlighted(average(false, false, 1)), [3]);
}

#[test]
fn sheet_view_flags_hide_gridlines_and_show_formulas_left_aligned() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(4, 3).unwrap();
        let (r0, c0) = sheet.cell_ids_at(0, 0).unwrap();
        let (r0_1, c1) = sheet.cell_ids_at(0, 1).unwrap();
        let (r0_2, c2) = sheet.cell_ids_at(0, 2).unwrap();
        sheet.set_value(r0, c0, CellValue::Number(42.0));
        sheet.set_value(r0_1, c1, CellValue::Number(84.0));
        sheet.set_formula(r0_1, c1, Some(rspreadsheet_model::FormulaId(7)));
        sheet.set_value(r0_2, c2, CellValue::Error(CellError::Div0));
        sheet.set_formula(r0_2, c2, Some(rspreadsheet_model::FormulaId(8)));
        sheet.show_gridlines = false;
        sheet.show_formulas = true;
    }

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut enc = FrameEncoder::new();
    let resolver = |fid: rspreadsheet_model::FormulaId| match fid.0 {
        7 => Some("=A1*2".to_string()),
        8 => Some("=1/0".to_string()),
        _ => None,
    };
    let mut ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 500.0, 200.0);
    ctx.formula_display = Some(&resolver);
    let dec = decode_rsf1_frame(enc.encode_viewport_frame(&ctx)).unwrap();

    assert!(dec.header.hide_gridlines());
    let plain = dec.cells.iter().find(|c| c.text == "42").unwrap();
    assert_eq!(plain.cmd.h_align(), Rsf1HAlign::Right);
    let formula_num = dec.cells.iter().find(|c| c.text == "=A1*2").unwrap();
    assert_eq!(formula_num.cmd.h_align(), Rsf1HAlign::Left);
    let formula_err = dec.cells.iter().find(|c| c.text == "=1/0").unwrap();
    assert_eq!(formula_err.cmd.h_align(), Rsf1HAlign::Left);
    assert_eq!(
        formula_err.cmd.fg_argb, plain.cmd.fg_argb,
        "Show Formulas mode must render formula text with normal ink, not error ink"
    );
}

#[test]
fn show_formulas_suppresses_cf_databar_and_cell_icon_overlays_on_formula_cells() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    {
        let sheet = wb.sheet_mut(sid).unwrap();
        sheet.ensure_grid_size(4, 2).unwrap();
        let (r0, c0) = sheet.cell_ids_at(0, 0).unwrap();
        let (r1, _) = sheet.cell_ids_at(1, 0).unwrap();
        sheet.set_value(r0, c0, CellValue::Number(50.0));
        sheet.set_value(r1, c0, CellValue::Number(100.0));
        sheet.set_formula(r1, c0, Some(rspreadsheet_model::FormulaId(11)));
        let range = StableRange::new(r0, c0, r1, c0);
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![range],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::DataBar {
                min: CfValueObject::Number(0.0),
                max: CfValueObject::Number(100.0),
                fill_argb: 0xFF21_96F3,
                border_argb: None,
                negative_fill_argb: None,
                show_value: true,
            },
        });
        sheet.conditional_formats.push(ConditionalFormatRule {
            id: RuleId(2),
            ranges: vec![range],
            priority: 2,
            stop_if_true: false,
            kind: ConditionalFormatKind::IconSet {
                kind: IconSetKind::Arrows3,
                thresholds: Vec::new(),
                show_value: true,
                reverse: false,
            },
        });
        sheet.show_formulas = true;
    }

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut enc = FrameEncoder::new();
    let resolver = |fid: rspreadsheet_model::FormulaId| match fid.0 {
        11 => Some("=A1*2".to_string()),
        _ => None,
    };
    let mut ctx = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 400.0, 200.0);
    ctx.formula_display = Some(&resolver);
    let dec = decode_rsf1_frame(enc.encode_viewport_frame(&ctx)).unwrap();

    // Only row 0 (plain cell `50`) should have DataBar & CellIcon; row 1 (`=A1*2`) must have neither!
    let data_bars: Vec<_> = dec
        .overlays
        .iter()
        .filter(|o| o.cmd.kind == OverlayKind::DataBar)
        .collect();
    let cell_icons: Vec<_> = dec
        .overlays
        .iter()
        .filter(|o| o.cmd.kind == OverlayKind::CellIcon)
        .collect();
    assert_eq!(data_bars.len(), 1, "formula cell DataBar must be suppressed");
    assert_eq!(cell_icons.len(), 1, "formula cell CellIcon must be suppressed");
    let formula_cell = dec.cells.iter().find(|c| c.text == "=A1*2").unwrap();
    assert_eq!(
        formula_cell.cmd.indent_level(),
        0,
        "Show Formulas must not add icon left-indent onto `=...` formula text"
    );

    // Turning `show_formulas` off restores both DataBars and both CellIcons!
    wb.sheet_mut(sid).unwrap().show_formulas = false;
    let mut ctx2 = RenderFrameInput::new(&wb, sid, &spatial, 0.0, 0.0, 400.0, 200.0);
    ctx2.formula_display = Some(&resolver);
    let dec2 = decode_rsf1_frame(enc.encode_viewport_frame(&ctx2)).unwrap();
    assert_eq!(
        dec2.overlays
            .iter()
            .filter(|o| o.cmd.kind == OverlayKind::DataBar)
            .count(),
        2
    );
    assert_eq!(
        dec2.overlays
            .iter()
            .filter(|o| o.cmd.kind == OverlayKind::CellIcon)
            .count(),
        2
    );
}

/// Columns are 120px wide, so column `c` spans `120 * c` on, after the row header.
#[test]
fn long_text_gets_the_blank_cells_beside_it_and_stops_at_the_next_filled_one() {
    let long = "Một đoạn chữ dài hơn hẳn bề rộng của ô chứa nó và còn dài thêm nữa";
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let center = wb.styles.intern(CellStyle { h_align: HorizontalAlign::Center, ..CellStyle::default() });
    let right = wb.styles.intern(CellStyle { h_align: HorizontalAlign::Right, ..CellStyle::default() });
    let wrapped = wb.styles.intern(CellStyle { wrap_text: true, ..CellStyle::default() });
    let [long, x, full, short, name] =
        [long, "x", "đầy", "ngắn", "CONG TY TNHH VMC HOANG GIA"].map(|s| CellValue::Text(wb.strings.intern(s)));
    let sheet = wb.sheet_mut(sid).unwrap();
    let mut put = |row, col, value: CellValue, style| {
        let (r, c) = sheet.ensure_cell_ids(row, col).unwrap();
        sheet.set_value(r, c, value);
        if let Some(style) = style {
            sheet.set_style(r, c, style);
        }
    };
    put(0, 0, long.clone(), None);
    put(0, 3, CellValue::Number(1.0), None);
    put(1, 2, long.clone(), Some(center));
    put(2, 3, long.clone(), Some(right));
    put(2, 1, x, None);
    put(3, 0, long.clone(), Some(wrapped));
    put(4, 0, long.clone(), None);
    put(4, 1, full, None);
    put(5, 0, CellValue::Number(123_456_789_012.0), None);
    put(6, 0, short, None);
    put(7, 0, name, None);

    let spatial = ViewportSpatialIndex::from_sheet(wb.sheet(sid).unwrap());
    let mut encoder = FrameEncoder::new();
    let mut rooms = |scroll_x: f64| {
        let ctx = RenderFrameInput::new(&wb, sid, &spatial, scroll_x, 0.0, 900.0, 400.0);
        let frame = decode_rsf1_frame(encoder.encode_viewport_frame(&ctx)).unwrap();
        let header = frame.header.frozen_x_px;
        let cells = &frame.cells;
        frame
            .overlays
            .iter()
            .map(|o| &o.cmd)
            .filter(|o| o.kind == OverlayKind::TextRoom)
            .map(|o| {
                let row = (cells[o.aux as usize].cmd.y_px - cells[0].cmd.y_px) / 30.0;
                let from = (o.x_px - header + scroll_x as f32) / 120.0;
                (row, from, from + o.w_px / 120.0)
            })
            .collect::<Vec<_>>()
    };
    let near = |got: &[(f32, f32, f32)], row: f32| got.iter().copied().find(|r| r.0 == row);
    let at_home = rooms(0.0);
    assert_eq!(near(&at_home, 0.0), Some((0.0, 0.0, 3.0)), "{at_home:?}");
    let (_, from, to) = near(&at_home, 1.0).expect("centred text spreads both ways");
    assert!(from < 2.0 && to > 3.0, "{at_home:?}");
    assert_eq!(near(&at_home, 2.0), Some((2.0, 2.0, 4.0)), "{at_home:?}");
    assert!((3..7).all(|row| near(&at_home, row as f32).is_none()), "{at_home:?}");
    let (_, from, to) = near(&at_home, 7.0).expect("a text a little wider than its cell spreads too");
    assert!(from == 0.0 && to >= 3.0, "{at_home:?}");

    // Column A is off the screen: what its text covers of B and C still shows.
    assert_eq!(near(&rooms(130.0), 0.0), Some((0.0, 0.0, 3.0)));
}
