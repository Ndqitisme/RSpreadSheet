//! Whole-cell, merge-aware Pagination Engine for Printing and Vector PDF Export (`paginate_for_print`).
//!
//! Honors `PageSetup` and `PageMargins` (`A4`/`Letter`/`A3`/`Legal`/`CustomMm`, `Portrait`/`Landscape`,
//! manual `scale_percent`, `Fit All Columns on One Page`, `Fit Sheet on One Page`, multi-page
//! `fit_to_width`/`fit_to_height`, `print_area`, repeating `print_title_rows`/`print_title_cols`,
//! `manual_row_breaks`/`manual_col_breaks`, `DownThenOver`/`OverThenDown`) while guaranteeing:
//! 1. **Never cuts a cell or merged region (including staggered chains of merges) across page boundaries**
//!    unless a single cell/merge cluster by itself exceeds an entire blank page's printable dimension.
//! 2. **Always produces Light-Mode paper output** (`#FFFFFF` paper, `#22252A` default ink), strictly
//!    bypassing Dark Mode [`crate::ink_map::CellInkMap`].

use std::collections::HashSet;

use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{
    resolve_stable_range, CellBorders, CellValue, DrawingAnchor, PageOrder, PageOrientation,
    PageSetup, SheetId, SheetStore, VisualRect, Workbook, EMU_PER_PX,
};

use crate::encoder::{
    format_cell_for_display, free_run, pack_style_flags, resolve_cell_borders, resolve_h_align,
    resolve_v_align, text_may_spill,
};
use crate::ink_map::{unpack_argb, CellInkMap, ThemePalette};
use crate::look::{CellLookProvider, RuleContext, SheetConditionalLookEvaluator};
use crate::spatial::ViewportSpatialIndex;

/// Logical pixels per millimeter at the CSS/Excel 96 DPI baseline (`96.0 / 25.4`).
pub const PX_PER_MM_96DPI: f32 = 96.0 / 25.4;
/// Logical pixels per inch at 96 DPI.
pub const PX_PER_INCH_96DPI: f32 = 96.0;
/// Width of the printed row-number heading column (`1, 2, 3...`) when `print_headings == true`.
pub const PRINT_ROW_HEADING_WIDTH_PX: f32 = 40.0;
/// Height of the printed column-letter heading row (`A, B, C...`) when `print_headings == true`.
pub const PRINT_COL_HEADING_HEIGHT_PX: f32 = 24.0;

/// Pre-laid-out Light-Mode cell record inside a printed [`PageSlice`].
#[derive(Clone, PartialEq, Debug)]
pub struct PrintCellLayout {
    pub visual_row: u32,
    pub visual_col: u32,
    /// Number of visible printed rows spanned on this page (`>= 1`).
    pub row_span: u32,
    /// Number of visible printed columns spanned on this page (`>= 1`).
    pub col_span: u32,
    /// Scaled X position in printable page pixels (`>= 0.0`).
    pub x_px: f32,
    /// Scaled Y position in printable page pixels (`>= 0.0`).
    pub y_px: f32,
    /// Scaled width in printable page pixels.
    pub w_px: f32,
    /// Scaled height in printable page pixels.
    pub h_px: f32,
    /// Light-paper fill color (`0xFFFF_FFFF` when unset — never Dark Mode `#2B2724`).
    pub bg_argb: u32,
    /// Light-paper foreground text color (`0xFF22_252A` when unset — never Dark Mode lifted ink).
    pub fg_argb: u32,
    /// Packed `RSF1` 16-bit style flags (alignment, bold, italic, underline, strike, wrap, indent).
    pub style_flags: u16,
    /// Raw cell borders (with `black_and_white` monochrome filter applied if enabled).
    pub borders: CellBorders,
    /// Formatted display text (`rspreadsheet_locale`).
    pub text: String,
    /// Scaled room left and right of the cell that its one-line text may run into.
    pub text_room: Option<(f32, f32)>,
    /// `Some(checked)` when rendered as a vector checkbox widget.
    pub checkbox: Option<bool>,
}

/// One paginated printed page slice with exact whole-cell row/column indices, uniform scale,
/// physical paper geometry, and Light-Mode cell layouts.
#[derive(Clone, PartialEq, Debug)]
pub struct PageSlice {
    /// 1-based page number (`1..=total_pages`).
    pub page_number: u32,
    /// Total number of pages produced for the worksheet.
    pub total_pages: u32,
    /// 0-based vertical row band index.
    pub row_band_index: u32,
    /// 0-based horizontal column band index.
    pub col_band_index: u32,
    /// Visible title rows repeated at the top of this page.
    pub repeated_rows: Vec<u32>,
    /// Visible body rows printed on this page.
    pub body_rows: Vec<u32>,
    /// Visible title columns repeated at the left of this page.
    pub repeated_cols: Vec<u32>,
    /// Visible body columns printed on this page.
    pub body_cols: Vec<u32>,
    /// Effective uniform scale factor applied to cell sizes and typography (`0.05..=4.0`).
    pub scale: f32,
    /// Physical paper width in millimeters (after applying `Portrait`/`Landscape`).
    pub paper_width_mm: f32,
    /// Physical paper height in millimeters (after applying `Portrait`/`Landscape`).
    pub paper_height_mm: f32,
    /// Available printable width inside margins at 96 DPI (`px`).
    pub printable_width_px: f32,
    /// Available printable height inside margins at 96 DPI (`px`).
    pub printable_height_px: f32,
    /// Actual scaled width of all columns (+ optional row heading) on this page (`px`).
    pub content_width_px: f32,
    /// Actual scaled height of all rows (+ optional column heading) on this page (`px`).
    pub content_height_px: f32,
    pub print_gridlines: bool,
    pub print_headings: bool,
    pub center_horizontally: bool,
    pub center_vertically: bool,
    /// Expanded header text for this page (`&P`, `&N`, `&A` resolved).
    pub header_text: String,
    /// Expanded footer text for this page (`&P`, `&N`, `&A` resolved).
    pub footer_text: String,
    /// Pre-laid-out Light-Mode cells on this page (merged regions emitted once at anchor, sub-cells skipped).
    pub cells: Vec<PrintCellLayout>,
}

impl PageSlice {
    /// Returns all visible rows on this page in print order (`repeated_rows` followed by `body_rows`).
    pub fn all_rows(&self) -> Vec<u32> {
        let mut out = Vec::with_capacity(self.repeated_rows.len() + self.body_rows.len());
        out.extend_from_slice(&self.repeated_rows);
        out.extend_from_slice(&self.body_rows);
        out
    }

    /// Returns all visible columns on this page in print order (`repeated_cols` followed by `body_cols`).
    pub fn all_cols(&self) -> Vec<u32> {
        let mut out = Vec::with_capacity(self.repeated_cols.len() + self.body_cols.len());
        out.extend_from_slice(&self.repeated_cols);
        out.extend_from_slice(&self.body_cols);
        out
    }
}

/// Options controlling Phase-1 [`compute_print_plan`] pagination without laying out all cells.
#[derive(Clone, Default)]
pub struct PrintPlanOptions<'a> {
    /// Optional temporary `PageSetup` override (e.g. unsaved dialog preview settings).
    pub setup_override: Option<&'a PageSetup>,
    /// Optional explicit range override (e.g. *Print Selection*).
    pub area_override: Option<VisualRect>,
    /// When `true`, ignores `setup.print_area` and paginates the worksheet's used bounds.
    pub ignore_print_area: bool,
    /// Optional spatial index to honor viewer-local hidden rows (`LocalFilterView`).
    pub spatial: Option<&'a ViewportSpatialIndex>,
}

/// Lightweight (`O(rows + cols)`, zero cell allocations) pagination plan for a worksheet.
#[derive(Clone, Debug)]
pub struct PrintPlan {
    pub sheet_id: SheetId,
    pub sheet_name: String,
    pub total_pages: u32,
    pub scale: f32,
    pub paper_width_mm: f32,
    pub paper_height_mm: f32,
    pub printable_width_px: f32,
    pub printable_height_px: f32,
    /// Effective resolved print area (`None` when the worksheet has no printable cells or drawings).
    pub print_area: Option<VisualRect>,
    /// Explicit `setup.print_area` resolved on the sheet (`None` if unset or `ignore_print_area`).
    pub explicit_print_area: Option<VisualRect>,
    pub row_bands: Vec<(Vec<u32>, Vec<u32>)>,
    pub col_bands: Vec<(Vec<u32>, Vec<u32>)>,
    pub band_pairs: Vec<(usize, usize)>,
    /// Visual row indices inside `print_area` before which a horizontal page break occurs.
    pub row_breaks: Vec<u32>,
    /// Visual column indices inside `print_area` before which a vertical page break occurs.
    pub col_breaks: Vec<u32>,
    /// Rows a manual break stands before, sorted, moved off merged cells and hidden rows.
    pub manual_row_breaks: Vec<u32>,
    /// Columns a manual break stands before, sorted, moved off merged cells and hidden columns.
    pub manual_col_breaks: Vec<u32>,
    pub active_merges: Vec<VisualRect>,
    pub setup: PageSetup,
}

/// Computes the Phase-1 [`PrintPlan`] for `sheet_id` in `< 2ms` without reading or formatting cells.
#[cold]
#[inline(never)]
pub fn compute_print_plan(
    wb: &Workbook,
    sheet_id: SheetId,
    opts: &PrintPlanOptions<'_>,
) -> PrintPlan {
    let Some(sheet) = wb.sheet(sheet_id) else {
        let default_setup = opts.setup_override.cloned().unwrap_or_default();
        let (pw, ph) = resolve_paper_dimensions_mm(&default_setup);
        let (prw, prh) = compute_printable_area_px(&default_setup, pw, ph);
        return PrintPlan {
            sheet_id,
            sheet_name: String::new(),
            total_pages: 0,
            scale: 1.0,
            paper_width_mm: pw,
            paper_height_mm: ph,
            printable_width_px: prw,
            printable_height_px: prh,
            print_area: None,
            explicit_print_area: None,
            row_bands: Vec::new(),
            col_bands: Vec::new(),
            band_pairs: Vec::new(),
            row_breaks: Vec::new(),
            col_breaks: Vec::new(),
            manual_row_breaks: Vec::new(),
            manual_col_breaks: Vec::new(),
            active_merges: Vec::new(),
            setup: default_setup,
        };
    };

    let setup = opts
        .setup_override
        .cloned()
        .unwrap_or_else(|| sheet.page_setup.clone());
    let (paper_width_mm, paper_height_mm) = resolve_paper_dimensions_mm(&setup);
    let (printable_width_px, printable_height_px) =
        compute_printable_area_px(&setup, paper_width_mm, paper_height_mm);

    let explicit_print_area = if opts.ignore_print_area {
        None
    } else {
        setup
            .print_area
            .as_ref()
            .and_then(|pa| resolve_stable_range(pa, &sheet.rows, &sheet.cols))
    };

    let base_scale = if setup.use_fit_to_page {
        1.0
    } else {
        ((setup.scale_percent.clamp(10, 400)) as f32) / 100.0
    };

    if sheet.rows.is_empty() || sheet.cols.is_empty() {
        return PrintPlan {
            sheet_id,
            sheet_name: sheet.name.clone(),
            total_pages: 0,
            scale: base_scale,
            paper_width_mm,
            paper_height_mm,
            printable_width_px,
            printable_height_px,
            print_area: None,
            explicit_print_area,
            row_bands: Vec::new(),
            col_bands: Vec::new(),
            band_pairs: Vec::new(),
            row_breaks: Vec::new(),
            col_breaks: Vec::new(),
            manual_row_breaks: Vec::new(),
            manual_col_breaks: Vec::new(),
            active_merges: Vec::new(),
            setup,
        };
    }

    let resolved_area = opts
        .area_override
        .or(explicit_print_area)
        .or_else(|| resolve_default_used_print_area(sheet, opts.spatial));

    let Some(area) = resolved_area else {
        return PrintPlan {
            sheet_id,
            sheet_name: sheet.name.clone(),
            total_pages: 0,
            scale: base_scale,
            paper_width_mm,
            paper_height_mm,
            printable_width_px,
            printable_height_px,
            print_area: None,
            explicit_print_area,
            row_bands: Vec::new(),
            col_bands: Vec::new(),
            band_pairs: Vec::new(),
            row_breaks: Vec::new(),
            col_breaks: Vec::new(),
            manual_row_breaks: Vec::new(),
            manual_col_breaks: Vec::new(),
            active_merges: Vec::new(),
            setup,
        };
    };

    let is_r_hidden = |r: u32| -> bool {
        is_row_hidden(sheet, r) || opts.spatial.is_some_and(|sp| sp.is_row_hidden(r))
    };
    let is_c_hidden = |c: u32| -> bool {
        is_col_hidden(sheet, c) || opts.spatial.is_some_and(|sp| sp.is_col_hidden(c))
    };

    let title_row_bounds = setup.print_title_rows.and_then(|(r0, r1)| {
        let i0 = sheet.rows.index_of(r0)?;
        let i1 = sheet.rows.index_of(r1)?;
        Some((i0.min(i1), i0.max(i1)))
    });
    let title_col_bounds = setup.print_title_cols.and_then(|(c0, c1)| {
        let i0 = sheet.cols.index_of(c0)?;
        let i1 = sheet.cols.index_of(c1)?;
        Some((i0.min(i1), i0.max(i1)))
    });

    let Some(row_plan) = AxisTitleMode::build(
        area.top_row,
        area.bottom_row,
        title_row_bounds,
        sheet.rows.len(),
        is_r_hidden,
        |r| row_size_px(sheet, r),
    ) else {
        return PrintPlan {
            sheet_id,
            sheet_name: sheet.name.clone(),
            total_pages: 0,
            scale: base_scale,
            paper_width_mm,
            paper_height_mm,
            printable_width_px,
            printable_height_px,
            print_area: Some(area),
            explicit_print_area,
            row_bands: Vec::new(),
            col_bands: Vec::new(),
            band_pairs: Vec::new(),
            row_breaks: Vec::new(),
            col_breaks: Vec::new(),
            manual_row_breaks: Vec::new(),
            manual_col_breaks: Vec::new(),
            active_merges: Vec::new(),
            setup,
        };
    };

    let Some(col_plan) = AxisTitleMode::build(
        area.left_col,
        area.right_col,
        title_col_bounds,
        sheet.cols.len(),
        is_c_hidden,
        |c| col_size_px(sheet, c),
    ) else {
        return PrintPlan {
            sheet_id,
            sheet_name: sheet.name.clone(),
            total_pages: 0,
            scale: base_scale,
            paper_width_mm,
            paper_height_mm,
            printable_width_px,
            printable_height_px,
            print_area: Some(area),
            explicit_print_area,
            row_bands: Vec::new(),
            col_bands: Vec::new(),
            band_pairs: Vec::new(),
            row_breaks: Vec::new(),
            col_breaks: Vec::new(),
            manual_row_breaks: Vec::new(),
            manual_col_breaks: Vec::new(),
            active_merges: Vec::new(),
            setup,
        };
    };

    let heading_w = if setup.print_headings {
        PRINT_ROW_HEADING_WIDTH_PX
    } else {
        0.0
    };
    let heading_h = if setup.print_headings {
        PRINT_COL_HEADING_HEIGHT_PX
    } else {
        0.0
    };

    let active_merges: Vec<VisualRect> = if sheet.merges.is_empty() {
        Vec::new()
    } else {
        sheet
            .active_merges()
            .into_iter()
            .map(|(_, rect)| rect)
            .filter(|rect| {
                row_plan.contains_any_in_span(rect.top_row, rect.bottom_row)
                    && col_plan.contains_any_in_span(rect.left_col, rect.right_col)
            })
            .collect()
    };

    let row_merge_clusters = build_merge_clusters(
        active_merges
            .iter()
            .map(|m| (m.top_row, m.bottom_row))
            .collect(),
    );
    let col_merge_clusters = build_merge_clusters(
        active_merges
            .iter()
            .map(|m| (m.left_col, m.right_col))
            .collect(),
    );

    let manual_row_breaks = resolve_safe_manual_breaks(
        setup
            .manual_row_breaks
            .iter()
            .filter_map(|&rid| sheet.rows.index_of(rid))
            .map(|r| row_plan.shown_from(r)),
        &row_merge_clusters,
    );
    let manual_col_breaks = resolve_safe_manual_breaks(
        setup
            .manual_col_breaks
            .iter()
            .filter_map(|&cid| sheet.cols.index_of(cid))
            .map(|c| col_plan.shown_from(c)),
        &col_merge_clusters,
    );

    let (scale, col_bands, row_bands) = compute_scale_and_axis_slices(
        sheet,
        &setup,
        printable_width_px,
        printable_height_px,
        heading_w,
        heading_h,
        &col_plan,
        &row_plan,
        &col_merge_clusters,
        &row_merge_clusters,
        &manual_col_breaks,
        &manual_row_breaks,
    );

    let mut row_breaks = Vec::with_capacity(row_bands.len().saturating_sub(1));
    for (_, body) in row_bands.iter().skip(1) {
        if let Some(&first_r) = body.first() {
            if row_breaks.last() != Some(&first_r) {
                row_breaks.push(first_r);
            }
        }
    }

    let mut col_breaks = Vec::with_capacity(col_bands.len().saturating_sub(1));
    for (_, body) in col_bands.iter().skip(1) {
        if let Some(&first_c) = body.first() {
            if col_breaks.last() != Some(&first_c) {
                col_breaks.push(first_c);
            }
        }
    }

    let mut band_pairs: Vec<(usize, usize)> = Vec::with_capacity(row_bands.len() * col_bands.len());
    match setup.page_order {
        PageOrder::DownThenOver => {
            for c_band in 0..col_bands.len() {
                for r_band in 0..row_bands.len() {
                    band_pairs.push((r_band, c_band));
                }
            }
        }
        PageOrder::OverThenDown => {
            for r_band in 0..row_bands.len() {
                for c_band in 0..col_bands.len() {
                    band_pairs.push((r_band, c_band));
                }
            }
        }
    }

    let total_pages = band_pairs.len() as u32;
    PrintPlan {
        sheet_id,
        sheet_name: sheet.name.clone(),
        total_pages,
        scale,
        paper_width_mm,
        paper_height_mm,
        printable_width_px,
        printable_height_px,
        print_area: Some(area),
        explicit_print_area,
        row_bands,
        col_bands,
        band_pairs,
        row_breaks,
        col_breaks,
        manual_row_breaks: sorted_breaks(&manual_row_breaks),
        manual_col_breaks: sorted_breaks(&manual_col_breaks),
        active_merges,
        setup,
    }
}

/// Phase-2 cell layout for an arbitrary 1-based page range `start_page..=end_page` of a [`PrintPlan`].
///
/// Evaluates cell display strings, borders, fills, checkboxes, and Conditional Formatting (including
/// formula rules when `rules` is supplied) ONLY for the requested pages.
#[cold]
#[inline(never)]
#[allow(clippy::too_many_arguments)]
pub fn layout_print_page_range(
    wb: &Workbook,
    plan: &PrintPlan,
    culture: &NumberCulture,
    start_page: u32,
    end_page: u32,
    rules: Option<RuleContext<'_>>,
    workbook_title: &str,
    date_text: &str,
) -> Vec<PageSlice> {
    if plan.total_pages == 0 || start_page > end_page || start_page > plan.total_pages {
        return Vec::new();
    }
    let Some(sheet) = wb.sheet(plan.sheet_id) else {
        return Vec::new();
    };

    let lo = start_page.max(1);
    let hi = end_page.min(plan.total_pages);
    let count = (hi - lo + 1) as usize;

    let heading_w = if plan.setup.print_headings {
        PRINT_ROW_HEADING_WIDTH_PX
    } else {
        0.0
    };
    let heading_h = if plan.setup.print_headings {
        PRINT_COL_HEADING_HEIGHT_PX
    } else {
        0.0
    };

    let cf_eval = SheetConditionalLookEvaluator::new(wb, sheet, rules);
    let mut light_ink_map = CellInkMap::light_default();

    let mut slices = Vec::with_capacity(count);
    for page_number in lo..=hi {
        let idx = (page_number - 1) as usize;
        let &(r_band, c_band) = &plan.band_pairs[idx];
        let repeated_rows = plan.row_bands[r_band].0.clone();
        let body_rows = plan.row_bands[r_band].1.clone();
        let repeated_cols = plan.col_bands[c_band].0.clone();
        let body_cols = plan.col_bands[c_band].1.clone();

        let (cells, unscaled_w, unscaled_h) = layout_page_cells_light_only(
            wb,
            sheet,
            culture,
            &cf_eval,
            &mut light_ink_map,
            &plan.active_merges,
            &repeated_rows,
            &body_rows,
            &repeated_cols,
            &body_cols,
            heading_w,
            heading_h,
            plan.scale,
            plan.setup.black_and_white,
        );

        let (raw_hdr, raw_ftr) = select_header_footer_templates(&plan.setup, page_number);
        let header_text = expand_print_tokens_full(
            raw_hdr.unwrap_or(""),
            page_number,
            plan.total_pages,
            &sheet.name,
            workbook_title,
            date_text,
        );
        let footer_text = expand_print_tokens_full(
            raw_ftr.unwrap_or(""),
            page_number,
            plan.total_pages,
            &sheet.name,
            workbook_title,
            date_text,
        );

        slices.push(PageSlice {
            page_number,
            total_pages: plan.total_pages,
            row_band_index: r_band as u32,
            col_band_index: c_band as u32,
            repeated_rows,
            body_rows,
            repeated_cols,
            body_cols,
            scale: plan.scale,
            paper_width_mm: plan.paper_width_mm,
            paper_height_mm: plan.paper_height_mm,
            printable_width_px: plan.printable_width_px,
            printable_height_px: plan.printable_height_px,
            content_width_px: unscaled_w * plan.scale,
            content_height_px: unscaled_h * plan.scale,
            print_gridlines: plan.setup.print_gridlines,
            print_headings: plan.setup.print_headings,
            center_horizontally: plan.setup.center_horizontally,
            center_vertically: plan.setup.center_vertically,
            header_text,
            footer_text,
            cells,
        });
    }

    slices
}

/// Paginates `sheet_id` in `wb` using pinned `vi-VN` number formatting and Light-Mode paper colors.
#[inline]
pub fn paginate_for_print(wb: &Workbook, sheet_id: SheetId) -> Vec<PageSlice> {
    paginate_for_print_with_culture(wb, sheet_id, &NumberCulture::VI_VN_PINNED)
}

/// Paginates `sheet_id` in `wb` with an explicit [`NumberCulture`] while forcing Light-Mode paper colors.
pub fn paginate_for_print_with_culture(
    wb: &Workbook,
    sheet_id: SheetId,
    culture: &NumberCulture,
) -> Vec<PageSlice> {
    let plan = compute_print_plan(wb, sheet_id, &PrintPlanOptions::default());
    if plan.total_pages == 0 {
        return Vec::new();
    }
    layout_print_page_range(wb, &plan, culture, 1, plan.total_pages, None, "", "")
}

pub(crate) fn resolve_paper_dimensions_mm(setup: &PageSetup) -> (f32, f32) {
    let (raw_w, raw_h) = setup.paper_size.dimensions_mm();
    let base_w = if raw_w.is_finite() && raw_w >= 40.0 {
        raw_w
    } else {
        210.0
    };
    let base_h = if raw_h.is_finite() && raw_h >= 40.0 {
        raw_h
    } else {
        297.0
    };
    match setup.orientation {
        PageOrientation::Portrait => (base_w, base_h),
        PageOrientation::Landscape => (base_h, base_w),
    }
}

fn compute_printable_area_px(setup: &PageSetup, paper_w_mm: f32, paper_h_mm: f32) -> (f32, f32) {
    let m = &setup.margins;
    let left_mm = safe_margin_mm(m.left_mm());
    let right_mm = safe_margin_mm(m.right_mm());
    let mut top_mm = safe_margin_mm(m.top_mm());
    let mut bottom_mm = safe_margin_mm(m.bottom_mm());

    let has_non_empty =
        |opt: &Option<String>| opt.as_deref().is_some_and(|s| !s.trim().is_empty());
    let has_any_header = has_non_empty(&setup.header_footer.odd_header)
        || has_non_empty(&setup.header_footer.even_header)
        || has_non_empty(&setup.header_footer.first_header);
    let has_any_footer = has_non_empty(&setup.header_footer.odd_footer)
        || has_non_empty(&setup.header_footer.even_footer)
        || has_non_empty(&setup.header_footer.first_footer);

    if has_any_header {
        let hdr_reserve_mm = safe_margin_mm(m.header_in * 25.4) + 4.0;
        if hdr_reserve_mm > top_mm {
            top_mm = hdr_reserve_mm;
        }
    }
    if has_any_footer {
        let ftr_reserve_mm = safe_margin_mm(m.footer_in * 25.4) + 4.0;
        if ftr_reserve_mm > bottom_mm {
            bottom_mm = ftr_reserve_mm;
        }
    }

    let usable_w_mm = (paper_w_mm - left_mm - right_mm).max(30.0);
    let usable_h_mm = (paper_h_mm - top_mm - bottom_mm).max(30.0);
    (usable_w_mm * PX_PER_MM_96DPI, usable_h_mm * PX_PER_MM_96DPI)
}

#[inline]
fn safe_margin_mm(mm: f64) -> f32 {
    if mm.is_finite() && mm >= 0.0 {
        mm as f32
    } else {
        0.0
    }
}

#[cold]
#[inline(never)]
fn resolve_default_used_print_area(
    sheet: &SheetStore,
    spatial: Option<&ViewportSpatialIndex>,
) -> Option<VisualRect> {
    let mut max_row: Option<u32> = None;
    let mut max_col: Option<u32> = None;

    if let Some(used) = sheet.used_visual_bounds() {
        max_row = Some(used.bottom_row);
        max_col = Some(used.right_col);
    }

    for (_, m) in sheet.active_merges() {
        max_row = Some(max_row.map_or(m.bottom_row, |r| r.max(m.bottom_row)));
        max_col = Some(max_col.map_or(m.right_col, |c| c.max(m.right_col)));
    }

    if !sheet.drawings.is_empty() {
        let max_r_idx = sheet.rows.len().saturating_sub(1);
        let max_c_idx = sheet.cols.len().saturating_sub(1);
        for d in &sheet.drawings {
            if d.hidden {
                continue;
            }
            match d.anchor {
                DrawingAnchor::TwoCell { from, to, .. } => {
                    if let Some(r) = sheet
                        .rows
                        .index_of(to.row)
                        .or_else(|| sheet.rows.index_of(from.row))
                    {
                        max_row = Some(max_row.map_or(r, |cur| cur.max(r)));
                    }
                    if let Some(c) = sheet
                        .cols
                        .index_of(to.col)
                        .or_else(|| sheet.cols.index_of(from.col))
                    {
                        max_col = Some(max_col.map_or(c, |cur| cur.max(c)));
                    }
                }
                DrawingAnchor::OneCell {
                    from,
                    ext_cx_emu,
                    ext_cy_emu,
                } => {
                    if let (Some(fr), Some(fc)) =
                        (sheet.rows.index_of(from.row), sheet.cols.index_of(from.col))
                    {
                        let w_px = (ext_cx_emu as f64 / EMU_PER_PX).max(0.0);
                        let h_px = (ext_cy_emu as f64 / EMU_PER_PX).max(0.0);
                        if let Some(sp) = spatial {
                            let end_x = (sp.col_offset_px(fc) as f64)
                                + (from.col_off_emu as f64 / EMU_PER_PX).max(0.0)
                                + w_px;
                            let end_y = (sp.row_offset_px(fr) as f64)
                                + (from.row_off_emu as f64 / EMU_PER_PX).max(0.0)
                                + h_px;
                            let rc = sp.row_at_y(end_y).0.min(max_r_idx);
                            let cc = sp.col_at_x(end_x).0.min(max_c_idx);
                            max_row = Some(max_row.map_or(rc.max(fr), |cur| cur.max(rc).max(fr)));
                            max_col = Some(max_col.map_or(cc.max(fc), |cur| cur.max(cc).max(fc)));
                        } else {
                            let approx_rows = (h_px / (sheet.rows.default_size_px().max(1) as f64))
                                .ceil() as u32;
                            let approx_cols = (w_px / (sheet.cols.default_size_px().max(1) as f64))
                                .ceil() as u32;
                            let r_end = fr.saturating_add(approx_rows).min(max_r_idx);
                            let c_end = fc.saturating_add(approx_cols).min(max_c_idx);
                            max_row = Some(max_row.map_or(r_end, |cur| cur.max(r_end)));
                            max_col = Some(max_col.map_or(c_end, |cur| cur.max(c_end)));
                        }
                    }
                }
                DrawingAnchor::Absolute {
                    x_emu,
                    y_emu,
                    cx_emu,
                    cy_emu,
                } => {
                    let end_x = ((x_emu + cx_emu) as f64 / EMU_PER_PX).max(0.0);
                    let end_y = ((y_emu + cy_emu) as f64 / EMU_PER_PX).max(0.0);
                    if let Some(sp) = spatial {
                        let rc = sp.row_at_y(end_y).0.min(max_r_idx);
                        let cc = sp.col_at_x(end_x).0.min(max_c_idx);
                        max_row = Some(max_row.map_or(rc, |cur| cur.max(rc)));
                        max_col = Some(max_col.map_or(cc, |cur| cur.max(cc)));
                    } else {
                        let r_end = ((end_y / (sheet.rows.default_size_px().max(1) as f64)).floor()
                            as u32)
                            .min(max_r_idx);
                        let c_end = ((end_x / (sheet.cols.default_size_px().max(1) as f64)).floor()
                            as u32)
                            .min(max_c_idx);
                        max_row = Some(max_row.map_or(r_end, |cur| cur.max(r_end)));
                        max_col = Some(max_col.map_or(c_end, |cur| cur.max(c_end)));
                    }
                }
            }
        }
    }

    match (max_row, max_col) {
        (Some(bottom_row), Some(right_col)) => Some(VisualRect {
            top_row: 0,
            left_col: 0,
            bottom_row: bottom_row.min(sheet.rows.len().saturating_sub(1)),
            right_col: right_col.min(sheet.cols.len().saturating_sub(1)),
        }),
        _ => None,
    }
}

#[inline]
pub(crate) fn is_row_hidden(sheet: &SheetStore, visual_row: u32) -> bool {
    sheet
        .rows
        .id_at(visual_row)
        .is_some_and(|id| sheet.rows.metric_of(id).effective_size_px() == 0)
}

#[inline]
pub(crate) fn is_col_hidden(sheet: &SheetStore, visual_col: u32) -> bool {
    sheet
        .cols
        .id_at(visual_col)
        .is_some_and(|id| sheet.cols.metric_of(id).effective_size_px() == 0)
}

#[inline]
pub(crate) fn row_size_px(sheet: &SheetStore, visual_row: u32) -> f32 {
    sheet
        .rows
        .id_at(visual_row)
        .map(|id| sheet.rows.metric_of(id).effective_size_px() as f32)
        .unwrap_or(sheet.rows.default_size_px() as f32)
        .max(1.0)
}

#[inline]
pub(crate) fn col_size_px(sheet: &SheetStore, visual_col: u32) -> f32 {
    sheet
        .cols
        .id_at(visual_col)
        .map(|id| sheet.cols.metric_of(id).effective_size_px() as f32)
        .unwrap_or(sheet.cols.default_size_px() as f32)
        .max(1.0)
}

/// Computes the interval union (transitive closure) of merged spans `(start, end)` so staggered
/// overlapping merges along an axis form indivisible multi-row/multi-column clusters.
fn build_merge_clusters(mut spans: Vec<(u32, u32)>) -> Vec<(u32, u32)> {
    spans.retain(|&(s, e)| s < e);
    if spans.is_empty() {
        return spans;
    }
    for i in 1..spans.len() {
        let cur = spans[i];
        let mut j = i;
        while j > 0 && spans[j - 1] > cur {
            spans[j] = spans[j - 1];
            j -= 1;
        }
        spans[j] = cur;
    }
    let mut merged: Vec<(u32, u32)> = Vec::with_capacity(spans.len());
    for (s, e) in spans {
        if let Some(last) = merged.last_mut() {
            if s <= last.1 {
                if e > last.1 {
                    last.1 = e;
                }
                continue;
            }
        }
        merged.push((s, e));
    }
    merged
}

fn sorted_breaks(breaks: &HashSet<u32>) -> Vec<u32> {
    let mut out: Vec<u32> = breaks.iter().copied().collect();
    out.sort_unstable();
    out
}

fn resolve_safe_manual_breaks<I: Iterator<Item = u32>>(
    raw_breaks: I,
    merge_clusters: &[(u32, u32)],
) -> HashSet<u32> {
    let mut set = HashSet::new();
    for brk in raw_breaks {
        if brk == 0 {
            continue;
        }
        // If a manual break lands strictly inside a merge cluster `(s < brk <= e)`, snap it to `s`
        // (start of the merge) so manual breaks never tear a merged region!
        if let Some(&(s, _)) = merge_clusters.iter().find(|&&(s, e)| brk > s && brk <= e) {
            if s > 0 {
                set.insert(s);
            }
        } else {
            set.insert(brk);
        }
    }
    set
}

/// Packs a single page slice starting at `indices[0]` up to `max_budget_px` without tearing any
/// merge cluster (unless a single cell or single merge cluster exceeds an entire blank page),
/// returning `(packed_indices, consumed_count)`.
fn slice_one_axis_page(
    indices: &[u32],
    size_of: &dyn Fn(u32) -> f32,
    max_budget_px: f32,
    merge_clusters: &[(u32, u32)],
    manual_breaks: &HashSet<u32>,
    ignore_manual_breaks: bool,
) -> (Vec<u32>, usize) {
    if indices.is_empty() {
        return (Vec::new(), 0);
    }
    if !max_budget_px.is_finite() {
        return (indices.to_vec(), indices.len());
    }

    let budget = max_budget_px.max(0.0);
    let mut page: Vec<u32> = Vec::new();
    let mut used_px = 0.0_f32;
    let mut i = 0usize;

    while i < indices.len() {
        let idx = indices[i];

        if !ignore_manual_breaks && !page.is_empty() && manual_breaks.contains(&idx) {
            break;
        }

        // Check if `idx` belongs to a transitive merge cluster `(s..=e)`.
        if let Some(&(_, cluster_end)) = merge_clusters.iter().find(|&&(s, e)| idx >= s && idx <= e)
        {
            let mut group_end = i;
            let mut group_px = 0.0_f32;
            while group_end < indices.len() && indices[group_end] <= cluster_end {
                group_px += size_of(indices[group_end]);
                group_end += 1;
            }

            if used_px + group_px <= budget + 0.05 {
                page.extend_from_slice(&indices[i..group_end]);
                used_px += group_px;
                i = group_end;
                continue;
            }

            // Cluster does not fit in remaining space on a non-empty page -> start a new page BEFORE the cluster!
            if !page.is_empty() {
                break;
            }

            // Single cluster on a fresh blank page exceeds `budget`!
            // Advance at least 1 whole cell and pack whole cells up to `budget` (the only case allowed
            // to split an oversized >1-page merge per specification).
            let item_px = size_of(idx);
            page.push(idx);
            used_px += item_px;
            i += 1;
            while i < group_end && used_px + size_of(indices[i]) <= budget + 0.05 {
                used_px += size_of(indices[i]);
                page.push(indices[i]);
                i += 1;
            }
            break;
        }

        let item_px = size_of(idx);
        if !page.is_empty() && used_px + item_px > budget + 0.05 {
            break;
        }

        // Always advance at least 1 whole cell on an empty page even if `item_px > budget`.
        page.push(idx);
        used_px += item_px;
        i += 1;
    }

    (page, i)
}

/// Slices ordered visible axis indices into whole-cell pages without tearing any merge cluster.
fn slice_axis_whole_cells<F>(
    indices: &[u32],
    size_of: F,
    max_budget_px: f32,
    merge_clusters: &[(u32, u32)],
    manual_breaks: &HashSet<u32>,
    ignore_manual_breaks: bool,
) -> Vec<Vec<u32>>
where
    F: Fn(u32) -> f32,
{
    if indices.is_empty() {
        return vec![Vec::new()];
    }
    if !max_budget_px.is_finite() {
        return vec![indices.to_vec()];
    }

    let mut pages: Vec<Vec<u32>> = Vec::new();
    let mut cursor = 0usize;
    while cursor < indices.len() {
        let (page, consumed) = slice_one_axis_page(
            &indices[cursor..],
            &size_of,
            max_budget_px,
            merge_clusters,
            manual_breaks,
            ignore_manual_breaks,
        );
        pages.push(page);
        cursor += consumed.max(1);
    }
    pages
}

/// Describes how an axis (`rows` or `cols`) combines `print_area` items with optional repeating
/// `print_title_rows` / `print_title_cols` so preamble items (`0..t0`) stay in natural order on
/// Band 0 while `t0..=t1` repeats cleanly at the top/left of continuation bands (`> t1`).
enum AxisTitleMode {
    /// No repeating header needed (none configured, or 0 body items exist after `t1` — e.g. 100% of
    /// `print_area` lies inside `print_title_rows`, which must paginate normally across pages).
    None { items: Vec<u32>, total_px: f32 },
    /// `area` has no preamble items before `t0` (`first >= t0`) and has continuation items `> t1`:
    /// `titles` repeats at the start of every band (`0..N`), followed by sliced `post_body` (`> t1`).
    RepeatAllBands {
        titles: Vec<u32>,
        titles_px: f32,
        post_body: Vec<u32>,
        post_body_px: f32,
    },
    /// `area` starts with preamble items before `t0` (`first < t0`) and continues past `t1`:
    /// initial band(s) print `all_items` in natural order (`[0, 1, 2, 3, 4, 5, ...]`) with `repeated = []`,
    /// and continuation bands (`> t1`) prepend `titles` (`[3, 4]`).
    PreambleThenRepeat {
        t0: u32,
        t1: u32,
        titles: Vec<u32>,
        titles_px: f32,
        all_items: Vec<u32>,
        all_items_px: f32,
    },
}

#[inline]
fn sorted_slice_intersects_span(sorted: &[u32], lo: u32, hi: u32) -> bool {
    if lo > hi || sorted.is_empty() {
        return false;
    }
    let pos = sorted.partition_point(|&v| v < lo);
    sorted.get(pos).is_some_and(|&v| v <= hi)
}

impl AxisTitleMode {
    fn build<H, S>(
        area_start: u32,
        area_end: u32,
        title_bounds: Option<(u32, u32)>,
        axis_len: u32,
        is_hidden: H,
        size_of: S,
    ) -> Option<Self>
    where
        H: Fn(u32) -> bool,
        S: Fn(u32) -> f32,
    {
        if axis_len == 0 || area_start >= axis_len {
            return None;
        }
        let clamped_area_end = area_end.min(axis_len - 1);
        if area_start > clamped_area_end {
            return None;
        }

        let mut area_visible = Vec::new();
        for idx in area_start..=clamped_area_end {
            if !is_hidden(idx) {
                area_visible.push(idx);
            }
        }
        if area_visible.is_empty() {
            return None;
        }

        if let Some((raw0, raw1)) = title_bounds {
            let t0 = raw0.min(raw1);
            let t1 = raw0.max(raw1).min(axis_len - 1);
            if t0 <= t1 {
                let mut title_visible = Vec::new();
                for idx in t0..=t1 {
                    if !is_hidden(idx) {
                        title_visible.push(idx);
                    }
                }
                let has_post_title_body =
                    !title_visible.is_empty() && area_visible.iter().any(|&idx| idx > t1);

                if has_post_title_body {
                    let titles_px: f32 = title_visible.iter().map(|&idx| size_of(idx)).sum();
                    if area_visible[0] >= t0 {
                        let post_body: Vec<u32> =
                            area_visible.into_iter().filter(|&idx| idx > t1).collect();
                        let post_body_px: f32 = post_body.iter().map(|&idx| size_of(idx)).sum();
                        return Some(Self::RepeatAllBands {
                            titles: title_visible,
                            titles_px,
                            post_body,
                            post_body_px,
                        });
                    } else {
                        let all_items_px: f32 = area_visible.iter().map(|&idx| size_of(idx)).sum();
                        return Some(Self::PreambleThenRepeat {
                            t0,
                            t1,
                            titles: title_visible,
                            titles_px,
                            all_items: area_visible,
                            all_items_px,
                        });
                    }
                }
            }
        }

        let total_px: f32 = area_visible.iter().map(|&idx| size_of(idx)).sum();
        Some(Self::None {
            items: area_visible,
            total_px,
        })
    }

    #[inline]
    fn contains_any_in_span(&self, lo: u32, hi: u32) -> bool {
        match self {
            Self::None { items, .. } => sorted_slice_intersects_span(items, lo, hi),
            Self::RepeatAllBands {
                titles, post_body, ..
            } => {
                sorted_slice_intersects_span(titles, lo, hi)
                    || sorted_slice_intersects_span(post_body, lo, hi)
            }
            Self::PreambleThenRepeat {
                titles, all_items, ..
            } => {
                sorted_slice_intersects_span(all_items, lo, hi)
                    || sorted_slice_intersects_span(titles, lo, hi)
            }
        }
    }

    /// The first printed index at or after `idx`, so that a break before a hidden row or column still
    /// breaks there. `idx` itself when nothing printed follows it, or when it lies before the area.
    fn shown_from(&self, idx: u32) -> u32 {
        let items = match self {
            Self::None { items, .. } => items,
            Self::RepeatAllBands { post_body, .. } => post_body,
            Self::PreambleThenRepeat { all_items, .. } => all_items,
        };
        match items.partition_point(|&v| v < idx) {
            0 => idx,
            pos => items.get(pos).copied().unwrap_or(idx),
        }
    }

    /// Unscaled pixel span when the entire axis is fitted onto 1 single page (`fit_to_* == Some(1)`).
    fn single_page_total_px(&self, heading_px: f32) -> f32 {
        match *self {
            Self::None { total_px, .. } => heading_px + total_px,
            Self::RepeatAllBands {
                titles_px,
                post_body_px,
                ..
            } => heading_px + titles_px + post_body_px,
            Self::PreambleThenRepeat { all_items_px, .. } => heading_px + all_items_px,
        }
    }

    /// Unscaled cumulative pixel estimate across `pages` bands (`pages >= 1`) for initial `scale` estimation.
    fn multi_page_total_px_estimate(&self, heading_px: f32, pages: u16) -> f32 {
        let p = (pages.max(1)) as f32;
        match *self {
            Self::None { total_px, .. } => heading_px * p + total_px,
            Self::RepeatAllBands {
                titles_px,
                post_body_px,
                ..
            } => (heading_px + titles_px) * p + post_body_px,
            Self::PreambleThenRepeat {
                titles_px,
                all_items_px,
                ..
            } => heading_px * p + titles_px * (p - 1.0) + all_items_px,
        }
    }

    /// Slices this axis into `(band_repeated, band_body)` pairs at `scale`, guaranteeing that even
    /// when `fit_pages == Some(1)` hits the `0.05` (`5%`) minimum scale floor on ultra-wide/tall sheets,
    /// bands never overflow `printable_px`.
    #[allow(clippy::too_many_arguments)]
    fn slice_bands<S>(
        &self,
        scale: f32,
        printable_px: f32,
        heading_px: f32,
        fit_pages: Option<u16>,
        size_of: S,
        merge_clusters: &[(u32, u32)],
        manual_breaks: &HashSet<u32>,
    ) -> Vec<(Vec<u32>, Vec<u32>)>
    where
        S: Fn(u32) -> f32,
    {
        let ignore_manual = fit_pages.is_some();
        let fits_single_page = fit_pages == Some(1)
            && self.single_page_total_px(heading_px) * scale <= printable_px + 0.5;
        let full_budget = if fits_single_page {
            f32::INFINITY
        } else {
            (printable_px / scale - heading_px).max(0.0)
        };

        match self {
            Self::None { items, .. } => slice_axis_whole_cells(
                items,
                size_of,
                full_budget,
                merge_clusters,
                manual_breaks,
                ignore_manual,
            )
            .into_iter()
            .map(|body| (Vec::new(), body))
            .collect(),

            Self::RepeatAllBands {
                titles,
                titles_px,
                post_body,
                ..
            } => {
                let cont_budget = if fits_single_page {
                    f32::INFINITY
                } else {
                    (full_budget - *titles_px).max(0.0)
                };
                slice_axis_whole_cells(
                    post_body,
                    size_of,
                    cont_budget,
                    merge_clusters,
                    manual_breaks,
                    ignore_manual,
                )
                .into_iter()
                .map(|body| (titles.clone(), body))
                .collect()
            }

            Self::PreambleThenRepeat {
                t0,
                t1,
                titles,
                titles_px,
                all_items,
                ..
            } => {
                if fits_single_page {
                    return vec![(Vec::new(), all_items.clone())];
                }

                // Keep multi-row/multi-col title header `t0..=t1` together on the transition page when it fits.
                let initial_clusters = if *t0 < *t1 && *titles_px <= full_budget + 0.05 {
                    let mut spans = merge_clusters.to_vec();
                    spans.push((*t0, *t1));
                    build_merge_clusters(spans)
                } else {
                    merge_clusters.to_vec()
                };

                let mut bands: Vec<(Vec<u32>, Vec<u32>)> = Vec::new();
                let mut cursor = 0usize;

                while cursor < all_items.len()
                    && (all_items[cursor] < *t0
                        || (all_items[cursor] > *t0 && all_items[cursor] <= *t1))
                {
                    let (page, consumed) = slice_one_axis_page(
                        &all_items[cursor..],
                        &size_of,
                        full_budget,
                        &initial_clusters,
                        manual_breaks,
                        ignore_manual,
                    );
                    bands.push((Vec::new(), page));
                    cursor += consumed.max(1);
                }

                if cursor < all_items.len() {
                    let post_body: Vec<u32> = all_items[cursor..]
                        .iter()
                        .copied()
                        .filter(|&idx| idx > *t1)
                        .collect();
                    if !post_body.is_empty() {
                        let cont_budget = (full_budget - *titles_px).max(0.0);
                        for body in slice_axis_whole_cells(
                            &post_body,
                            &size_of,
                            cont_budget,
                            merge_clusters,
                            manual_breaks,
                            ignore_manual,
                        ) {
                            bands.push((titles.clone(), body));
                        }
                    }
                }

                if bands.is_empty() {
                    bands.push((Vec::new(), Vec::new()));
                }
                bands
            }
        }
    }
}

type AxisBandList = Vec<(Vec<u32>, Vec<u32>)>;

#[allow(clippy::too_many_arguments)]
#[cold]
#[inline(never)]
fn compute_scale_and_axis_slices(
    sheet: &SheetStore,
    setup: &PageSetup,
    printable_w_px: f32,
    printable_h_px: f32,
    heading_w: f32,
    heading_h: f32,
    col_plan: &AxisTitleMode,
    row_plan: &AxisTitleMode,
    col_clusters: &[(u32, u32)],
    row_clusters: &[(u32, u32)],
    manual_col_breaks: &HashSet<u32>,
    manual_row_breaks: &HashSet<u32>,
) -> (f32, AxisBandList, AxisBandList) {
    let total_w = col_plan.single_page_total_px(heading_w);
    let total_h = row_plan.single_page_total_px(heading_h);

    let fit_w = if setup.use_fit_to_page {
        setup.fit_to_width.filter(|&n| n > 0)
    } else {
        None
    };
    let fit_h = if setup.use_fit_to_page {
        setup.fit_to_height.filter(|&n| n > 0)
    } else {
        None
    };

    let mut scale = match (fit_w, fit_h) {
        (None, None) => ((setup.scale_percent.clamp(10, 400)) as f32) / 100.0,
        (Some(1), None) => {
            if total_w > printable_w_px && total_w > 0.0 {
                (printable_w_px / total_w).clamp(0.05, 1.0)
            } else {
                1.0
            }
        }
        (None, Some(1)) => {
            if total_h > printable_h_px && total_h > 0.0 {
                (printable_h_px / total_h).clamp(0.05, 1.0)
            } else {
                1.0
            }
        }
        (Some(1), Some(1)) => {
            let sx = if total_w > 0.0 {
                printable_w_px / total_w
            } else {
                1.0
            };
            let sy = if total_h > 0.0 {
                printable_h_px / total_h
            } else {
                1.0
            };
            sx.min(sy).clamp(0.05, 1.0)
        }
        (w_opt, h_opt) => {
            let mut target = 1.0_f32;
            if let Some(wp) = w_opt {
                let total_needed = col_plan.multi_page_total_px_estimate(heading_w, wp);
                let avail = printable_w_px * (wp as f32);
                if total_needed > avail && total_needed > 0.0 {
                    target = target.min(avail / total_needed);
                }
            }
            if let Some(hp) = h_opt {
                let total_needed = row_plan.multi_page_total_px_estimate(heading_h, hp);
                let avail = printable_h_px * (hp as f32);
                if total_needed > avail && total_needed > 0.0 {
                    target = target.min(avail / total_needed);
                }
            }
            target.clamp(0.05, 1.0)
        }
    };

    // If multi-page `fit_to_width > 1` or `fit_to_height > 1` is active, refine `scale` downward
    // via binary search if whole-cell / merge-cluster packing spilled onto an extra page.
    if fit_w.is_some_and(|w| w > 1) || fit_h.is_some_and(|h| h > 1) {
        let fits_at = |s: f32| -> bool {
            if let Some(wp) = fit_w {
                if wp > 1 {
                    let cp = col_plan.slice_bands(
                        s,
                        printable_w_px,
                        heading_w,
                        fit_w,
                        |c| col_size_px(sheet, c),
                        col_clusters,
                        manual_col_breaks,
                    );
                    if cp.len() > wp as usize {
                        return false;
                    }
                }
            }
            if let Some(hp) = fit_h {
                if hp > 1 {
                    let rp = row_plan.slice_bands(
                        s,
                        printable_h_px,
                        heading_h,
                        fit_h,
                        |r| row_size_px(sheet, r),
                        row_clusters,
                        manual_row_breaks,
                    );
                    if rp.len() > hp as usize {
                        return false;
                    }
                }
            }
            true
        };

        if !fits_at(scale) {
            let mut lo = 0.05_f32;
            let mut hi = scale;
            for _ in 0..16 {
                let mid = (lo + hi) * 0.5;
                if fits_at(mid) {
                    lo = mid;
                } else {
                    hi = mid;
                }
            }
            scale = lo;
        }
    }

    let col_bands = col_plan.slice_bands(
        scale,
        printable_w_px,
        heading_w,
        fit_w,
        |c| col_size_px(sheet, c),
        col_clusters,
        manual_col_breaks,
    );
    let row_bands = row_plan.slice_bands(
        scale,
        printable_h_px,
        heading_h,
        fit_h,
        |r| row_size_px(sheet, r),
        row_clusters,
        manual_row_breaks,
    );

    (scale, col_bands, row_bands)
}

#[cold]
#[inline(never)]
#[allow(clippy::too_many_arguments)]
fn layout_page_cells_light_only(
    wb: &Workbook,
    sheet: &SheetStore,
    culture: &NumberCulture,
    cf_eval: &SheetConditionalLookEvaluator<'_>,
    light_ink_map: &mut CellInkMap,
    active_merges: &[VisualRect],
    repeated_rows: &[u32],
    body_rows: &[u32],
    repeated_cols: &[u32],
    body_cols: &[u32],
    heading_w: f32,
    heading_h: f32,
    scale: f32,
    black_and_white: bool,
) -> (Vec<PrintCellLayout>, f32, f32) {
    debug_assert!(
        !light_ink_map.is_dark_background(),
        "Print layout must strictly operate in Light Mode"
    );

    let mut all_rows = Vec::with_capacity(repeated_rows.len() + body_rows.len());
    all_rows.extend_from_slice(repeated_rows);
    all_rows.extend_from_slice(body_rows);

    let mut all_cols = Vec::with_capacity(repeated_cols.len() + body_cols.len());
    all_cols.extend_from_slice(repeated_cols);
    all_cols.extend_from_slice(body_cols);

    let mut row_y_unscaled = Vec::with_capacity(all_rows.len());
    let mut row_h_unscaled = Vec::with_capacity(all_rows.len());
    let mut cur_y = heading_h;
    for &r in &all_rows {
        let h = row_size_px(sheet, r);
        row_y_unscaled.push(cur_y);
        row_h_unscaled.push(h);
        cur_y += h;
    }

    let mut col_x_unscaled = Vec::with_capacity(all_cols.len());
    let mut col_w_unscaled = Vec::with_capacity(all_cols.len());
    let mut cur_x = heading_w;
    for &c in &all_cols {
        let w = col_size_px(sheet, c);
        col_x_unscaled.push(cur_x);
        col_w_unscaled.push(w);
        cur_x += w;
    }

    struct PageMergeSpan {
        r0: usize,
        c0: usize,
        row_span: u32,
        col_span: u32,
        span_w: f32,
        span_h: f32,
        anchor_r: u32,
        anchor_c: u32,
        full_rect: VisualRect,
    }

    // Track covered positions `(r_slot, c_slot)` on this page for merges.
    let mut covered_slots: HashSet<(usize, usize)> = HashSet::new();
    let mut merge_spans_on_page: Vec<PageMergeSpan> = Vec::new();

    for m in active_merges {
        let mut r_slots = Vec::new();
        for (ri, &r) in all_rows.iter().enumerate() {
            if r >= m.top_row && r <= m.bottom_row {
                r_slots.push(ri);
            }
        }
        if r_slots.is_empty() {
            continue;
        }
        let mut c_slots = Vec::new();
        for (ci, &c) in all_cols.iter().enumerate() {
            if c >= m.left_col && c <= m.right_col {
                c_slots.push(ci);
            }
        }
        if c_slots.is_empty() {
            continue;
        }

        let r0 = r_slots[0];
        let c0 = c_slots[0];
        let span_h: f32 = r_slots.iter().map(|&ri| row_h_unscaled[ri]).sum();
        let span_w: f32 = c_slots.iter().map(|&ci| col_w_unscaled[ci]).sum();

        for &ri in &r_slots {
            for &ci in &c_slots {
                if ri != r0 || ci != c0 {
                    covered_slots.insert((ri, ci));
                }
            }
        }
        merge_spans_on_page.push(PageMergeSpan {
            r0,
            c0,
            row_span: r_slots.len() as u32,
            col_span: c_slots.len() as u32,
            span_w,
            span_h,
            anchor_r: m.top_row,
            anchor_c: m.left_col,
            full_rect: *m,
        });
    }

    let mut cells = Vec::new();
    for (ri, &r) in all_rows.iter().enumerate() {
        for (ci, &c) in all_cols.iter().enumerate() {
            if covered_slots.contains(&(ri, ci)) {
                continue;
            }

            let (row_span, col_span, w_unscaled, h_unscaled, anchor_r, anchor_c, merge_rect) =
                if let Some(ms) = merge_spans_on_page
                    .iter()
                    .find(|ms| ms.r0 == ri && ms.c0 == ci)
                {
                    (
                        ms.row_span,
                        ms.col_span,
                        ms.span_w,
                        ms.span_h,
                        ms.anchor_r,
                        ms.anchor_c,
                        Some(ms.full_rect),
                    )
                } else {
                    (1, 1, col_w_unscaled[ci], row_h_unscaled[ri], r, c, None)
                };

            let Some((rid, cid)) = sheet.cell_ids_at(anchor_r, anchor_c) else {
                continue;
            };
            let cell_view = sheet.get_cell(rid, cid);
            let style = wb.styles.get(cell_view.style);
            let extra = if cell_view.has_extra {
                sheet.get_extra(rid, cid)
            } else {
                None
            };
            let cf_look = cf_eval.try_get_look(anchor_r, anchor_c);
            let is_checkbox = style.checkbox || extra.is_some_and(|e| e.checkbox);

            let (formatted, ssf_color) = format_cell_for_display(
                wb,
                &cell_view.value,
                style,
                extra,
                culture,
                is_checkbox || cf_look.as_ref().is_some_and(|l| l.hide_text),
            );

            let mut borders = resolve_cell_borders(
                wb,
                sheet,
                style,
                merge_rect,
                cf_look.as_ref().and_then(|l| l.borders),
            );

            // Skip completely unstyled blank single cells to keep `PageSlice::cells` compact,
            // while always retaining populated, styled, bordered, merged, or checkbox cells.
            let has_visual_content = !formatted.is_empty()
                || is_checkbox
                || row_span > 1
                || col_span > 1
                || !cell_view.style.is_default()
                || !borders.is_empty()
                || cf_look.is_some();

            if !has_visual_content {
                continue;
            }

            let raw_fill = cf_look
                .as_ref()
                .filter(|l| l.has_back_override())
                .map(|l| l.back_argb)
                .or(style.bg_argb)
                .unwrap_or(0);

            let bg_argb = if black_and_white || (raw_fill >> 24) == 0 {
                ThemePalette::LIGHT.cell_back // 0xFFFF_FFFF pure white paper
            } else {
                raw_fill
            };

            let raw_ink_opt = cf_look
                .as_ref()
                .filter(|l| l.has_text_override())
                .map(|l| l.text_argb)
                .or(ssf_color)
                .or(style.fg_argb);

            let fg_argb = if black_and_white {
                0xFF00_0000
            } else {
                match raw_ink_opt {
                    Some(ink) => light_ink_map.resolve_text_argb(raw_fill, true, ink),
                    None if matches!(cell_view.value, CellValue::Error(_)) => light_ink_map
                        .resolve_error_ink_argb(raw_fill, ThemePalette::LIGHT.error_ink),
                    None => ThemePalette::LIGHT.cell_text, // 0xFF22_252A crisp dark ink
                }
            };

            let h_align = resolve_h_align(style.h_align, &cell_view.value, is_checkbox);
            let v_align = resolve_v_align(style.v_align);
            let add_styles = cf_look.as_ref().map(|l| l.add_styles).unwrap_or_default();
            let style_flags = pack_style_flags(
                h_align,
                v_align,
                style.bold || add_styles.bold(),
                style.italic || add_styles.italic(),
                style.underline.is_underlined() || add_styles.underline(),
                style.strike || add_styles.strike(),
                style.wrap_text,
                false,
                false,
                false,
                style.indent.min(15),
            );

            if black_and_white && !borders.is_empty() {
                borders = monochrome_borders(borders);
            }

            let checkbox = if is_checkbox {
                let checked = matches!(cell_view.value, CellValue::Bool(true))
                    || matches!(cell_view.value, CellValue::Text(sid) if wb.strings.get(sid).eq_ignore_ascii_case("TRUE"));
                Some(checked)
            } else {
                None
            };

            let is_free = |j: usize| {
                !covered_slots.contains(&(ri, j))
                    && !merge_spans_on_page.iter().any(|m| m.r0 == ri && m.c0 == j)
                    && sheet
                        .cell_ids_at(r, all_cols[j])
                        .map_or(true, |(rid, cid)| {
                            matches!(sheet.get_cell(rid, cid).value, CellValue::Empty)
                        })
            };
            let text_room = (merge_rect.is_none()
                && !is_checkbox
                && text_may_spill(&cell_view.value, style, &formatted, w_unscaled))
            .then(|| free_run(ci, all_cols.len(), h_align, is_free))
            .filter(|(lo, hi)| lo < hi)
            .map(|(lo, hi)| {
                let left = col_x_unscaled[ci] - col_x_unscaled[lo];
                let right = col_x_unscaled[hi] + col_w_unscaled[hi] - col_x_unscaled[ci] - w_unscaled;
                (left * scale, right * scale)
            });

            cells.push(PrintCellLayout {
                visual_row: anchor_r,
                visual_col: anchor_c,
                row_span,
                col_span,
                x_px: col_x_unscaled[ci] * scale,
                y_px: row_y_unscaled[ri] * scale,
                w_px: w_unscaled * scale,
                h_px: h_unscaled * scale,
                bg_argb,
                fg_argb,
                style_flags,
                borders,
                text: formatted.into_owned(),
                text_room,
                checkbox,
            });
        }
    }

    (cells, cur_x, cur_y)
}

fn monochrome_borders(mut b: CellBorders) -> CellBorders {
    for edge in [&mut b.top, &mut b.right, &mut b.bottom, &mut b.left] {
        if !edge.is_none() {
            let a = edge.color_argb.map(|c| unpack_argb(c).0).unwrap_or(0xFF);
            edge.color_argb = Some((a as u32) << 24);
        }
    }
    b
}

pub(crate) fn select_header_footer_templates(
    setup: &PageSetup,
    page_number: u32,
) -> (Option<&str>, Option<&str>) {
    let hf = &setup.header_footer;
    if page_number == 1 && hf.different_first {
        return (
            hf.first_header.as_deref().or(hf.odd_header.as_deref()),
            hf.first_footer.as_deref().or(hf.odd_footer.as_deref()),
        );
    }
    if hf.different_odd_even && page_number % 2 == 0 {
        return (
            hf.even_header.as_deref().or(hf.odd_header.as_deref()),
            hf.even_footer.as_deref().or(hf.odd_footer.as_deref()),
        );
    }
    (hf.odd_header.as_deref(), hf.odd_footer.as_deref())
}

#[cold]
#[inline(never)]
pub fn expand_print_tokens_full(
    template: &str,
    page_number: u32,
    total_pages: u32,
    sheet_name: &str,
    workbook_title: &str,
    date_text: &str,
) -> String {
    if template.is_empty() {
        return String::new();
    }
    let mut out = String::with_capacity(template.len() + 16);
    let mut chars = template.chars().peekable();
    while let Some(ch) = chars.next() {
        if ch == '&' {
            match chars.peek().copied() {
                Some('&') => {
                    let _ = chars.next();
                    out.push('&');
                }
                Some('P' | 'p') => {
                    let _ = chars.next();
                    out.push_str(&page_number.to_string());
                }
                Some('N' | 'n') => {
                    let _ = chars.next();
                    out.push_str(&total_pages.to_string());
                }
                Some('A' | 'a') => {
                    let _ = chars.next();
                    out.push_str(sheet_name);
                }
                Some('F' | 'f') => {
                    let _ = chars.next();
                    out.push_str(workbook_title);
                }
                Some('D' | 'd') => {
                    let _ = chars.next();
                    out.push_str(date_text);
                }
                _ => out.push('&'),
            }
        } else {
            out.push(ch);
        }
    }
    out
}

#[cfg(test)]
mod print_margin_and_merge_tests {
    use super::*;
    use rspreadsheet_model::{CellValue, MergedRegion, Workbook};

    #[test]
    fn empty_or_whitespace_header_footer_never_reserves_11_62mm_margin_and_merges_filter_without_hashset() {
        let mut setup_none = PageSetup::default();
        setup_none.margins.top_in = 6.0 / 25.4; // 6mm narrow top margin
        setup_none.margins.bottom_in = 6.0 / 25.4; // 6mm narrow bottom margin
        setup_none.header_footer.odd_header = None;
        setup_none.header_footer.odd_footer = None;

        let mut setup_empty = setup_none.clone();
        setup_empty.header_footer.odd_header = Some(String::new());
        setup_empty.header_footer.even_header = Some("   ".to_string());
        setup_empty.header_footer.odd_footer = Some(String::new());

        let (w_none, h_none) = compute_printable_area_px(&setup_none, 210.0, 297.0);
        let (w_empty, h_empty) = compute_printable_area_px(&setup_empty, 210.0, 297.0);
        assert_eq!(w_none, w_empty);
        assert!(
            (h_none - h_empty).abs() < 0.01,
            "Some(\"\") / whitespace header-footer must NOT eat 11.62mm margin: none={h_none}, empty={h_empty}"
        );
        // Full bleed check: 297mm - 6mm - 6mm = 285mm * (96 / 25.4) = 1077.165 px
        assert!((h_empty - 285.0 * PX_PER_MM_96DPI).abs() < 0.1);

        // Non-empty header/footer DOES reserve `header_in * 25.4 + 4.0` when top margin is narrower
        let mut setup_real = setup_none.clone();
        setup_real.header_footer.odd_header = Some("&C Báo cáo".to_string());
        let (_, h_real) = compute_printable_area_px(&setup_real, 210.0, 297.0);
        assert!(h_real < h_none - 10.0);

        // Verify merge filtering inside `compute_print_plan` works accurately
        let mut wb = Workbook::new();
        let sid = wb.sheets[0].id;
        wb.sheets[0].ensure_grid_size(30, 10).unwrap();
        wb.sheets[0]
            .set_value_at(0, 0, CellValue::Number(1.0))
            .unwrap();
        wb.sheets[0]
            .set_value_at(25, 5, CellValue::Number(2.0))
            .unwrap();
        let m_in = MergedRegion::new(
            wb.sheets[0].rows.id_at(2).unwrap(),
            wb.sheets[0].cols.id_at(1).unwrap(),
            wb.sheets[0].rows.id_at(4).unwrap(),
            wb.sheets[0].cols.id_at(2).unwrap(),
        );
        let m_out = MergedRegion::new(
            wb.sheets[0].rows.id_at(20).unwrap(),
            wb.sheets[0].cols.id_at(1).unwrap(),
            wb.sheets[0].rows.id_at(22).unwrap(),
            wb.sheets[0].cols.id_at(2).unwrap(),
        );
        wb.sheets[0].add_merge(m_in).unwrap();
        wb.sheets[0].add_merge(m_out).unwrap();
        wb.sheets[0].page_setup.print_area =
            wb.sheets[0].stable_range(VisualRect::normalized(0, 0, 10, 5));

        let plan = compute_print_plan(&wb, sid, &PrintPlanOptions::default());
        assert_eq!(plan.active_merges.len(), 1);
        assert_eq!(plan.active_merges[0], VisualRect::normalized(2, 1, 4, 2));
    }
}
