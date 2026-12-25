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
    CellBorders, CellValue, PageOrder, PageOrientation, PageSetup, SheetId, SheetStore,
    VisualRect, Workbook, resolve_stable_range,
};

use crate::encoder::{
    format_cell_for_display, pack_style_flags, resolve_cell_borders, resolve_h_align,
    resolve_v_align,
};
use crate::ink_map::{CellInkMap, ThemePalette, unpack_argb};
use crate::look::{CellLookProvider, SheetConditionalLookEvaluator};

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
    let Some(sheet) = wb.sheet(sheet_id) else {
        return Vec::new();
    };
    if sheet.rows.is_empty() || sheet.cols.is_empty() {
        return Vec::new();
    }

    let setup = &sheet.page_setup;
    let (paper_width_mm, paper_height_mm) = resolve_paper_dimensions_mm(setup);
    let (printable_width_px, printable_height_px) =
        compute_printable_area_px(setup, paper_width_mm, paper_height_mm);

    let Some(area) = resolve_print_area(sheet, setup) else {
        return Vec::new();
    };

    // Resolve repeating title rows & columns (skipping hidden rows/columns) and build axis print plans.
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

    let Some((row_plan, printed_row_set)) = AxisTitleMode::build(
        area.top_row,
        area.bottom_row,
        title_row_bounds,
        sheet.rows.len(),
        |r| is_row_hidden(sheet, r),
        |r| row_size_px(sheet, r),
    ) else {
        return Vec::new();
    };
    let Some((col_plan, printed_col_set)) = AxisTitleMode::build(
        area.left_col,
        area.right_col,
        title_col_bounds,
        sheet.cols.len(),
        |c| is_col_hidden(sheet, c),
        |c| col_size_px(sheet, c),
    ) else {
        return Vec::new();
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

    // Collect active merges intersecting ANY printed rows & columns (including detached `print_title_rows`
    // and `print_title_cols` outside `print_area`!), and build transitive merge clusters so staggered 2D merges
    // (e.g. A9:A11 + B11:B13) are never torn across pages.
    let active_merges: Vec<VisualRect> = sheet
        .active_merges()
        .into_iter()
        .map(|(_, rect)| rect)
        .filter(|rect| {
            (rect.top_row..=rect.bottom_row).any(|r| printed_row_set.contains(&r))
                && (rect.left_col..=rect.right_col).any(|c| printed_col_set.contains(&c))
        })
        .collect();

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

    // Resolve manual page breaks (snapped safely outside merge clusters so manual breaks never cut merges!).
    let manual_row_breaks = resolve_safe_manual_breaks(
        setup
            .manual_row_breaks
            .iter()
            .filter_map(|&rid| sheet.rows.index_of(rid)),
        &row_merge_clusters,
    );
    let manual_col_breaks = resolve_safe_manual_breaks(
        setup
            .manual_col_breaks
            .iter()
            .filter_map(|&cid| sheet.cols.index_of(cid)),
        &col_merge_clusters,
    );

    let (scale, col_bands, row_bands) = compute_scale_and_axis_slices(
        sheet,
        setup,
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

    // Order `(row_band_idx, col_band_idx)` pairs according to `PageOrder`.
    let mut band_pairs: Vec<(usize, usize)> =
        Vec::with_capacity(row_bands.len() * col_bands.len());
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
    let cf_eval = SheetConditionalLookEvaluator::new(wb, sheet);
    // Light-only ink map for auto-ink on colored fills without explicit ink (NEVER Dark Mode!).
    let mut light_ink_map = CellInkMap::light_default();

    let mut slices = Vec::with_capacity(band_pairs.len());
    for (idx, (r_band, c_band)) in band_pairs.into_iter().enumerate() {
        let page_number = (idx as u32) + 1;
        let repeated_rows = row_bands[r_band].0.clone();
        let body_rows = row_bands[r_band].1.clone();
        let repeated_cols = col_bands[c_band].0.clone();
        let body_cols = col_bands[c_band].1.clone();

        let (cells, unscaled_w, unscaled_h) = layout_page_cells_light_only(
            wb,
            sheet,
            culture,
            &cf_eval,
            &mut light_ink_map,
            &active_merges,
            &repeated_rows,
            &body_rows,
            &repeated_cols,
            &body_cols,
            heading_w,
            heading_h,
            scale,
            setup.black_and_white,
        );

        let (raw_hdr, raw_ftr) = select_header_footer_templates(setup, page_number);
        let header_text = expand_print_tokens(raw_hdr.unwrap_or(""), page_number, total_pages, &sheet.name);
        let footer_text = expand_print_tokens(raw_ftr.unwrap_or(""), page_number, total_pages, &sheet.name);

        slices.push(PageSlice {
            page_number,
            total_pages,
            row_band_index: r_band as u32,
            col_band_index: c_band as u32,
            repeated_rows,
            body_rows,
            repeated_cols,
            body_cols,
            scale,
            paper_width_mm,
            paper_height_mm,
            printable_width_px,
            printable_height_px,
            content_width_px: unscaled_w * scale,
            content_height_px: unscaled_h * scale,
            print_gridlines: setup.print_gridlines,
            print_headings: setup.print_headings,
            center_horizontally: setup.center_horizontally,
            center_vertically: setup.center_vertically,
            header_text,
            footer_text,
            cells,
        });
    }

    slices
}

fn resolve_paper_dimensions_mm(setup: &PageSetup) -> (f32, f32) {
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

    let has_any_header = setup.header_footer.odd_header.is_some()
        || setup.header_footer.even_header.is_some()
        || setup.header_footer.first_header.is_some();
    let has_any_footer = setup.header_footer.odd_footer.is_some()
        || setup.header_footer.even_footer.is_some()
        || setup.header_footer.first_footer.is_some();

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

fn resolve_print_area(sheet: &SheetStore, setup: &PageSetup) -> Option<VisualRect> {
    if let Some(ref pa) = setup.print_area {
        return resolve_stable_range(pa, &sheet.rows, &sheet.cols);
    }
    if let Some(used) = sheet.used_visual_bounds() {
        return Some(VisualRect {
            top_row: 0,
            left_col: 0,
            bottom_row: used.bottom_row,
            right_col: used.right_col,
        });
    }
    // Completely empty worksheet with no explicit `print_area` prints 0 pages (matching Excel).
    None
}

#[inline]
fn is_row_hidden(sheet: &SheetStore, visual_row: u32) -> bool {
    sheet
        .rows
        .id_at(visual_row)
        .is_some_and(|id| sheet.rows.metric_of(id).effective_size_px() == 0)
}

#[inline]
fn is_col_hidden(sheet: &SheetStore, visual_col: u32) -> bool {
    sheet
        .cols
        .id_at(visual_col)
        .is_some_and(|id| sheet.cols.metric_of(id).effective_size_px() == 0)
}

#[inline]
fn row_size_px(sheet: &SheetStore, visual_row: u32) -> f32 {
    sheet
        .rows
        .id_at(visual_row)
        .map(|id| sheet.rows.metric_of(id).effective_size_px() as f32)
        .unwrap_or(sheet.rows.default_size_px() as f32)
        .max(1.0)
}

#[inline]
fn col_size_px(sheet: &SheetStore, visual_col: u32) -> f32 {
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
    spans.sort_unstable_by_key(|&(s, e)| (s, e));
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
        if let Some(&(s, _)) = merge_clusters
            .iter()
            .find(|&&(s, e)| brk > s && brk <= e)
        {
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
fn slice_one_axis_page<F>(
    indices: &[u32],
    size_of: &F,
    max_budget_px: f32,
    merge_clusters: &[(u32, u32)],
    manual_breaks: &HashSet<u32>,
    ignore_manual_breaks: bool,
) -> (Vec<u32>, usize)
where
    F: Fn(u32) -> f32,
{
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
        if let Some(&(_, cluster_end)) = merge_clusters
            .iter()
            .find(|&&(s, e)| idx >= s && idx <= e)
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
    None {
        items: Vec<u32>,
        total_px: f32,
    },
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

impl AxisTitleMode {
    fn build<H, S>(
        area_start: u32,
        area_end: u32,
        title_bounds: Option<(u32, u32)>,
        axis_len: u32,
        is_hidden: H,
        size_of: S,
    ) -> Option<(Self, HashSet<u32>)>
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
                        let post_body: Vec<u32> = area_visible
                            .into_iter()
                            .filter(|&idx| idx > t1)
                            .collect();
                        let post_body_px: f32 = post_body.iter().map(|&idx| size_of(idx)).sum();
                        let mut printed_set: HashSet<u32> =
                            title_visible.iter().copied().collect();
                        printed_set.extend(post_body.iter().copied());
                        return Some((
                            Self::RepeatAllBands {
                                titles: title_visible,
                                titles_px,
                                post_body,
                                post_body_px,
                            },
                            printed_set,
                        ));
                    } else {
                        let all_items_px: f32 =
                            area_visible.iter().map(|&idx| size_of(idx)).sum();
                        let printed_set: HashSet<u32> = area_visible.iter().copied().collect();
                        return Some((
                            Self::PreambleThenRepeat {
                                t0,
                                t1,
                                titles: title_visible,
                                titles_px,
                                all_items: area_visible,
                                all_items_px,
                            },
                            printed_set,
                        ));
                    }
                }
            }
        }

        let total_px: f32 = area_visible.iter().map(|&idx| size_of(idx)).sum();
        let printed_set: HashSet<u32> = area_visible.iter().copied().collect();
        Some((
            Self::None {
                items: area_visible,
                total_px,
            },
            printed_set,
        ))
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
                    None if matches!(cell_view.value, CellValue::Error(_)) => {
                        light_ink_map.resolve_error_ink_argb(raw_fill, ThemePalette::LIGHT.error_ink)
                    }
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

fn select_header_footer_templates(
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

fn expand_print_tokens(template: &str, page_number: u32, total_pages: u32, sheet_name: &str) -> String {
    if template.is_empty() {
        return String::new();
    }
    template
        .replace("&P", &page_number.to_string())
        .replace("&N", &total_pages.to_string())
        .replace("&A", sheet_name)
}
