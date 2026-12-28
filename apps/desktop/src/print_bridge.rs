//! Native Rust Vector HTML/CSS/SVG Print & PDF Pagination Bridge.
//!
//! Invariants enforced (`docs/DESIGN.md` §3.4(5)):
//! 1. **Always Light Paper:** Regardless of whether the Desktop UI is in `Dark` or `Light` mode,
//!    the generated print document ALWAYS bypasses Dark Mode (`CellInkMap`), emitting pure white
//!    paper (`#FFFFFF`) and dark ink (`#22252A`) with `color-scheme: light only !important` while
//!    preserving explicit cell fill/text colors stored in the workbook.
//! 2. **Whole-Cell & Merge-Aware Pagination:** Never slices a cell, row, or in-bounds
//!    merged region across a page boundary; emits explicit `@page` rules and `break-after: page`.
//! 3. **Vietnamese Diacritic Safety:** Uses `'Inter', 'Be Vietnam Pro', 'Segoe UI', ...`
//!    with `line-height: 1.45` and `font-variant-numeric: tabular-nums`.
//! 4. **Zero XSS:** Strictly HTML-escapes workbook titles, sheet names, cell values, header/footer
//!    templates, and sanitizes font-family names so untrusted `<script>` / attribute payloads can
//!    never execute inside the print frame or PDF renderer.

use std::collections::{HashMap, HashSet};
use std::fmt::{self, Write as _};

use rspreadsheet_model::{
    BorderEdge, BorderStyle, CellStyle, CellValue, DEFAULT_COL_WIDTH_PX, DEFAULT_ROW_HEIGHT_PX,
    HorizontalAlign, SheetStore, VerticalAlign, VisualRect, Workbook, col_index_to_letters,
};
use serde::{Deserialize, Serialize};

const PX_PER_MM_96DPI: f64 = 96.0 / 25.4;
const MM_PER_INCH: f64 = 25.4;
const PRINT_ROW_HEADING_WIDTH_PX: f64 = 40.0;
const PRINT_COL_HEADING_HEIGHT_PX: f64 = 24.0;

/// Supported physical paper sizes.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
pub enum DesktopPrintPaperSize {
    #[default]
    A4,
    Letter,
    A3,
    Legal,
}

impl DesktopPrintPaperSize {
    /// Physical paper dimensions `(width_mm, height_mm)` in Portrait orientation.
    #[inline]
    pub const fn dimensions_mm(self) -> (f64, f64) {
        match self {
            Self::A4 => (210.0, 297.0),
            Self::Letter => (215.9, 279.4),
            Self::A3 => (297.0, 420.0),
            Self::Legal => (215.9, 355.6),
        }
    }
}

/// Page orientation.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum DesktopPrintOrientation {
    #[default]
    Portrait,
    Landscape,
}

/// Page scaling / fitting mode (`FitColumns` = *Fit All Columns on One Page*).
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "kebab-case")]
pub enum DesktopPrintFitMode {
    Actual,
    #[default]
    FitColumns,
    FitSheet,
}

/// Ambient UI theme passed in to verify that Dark Mode is ALWAYS ignored during print/PDF generation.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum ActiveUiTheme {
    #[default]
    Light,
    Dark,
}

/// Page margins in millimeters.
#[derive(Clone, Copy, PartialEq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DesktopPrintMarginsMm {
    pub top: f64,
    pub right: f64,
    pub bottom: f64,
    pub left: f64,
    pub header: f64,
    pub footer: f64,
}

impl Default for DesktopPrintMarginsMm {
    fn default() -> Self {
        Self {
            top: 19.05,
            right: 17.78,
            bottom: 19.05,
            left: 17.78,
            header: 7.62,
            footer: 7.62,
        }
    }
}

/// Complete page setup configuration shared between Desktop UI, Print Preview, and WebView2 `PrintToPdf`.
#[derive(Clone, PartialEq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct DesktopPrintSetup {
    #[serde(default)]
    pub paper_size: DesktopPrintPaperSize,
    #[serde(default)]
    pub orientation: DesktopPrintOrientation,
    #[serde(default)]
    pub fit_mode: DesktopPrintFitMode,
    #[serde(default = "default_scale_percent")]
    pub scale_percent: f64,
    #[serde(default)]
    pub margins_mm: DesktopPrintMarginsMm,
    #[serde(default)]
    pub repeat_header_rows: u32,
    #[serde(default)]
    pub repeat_header_cols: u32,
    #[serde(default = "default_true")]
    pub show_gridlines: bool,
    #[serde(default)]
    pub show_headings: bool,
    #[serde(default = "default_header_template")]
    pub header_template: Option<String>,
    #[serde(default = "default_footer_template")]
    pub footer_template: Option<String>,
    #[serde(default)]
    pub locale: Option<String>,
    #[serde(default)]
    pub sheet_index: Option<usize>,
    #[serde(default)]
    pub print_date_text: Option<String>,
}

const fn default_scale_percent() -> f64 {
    100.0
}

const fn default_true() -> bool {
    true
}

fn default_header_template() -> Option<String> {
    Some("&F — &A".to_string())
}

const DEFAULT_FOOTER_VI: &str = "Trang &P / &N";
const DEFAULT_FOOTER_EN: &str = "Page &P / &N";
const DEFAULT_FOOTER_ZH: &str = "第 &P / &N 页";

/// Returns the localized default page-number footer template for `locale` (`vi-VN`, `en-US`, `zh-CN`).
#[must_use]
pub fn default_footer_template_for_locale(locale: &str) -> &'static str {
    let lower = locale.trim().to_ascii_lowercase();
    if lower.starts_with("zh") {
        DEFAULT_FOOTER_ZH
    } else if lower.starts_with("en") {
        DEFAULT_FOOTER_EN
    } else {
        DEFAULT_FOOTER_VI
    }
}

fn default_footer_template() -> Option<String> {
    Some(DEFAULT_FOOTER_VI.to_string())
}

impl Default for DesktopPrintSetup {
    fn default() -> Self {
        Self {
            paper_size: DesktopPrintPaperSize::A4,
            orientation: DesktopPrintOrientation::Portrait,
            fit_mode: DesktopPrintFitMode::FitColumns,
            scale_percent: 100.0,
            margins_mm: DesktopPrintMarginsMm::default(),
            repeat_header_rows: 0,
            repeat_header_cols: 0,
            show_gridlines: true,
            show_headings: false,
            header_template: default_header_template(),
            footer_template: default_footer_template(),
            locale: None,
            sheet_index: None,
            print_date_text: None,
        }
    }
}

impl DesktopPrintSetup {
    /// Effective footer template, translating the built-in default footer to `self.locale` when
    /// a non-Vietnamese locale (`en-US`, `zh-CN`) is active and no custom footer was specified.
    #[must_use]
    pub fn resolved_footer_template(&self) -> Option<&str> {
        match self.footer_template.as_deref() {
            Some(DEFAULT_FOOTER_VI) => match self.locale.as_deref() {
                Some(loc) if !loc.trim().is_empty() => Some(default_footer_template_for_locale(loc)),
                _ => Some(DEFAULT_FOOTER_VI),
            },
            other => other,
        }
    }

    #[must_use]
    fn resolved_html_lang(&self) -> &'static str {
        match self.locale.as_deref() {
            Some(loc) => {
                let lower = loc.trim().to_ascii_lowercase();
                if lower.starts_with("zh") {
                    "zh-CN"
                } else if lower.starts_with("en") {
                    "en"
                } else {
                    "vi"
                }
            }
            None => "vi",
        }
    }
    /// Returns `(width_mm, height_mm)` respecting `paper_size` and `orientation`.
    #[inline]
    pub fn effective_paper_mm(&self) -> (f64, f64) {
        let (w, h) = self.paper_size.dimensions_mm();
        match self.orientation {
            DesktopPrintOrientation::Portrait => (w, h),
            DesktopPrintOrientation::Landscape => (h, w),
        }
    }

    /// Returns `(width_inches, height_inches)` for `ICoreWebView2PrintSettings`.
    #[inline]
    pub fn effective_paper_inches(&self) -> (f64, f64) {
        let (w_mm, h_mm) = self.effective_paper_mm();
        (w_mm / MM_PER_INCH, h_mm / MM_PER_INCH)
    }
}

/// Metadata & HTML payload produced by [`generate_vector_print_document`].
#[derive(Clone, PartialEq, Debug, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct GeneratedPrintDocument {
    pub html: String,
    pub page_count: usize,
    pub scale_factor: f64,
    pub paper_width_mm: f64,
    pub paper_height_mm: f64,
    pub sheet_name: String,
}

/// Actionable error returned by [`generate_vector_print_document`].
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum PrintBridgeError {
    EmptyWorkbook,
    SheetIndexOutOfRange { requested: usize, count: usize },
}

impl fmt::Display for PrintBridgeError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Self::EmptyWorkbook => {
                f.write_str("Bảng tính không có trang tính nào để tạo bản in.")
            }
            Self::SheetIndexOutOfRange { requested, count } => write!(
                f,
                "Chỉ số trang tính cần in ({requested}) vượt quá số trang tính hiện có ({count}).",
            ),
        }
    }
}

impl std::error::Error for PrintBridgeError {}

/// Strict HTML entity escaping blocking `<script>`, tag injection, and attribute breakouts.
pub fn escape_html(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len() + 8);
    for ch in raw.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\'' => out.push_str("&#39;"),
            _ => out.push(ch),
        }
    }
    out
}

/// Generates a complete, standalone paginated Vector HTML/CSS/SVG print document from `wb`.
///
/// `_active_ui_theme` is accepted explicitly to guarantee and test that Dark Mode UI state NEVER
/// bleeds dark surface/ink colors into printed pages or exported PDFs.
pub fn generate_vector_print_document(
    wb: &Workbook,
    workbook_title: &str,
    setup: &DesktopPrintSetup,
    _active_ui_theme: ActiveUiTheme,
) -> Result<GeneratedPrintDocument, PrintBridgeError> {
    if wb.sheets.is_empty() {
        return Err(PrintBridgeError::EmptyWorkbook);
    }

    let sheet: &SheetStore = match setup.sheet_index {
        Some(idx) => wb.sheets.get(idx).ok_or(PrintBridgeError::SheetIndexOutOfRange {
            requested: idx,
            count: wb.sheets.len(),
        })?,
        None => wb
            .sheets
            .iter()
            .find(|s| s.id == wb.active_sheet)
            .or_else(|| wb.sheets.first())
            .ok_or(PrintBridgeError::EmptyWorkbook)?,
    };

    let (used_end_row, used_end_col) = detect_used_bounds(sheet);
    let (paper_width_mm, paper_height_mm) = setup.effective_paper_mm();

    let printable_w_mm = (paper_width_mm - setup.margins_mm.left - setup.margins_mm.right).max(30.0);
    let header_reserve_mm = if setup.header_template.as_deref().is_some_and(|s| !s.is_empty()) {
        setup.margins_mm.header.max(6.0)
    } else {
        0.0
    };
    let resolved_footer = setup.resolved_footer_template();
    let footer_reserve_mm = if resolved_footer.is_some_and(|s| !s.is_empty()) {
        setup.margins_mm.footer.max(6.0)
    } else {
        0.0
    };
    let printable_h_mm = (paper_height_mm
        - setup.margins_mm.top
        - setup.margins_mm.bottom
        - header_reserve_mm * 0.5
        - footer_reserve_mm * 0.5)
        .max(30.0);

    let printable_w_px = printable_w_mm * PX_PER_MM_96DPI;
    let printable_h_px = printable_h_mm * PX_PER_MM_96DPI;

    let mut repeated_rows = Vec::new();
    for r in 0..setup.repeat_header_rows.min(used_end_row + 1) {
        if !is_row_hidden(sheet, r) {
            repeated_rows.push(r);
        }
    }
    let mut body_rows = Vec::new();
    for r in setup.repeat_header_rows..=used_end_row {
        if !is_row_hidden(sheet, r) {
            body_rows.push(r);
        }
    }

    let mut repeated_cols = Vec::new();
    for c in 0..setup.repeat_header_cols.min(used_end_col + 1) {
        if !is_col_hidden(sheet, c) {
            repeated_cols.push(c);
        }
    }
    let mut body_cols = Vec::new();
    for c in setup.repeat_header_cols..=used_end_col {
        if !is_col_hidden(sheet, c) {
            body_cols.push(c);
        }
    }

    let heading_w = if setup.show_headings {
        PRINT_ROW_HEADING_WIDTH_PX
    } else {
        0.0
    };
    let heading_h = if setup.show_headings {
        PRINT_COL_HEADING_HEIGHT_PX
    } else {
        0.0
    };

    let rep_cols_w: f64 = repeated_cols.iter().map(|&c| col_width_px(sheet, c)).sum();
    let body_cols_w: f64 = body_cols.iter().map(|&c| col_width_px(sheet, c)).sum();
    let total_unscaled_w = heading_w + rep_cols_w + body_cols_w;

    let rep_rows_h: f64 = repeated_rows.iter().map(|&r| row_height_px(sheet, r)).sum();
    let body_rows_h: f64 = body_rows.iter().map(|&r| row_height_px(sheet, r)).sum();
    let total_unscaled_h = heading_h + rep_rows_h + body_rows_h;

    let mut scale = (setup.scale_percent / 100.0).clamp(0.1, 4.0);
    match setup.fit_mode {
        DesktopPrintFitMode::FitColumns => {
            scale = if total_unscaled_w > printable_w_px {
                (printable_w_px / total_unscaled_w).max(0.1)
            } else {
                1.0
            };
        }
        DesktopPrintFitMode::FitSheet => {
            let sx = if total_unscaled_w > 0.0 {
                printable_w_px / total_unscaled_w
            } else {
                1.0
            };
            let sy = if total_unscaled_h > 0.0 {
                printable_h_px / total_unscaled_h
            } else {
                1.0
            };
            scale = sx.min(sy).clamp(0.1, 1.0);
        }
        DesktopPrintFitMode::Actual => {}
    }

    let unscaled_col_budget = match setup.fit_mode {
        DesktopPrintFitMode::FitColumns | DesktopPrintFitMode::FitSheet => f64::INFINITY,
        DesktopPrintFitMode::Actual => (printable_w_px / scale - heading_w - rep_cols_w).max(40.0),
    };
    let unscaled_row_budget = match setup.fit_mode {
        DesktopPrintFitMode::FitSheet => f64::INFINITY,
        DesktopPrintFitMode::Actual | DesktopPrintFitMode::FitColumns => {
            (printable_h_px / scale - heading_h - rep_rows_h).max(24.0)
        }
    };

    let resolved_merges: Vec<VisualRect> = sheet
        .merges
        .iter()
        .filter_map(|m| m.resolve_visual(&sheet.rows, &sheet.cols))
        .collect();

    let row_merge_spans: Vec<(u32, u32)> = resolved_merges
        .iter()
        .map(|m| (m.top_row, m.bottom_row))
        .collect();
    let col_merge_spans: Vec<(u32, u32)> = resolved_merges
        .iter()
        .map(|m| (m.left_col, m.right_col))
        .collect();

    let col_pages = if body_cols.is_empty() {
        vec![Vec::new()]
    } else {
        slice_axis_whole_cells(
            &body_cols,
            |c| col_width_px(sheet, c),
            unscaled_col_budget,
            &col_merge_spans,
        )
    };
    let row_pages = if body_rows.is_empty() {
        vec![Vec::new()]
    } else {
        slice_axis_whole_cells(
            &body_rows,
            |r| row_height_px(sheet, r),
            unscaled_row_budget,
            &row_merge_spans,
        )
    };

    let mut page_slices: Vec<(Vec<u32>, Vec<u32>)> = Vec::new();
    for cg in &col_pages {
        for rg in &row_pages {
            let mut cols_on_page = repeated_cols.clone();
            cols_on_page.extend_from_slice(cg);
            let mut rows_on_page = repeated_rows.clone();
            rows_on_page.extend_from_slice(rg);
            if !cols_on_page.is_empty() || !rows_on_page.is_empty() {
                page_slices.push((rows_on_page, cols_on_page));
            }
        }
    }
    if page_slices.is_empty() {
        page_slices.push((vec![0], vec![0]));
    }

    let total_pages = page_slices.len();
    let date_text = setup
        .print_date_text
        .clone()
        .unwrap_or_else(current_local_date_iso);

    let mut pages_html = String::with_capacity(total_pages * 1024);

    for (idx, (all_rows, all_cols)) in page_slices.iter().enumerate() {
        let page_num = idx + 1;
        let is_last = page_num == total_pages;

        // Compute in-page merged spans (never crossing page boundary)
        let mut anchor_spans: HashMap<(u32, u32), (usize, usize, f64, f64)> = HashMap::new();
        let mut covered: HashSet<(u32, u32)> = HashSet::new();

        for m in &resolved_merges {
            let m_rows: Vec<u32> = all_rows
                .iter()
                .copied()
                .filter(|&r| r >= m.top_row && r <= m.bottom_row)
                .collect();
            let m_cols: Vec<u32> = all_cols
                .iter()
                .copied()
                .filter(|&c| c >= m.left_col && c <= m.right_col)
                .collect();
            if m_rows.is_empty() || m_cols.is_empty() || (m_rows.len() == 1 && m_cols.len() == 1) {
                continue;
            }
            let anchor = (m_rows[0], m_cols[0]);
            let w_px: f64 = m_cols.iter().map(|&c| col_width_px(sheet, c)).sum::<f64>() * scale;
            let h_px: f64 = m_rows.iter().map(|&r| row_height_px(sheet, r)).sum::<f64>() * scale;
            anchor_spans.insert(anchor, (m_rows.len(), m_cols.len(), w_px, h_px));
            for &rr in &m_rows {
                for &cc in &m_cols {
                    if (rr, cc) != anchor {
                        covered.insert((rr, cc));
                    }
                }
            }
        }

        let break_css = if is_last {
            "break-after:auto;page-break-after:auto;"
        } else {
            "break-after:page;page-break-after:always;"
        };

        let _ = write!(
            pages_html,
            "<section class=\"rs-print-page\" data-page=\"{page_num}\" style=\"width:{paper_width_mm}mm;min-height:{paper_height_mm}mm;padding:{top}mm {right}mm {bottom}mm {left}mm;{break_css}\">",
            top = setup.margins_mm.top,
            right = setup.margins_mm.right,
            bottom = setup.margins_mm.bottom,
            left = setup.margins_mm.left,
        );

        if let Some(ref hdr_tpl) = setup.header_template {
            let expanded = expand_hf_tokens(
                hdr_tpl,
                page_num,
                total_pages,
                &date_text,
                workbook_title,
                &sheet.name,
            );
            if !expanded.is_empty() {
                let _ = write!(
                    pages_html,
                    "<header class=\"rs-print-hf rs-print-header\">{}</header>",
                    escape_html(&expanded)
                );
            }
        }

        pages_html.push_str("<div class=\"rs-print-body\"><table class=\"rs-print-table\"><colgroup>");
        if setup.show_headings {
            let _ = write!(
                pages_html,
                "<col style=\"width:{:.2}px\">",
                PRINT_ROW_HEADING_WIDTH_PX * scale
            );
        }
        for &c in all_cols {
            let _ = write!(
                pages_html,
                "<col style=\"width:{:.2}px\">",
                col_width_px(sheet, c) * scale
            );
        }
        pages_html.push_str("</colgroup><tbody>");

        if setup.show_headings {
            let head_h = PRINT_COL_HEADING_HEIGHT_PX * scale;
            let _ = write!(
                pages_html,
                "<tr><th class=\"rs-print-heading\" style=\"height:{head_h:.2}px\"></th>"
            );
            for &c in all_cols {
                let _ = write!(
                    pages_html,
                    "<th class=\"rs-print-heading\" style=\"height:{head_h:.2}px\">{}</th>",
                    col_index_to_letters(c)
                );
            }
            pages_html.push_str("</tr>");
        }

        for &r in all_rows {
            let row_h = row_height_px(sheet, r) * scale;
            let _ = write!(pages_html, "<tr data-print-row=\"{r}\">");
            if setup.show_headings {
                let _ = write!(
                    pages_html,
                    "<th class=\"rs-print-heading rs-tabular-nums\" style=\"height:{row_h:.2}px\">{}</th>",
                    r + 1
                );
            }

            for &c in all_cols {
                if covered.contains(&(r, c)) {
                    continue;
                }
                let (row_span, col_span, w_px, h_px) =
                    if let Some(&(rs, cs, wp, hp)) = anchor_spans.get(&(r, c)) {
                        (rs, cs, wp, hp)
                    } else {
                        (1, 1, col_width_px(sheet, c) * scale, row_h)
                    };

                let (val, style) = read_visual_cell(wb, sheet, r, c);
                let is_num = matches!(val, CellValue::Number(_));
                let css = build_cell_css(&val, style, w_px, h_px, scale, setup.show_gridlines);

                pages_html.push_str("<td");
                if row_span > 1 {
                    let _ = write!(pages_html, " rowspan=\"{row_span}\"");
                }
                if col_span > 1 {
                    let _ = write!(pages_html, " colspan=\"{col_span}\"");
                }
                if is_num {
                    pages_html.push_str(" class=\"rs-tabular-nums\"");
                }
                let _ = write!(
                    pages_html,
                    " data-row=\"{r}\" data-col=\"{c}\" style=\"{}\">",
                    escape_html(&css)
                );

                if style.checkbox {
                    let checked = matches!(val, CellValue::Bool(true));
                    pages_html.push_str(&render_checkbox_svg(checked, scale));
                } else {
                    let text = format_cell_display_text(wb, &val);
                    pages_html.push_str(&escape_html(&text));
                }
                pages_html.push_str("</td>");
            }
            pages_html.push_str("</tr>");
        }

        pages_html.push_str("</tbody></table></div>");

        if let Some(ftr_tpl) = resolved_footer {
            let expanded = expand_hf_tokens(
                ftr_tpl,
                page_num,
                total_pages,
                &date_text,
                workbook_title,
                &sheet.name,
            );
            if !expanded.is_empty() {
                let _ = write!(
                    pages_html,
                    "<footer class=\"rs-print-hf rs-print-footer rs-tabular-nums\">{}</footer>",
                    escape_html(&expanded)
                );
            }
        }

        pages_html.push_str("</section>");
    }

    let html_lang = setup.resolved_html_lang();
    let html = format!(
        "<!DOCTYPE html><html lang=\"{html_lang}\" data-rs-print=\"light-only\"><head><meta charset=\"utf-8\">\
         <title>{title} — {sheet_name}</title>\
         <style>\
         @page{{size:{paper_width_mm}mm {paper_height_mm}mm;margin:0;}}\
         :root{{color-scheme:light only !important;--rs-print-font:'Inter','Be Vietnam Pro','Segoe UI',system-ui,-apple-system,'Microsoft YaHei UI','PingFang SC','Noto Sans SC',sans-serif;}}\
         *,*::before,*::after{{box-sizing:border-box;-webkit-print-color-adjust:exact !important;print-color-adjust:exact !important;}}\
         html,body{{margin:0;padding:0;background:#FFFFFF !important;color:#22252A !important;font-family:var(--rs-print-font);}}\
         .rs-tabular-nums{{font-variant-numeric:tabular-nums;font-feature-settings:\"tnum\" 1;}}\
         .rs-print-page{{display:flex;flex-direction:column;justify-content:space-between;background:#FFFFFF !important;color:#22252A !important;overflow:hidden;break-inside:avoid;}}\
         .rs-print-body{{flex:1 1 auto;}}\
         .rs-print-hf{{font-size:10px;line-height:15px;color:#565B62 !important;display:flex;justify-content:space-between;}}\
         .rs-print-header{{margin-bottom:3mm;}}\
         .rs-print-footer{{margin-top:3mm;justify-content:flex-end;}}\
         .rs-print-table{{border-collapse:collapse;table-layout:fixed;background:#FFFFFF !important;}}\
         .rs-print-table tr,.rs-print-table td,.rs-print-table th{{break-inside:avoid;page-break-inside:avoid;}}\
         .rs-print-heading{{background:#F6F3EF !important;color:#4A4F56 !important;font-size:10px;font-weight:600;line-height:1.4;text-align:center;border:0.75px solid #D8D2C9;padding:0 4px;}}\
         </style></head><body>{pages_html}</body></html>",
        title = escape_html(workbook_title),
        sheet_name = escape_html(&sheet.name),
    );

    Ok(GeneratedPrintDocument {
        html,
        page_count: total_pages,
        scale_factor: scale,
        paper_width_mm,
        paper_height_mm,
        sheet_name: sheet.name.clone(),
    })
}

fn detect_used_bounds(sheet: &SheetStore) -> (u32, u32) {
    let mut max_r = 0u32;
    let mut max_c = 0u32;

    let row_len = sheet.rows.len();
    let col_len = sheet.cols.len();
    for r in 0..row_len {
        let Some(rid) = sheet.rows.id_at(r) else {
            continue;
        };
        for c in 0..col_len {
            let Some(cid) = sheet.cols.id_at(c) else {
                continue;
            };
            if !sheet.get_value(rid, cid).is_empty() || !sheet.get_style(rid, cid).is_default() {
                max_r = max_r.max(r);
                max_c = max_c.max(c);
            }
        }
    }

    for m in &sheet.merges {
        if let Some(rect) = m.resolve_visual(&sheet.rows, &sheet.cols) {
            max_r = max_r.max(rect.bottom_row);
            max_c = max_c.max(rect.right_col);
        }
    }

    (max_r, max_c)
}

fn is_row_hidden(sheet: &SheetStore, v_row: u32) -> bool {
    sheet
        .rows
        .id_at(v_row)
        .is_some_and(|id| sheet.rows.metric_of(id).hidden)
}

fn is_col_hidden(sheet: &SheetStore, v_col: u32) -> bool {
    sheet
        .cols
        .id_at(v_col)
        .is_some_and(|id| sheet.cols.metric_of(id).hidden)
}

fn row_height_px(sheet: &SheetStore, v_row: u32) -> f64 {
    sheet
        .rows
        .id_at(v_row)
        .map(|id| f64::from(sheet.rows.metric_of(id).size_px.max(1)))
        .unwrap_or(f64::from(DEFAULT_ROW_HEIGHT_PX))
}

fn col_width_px(sheet: &SheetStore, v_col: u32) -> f64 {
    sheet
        .cols
        .id_at(v_col)
        .map(|id| f64::from(sheet.cols.metric_of(id).size_px.max(1)))
        .unwrap_or(f64::from(DEFAULT_COL_WIDTH_PX))
}

fn read_visual_cell<'a>(
    wb: &'a Workbook,
    sheet: &SheetStore,
    v_row: u32,
    v_col: u32,
) -> (CellValue, &'a CellStyle) {
    if let Some((rid, cid)) = sheet.cell_ids_at(v_row, v_col) {
        let val = sheet.get_value(rid, cid);
        let st_id = sheet.get_style(rid, cid);
        (val, wb.styles.get(st_id))
    } else {
        (CellValue::Empty, wb.styles.get(rspreadsheet_model::StyleId::DEFAULT))
    }
}

fn format_cell_display_text(wb: &Workbook, val: &CellValue) -> String {
    match val {
        CellValue::Empty => String::new(),
        CellValue::Number(n) => {
            if n.fract() == 0.0 && n.abs() < 1e15 {
                format!("{:.0}", *n)
            } else {
                format!("{n}")
            }
        }
        CellValue::Text(sid) => wb.strings.get(*sid).to_string(),
        CellValue::Bool(b) => {
            if *b {
                "TRUE".to_string()
            } else {
                "FALSE".to_string()
            }
        }
        CellValue::Error(err) => err.as_str().to_string(),
    }
}

fn argb_to_print_hex(argb: Option<u32>) -> Option<String> {
    let raw = argb?;
    let alpha = (raw >> 24) & 0xFF;
    if alpha == 0 {
        return None;
    }
    let rgb = raw & 0x00FF_FFFF;
    Some(format!("#{rgb:06X}"))
}

fn build_cell_css(
    val: &CellValue,
    style: &CellStyle,
    w_px: f64,
    h_px: f64,
    scale: f64,
    show_gridlines: bool,
) -> String {
    // Always Light Paper (#FFFFFF) and InkOnLightFill (#22252A), ignoring Dark Mode (`docs/DESIGN.md` §3.4(5)).
    let bg_hex = argb_to_print_hex(style.bg_argb).unwrap_or_else(|| "#FFFFFF".to_string());
    let fg_hex = argb_to_print_hex(style.fg_argb).unwrap_or_else(|| match val {
        CellValue::Error(_) => "#BE3B3B".to_string(),
        _ => "#22252A".to_string(),
    });

    let font_pt = f64::from(style.font_size_pt) * scale;
    let font_px = ((font_pt * 96.0) / 72.0).max(7.0);
    let pad_x = (6.0 * scale).max(2.0);
    let indent_px = f64::from(style.indent) * 10.0 * scale;

    let h_align = match style.h_align {
        HorizontalAlign::Left => "left",
        HorizontalAlign::Center | HorizontalAlign::CenterContinuous => "center",
        HorizontalAlign::Right => "right",
        HorizontalAlign::Justify | HorizontalAlign::Distributed => "justify",
        HorizontalAlign::General | HorizontalAlign::Fill => match val {
            CellValue::Number(_) => "right",
            CellValue::Bool(_) | CellValue::Error(_) => "center",
            _ if style.checkbox => "center",
            _ => "left",
        },
    };
    let v_align = match style.v_align {
        VerticalAlign::Top => "top",
        VerticalAlign::Middle | VerticalAlign::Justify | VerticalAlign::Distributed => "middle",
        VerticalAlign::Bottom => "bottom",
    };

    let wrap_css = if style.wrap_text {
        "white-space:pre-wrap;overflow-wrap:anywhere"
    } else {
        "white-space:nowrap;overflow:hidden;text-overflow:clip"
    };

    let mut css = format!(
        "width:{w_px:.2}px;height:{h_px:.2}px;max-width:{w_px:.2}px;background-color:{bg_hex};color:{fg_hex};\
         font-size:{font_px:.2}px;line-height:1.45;padding:0 {pad_x:.1}px 0 {pad_left:.1}px;\
         text-align:{h_align};vertical-align:{v_align};{wrap_css}",
        pad_left = pad_x + indent_px,
    );

    if let Some(ref fam) = style.font_family {
        let clean: String = fam
            .chars()
            .filter(|c| !matches!(c, '"' | '\'' | ';' | '<' | '>' | '\\') && !c.is_control())
            .collect();
        let trimmed = clean.trim();
        if !trimmed.is_empty() {
            let _ = write!(css, ";font-family:'{trimmed}',var(--rs-print-font)");
        }
    }
    if style.bold {
        css.push_str(";font-weight:700");
    }
    if style.italic {
        css.push_str(";font-style:italic");
    }
    if style.underline.is_underlined() && style.strike {
        css.push_str(";text-decoration:underline line-through");
    } else if style.underline.is_underlined() {
        css.push_str(";text-decoration:underline");
    } else if style.strike {
        css.push_str(";text-decoration:line-through");
    }

    let grid_border = if show_gridlines {
        "0.75px solid #D8D2C9"
    } else {
        "none"
    };
    let _ = write!(
        css,
        ";border-top:{};border-right:{};border-bottom:{};border-left:{}",
        format_border_edge(style.borders.top, grid_border),
        format_border_edge(style.borders.right, grid_border),
        format_border_edge(style.borders.bottom, grid_border),
        format_border_edge(style.borders.left, grid_border),
    );

    css
}

fn format_border_edge(edge: BorderEdge, fallback: &str) -> String {
    if edge.is_none() {
        return fallback.to_string();
    }
    let color = argb_to_print_hex(edge.color_argb).unwrap_or_else(|| "#22252A".to_string());
    match edge.style {
        BorderStyle::None => fallback.to_string(),
        BorderStyle::Medium => format!("1.5px solid {color}"),
        BorderStyle::Thick => format!("2.5px solid {color}"),
        BorderStyle::Dashed | BorderStyle::MediumDashed => format!("1px dashed {color}"),
        BorderStyle::Dotted => format!("1px dotted {color}"),
        BorderStyle::Double => format!("3px double {color}"),
        _ => format!("1px solid {color}"),
    }
}

fn render_checkbox_svg(checked: bool, scale: f64) -> String {
    let box_px = (14.0 * scale).round().max(10.0) as u32;
    if checked {
        format!(
            "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{box_px}\" height=\"{box_px}\" viewBox=\"0 0 16 16\" aria-label=\"TRUE\">\
             <rect x=\"1\" y=\"1\" width=\"14\" height=\"14\" rx=\"3\" fill=\"#1D6AD0\" stroke=\"#1D6AD0\" stroke-width=\"1\"/>\
             <path d=\"M4.2 8.3 6.8 11 11.8 5.2\" fill=\"none\" stroke=\"#FFFFFF\" stroke-width=\"1.8\" stroke-linecap=\"round\" stroke-linejoin=\"round\"/>\
             </svg>"
        )
    } else {
        format!(
            "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"{box_px}\" height=\"{box_px}\" viewBox=\"0 0 16 16\" aria-label=\"FALSE\">\
             <rect x=\"1\" y=\"1\" width=\"14\" height=\"14\" rx=\"3\" fill=\"#FFFFFF\" stroke=\"#8F8980\" stroke-width=\"1.2\"/>\
             </svg>"
        )
    }
}

fn expand_hf_tokens(
    tpl: &str,
    page_num: usize,
    total_pages: usize,
    date_text: &str,
    workbook_title: &str,
    sheet_name: &str,
) -> String {
    tpl.replace("&P", &page_num.to_string())
        .replace("&N", &total_pages.to_string())
        .replace("&D", date_text)
        .replace("&F", workbook_title)
        .replace("&A", sheet_name)
}

fn slice_axis_whole_cells<F>(
    indices: &[u32],
    size_of: F,
    max_budget_px: f64,
    merged_spans: &[(u32, u32)],
) -> Vec<Vec<u32>>
where
    F: Fn(u32) -> f64,
{
    if indices.is_empty() {
        return vec![Vec::new()];
    }
    let budget = max_budget_px.max(1.0);
    let mut pages = Vec::new();
    let mut i = 0usize;

    while i < indices.len() {
        let mut page = Vec::new();
        let mut used_px = 0.0;

        while i < indices.len() {
            let idx = indices[i];
            let item_size = size_of(idx).max(1.0);

            let mut merge_end = idx;
            for &(start, end) in merged_spans {
                if start <= idx && end > merge_end {
                    merge_end = end;
                }
            }

            if merge_end > idx {
                let mut group_size = 0.0;
                let mut end_cursor = i;
                while end_cursor < indices.len() && indices[end_cursor] <= merge_end {
                    group_size += size_of(indices[end_cursor]).max(1.0);
                    end_cursor += 1;
                }
                if used_px + group_size <= budget + 0.01 {
                    while i < end_cursor {
                        page.push(indices[i]);
                        i += 1;
                    }
                    used_px += group_size;
                    continue;
                }
                if !page.is_empty() && group_size <= budget + 0.01 {
                    break;
                }
            }

            if !page.is_empty() && used_px + item_size > budget + 0.01 {
                break;
            }

            page.push(idx);
            used_px += item_size;
            i += 1;
        }
        pages.push(page);
    }

    pages
}

/// Returns the current local calendar date formatted as `YYYY-MM-DD` (fixed locale-independent ISO format).
fn current_local_date_iso() -> String {
    #[cfg(windows)]
    {
        use windows::Win32::System::SystemInformation::GetLocalTime;
        // SAFETY: `GetLocalTime` writes the current local system time into a stack-allocated `SYSTEMTIME`.
        let st = unsafe { GetLocalTime() };
        format!("{:04}-{:02}-{:02}", st.wYear, st.wMonth, st.wDay)
    }
    #[cfg(not(windows))]
    {
        use std::time::{SystemTime, UNIX_EPOCH};
        let secs = SystemTime::now()
            .duration_since(UNIX_EPOCH)
            .map(|d| d.as_secs() as i64)
            .unwrap_or(0);
        // Howard Hinnant's civil-from-days algorithm (UTC fallback on non-Windows).
        let z = secs.div_euclid(86_400) + 719_468;
        let era = z.div_euclid(146_097);
        let doe = z.rem_euclid(146_097) as u64;
        let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
        let y = yoe as i64 + era * 400;
        let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
        let mp = (5 * doy + 2) / 153;
        let d = doy - (153 * mp + 2) / 5 + 1;
        let m = if mp < 10 { mp + 3 } else { mp - 9 };
        let year = y + i64::from(m <= 2);
        format!("{year:04}-{m:02}-{d:02}")
    }
}
