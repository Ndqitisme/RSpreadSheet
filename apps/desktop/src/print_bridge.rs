//! Native Rust Vector HTML/CSS/SVG Print & PDF Pagination Bridge (`apps/desktop`).
//!
//! Unified 1:1 with `rspreadsheet-wasm` via [`rspreadsheet_layout::compute_print_plan`] and
//! [`rspreadsheet_layout::render_print_plan_to_html`], guaranteeing identical page geometry,
//! merge non-splitting, Conditional Formatting, embedded drawings, Light-Paper output, and XSS safety.

use std::fmt;

use rspreadsheet_layout::{
    append_print_plan_sections_html, compute_print_plan, escape_print_html,
    render_print_plan_to_html, wrap_print_document_html, MediaBytesResolver,
    PrintHtmlRenderOptions, PrintPlan, PrintPlanOptions, ViewportSpatialIndex,
};
use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{
    HeaderFooterSetup, PageMargins, PageOrder, PageOrientation, PageSetup, PaperSize, SheetStore,
    SheetVisibility, VisualRect, Workbook, EXCEL_MAX_COLS, EXCEL_MAX_ROWS,
};
use rspreadsheet_xlsx::inflate_media_asset;
use serde::{Deserialize, Serialize};

const MM_PER_INCH: f64 = 25.4;

/// Supported physical paper sizes.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
pub enum DesktopPrintPaperSize {
    #[default]
    A4,
    Letter,
    A3,
    Legal,
    Custom,
}

impl DesktopPrintPaperSize {
    /// Physical paper dimensions `(width_mm, height_mm)` in Portrait orientation.
    #[inline]
    pub const fn dimensions_mm(self) -> (f64, f64) {
        match self {
            Self::A4 | Self::Custom => (210.0, 297.0),
            Self::Letter => (215.9, 279.4),
            Self::A3 => (297.0, 420.0),
            Self::Legal => (215.9, 355.6),
        }
    }

    #[inline]
    const fn to_model(self) -> PaperSize {
        match self {
            Self::A4 | Self::Custom => PaperSize::A4,
            Self::Letter => PaperSize::Letter,
            Self::A3 => PaperSize::A3,
            Self::Legal => PaperSize::Legal,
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
    FitRows,
    FitCustom,
}

/// Multi-page traversal order.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "kebab-case")]
pub enum DesktopPrintPageOrder {
    #[default]
    DownThenOver,
    OverThenDown,
}

/// Print target scope.
#[derive(Clone, Copy, PartialEq, Eq, Debug, Default, Serialize, Deserialize)]
#[serde(rename_all = "kebab-case")]
pub enum DesktopPrintScope {
    #[default]
    ActiveSheet,
    Selection,
    Workbook,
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
    /// Explicit Portrait `[width_mm, height_mm]` when `paper_size == DesktopPrintPaperSize::Custom`
    /// (e.g. JIS B5 `[182.0, 257.0]`). When omitted and `paper_size == Custom` (or `preserve_sheet_paper_size == true`),
    /// preserves the target worksheet's `page_setup.paper_size` (`PaperSize::CustomMm`).
    #[serde(default)]
    pub custom_paper_mm: Option<[f64; 2]>,
    #[serde(default)]
    pub preserve_sheet_paper_size: bool,
    #[serde(default)]
    pub orientation: DesktopPrintOrientation,
    #[serde(default)]
    pub fit_mode: DesktopPrintFitMode,
    #[serde(default = "default_scale_percent")]
    pub scale_percent: f64,
    #[serde(default)]
    pub fit_to_width: Option<u16>,
    #[serde(default)]
    pub fit_to_height: Option<u16>,
    #[serde(default)]
    pub margins_mm: DesktopPrintMarginsMm,
    #[serde(default)]
    pub center_horizontally: bool,
    #[serde(default)]
    pub center_vertically: bool,
    #[serde(default)]
    pub page_order: DesktopPrintPageOrder,
    #[serde(default)]
    pub repeat_header_rows: u32,
    #[serde(default)]
    pub repeat_header_cols: u32,
    #[serde(default)]
    pub title_rows: Option<[u32; 2]>,
    #[serde(default)]
    pub title_cols: Option<[u32; 2]>,
    #[serde(default = "default_true")]
    pub show_gridlines: bool,
    #[serde(default)]
    pub show_headings: bool,
    #[serde(default)]
    pub black_and_white: bool,
    #[serde(default = "default_header_template")]
    pub header_template: Option<String>,
    #[serde(default = "default_footer_template")]
    pub footer_template: Option<String>,
    #[serde(default)]
    pub print_area: Option<[u32; 4]>,
    #[serde(default)]
    pub ignore_print_area: bool,
    #[serde(default)]
    pub scope: DesktopPrintScope,
    #[serde(default)]
    pub selection_range: Option<[u32; 4]>,
    #[serde(default)]
    pub start_page: Option<u32>,
    #[serde(default)]
    pub end_page: Option<u32>,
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
    None
}

const DEFAULT_FOOTER_VI: &str = "Trang &P / &N";
const DEFAULT_FOOTER_EN: &str = "Page &P / &N";
const DEFAULT_FOOTER_ZH: &str = "第 &P / &N 页";

/// Returns the localized page-number footer template for any of the 32 supported locales.
#[must_use]
pub fn default_footer_template_for_locale(locale: &str) -> &'static str {
    use rspreadsheet_locale::LocaleId;
    match LocaleId::from_locale_tag(locale).unwrap_or(LocaleId::EnUs) {
        LocaleId::ViVn => DEFAULT_FOOTER_VI,
        LocaleId::ZhCn => DEFAULT_FOOTER_ZH,
        LocaleId::ZhTw => "第 &P / &N 頁",
        LocaleId::JaJp => "&P / &N ページ",
        LocaleId::KoKr => "&P / &N 페이지",
        LocaleId::EsEs => "Página &P / &N",
        LocaleId::FrFr => "Page &P / &N",
        LocaleId::DeDe => "Seite &P / &N",
        LocaleId::PtBr => "Página &P / &N",
        LocaleId::RuRu => "Стр. &P / &N",
        LocaleId::ItIt => "Pagina &P / &N",
        LocaleId::ArSa => "صفحة &P / &N",
        LocaleId::HiIn => "पृष्ठ &P / &N",
        LocaleId::IdId => "Halaman &P / &N",
        LocaleId::TrTr => "Sayfa &P / &N",
        LocaleId::ThTh => "หน้า &P / &N",
        LocaleId::PlPl => "Strona &P / &N",
        LocaleId::UkUa => "Стор. &P / &N",
        LocaleId::NlNl => "Pagina &P / &N",
        LocaleId::BnBd => "পৃষ্ঠা &P / &N",
        LocaleId::UrPk => "صفحہ &P / &N",
        LocaleId::FaIr => "صفحه &P / &N",
        LocaleId::MsMy => "Halaman &P / &N",
        LocaleId::FilPh => "Pahina &P / &N",
        LocaleId::RoRo => "Pagina &P / &N",
        LocaleId::CsCz => "Strana &P / &N",
        LocaleId::ElGr => "Σελίδα &P / &N",
        LocaleId::SvSe => "Sida &P / &N",
        LocaleId::HuHu => "&P / &N. oldal",
        LocaleId::HeIl => "עמוד &P / &N",
        LocaleId::DaDk => "Side &P / &N",
        LocaleId::EnUs => DEFAULT_FOOTER_EN,
    }
}

fn default_footer_template() -> Option<String> {
    None
}

impl Default for DesktopPrintSetup {
    fn default() -> Self {
        Self {
            paper_size: DesktopPrintPaperSize::A4,
            custom_paper_mm: None,
            preserve_sheet_paper_size: false,
            orientation: DesktopPrintOrientation::Portrait,
            fit_mode: DesktopPrintFitMode::FitColumns,
            scale_percent: 100.0,
            fit_to_width: None,
            fit_to_height: None,
            margins_mm: DesktopPrintMarginsMm::default(),
            center_horizontally: false,
            center_vertically: false,
            page_order: DesktopPrintPageOrder::DownThenOver,
            repeat_header_rows: 0,
            repeat_header_cols: 0,
            title_rows: None,
            title_cols: None,
            show_gridlines: true,
            show_headings: false,
            black_and_white: false,
            header_template: default_header_template(),
            footer_template: default_footer_template(),
            print_area: None,
            ignore_print_area: false,
            scope: DesktopPrintScope::ActiveSheet,
            selection_range: None,
            start_page: None,
            end_page: None,
            locale: None,
            sheet_index: None,
            print_date_text: None,
        }
    }
}

impl DesktopPrintSetup {
    /// Effective header template, normalizing empty strings (`""` = `"Không in"`) to `None`
    /// so no header space is reserved when header printing is off.
    #[must_use]
    pub fn resolved_header_template(&self) -> Option<&str> {
        self.header_template.as_deref().filter(|s| !s.is_empty())
    }

    /// Effective footer template, normalizing empty strings (`""` = `"Không in"`) to `None`
    /// and translating the built-in page-number footer preset to `self.locale` when selected.
    #[must_use]
    pub fn resolved_footer_template(&self) -> Option<&str> {
        match self.footer_template.as_deref().filter(|s| !s.is_empty()) {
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
            Some(loc) => match rspreadsheet_locale::LocaleId::from_locale_tag(loc) {
                Some(rspreadsheet_locale::LocaleId::ViVn) => "vi",
                Some(rspreadsheet_locale::LocaleId::EnUs) | None => "en",
                Some(other) => other.tag(),
            },
            None => "vi",
        }
    }

    /// Resolves the model [`PaperSize`], preserving `PaperSize::CustomMm` (e.g. B5 `182×257 mm`)
    /// whenever `paper_size == DesktopPrintPaperSize::Custom` or `preserve_sheet_paper_size == true`.
    #[inline]
    pub fn resolve_model_paper_size(&self, sheet: Option<&SheetStore>) -> PaperSize {
        if self.preserve_sheet_paper_size {
            if let Some(sh) = sheet {
                return sh.page_setup.paper_size;
            }
        }
        match self.paper_size {
            DesktopPrintPaperSize::Custom => {
                if let Some([w, h]) = self.custom_paper_mm {
                    if w.is_finite() && h.is_finite() && w >= 25.0 && h >= 25.0 {
                        return PaperSize::CustomMm {
                            width_mm: (w as f32).clamp(25.0, 2000.0),
                            height_mm: (h as f32).clamp(25.0, 2000.0),
                        };
                    }
                }
                if let Some(sh) = sheet {
                    sh.page_setup.paper_size
                } else {
                    PaperSize::A4
                }
            }
            other => other.to_model(),
        }
    }

    /// Returns Portrait `(width_mm, height_mm)` before orientation rotation.
    #[inline]
    pub fn base_paper_mm(&self) -> (f64, f64) {
        self.base_paper_mm_for_sheet(None)
    }

    /// Returns Portrait `(width_mm, height_mm)` before orientation rotation, falling back to `sheet`'s
    /// `PaperSize::CustomMm` when `paper_size == Custom` and `custom_paper_mm` was omitted.
    #[inline]
    pub fn base_paper_mm_for_sheet(&self, sheet: Option<&SheetStore>) -> (f64, f64) {
        let (w, h) = self.resolve_model_paper_size(sheet).dimensions_mm();
        (f64::from(w), f64::from(h))
    }

    /// Returns `(width_mm, height_mm)` respecting `paper_size` (`custom_paper_mm`) and `orientation`.
    #[inline]
    pub fn effective_paper_mm(&self) -> (f64, f64) {
        self.effective_paper_mm_for_sheet(None)
    }

    /// Returns `(width_mm, height_mm)` respecting `sheet`'s `CustomMm` paper size and `orientation`.
    #[inline]
    pub fn effective_paper_mm_for_sheet(&self, sheet: Option<&SheetStore>) -> (f64, f64) {
        let (w, h) = self.base_paper_mm_for_sheet(sheet);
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

    fn to_model_page_setup(&self, sheet: &SheetStore) -> PageSetup {
        let (use_fit_to_page, fit_to_width, fit_to_height) = match self.fit_mode {
            DesktopPrintFitMode::Actual => (false, None, None),
            DesktopPrintFitMode::FitColumns => (true, Some(1), None),
            DesktopPrintFitMode::FitSheet => (true, Some(1), Some(1)),
            DesktopPrintFitMode::FitRows => (true, None, Some(1)),
            DesktopPrintFitMode::FitCustom => (
                true,
                self.fit_to_width.filter(|&w| w > 0),
                self.fit_to_height.filter(|&h| h > 0),
            ),
        };

        let mm_in = |mm: f64| {
            if mm.is_finite() && mm >= 0.0 {
                mm / MM_PER_INCH
            } else {
                0.0
            }
        };

        let print_area = if let Some([r1, c1, r2, c2]) = self.print_area {
            sheet.stable_range(VisualRect::normalized(
                r1.min(EXCEL_MAX_ROWS - 1),
                c1.min(EXCEL_MAX_COLS - 1),
                r2.min(EXCEL_MAX_ROWS - 1),
                c2.min(EXCEL_MAX_COLS - 1),
            ))
        } else {
            sheet.page_setup.print_area
        };

        let print_title_rows = if let Some([r0, r1]) = self.title_rows {
            let lo = r0.min(r1);
            let hi = r0.max(r1);
            match (sheet.rows.id_at(lo), sheet.rows.id_at(hi)) {
                (Some(a), Some(b)) => Some((a, b)),
                _ => None,
            }
        } else if self.repeat_header_rows > 0 && !sheet.rows.is_empty() {
            let end_r = (self.repeat_header_rows - 1).min(sheet.rows.len() - 1);
            match (sheet.rows.id_at(0), sheet.rows.id_at(end_r)) {
                (Some(a), Some(b)) => Some((a, b)),
                _ => None,
            }
        } else {
            None
        };

        let print_title_cols = if let Some([c0, c1]) = self.title_cols {
            let lo = c0.min(c1);
            let hi = c0.max(c1);
            match (sheet.cols.id_at(lo), sheet.cols.id_at(hi)) {
                (Some(a), Some(b)) => Some((a, b)),
                _ => None,
            }
        } else if self.repeat_header_cols > 0 && !sheet.cols.is_empty() {
            let end_c = (self.repeat_header_cols - 1).min(sheet.cols.len() - 1);
            match (sheet.cols.id_at(0), sheet.cols.id_at(end_c)) {
                (Some(a), Some(b)) => Some((a, b)),
                _ => None,
            }
        } else {
            None
        };

        PageSetup {
            paper_size: self.resolve_model_paper_size(Some(sheet)),
            orientation: match self.orientation {
                DesktopPrintOrientation::Portrait => PageOrientation::Portrait,
                DesktopPrintOrientation::Landscape => PageOrientation::Landscape,
            },
            scale_percent: (self.scale_percent.round() as i64).clamp(10, 400) as u16,
            use_fit_to_page,
            fit_to_width,
            fit_to_height,
            margins: PageMargins {
                top_in: mm_in(self.margins_mm.top),
                right_in: mm_in(self.margins_mm.right),
                bottom_in: mm_in(self.margins_mm.bottom),
                left_in: mm_in(self.margins_mm.left),
                header_in: mm_in(self.margins_mm.header),
                footer_in: mm_in(self.margins_mm.footer),
            },
            print_area,
            print_title_rows,
            print_title_cols,
            manual_row_breaks: sheet.page_setup.manual_row_breaks.clone(),
            manual_col_breaks: sheet.page_setup.manual_col_breaks.clone(),
            print_gridlines: self.show_gridlines,
            print_headings: self.show_headings,
            black_and_white: self.black_and_white,
            center_horizontally: self.center_horizontally,
            center_vertically: self.center_vertically,
            page_order: match self.page_order {
                DesktopPrintPageOrder::DownThenOver => PageOrder::DownThenOver,
                DesktopPrintPageOrder::OverThenDown => PageOrder::OverThenDown,
            },
            header_footer: HeaderFooterSetup {
                odd_header: self.resolved_header_template().map(str::to_string),
                odd_footer: self.resolved_footer_template().map(str::to_string),
                ..sheet.page_setup.header_footer.clone()
            },
        }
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
#[inline]
pub fn escape_html(raw: &str) -> String {
    escape_print_html(raw)
}

/// Generates a standalone paginated Vector HTML/CSS/SVG print document from `wb` using the shared
/// `rspreadsheet-layout` two-phase pagination engine (`1:1` parity with `rspreadsheet-wasm`).
pub fn generate_vector_print_document(
    wb: &Workbook,
    workbook_title: &str,
    setup: &DesktopPrintSetup,
    _active_ui_theme: ActiveUiTheme,
) -> Result<GeneratedPrintDocument, PrintBridgeError> {
    if wb.sheets.is_empty() {
        return Err(PrintBridgeError::EmptyWorkbook);
    }

    let primary_sheet: &SheetStore = match setup.sheet_index {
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

    let culture = match setup.locale.as_deref() {
        Some(loc) if !loc.trim().is_empty() => NumberCulture::from_locale_id(loc),
        _ => NumberCulture::VI_VN_PINNED,
    };
    let html_lang = setup.resolved_html_lang();
    let date_text = setup
        .print_date_text
        .clone()
        .unwrap_or_else(current_local_date_iso);
    let (paper_width_mm, paper_height_mm) = setup.effective_paper_mm_for_sheet(Some(primary_sheet));

    let wb_media = &wb.media;
    let resolver = |mid| {
        let asset = wb_media.get(mid)?;
        let bytes = inflate_media_asset(asset).ok()?;
        Some((asset.mime, bytes))
    };

    if setup.scope == DesktopPrintScope::Workbook {
        let mut plans: Vec<(&SheetStore, ViewportSpatialIndex, PrintPlan)> = Vec::new();
        let mut total_pages = 0u32;
        for sh in &wb.sheets {
            if sh.visible != SheetVisibility::Visible {
                continue;
            }
            let sp = ViewportSpatialIndex::from_sheet(sh);
            let model_ps = setup.to_model_page_setup(sh);
            let p = compute_print_plan(
                wb,
                sh.id,
                &PrintPlanOptions {
                    setup_override: Some(&model_ps),
                    area_override: None,
                    ignore_print_area: setup.ignore_print_area,
                    spatial: Some(&sp),
                },
            );
            if p.total_pages > 0 {
                total_pages = total_pages.saturating_add(p.total_pages);
                plans.push((sh, sp, p));
            }
        }

        if plans.is_empty() {
            let sp = ViewportSpatialIndex::from_sheet(primary_sheet);
            let model_ps = setup.to_model_page_setup(primary_sheet);
            let plan = compute_print_plan(
                wb,
                primary_sheet.id,
                &PrintPlanOptions {
                    setup_override: Some(&model_ps),
                    area_override: None,
                    ignore_print_area: true,
                    spatial: Some(&sp),
                },
            );
            let html = render_print_plan_to_html(
                wb,
                &plan,
                &culture,
                1,
                1,
                None,
                &PrintHtmlRenderOptions {
                    html_lang,
                    workbook_title,
                    date_text: &date_text,
                    default_header: None,
                    default_footer: None,
                    global_page_offset: 0,
                    global_total_pages: Some(1),
                    emit_blank_page_when_empty: true,
                    spatial: Some(&sp),
                    media_resolver: Some(&resolver as &MediaBytesResolver<'_>),
                },
            );
            return Ok(GeneratedPrintDocument {
                html,
                page_count: 1,
                scale_factor: f64::from(plan.scale),
                paper_width_mm,
                paper_height_mm,
                sheet_name: primary_sheet.name.clone(),
            });
        }

        let lo = setup.start_page.unwrap_or(1).max(1).min(total_pages);
        let hi = setup
            .end_page
            .unwrap_or(total_pages)
            .max(lo)
            .min(total_pages);

        let mut matching = Vec::new();
        let mut cursor = 0u32;
        for (_, sp, plan) in &plans {
            let seg_start = cursor + 1;
            let seg_end = cursor + plan.total_pages;
            if seg_end >= lo && seg_start <= hi {
                let local_lo = lo.saturating_sub(cursor).max(1);
                let local_hi = (hi - cursor).min(plan.total_pages);
                matching.push((sp, plan, cursor, local_lo, local_hi));
            }
            cursor = seg_end;
        }

        let mut sections = String::new();
        let seg_count = matching.len();
        let mut emitted_pages = 0usize;
        for (i, (sp, plan, offset, local_lo, local_hi)) in matching.into_iter().enumerate() {
            emitted_pages += (local_hi - local_lo + 1) as usize;
            let opts = PrintHtmlRenderOptions {
                html_lang,
                workbook_title,
                date_text: &date_text,
                default_header: None,
                default_footer: None,
                global_page_offset: offset,
                global_total_pages: Some(total_pages),
                emit_blank_page_when_empty: false,
                spatial: Some(sp),
                media_resolver: Some(&resolver as &MediaBytesResolver<'_>),
            };
            append_print_plan_sections_html(
                &mut sections,
                wb,
                plan,
                &culture,
                local_lo,
                local_hi,
                None,
                &opts,
                i + 1 == seg_count,
            );
        }

        let scale_factor = f64::from(plans[0].2.scale);
        let html = wrap_print_document_html(
            html_lang,
            workbook_title,
            paper_width_mm as f32,
            paper_height_mm as f32,
            &sections,
        );
        return Ok(GeneratedPrintDocument {
            html,
            page_count: emitted_pages.max(1),
            scale_factor,
            paper_width_mm,
            paper_height_mm,
            sheet_name: primary_sheet.name.clone(),
        });
    }

    let sp = ViewportSpatialIndex::from_sheet(primary_sheet);
    let model_ps = setup.to_model_page_setup(primary_sheet);
    let area_override = if setup.scope == DesktopPrintScope::Selection {
        setup.selection_range.map(|[r1, c1, r2, c2]| {
            VisualRect::normalized(
                r1.min(EXCEL_MAX_ROWS - 1),
                c1.min(EXCEL_MAX_COLS - 1),
                r2.min(EXCEL_MAX_ROWS - 1),
                c2.min(EXCEL_MAX_COLS - 1),
            )
        })
    } else {
        None
    };

    let plan = compute_print_plan(
        wb,
        primary_sheet.id,
        &PrintPlanOptions {
            setup_override: Some(&model_ps),
            area_override,
            ignore_print_area: setup.ignore_print_area
                || setup.scope == DesktopPrintScope::Selection,
            spatial: Some(&sp),
        },
    );

    let raw_total = plan.total_pages.max(1);
    let lo = setup.start_page.unwrap_or(1).max(1).min(raw_total);
    let hi = setup.end_page.unwrap_or(raw_total).max(lo).min(raw_total);
    let emitted_count = (hi - lo + 1) as usize;

    let html = render_print_plan_to_html(
        wb,
        &plan,
        &culture,
        lo,
        hi,
        None,
        &PrintHtmlRenderOptions {
            html_lang,
            workbook_title,
            date_text: &date_text,
            default_header: None,
            default_footer: None,
            global_page_offset: 0,
            global_total_pages: None,
            emit_blank_page_when_empty: true,
            spatial: Some(&sp),
            media_resolver: Some(&resolver as &MediaBytesResolver<'_>),
        },
    );

    Ok(GeneratedPrintDocument {
        html,
        page_count: emitted_count,
        scale_factor: f64::from(plan.scale),
        paper_width_mm,
        paper_height_mm,
        sheet_name: primary_sheet.name.clone(),
    })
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
