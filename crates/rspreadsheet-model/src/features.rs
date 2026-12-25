//! Worksheet features: merged regions, comments/notes, hyperlinks, conditional formatting,
//! data validation, auto-filter, Excel tables (ListObjects), and page setup / print margins.

use std::collections::HashSet;
use std::fmt;

use crate::axis::AxisIndex;
use crate::ids::{ColId, RowId, StableRange, VisualRect};
use crate::style::{CellBorders, UnderlineStyle};

/// Cell merge region anchored by stable [`RowId`] and [`ColId`] endpoints so remote row/column
/// insertions never tear or misalign merged blocks.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct MergedRegion {
    pub top_row: RowId,
    pub left_col: ColId,
    pub bottom_row: RowId,
    pub right_col: ColId,
}

impl MergedRegion {
    #[inline]
    pub const fn new(top_row: RowId, left_col: ColId, bottom_row: RowId, right_col: ColId) -> Self {
        Self {
            top_row,
            left_col,
            bottom_row,
            right_col,
        }
    }

    /// Resolves this active merged region against the current row/column axes.
    ///
    /// Returns `None` if any anchor ID was deleted OR if a raw axis move inverted the top-left
    /// anchor past the bottom-right corner (`top_row > bottom_row` or `left_col > right_col`),
    /// preventing silent anchor corruption or unintended expansion over neighboring merges.
    pub fn resolve_visual(
        &self,
        rows: &AxisIndex<RowId>,
        cols: &AxisIndex<ColId>,
    ) -> Option<VisualRect> {
        let r1 = rows.index_of(self.top_row)?;
        let r2 = rows.index_of(self.bottom_row)?;
        let c1 = cols.index_of(self.left_col)?;
        let c2 = cols.index_of(self.right_col)?;
        if r1 > r2 || c1 > c2 {
            return None;
        }
        Some(VisualRect {
            top_row: r1,
            left_col: c1,
            bottom_row: r2,
            right_col: c2,
        })
    }

    /// Resolves arbitrary user-selected corner endpoints into a normalized [`VisualRect`]
    /// prior to canonicalizing and registering a new [`MergedRegion`].
    pub fn resolve_endpoints_normalized(
        &self,
        rows: &AxisIndex<RowId>,
        cols: &AxisIndex<ColId>,
    ) -> Option<VisualRect> {
        let r1 = rows.index_of(self.top_row)?;
        let r2 = rows.index_of(self.bottom_row)?;
        let c1 = cols.index_of(self.left_col)?;
        let c2 = cols.index_of(self.right_col)?;
        Some(VisualRect::normalized(r1, c1, r2, c2))
    }
}

/// Validation failure returned when registering or moving axes across a [`MergedRegion`].
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum MergeError {
    /// One or more anchor [`RowId`]/[`ColId`]s do not exist on the worksheet.
    MissingAnchorAxis,
    /// A `1x1` single cell cannot be registered as a merged region.
    SingleCellRegion,
    /// The proposed region overlaps an existing merged region at the given index.
    OverlapsExisting { existing_index: usize },
    /// Moving a row or column would tear, invert the anchor of, or overlap an existing merged region.
    BrokenByAxisMove { existing_index: usize },
}

impl fmt::Display for MergeError {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        match *self {
            Self::MissingAnchorAxis => f.write_str("merged region references missing row or column ID"),
            Self::SingleCellRegion => f.write_str("1x1 single cell cannot be merged"),
            Self::OverlapsExisting { existing_index } => {
                write!(f, "merged region overlaps existing merge at index {existing_index}")
            }
            Self::BrokenByAxisMove { existing_index } => {
                write!(f, "axis move would tear or overlap merged region at index {existing_index}")
            }
        }
    }
}

impl std::error::Error for MergeError {}

/// Resolves a [`StableRange`] to a normalized [`VisualRect`] on the given axes.
pub fn resolve_stable_range(
    range: &StableRange,
    rows: &AxisIndex<RowId>,
    cols: &AxisIndex<ColId>,
) -> Option<VisualRect> {
    let r1 = rows.index_of(range.start_row)?;
    let r2 = rows.index_of(range.end_row)?;
    let c1 = cols.index_of(range.start_col)?;
    let c2 = cols.index_of(range.end_col)?;
    Some(VisualRect::normalized(r1, c1, r2, c2))
}

/// Cell note / threaded comment metadata.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct CellComment {
    pub author: String,
    pub text: String,
    pub resolved: bool,
}

/// Cell hyperlink target (external URL/mailto or internal workbook A1 target such as `'Kho hàng'!A1`).
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct Hyperlink {
    pub target: String,
    pub location: Option<String>,
    pub tooltip: Option<String>,
    pub display: Option<String>,
}

/// Comparison operator shared by conditional formatting (`cellIs`) and data validation.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum ComparisonOperator {
    Between,
    NotBetween,
    Equal,
    NotEqual,
    GreaterThan,
    LessThan,
    GreaterOrEqual,
    LessOrEqual,
}

/// Differential formatting style (`<dxf>`) applied at render time without mutating stored cell styles.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct DxfStyle {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<UnderlineStyle>,
    pub strike: Option<bool>,
    pub fg_argb: Option<u32>,
    pub bg_argb: Option<u32>,
    pub borders: Option<CellBorders>,
    pub num_fmt_code: Option<String>,
}

/// Threshold value specification (`<cfvo>`) for Color Scales, Data Bars, and Icon Sets.
#[derive(Clone, PartialEq, Debug)]
pub enum CfValueObject {
    Min,
    Max,
    Number(f64),
    Percent(f64),
    Percentile(f64),
    Formula(String),
}

/// Built-in Excel Icon Set families.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum IconSetKind {
    Arrows3,
    TrafficLights3,
    Flags3,
    Symbols3,
    Arrows4,
    Ratings4,
    TrafficLights4,
    Arrows5,
    Quarters5,
    Ratings5,
}

/// Rule body for one [`ConditionalFormatRule`].
#[derive(Clone, PartialEq, Debug)]
pub enum ConditionalFormatKind {
    CellValue {
        operator: ComparisonOperator,
        formula1: String,
        formula2: Option<String>,
        style: DxfStyle,
    },
    Formula {
        formula: String,
        style: DxfStyle,
    },
    ColorScale {
        min: (CfValueObject, u32),
        mid: Option<(CfValueObject, u32)>,
        max: (CfValueObject, u32),
    },
    DataBar {
        min: CfValueObject,
        max: CfValueObject,
        fill_argb: u32,
        border_argb: Option<u32>,
        negative_fill_argb: Option<u32>,
        show_value: bool,
    },
    IconSet {
        kind: IconSetKind,
        thresholds: Vec<(CfValueObject, bool /* >= if true, > if false */)>,
        reverse: bool,
        show_value: bool,
    },
}

/// Worksheet conditional formatting rule anchored to one or more [`StableRange`]s.
#[derive(Clone, PartialEq, Debug)]
pub struct ConditionalFormatRule {
    pub ranges: Vec<StableRange>,
    pub priority: u32,
    pub stop_if_true: bool,
    pub kind: ConditionalFormatKind,
}

/// Alert severity when user input violates a [`DataValidationRule`].
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum ValidationErrorStyle {
    #[default]
    Stop,
    Warning,
    Information,
}

/// Data validation constraint variants matching Excel Data Validation.
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum DataValidationKind {
    /// Explicit comma/list items or range formula (`=A1:A10`).
    List {
        source: String,
        show_dropdown: bool,
    },
    Whole {
        operator: ComparisonOperator,
        formula1: String,
        formula2: Option<String>,
    },
    Decimal {
        operator: ComparisonOperator,
        formula1: String,
        formula2: Option<String>,
    },
    Date {
        operator: ComparisonOperator,
        formula1: String,
        formula2: Option<String>,
    },
    Custom {
        formula: String,
    },
}

/// Worksheet data validation rule anchored to one or more [`StableRange`]s.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct DataValidationRule {
    pub ranges: Vec<StableRange>,
    pub kind: DataValidationKind,
    pub allow_blank: bool,
    pub show_input_message: bool,
    pub prompt_title: Option<String>,
    pub prompt_message: Option<String>,
    pub show_error_message: bool,
    pub error_style: ValidationErrorStyle,
    pub error_title: Option<String>,
    pub error_message: Option<String>,
}

/// Sort direction for a column inside an [`AutoFilterState`] or [`TableDef`].
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum SortOrder {
    Ascending,
    Descending,
}

/// Column sort key specification.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct SortSpec {
    pub col: ColId,
    pub order: SortOrder,
}

/// Filter criterion on one column.
#[derive(Clone, PartialEq, Debug)]
pub enum ColumnFilterKind {
    /// Whitelist of formatted display values (+ flag indicating whether blanks are included).
    Values {
        allowed: HashSet<String>,
        include_blanks: bool,
    },
    /// Substring / prefix / custom text or numeric predicate.
    ContainsText {
        query: String,
        case_sensitive: bool,
    },
    Numeric {
        operator: ComparisonOperator,
        value1: f64,
        value2: Option<f64>,
    },
}

/// Active filter attached to a specific [`ColId`].
#[derive(Clone, PartialEq, Debug)]
pub struct ColumnFilter {
    pub col: ColId,
    pub kind: ColumnFilterKind,
}

/// Worksheet or Table auto-filter state (`<autoFilter>`).
#[derive(Clone, PartialEq, Debug)]
pub struct AutoFilterState {
    pub range: StableRange,
    pub column_filters: Vec<ColumnFilter>,
    pub sort_specs: Vec<SortSpec>,
}

/// Built-in Excel Table (`ListObject`) totals-row aggregation function.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum TotalsRowFunction {
    None,
    Sum,
    Average,
    Count,
    CountNums,
    Min,
    Max,
    StdDev,
    Var,
    Custom,
}

/// Column definition inside an Excel [`TableDef`].
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct TableColumnDef {
    pub id: u32,
    pub col: ColId,
    pub name: String,
    pub calculated_column_formula: Option<String>,
    pub totals_row_label: Option<String>,
    pub totals_row_function: Option<TotalsRowFunction>,
    pub totals_row_formula: Option<String>,
}

/// Visual striping & style options for an Excel [`TableDef`] (`<tableStyleInfo>`).
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct TableStyleInfo {
    pub style_name: Option<String>,
    pub show_first_column: bool,
    pub show_last_column: bool,
    pub show_row_stripes: bool,
    pub show_column_stripes: bool,
}

impl Default for TableStyleInfo {
    fn default() -> Self {
        Self {
            style_name: Some("TableStyleMedium2".to_string()),
            show_first_column: false,
            show_last_column: false,
            show_row_stripes: true,
            show_column_stripes: false,
        }
    }
}

/// Structured Excel Table (`ListObject` / `xl/tables/table{n}.xml`).
#[derive(Clone, PartialEq, Debug)]
pub struct TableDef {
    pub id: u32,
    pub name: String,
    pub display_name: String,
    pub range: StableRange,
    pub header_row_count: u32,
    pub totals_row_count: u32,
    pub columns: Vec<TableColumnDef>,
    pub style_info: TableStyleInfo,
    pub auto_filter: Option<AutoFilterState>,
}

/// Standard and custom paper sizes for Excel printing & PDF export.
#[derive(Clone, Copy, PartialEq, Debug, Default)]
pub enum PaperSize {
    /// OpenXML `paperSize="1"` (`8.5 x 11 in` / `215.9 x 279.4 mm`).
    Letter,
    /// OpenXML `paperSize="5"` (`8.5 x 14 in` / `215.9 x 355.6 mm`).
    Legal,
    /// OpenXML `paperSize="8"` (`297 x 420 mm`).
    A3,
    /// OpenXML `paperSize="9"` (`210 x 297 mm` — default in Vietnam & ISO regions).
    #[default]
    A4,
    /// Custom paper dimensions in millimeters.
    CustomMm { width_mm: f32, height_mm: f32 },
}

impl PaperSize {
    /// Physical paper dimensions `(width_mm, height_mm)` in portrait orientation.
    #[inline]
    pub const fn dimensions_mm(self) -> (f32, f32) {
        match self {
            Self::Letter => (215.9, 279.4),
            Self::Legal => (215.9, 355.6),
            Self::A3 => (297.0, 420.0),
            Self::A4 => (210.0, 297.0),
            Self::CustomMm {
                width_mm,
                height_mm,
            } => (width_mm, height_mm),
        }
    }

    /// OpenXML `paperSize` code if standard.
    #[inline]
    pub const fn openxml_code(self) -> Option<u16> {
        match self {
            Self::Letter => Some(1),
            Self::Legal => Some(5),
            Self::A3 => Some(8),
            Self::A4 => Some(9),
            Self::CustomMm { .. } => None,
        }
    }

    #[inline]
    pub const fn from_openxml_code(code: u16) -> Option<Self> {
        match code {
            1 => Some(Self::Letter),
            5 => Some(Self::Legal),
            8 => Some(Self::A3),
            9 => Some(Self::A4),
            _ => None,
        }
    }
}

/// Page orientation (`Portrait` or `Landscape`).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum PageOrientation {
    #[default]
    Portrait,
    Landscape,
}

/// Multi-page traversal order when a sheet spans both rows and columns.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum PageOrder {
    #[default]
    DownThenOver,
    OverThenDown,
}

/// Page margins stored in inches to match Excel OpenXML `<pageMargins>` losslessly.
#[derive(Clone, Copy, PartialEq, Debug)]
pub struct PageMargins {
    pub left_in: f64,
    pub right_in: f64,
    pub top_in: f64,
    pub bottom_in: f64,
    pub header_in: f64,
    pub footer_in: f64,
}

impl Default for PageMargins {
    /// Standard Excel "Normal" page margins (`top/bottom = 0.75"`, `left/right = 0.70"`, `header/footer = 0.30"`).
    fn default() -> Self {
        Self {
            left_in: 0.70,
            right_in: 0.70,
            top_in: 0.75,
            bottom_in: 0.75,
            header_in: 0.30,
            footer_in: 0.30,
        }
    }
}

impl PageMargins {
    pub const MM_PER_INCH: f64 = 25.4;

    #[inline]
    pub fn left_mm(&self) -> f64 {
        self.left_in * Self::MM_PER_INCH
    }

    #[inline]
    pub fn right_mm(&self) -> f64 {
        self.right_in * Self::MM_PER_INCH
    }

    #[inline]
    pub fn top_mm(&self) -> f64 {
        self.top_in * Self::MM_PER_INCH
    }

    #[inline]
    pub fn bottom_mm(&self) -> f64 {
        self.bottom_in * Self::MM_PER_INCH
    }
}

/// Dynamic print header & footer strings supporting Excel tokens (`&P`, `&N`, `&D`, `&F`, `&A`).
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct HeaderFooterSetup {
    pub different_odd_even: bool,
    pub different_first: bool,
    pub odd_header: Option<String>,
    pub odd_footer: Option<String>,
    pub even_header: Option<String>,
    pub even_footer: Option<String>,
    pub first_header: Option<String>,
    pub first_footer: Option<String>,
}

/// Complete Excel-compatible worksheet print & PDF page setup.
#[derive(Clone, PartialEq, Debug)]
pub struct PageSetup {
    pub paper_size: PaperSize,
    pub orientation: PageOrientation,
    /// Manual zoom percentage (`10..=400`) when `use_fit_to_page == false`.
    pub scale_percent: u16,
    /// Enables `fit_to_width` / `fit_to_height` scaling (`fitToPage="1"`).
    pub use_fit_to_page: bool,
    /// Target page width count (`Some(1)` with `fit_to_height = None` or `Some(0)` = *Fit All Columns on One Page*).
    pub fit_to_width: Option<u16>,
    /// Target page height count (`None` or `Some(0)` = unbounded vertical pages).
    pub fit_to_height: Option<u16>,
    pub margins: PageMargins,
    pub print_area: Option<StableRange>,
    /// Repeating header rows on every printed page (`(first_row, last_row)`).
    pub print_title_rows: Option<(RowId, RowId)>,
    /// Repeating header columns on every printed page (`(first_col, last_col)`).
    pub print_title_cols: Option<(ColId, ColId)>,
    pub manual_row_breaks: Vec<RowId>,
    pub manual_col_breaks: Vec<ColId>,
    pub print_gridlines: bool,
    pub print_headings: bool,
    pub black_and_white: bool,
    pub center_horizontally: bool,
    pub center_vertically: bool,
    pub page_order: PageOrder,
    pub header_footer: HeaderFooterSetup,
}

impl Default for PageSetup {
    fn default() -> Self {
        Self {
            paper_size: PaperSize::A4,
            orientation: PageOrientation::Portrait,
            scale_percent: 100,
            use_fit_to_page: false,
            fit_to_width: Some(1),
            fit_to_height: None,
            margins: PageMargins::default(),
            print_area: None,
            print_title_rows: None,
            print_title_cols: None,
            manual_row_breaks: Vec::new(),
            manual_col_breaks: Vec::new(),
            print_gridlines: false,
            print_headings: false,
            black_and_white: false,
            center_horizontally: false,
            center_vertically: false,
            page_order: PageOrder::DownThenOver,
            header_footer: HeaderFooterSetup::default(),
        }
    }
}
