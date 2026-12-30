//! Worksheet features: merged regions, comments/notes, hyperlinks, conditional formatting,
//! data validation, auto-filter, Excel tables (ListObjects), and page setup / print margins.

use std::collections::HashSet;
use std::fmt;

use crate::axis::AxisIndex;
use crate::ids::{ColId, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, RowId, StableRange, VisualRect};
use crate::sheet::SheetStore;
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

/// Cell the relative references of a rule are written for: the top-left corner of the area that
/// encloses all its ranges.
pub fn rule_base_cell(ranges: &[StableRange], sheet: &SheetStore) -> Option<(u32, u32)> {
    ranges
        .iter()
        .filter_map(|r| resolve_stable_range(r, &sheet.rows, &sheet.cols))
        .map(|r| (r.top_row, r.left_col))
        .reduce(|a, b| (a.0.min(b.0), a.1.min(b.1)))
}

/// Resolves a [`StableRange`] to a normalized [`VisualRect`] on the given axes.
pub fn resolve_stable_range(
    range: &StableRange,
    rows: &AxisIndex<RowId>,
    cols: &AxisIndex<ColId>,
) -> Option<VisualRect> {
    let row = |id| match id {
        RowId::FIRST => Some(0),
        RowId::LAST => Some(EXCEL_MAX_ROWS - 1),
        id => rows.index_of(id),
    };
    let col = |id| match id {
        ColId::FIRST => Some(0),
        ColId::LAST => Some(EXCEL_MAX_COLS - 1),
        id => cols.index_of(id),
    };
    let (r1, r2) = (row(range.start_row)?, row(range.end_row)?);
    let (c1, c2) = (col(range.start_col)?, col(range.end_col)?);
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

impl IconSetKind {
    /// OpenXML `ST_IconSetType` names, in the order of the variants.
    const NAMES: [(Self, &'static str); 10] = [
        (Self::Arrows3, "3Arrows"),
        (Self::TrafficLights3, "3TrafficLights1"),
        (Self::Flags3, "3Flags"),
        (Self::Symbols3, "3Symbols"),
        (Self::Arrows4, "4Arrows"),
        (Self::Ratings4, "4Rating"),
        (Self::TrafficLights4, "4TrafficLights"),
        (Self::Arrows5, "5Arrows"),
        (Self::Quarters5, "5Quarters"),
        (Self::Ratings5, "5Rating"),
    ];

    pub fn name(self) -> &'static str {
        Self::NAMES[self as usize].1
    }

    pub fn from_name(name: &str) -> Option<Self> {
        Self::NAMES.iter().find(|(_, n)| *n == name).map(|(kind, _)| *kind)
    }

    /// The variant that `kind as u8` came from.
    pub fn from_code(code: u8) -> Option<Self> {
        Self::NAMES.get(usize::from(code)).map(|(kind, _)| *kind)
    }
}

/// How the text of a cell is compared by [`ConditionalFormatKind::Text`].
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum TextOperator {
    Contains,
    NotContains,
    BeginsWith,
    EndsWith,
}

/// Date window of [`ConditionalFormatKind::TimePeriod`], relative to today.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub enum TimePeriod {
    Yesterday,
    Today,
    Tomorrow,
    Last7Days,
    LastWeek,
    ThisWeek,
    NextWeek,
    LastMonth,
    ThisMonth,
    NextMonth,
}

impl TimePeriod {
    const NAMES: [(Self, &'static str); 10] = [
        (Self::Yesterday, "yesterday"),
        (Self::Today, "today"),
        (Self::Tomorrow, "tomorrow"),
        (Self::Last7Days, "last7Days"),
        (Self::LastWeek, "lastWeek"),
        (Self::ThisWeek, "thisWeek"),
        (Self::NextWeek, "nextWeek"),
        (Self::LastMonth, "lastMonth"),
        (Self::ThisMonth, "thisMonth"),
        (Self::NextMonth, "nextMonth"),
    ];

    /// OpenXML `ST_TimePeriod` name.
    pub fn name(self) -> &'static str {
        Self::NAMES[self as usize].1
    }

    pub fn from_name(name: &str) -> Option<Self> {
        Self::NAMES.iter().find(|(_, n)| *n == name).map(|(p, _)| *p)
    }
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
    Text {
        operator: TextOperator,
        text: String,
        style: DxfStyle,
    },
    /// Cells that are blank, or that are not.
    Blanks {
        blank: bool,
        style: DxfStyle,
    },
    /// Cells that hold an error, or that do not.
    Errors {
        error: bool,
        style: DxfStyle,
    },
    /// Values that occur more than once, or exactly once.
    Duplicates {
        unique: bool,
        style: DxfStyle,
    },
    /// The `rank` highest or lowest numbers, or that percentage of them.
    Top {
        rank: u32,
        percent: bool,
        bottom: bool,
        style: DxfStyle,
    },
    Average {
        below: bool,
        or_equal: bool,
        /// Distance from the average in standard deviations, `0` for the average itself.
        std_dev: u32,
        style: DxfStyle,
    },
    TimePeriod {
        period: TimePeriod,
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

impl ConditionalFormatKind {
    /// Format given to the matching cells; colour scales, data bars and icon sets have none.
    pub fn style(&self) -> Option<&DxfStyle> {
        match self {
            Self::CellValue { style, .. }
            | Self::Formula { style, .. }
            | Self::Text { style, .. }
            | Self::Blanks { style, .. }
            | Self::Errors { style, .. }
            | Self::Duplicates { style, .. }
            | Self::Top { style, .. }
            | Self::Average { style, .. }
            | Self::TimePeriod { style, .. } => Some(style),
            Self::ColorScale { .. } | Self::DataBar { .. } | Self::IconSet { .. } => None,
        }
    }

    /// The condition as Excel spells it out in the file for the cell `cell`; `None` for rules that
    /// compare the cell with the rest of the range.
    pub fn cell_formula(&self, cell: &str) -> Option<String> {
        let quoted = |text: &str| format!("\"{}\"", text.replace('"', "\"\""));
        Some(match self {
            Self::Formula { formula, .. } => formula.clone(),
            Self::Text { operator, text, .. } => match operator {
                TextOperator::Contains | TextOperator::NotContains => {
                    let mut escaped = String::with_capacity(text.len());
                    for ch in text.chars() {
                        if matches!(ch, '~' | '*' | '?') {
                            escaped.push('~');
                        }
                        escaped.push(ch);
                    }
                    let pattern = quoted(&escaped);
                    match operator {
                        TextOperator::Contains => {
                            format!("NOT(ISERROR(SEARCH({pattern},{cell})))")
                        }
                        TextOperator::NotContains => format!("ISERROR(SEARCH({pattern},{cell}))"),
                        _ => unreachable!(),
                    }
                }
                TextOperator::BeginsWith => {
                    let text = quoted(text);
                    format!("LEFT({cell},LEN({text}))={text}")
                }
                TextOperator::EndsWith => {
                    let text = quoted(text);
                    format!("RIGHT({cell},LEN({text}))={text}")
                }
            },
            Self::Blanks { blank: true, .. } => format!("LEN(TRIM({cell}))=0"),
            Self::Blanks { .. } => format!("LEN(TRIM({cell}))>0"),
            Self::Errors { error: true, .. } => format!("ISERROR({cell})"),
            Self::Errors { .. } => format!("NOT(ISERROR({cell}))"),
            Self::TimePeriod { period, .. } => {
                let day = format!("ROUNDDOWN({cell},0)");
                let month = |shift: &str| {
                    let there = format!("EDATE(TODAY(),{shift})");
                    format!("AND(MONTH({cell})=MONTH({there}),YEAR({cell})=YEAR({there}))")
                };
                match period {
                    TimePeriod::Yesterday => format!("FLOOR({cell},1)=TODAY()-1"),
                    TimePeriod::Today => format!("FLOOR({cell},1)=TODAY()"),
                    TimePeriod::Tomorrow => format!("FLOOR({cell},1)=TODAY()+1"),
                    TimePeriod::Last7Days => {
                        format!("AND(TODAY()-FLOOR({cell},1)<=6,FLOOR({cell},1)<=TODAY())")
                    }
                    TimePeriod::LastWeek => format!(
                        "AND(TODAY()-{day}>=(WEEKDAY(TODAY())),TODAY()-{day}<(WEEKDAY(TODAY())+7))"
                    ),
                    TimePeriod::ThisWeek => format!(
                        "AND(TODAY()-{day}<=WEEKDAY(TODAY())-1,{day}-TODAY()<=7-WEEKDAY(TODAY()))"
                    ),
                    TimePeriod::NextWeek => format!(
                        "AND({day}-TODAY()>(7-WEEKDAY(TODAY())),{day}-TODAY()<=(14-WEEKDAY(TODAY())))"
                    ),
                    TimePeriod::LastMonth => month("0-1"),
                    TimePeriod::ThisMonth => {
                        format!("AND(MONTH({cell})=MONTH(TODAY()),YEAR({cell})=YEAR(TODAY()))")
                    }
                    TimePeriod::NextMonth => month("0+1"),
                }
            }
            _ => return None,
        })
    }

    /// Formulas of the rule, written for its base cell (see [`rule_base_cell`]).
    pub fn formulas_mut(&mut self) -> Vec<&mut String> {
        let bound = |vo| match vo {
            &mut CfValueObject::Formula(ref mut f) => Some(f),
            _ => None,
        };
        match self {
            Self::CellValue {
                formula1, formula2, ..
            } => std::iter::once(formula1).chain(formula2).collect(),
            Self::Formula { formula, .. } => vec![formula],
            Self::ColorScale { min, mid, max } => [Some(min), mid.as_mut(), Some(max)]
                .into_iter()
                .flatten()
                .filter_map(|(vo, _)| bound(vo))
                .collect(),
            Self::DataBar { min, max, .. } => [min, max].into_iter().filter_map(bound).collect(),
            Self::IconSet { thresholds, .. } => {
                thresholds.iter_mut().filter_map(|(vo, _)| bound(vo)).collect()
            }
            _ => Vec::new(),
        }
    }
}

/// Axis placement mode for Excel 2010+ (`x14:dataBar`) data bars.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum DataBarAxisPosition {
    #[default]
    Automatic,
    Midpoint,
    None,
}

/// Bar growth direction for Excel 2010+ (`x14:dataBar`) data bars.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum DataBarDirection {
    #[default]
    Context,
    LeftToRight,
    RightToLeft,
}

/// Extended Excel 2010+ (`x14:conditionalFormattings` / `x14:dataBar`) visual metadata
/// stored in a side-map on [`SheetStore`] keyed by [`RuleId`] so [`ConditionalFormatRule`]
/// and binary snapshot layouts stay 100% compatible.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct DataBarExt {
    /// Original or generated GUID (e.g. `{...}`) linking `<cfRule>` `<x14:id>` to `<x14:cfRule id="...">`.
    pub x14_id: Option<String>,
    /// `true` for gradient fill (Excel 2010+ default), `false` for solid fill (`gradient="0"`).
    pub gradient: bool,
    /// `true` when positive/negative bars render an outline (`border="1"`).
    pub border: bool,
    /// Optional negative bar border color (`<x14:negativeBorderColor>`).
    pub negative_border_argb: Option<u32>,
    /// Optional negative axis line color (`<x14:axisColor>`).
    pub axis_argb: Option<u32>,
    /// Axis placement (`automatic` | `midpoint` | `none`).
    pub axis_position: DataBarAxisPosition,
    /// Bar direction (`context` | `leftToRight` | `rightToLeft`).
    pub direction: DataBarDirection,
    /// Minimum bar length percentage (`0..=100`, Excel default `0`).
    pub min_length: u8,
    /// Maximum bar length percentage (`0..=100`, Excel default `100`).
    pub max_length: u8,
    /// `true` when `<x14:cfvo type="autoMin"/>` is active.
    pub auto_min: bool,
    /// `true` when `<x14:cfvo type="autoMax"/>` is active.
    pub auto_max: bool,
}

impl Default for DataBarExt {
    fn default() -> Self {
        Self {
            x14_id: None,
            gradient: true,
            border: false,
            negative_border_argb: None,
            axis_argb: None,
            axis_position: DataBarAxisPosition::Automatic,
            direction: DataBarDirection::Context,
            min_length: 0,
            max_length: 100,
            auto_min: false,
            auto_max: false,
        }
    }
}

/// Identifies a conditional formatting or data validation rule on its worksheet. Rules read from a
/// file are numbered from 1; rules added later carry the peer that made them, like [`RowId`].
#[derive(Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Debug, Default)]
pub struct RuleId(pub u64);

/// Worksheet conditional formatting rule anchored to one or more [`StableRange`]s.
#[derive(Clone, PartialEq, Debug)]
pub struct ConditionalFormatRule {
    pub id: RuleId,
    pub ranges: Vec<StableRange>,
    /// The lowest number is applied first. A new rule goes below the lowest one, so it may be negative.
    pub priority: i32,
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
    /// No constraint; carries an input message only.
    Any,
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
    Time {
        operator: ComparisonOperator,
        formula1: String,
        formula2: Option<String>,
    },
    TextLength {
        operator: ComparisonOperator,
        formula1: String,
        formula2: Option<String>,
    },
    Custom {
        formula: String,
    },
}

impl DataValidationKind {
    /// Formulas of the rule, written for its base cell (see [`rule_base_cell`]).
    pub fn formulas_mut(&mut self) -> Vec<&mut String> {
        match self {
            Self::Any => Vec::new(),
            Self::List { source, .. } => vec![source],
            Self::Custom { formula } => vec![formula],
            Self::Whole {
                formula1, formula2, ..
            }
            | Self::Decimal {
                formula1, formula2, ..
            }
            | Self::Date {
                formula1, formula2, ..
            }
            | Self::Time {
                formula1, formula2, ..
            }
            | Self::TextLength {
                formula1, formula2, ..
            } => std::iter::once(formula1).chain(formula2).collect(),
        }
    }
}

/// Worksheet data validation rule anchored to one or more [`StableRange`]s.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct DataValidationRule {
    pub id: RuleId,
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

/// One comparison of a custom filter. `value` is kept as `<customFilter val>` stores it: numbers with
/// a decimal point, dates as serials, `*` and `?` as wildcards in text, empty for blank cells.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct FilterCondition {
    pub operator: ComparisonOperator,
    pub value: String,
}

/// Unit that periods relative to today are counted in.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum DateUnit {
    Day,
    /// From Sunday to Saturday.
    Week,
    /// Months in groups that start with the year: 3 for a quarter, 12 for a year.
    Months(i32),
}

/// Period of a dynamic date filter: OpenXML `ST_DynamicFilterType` without the averages.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct FilterPeriod(u8);

impl FilterPeriod {
    const NAMES: [&'static str; 32] = [
        "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth",
        "thisMonth", "lastMonth", "nextQuarter", "thisQuarter", "lastQuarter", "nextYear",
        "thisYear", "lastYear", "yearToDate", "Q1", "Q2", "Q3", "Q4", "M1", "M2", "M3", "M4", "M5",
        "M6", "M7", "M8", "M9", "M10", "M11", "M12",
    ];
    /// From 1 January to the end of today.
    pub const YEAR_TO_DATE: Self = Self(15);

    pub fn name(self) -> &'static str {
        Self::NAMES[usize::from(self.0)]
    }

    pub fn from_name(name: &str) -> Option<Self> {
        let code = Self::NAMES.iter().position(|n| *n == name)?;
        Some(Self(code as u8))
    }

    /// Number that stands for the period in binary formats.
    pub const fn code(self) -> u8 {
        self.0
    }

    pub fn from_code(code: u8) -> Option<Self> {
        (usize::from(code) < Self::NAMES.len()).then_some(Self(code))
    }

    /// Unit and distance from the current one, for the periods of one whole unit.
    pub fn relative(self) -> Option<(DateUnit, i32)> {
        let unit = match self.0 / 3 {
            0 => DateUnit::Day,
            1 => DateUnit::Week,
            2 => DateUnit::Months(1),
            3 => DateUnit::Months(3),
            4 => DateUnit::Months(12),
            _ => return None,
        };
        Some((unit, 1 - i32::from(self.0 % 3)))
    }

    /// First and last month, for the quarters and months of any year.
    pub fn months(self) -> Option<(u32, u32)> {
        let code = u32::from(self.0);
        match code {
            16..=19 => Some(((code - 16) * 3 + 1, (code - 16) * 3 + 3)),
            20..=31 => Some((code - 19, code - 19)),
            _ => None,
        }
    }
}

/// Filter criterion on one column.
#[derive(Clone, PartialEq, Debug)]
pub enum ColumnFilterKind {
    /// Whitelist of formatted display values (+ flag indicating whether blanks are included).
    Values {
        allowed: HashSet<String>,
        include_blanks: bool,
        /// Whole years, months, days... that pass, from the year down: `[2026, 12]` is December 2026.
        dates: Vec<Vec<u16>>,
    },
    /// One or two comparisons; `any` joins them with "or" instead of "and".
    Custom {
        conditions: Vec<FilterCondition>,
        any: bool,
    },
    /// The largest or smallest `count` numbers, or percent of the numbers.
    Top {
        count: f64,
        percent: bool,
        bottom: bool,
    },
    /// Numbers above or below the average of the column.
    Average { above: bool },
    /// Cells matching a fill colour (`cell_color = true`) or font colour (`cell_color = false`).
    /// `color_argb = None` matches "no fill" / "automatic font colour".
    Color {
        cell_color: bool,
        color_argb: Option<u32>,
    },
    /// Dates in a period such as this month. `window` holds the first day and the day after the last
    /// one, as worked out when the filter was last applied: rows do not come and go at midnight.
    /// Quarters and months of any year have none.
    Period {
        period: FilterPeriod,
        window: Option<(f64, f64)>,
    },
    /// Cells that a conditional format gives icon number `icon` of `set`, or no icon at all.
    Icon { set: IconSetKind, icon: Option<u8> },
    /// The same for a set of Excel 2010 that is not shown here, such as `3Stars`: the filter is kept as
    /// it came, together with the rows it hides.
    ForeignIcon { set: String, icon: Option<u8> },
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

/// Sizes with an OpenXML code that the model holds as `CustomMm`: `(code, width_mm, height_mm)`.
const CODED_CUSTOM_SIZES: [(u16, f32, f32); 3] =
    [(11, 148.0, 210.0), (12, 257.0, 364.0), (13, 182.0, 257.0)];

impl PaperSize {
    pub const A5: Self = Self::CustomMm {
        width_mm: 148.0,
        height_mm: 210.0,
    };
    /// JIS B5, the B5 of Excel.
    pub const B5: Self = Self::CustomMm {
        width_mm: 182.0,
        height_mm: 257.0,
    };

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
    pub fn openxml_code(self) -> Option<u16> {
        match self {
            Self::Letter => Some(1),
            Self::Legal => Some(5),
            Self::A3 => Some(8),
            Self::A4 => Some(9),
            Self::CustomMm {
                width_mm,
                height_mm,
            } => CODED_CUSTOM_SIZES
                .iter()
                .find(|(_, w, h)| (w - width_mm).abs() < 0.5 && (h - height_mm).abs() < 0.5)
                .map(|&(code, ..)| code),
        }
    }

    #[inline]
    pub fn from_openxml_code(code: u16) -> Option<Self> {
        match code {
            1 => Some(Self::Letter),
            5 => Some(Self::Legal),
            8 => Some(Self::A3),
            9 => Some(Self::A4),
            _ => CODED_CUSTOM_SIZES
                .iter()
                .find(|(c, ..)| *c == code)
                .map(|&(_, width_mm, height_mm)| Self::CustomMm {
                    width_mm,
                    height_mm,
                }),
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

/// Returns `desired` if it does not collide case-insensitively with any name in `reserved`,
/// otherwise appends the smallest numeric suffix `2, 3, ...` that is unique.
pub fn dedupe_table_col_name(desired: &str, reserved: &[String]) -> String {
    if !reserved
        .iter()
        .any(|existing| crate::workbook::excel_names_eq_ignore_case(existing, desired))
    {
        return desired.to_string();
    }
    let mut suffix = 2u32;
    loop {
        let cand = format!("{desired}{suffix}");
        if !reserved
            .iter()
            .any(|existing| crate::workbook::excel_names_eq_ignore_case(existing, &cand))
        {
            return cand;
        }
        suffix = suffix.saturating_add(1);
    }
}

/// Allocates a globally unique table name (case-insensitive) derived from `base` and
/// `preferred_id`, appending `used_names_lower` so subsequent allocations in the same batch stay
/// collision-free.
pub fn allocate_unique_table_name(
    base: &str,
    preferred_id: u32,
    used_names_lower: &mut Vec<String>,
) -> String {
    let mut suffix = preferred_id.max(1);
    loop {
        let candidate = format!("{base}_{suffix}");
        let lower = candidate.to_ascii_lowercase();
        if !used_names_lower.iter().any(|u| u == &lower) {
            used_names_lower.push(lower);
            return candidate;
        }
        suffix = suffix.saturating_add(1);
    }
}

/// Returns `true` when an Excel table column name must be wrapped in inner brackets inside an `@`
/// structured reference (`[@[Col Name]]` rather than `[@ColName]`).
///
/// Uses an allowlist matching Excel's unbracketed identifier syntax: non-empty, starting with an
/// alphabetic character or `_`, and containing only alphanumeric characters, `_`, or `.`.
pub fn table_col_needs_inner_brackets_after_at(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return true;
    };
    if !(first.is_alphabetic() || first == '_') {
        return true;
    }
    chars.any(|ch| !(ch.is_alphanumeric() || matches!(ch, '_' | '.')))
}

/// Resolves the canonical, globally unique column names for every live visual column inside
/// `table_rect` using a deterministic two-pass strategy:
/// 1. Columns whose live header cell text is unchanged (or blank) relative to their stored
///    `TableColumnDef::name` reserve their original names first.
/// 2. Renamed or newly inserted columns take their live header text if unique, otherwise receive
///    the lowest numeric suffix (`Name2`, `Name3`, ...) so worksheet header cells, `table*.xml`
///    `<tableColumn name="..."/>`, and structured formula references remain 100% consistent.
pub fn resolve_table_column_names(
    wb: &crate::Workbook,
    sheet: &crate::SheetStore,
    table: &TableDef,
    table_rect: VisualRect,
    format_num: impl Fn(f64) -> String,
) -> Vec<(u32, ColId, String)> {
    struct Slot {
        vc: u32,
        cid: ColId,
        orig_name: Option<String>,
        live_hdr: Option<String>,
    }

    let col_span = table_rect
        .right_col
        .saturating_sub(table_rect.left_col)
        .saturating_add(1) as usize;
    let mut slots: Vec<Slot> = Vec::with_capacity(col_span);
    for vc in table_rect.left_col..=table_rect.right_col {
        let Some(cid) = sheet.cols.id_at(vc) else {
            continue;
        };
        let orig_name = table
            .columns
            .iter()
            .find(|c| c.col == cid)
            .map(|c| c.name.clone());
        let live_hdr = if table.header_row_count > 0 {
            match sheet.get_value_at(table_rect.top_row, vc) {
                crate::CellValue::Text(sid) => {
                    let s = wb.strings.get(sid).trim();
                    if s.is_empty() {
                        None
                    } else {
                        Some(s.to_string())
                    }
                }
                crate::CellValue::Number(n) if n.is_finite() => Some(format_num(n)),
                crate::CellValue::Bool(b) => Some(if b { "TRUE" } else { "FALSE" }.to_string()),
                _ => None,
            }
        } else {
            None
        };
        slots.push(Slot {
            vc,
            cid,
            orig_name,
            live_hdr,
        });
    }

    let mut reserved: Vec<String> = Vec::with_capacity(slots.len());
    let mut resolved: Vec<Option<String>> = vec![None; slots.len()];

    // Pass 1: reserve unchanged original columns (or original columns with cleared header cells).
    for (idx, slot) in slots.iter().enumerate() {
        if let Some(ref orig) = slot.orig_name {
            let unchanged = match slot.live_hdr.as_deref() {
                None => true,
                Some(live) => live == orig,
            };
            if unchanged
                && !reserved
                    .iter()
                    .any(|e| crate::workbook::excel_names_eq_ignore_case(e, orig))
            {
                reserved.push(orig.clone());
                resolved[idx] = Some(orig.clone());
            }
        }
    }

    // Pass 2: resolve renamed and newly inserted columns without case-insensitive collisions.
    for (idx, slot) in slots.iter().enumerate() {
        if resolved[idx].is_some() {
            continue;
        }
        let fallback = || {
            slot.orig_name
                .clone()
                .unwrap_or_else(|| format!("Column{}", idx + 1))
        };
        let desired = slot.live_hdr.clone().unwrap_or_else(fallback);
        let chosen = if let Some(ref orig) = slot.orig_name {
            let same_ci_self = crate::workbook::excel_names_eq_ignore_case(&desired, orig);
            let collides = reserved
                .iter()
                .any(|e| crate::workbook::excel_names_eq_ignore_case(e, &desired));
            if !collides || same_ci_self {
                desired
            } else {
                dedupe_table_col_name(&desired, &reserved)
            }
        } else {
            dedupe_table_col_name(&desired, &reserved)
        };
        reserved.push(chosen.clone());
        resolved[idx] = Some(chosen);
    }

    slots
        .into_iter()
        .zip(resolved)
        .filter_map(|(s, name)| Some((s.vc, s.cid, name?)))
        .collect()
}

/// Rewrites qualified references `old_name[...]` to `new_name[...]` inside an Excel formula
/// (case-insensitively) while skipping double-quoted string literals `"..."` and single-quoted
/// worksheet names `'...'`.
pub fn rewrite_table_name_in_formula(formula: &str, old_name: &str, new_name: &str) -> String {
    if old_name.is_empty()
        || crate::workbook::excel_names_eq_ignore_case(old_name, new_name)
        || !formula.contains('[')
    {
        return formula.to_string();
    }
    let bytes = formula.as_bytes();
    let mut out = String::with_capacity(formula.len() + 8);
    let mut i = 0usize;
    let is_ident = |ch: char| ch.is_alphanumeric() || matches!(ch, '_' | '.' | '\\');

    while i < bytes.len() {
        if bytes[i] == b'"' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'"' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'"' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += 1;
            }
            out.push_str(&formula[start..i]);
            continue;
        }
        if bytes[i] == b'\'' {
            let start = i;
            i += 1;
            while i < bytes.len() {
                if bytes[i] == b'\'' {
                    i += 1;
                    if i < bytes.len() && bytes[i] == b'\'' {
                        i += 1;
                        continue;
                    }
                    break;
                }
                i += 1;
            }
            out.push_str(&formula[start..i]);
            continue;
        }
        let ch = formula[i..].chars().next().unwrap_or(' ');
        if is_ident(ch) {
            let start = i;
            while i < bytes.len() {
                let c = formula[i..].chars().next().unwrap_or(' ');
                if is_ident(c) {
                    i += c.len_utf8();
                } else {
                    break;
                }
            }
            let ident = &formula[start..i];
            if i < bytes.len()
                && bytes[i] == b'['
                && crate::workbook::excel_names_eq_ignore_case(ident, old_name)
            {
                out.push_str(new_name);
            } else {
                out.push_str(ident);
            }
            continue;
        }
        out.push(ch);
        i += ch.len_utf8();
    }
    out
}
