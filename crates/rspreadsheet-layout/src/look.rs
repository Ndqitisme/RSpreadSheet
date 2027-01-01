//! Render-only cell look overrides (`CellLook` & `CellLookProvider`, port of ReoGrid `ICellLookProvider.cs`)
//! and fast zero-mutation evaluator for worksheet `ConditionalFormatRule`s (`ColorScale`, `DataBar`,
//! `IconSet`, and highlights by value, rank or formula).

use std::cell::{Ref, RefCell};
use std::cmp::Ordering;
use std::collections::{HashMap, HashSet};
use std::rc::Rc;

use rspreadsheet_locale::{
    civil_from_days,
    excel_float_cmp, excel_float_eq, ymd_to_serial, NumberCulture,
};
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    excel_names_eq_ignore_case, format_a1, parse_a1_cell, resolve_stable_range, rule_base_cell,
    unquote_sheet_name, CellBorders, CellValue, CfValueObject, ComparisonOperator,
    ConditionalFormatKind, ConditionalFormatRule, DateUnit, DxfStyle, FilterPeriod, IconSetKind,
    SheetId, SheetStore, TimePeriod, VisualRect, Workbook,
};

use crate::ink_map::{pack_argb, unpack_argb};

/// Bitflags representing additive font styles applied by a [`CellLook`] (`CellLook.AddStyles` in C#).
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub struct AddedFontStyles(pub u8);

impl AddedFontStyles {
    pub const NONE: Self = Self(0);
    pub const BOLD: u8 = 1 << 0;
    pub const ITALIC: u8 = 1 << 1;
    pub const UNDERLINE: u8 = 1 << 2;
    pub const STRIKE: u8 = 1 << 3;

    #[inline]
    pub const fn new(bold: bool, italic: bool, underline: bool, strike: bool) -> Self {
        let mut bits = 0u8;
        if bold {
            bits |= Self::BOLD;
        }
        if italic {
            bits |= Self::ITALIC;
        }
        if underline {
            bits |= Self::UNDERLINE;
        }
        if strike {
            bits |= Self::STRIKE;
        }
        Self(bits)
    }

    #[inline]
    pub const fn bold(self) -> bool {
        (self.0 & Self::BOLD) != 0
    }

    #[inline]
    pub const fn italic(self) -> bool {
        (self.0 & Self::ITALIC) != 0
    }

    #[inline]
    pub const fn underline(self) -> bool {
        (self.0 & Self::UNDERLINE) != 0
    }

    #[inline]
    pub const fn strike(self) -> bool {
        (self.0 & Self::STRIKE) != 0
    }

    #[inline]
    pub const fn union(self, other: Self) -> Self {
        Self(self.0 | other.0)
    }
}

/// Render-only in-cell Data Bar decoration produced by conditional formatting.
#[derive(Clone, Copy, PartialEq, Debug, Default)]
pub struct DataBarLook {
    /// Normalized fill width ratio in `[0.0, 1.0]`.
    pub ratio: f32,
    /// Normalized zero-axis baseline position in `[0.0, 1.0]` within the cell's usable bar track
    /// (`0.0` = left edge for non-negative ranges, `1.0` = right edge for all-negative ranges,
    /// `|lo| / (hi - lo)` for mixed negative/positive ranges).
    pub axis_pos: f32,
    /// Bar fill color (`0xAARRGGBB`).
    pub fill_argb: u32,
    /// Optional bar border color (`0xAARRGGBB`).
    pub border_argb: Option<u32>,
    /// `true` when representing a negative value below the zero baseline.
    pub is_negative: bool,
}

/// Render-only Icon Set badge indicator produced by conditional formatting.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct IconSetBadge {
    pub kind: IconSetKind,
    /// Zero-based icon index within `kind` (`0..3`, `0..4`, or `0..5`).
    pub icon_index: u8,
}

/// Stack-allocated (`Copy`, 0 heap allocations) render-only appearance override for one cell.
///
/// Mirrors `unvell.ReoGrid.Rendering.CellLook` (`ICellLookProvider.cs`):
/// - `back_argb`: replaces the cell's fill color when alpha `> 0`.
/// - `text_argb`: replaces the cell's foreground ink when alpha `> 0`.
/// - `add_styles`: additive font flags OR'ed onto the cell's base style.
/// - `borders`: optional differential border overrides.
/// - `has_decoration`: `true` when `data_bar` or `icon` should be painted over background and under text.
/// - `text_indent_left_px`: pixels at 100% zoom reserved on the cell's left for an icon badge.
/// - `hide_text`: hides the cell's formatted value string (e.g. `show_value == false` DataBar/IconSet).
#[derive(Clone, Copy, PartialEq, Debug, Default)]
pub struct CellLook {
    pub back_argb: u32,
    pub text_argb: u32,
    pub add_styles: AddedFontStyles,
    pub borders: Option<CellBorders>,
    pub has_decoration: bool,
    pub text_indent_left_px: f32,
    pub hide_text: bool,
    pub data_bar: Option<DataBarLook>,
    pub icon: Option<IconSetBadge>,
}

impl CellLook {
    /// Width in logical pixels reserved on the left of a cell when an [`IconSetBadge`] is shown.
    pub const DEFAULT_ICON_INDENT_PX: f32 = 20.0;

    #[inline]
    pub const fn has_back_override(&self) -> bool {
        (self.back_argb >> 24) > 0
    }

    #[inline]
    pub const fn has_text_override(&self) -> bool {
        (self.text_argb >> 24) > 0
    }

    /// Layers a lower-priority [`CellLook`] underneath `self` without overwriting higher-priority overrides.
    pub fn merge_lower_priority(&mut self, lower: &Self) {
        if !self.has_back_override() && lower.has_back_override() {
            self.back_argb = lower.back_argb;
        }
        if !self.has_text_override() && lower.has_text_override() {
            self.text_argb = lower.text_argb;
        }
        self.add_styles = self.add_styles.union(lower.add_styles);
        match (&mut self.borders, lower.borders) {
            (Some(hi), Some(lo)) => {
                if hi.top.is_none() && !lo.top.is_none() {
                    hi.top = lo.top;
                }
                if hi.right.is_none() && !lo.right.is_none() {
                    hi.right = lo.right;
                }
                if hi.bottom.is_none() && !lo.bottom.is_none() {
                    hi.bottom = lo.bottom;
                }
                if hi.left.is_none() && !lo.left.is_none() {
                    hi.left = lo.left;
                }
            }
            (None, Some(lo)) => {
                self.borders = Some(lo);
            }
            _ => {}
        }
        if self.data_bar.is_none() && lower.data_bar.is_some() {
            self.data_bar = lower.data_bar;
            self.has_decoration = true;
        }
        if self.icon.is_none() && lower.icon.is_some() {
            self.icon = lower.icon;
            self.has_decoration = true;
            if lower.text_indent_left_px > self.text_indent_left_px {
                self.text_indent_left_px = lower.text_indent_left_px;
            }
        }
        if lower.has_decoration {
            self.has_decoration = true;
        }
        if lower.text_indent_left_px > self.text_indent_left_px {
            self.text_indent_left_px = lower.text_indent_left_px;
        }
        if lower.hide_text {
            self.hide_text = true;
        }
    }
}

/// View-only cell look provider trait (port of ReoGrid `ICellLookProvider`).
///
/// Called per visible cell (for merged regions: the merge's top-left anchor `(visual_row, visual_col)`).
/// Implementations must be pure and never mutate stored cell styles, values, or undo history.
pub trait CellLookProvider {
    fn try_get_look(&self, visual_row: u32, visual_col: u32) -> Option<CellLook>;
}

/// Value a rule compares a cell with, or that its formula gives.
#[derive(Clone, Debug)]
pub enum RuleValue {
    Empty,
    Number(f64),
    Bool(bool),
    Text(String),
    /// An error, which no rule matches.
    Invalid,
}

impl RuleValue {
    fn is_true(&self) -> bool {
        match *self {
            Self::Bool(b) => b,
            Self::Number(n) => n != 0.0,
            _ => false,
        }
    }
}

/// Evaluates the formulas of rules. Implemented where the formula engine is available.
pub trait RuleFormulas {
    /// Value of `formula`, written for the cell `base` of `sheet`, at the cell `at`.
    fn evaluate(
        &self,
        sheet: SheetId,
        formula: &str,
        base: (u32, u32),
        at: (u32, u32),
    ) -> RuleValue;

    /// Returns the display formula text (starting with `=`) for `formula_id`, used when
    /// `SheetStore::show_formulas` is enabled.
    fn formula_display(&self, _formula_id: rspreadsheet_model::FormulaId) -> Option<String> {
        None
    }
}

/// Sheet, position of the rule, nth formula of the rule, and cell.
type FormulaAt = (SheetId, usize, u8, u32, u32);

/// Formula results kept between frames: far more than a screen shows.
const MAX_CACHED_VALUES: usize = 100_000;

/// What the rules of a workbook worked out about its cells. Invalidate affected sheets when cells or rules change.
#[derive(Default)]
pub struct RuleCache {
    prepared: RefCell<HashMap<SheetId, Rc<Vec<PreparedCfRule>>>>,
    values: RefCell<HashMap<FormulaAt, RuleValue>>,
    /// Sheets whose conditional format rules contain cross-sheet (`!`), volatile (`NOW`/`TODAY`/`RAND*`/
    /// `INDIRECT`/`OFFSET`/`INFO`/`CELL`), or workbook defined-name formulas and must be invalidated
    /// whenever any other sheet or clock changes.
    cross_or_volatile: RefCell<HashSet<SheetId>>,
}

impl RuleCache {
    /// Drops all cached conditional formatting state across every sheet.
    pub fn clear(&self) {
        self.prepared.borrow_mut().clear();
        self.values.borrow_mut().clear();
        self.cross_or_volatile.borrow_mut().clear();
    }

    /// Drops cached conditional formatting state for `sheet` (plus any sheet with cross-sheet or
    /// volatile CF rules), keeping independent sheets warm.
    pub fn invalidate_sheet(&self, sheet: SheetId) {
        self.invalidate_sheets(std::iter::once(sheet));
    }

    /// Drops cached conditional formatting state for all sheets in `sheets` (plus any sheet with
    /// cross-sheet or volatile CF rules).
    pub fn invalidate_sheets<I: IntoIterator<Item = SheetId>>(&self, sheets: I) {
        let mut prepared = self.prepared.borrow_mut();
        let mut values = self.values.borrow_mut();
        if prepared.is_empty() && values.is_empty() {
            return;
        }
        let mut doomed: HashSet<SheetId> = sheets.into_iter().collect();
        if doomed.is_empty() {
            return;
        }
        {
            let cv = self.cross_or_volatile.borrow();
            doomed.extend(cv.iter().copied());
        }
        let mut removed_any = false;
        for &sid in &doomed {
            if prepared.remove(&sid).is_some() {
                removed_any = true;
            }
        }
        if !doomed.is_empty() {
            let mut cv = self.cross_or_volatile.borrow_mut();
            for &sid in &doomed {
                cv.remove(&sid);
            }
        }
        if !values.is_empty() && (removed_any || values.keys().any(|k| doomed.contains(&k.0))) {
            values.retain(|k, _| !doomed.contains(&k.0));
        }
    }

    /// Drops cached conditional formatting state only for sheets containing volatile/cross-sheet
    /// formulas (e.g. `TODAY()`, `NOW()`, `RAND()`), leaving static sheets cached across clock ticks.
    pub fn invalidate_volatile(&self) {
        let cv_sheets: Vec<SheetId> = self.cross_or_volatile.borrow().iter().copied().collect();
        if !cv_sheets.is_empty() {
            self.invalidate_sheets(cv_sheets);
        }
    }

    #[cfg(test)]
    fn is_sheet_cached(&self, sheet: SheetId) -> bool {
        self.prepared.borrow().contains_key(&sheet)
    }
}

fn formula_is_cross_sheet_or_volatile(formula: &str, has_defined_names: bool) -> bool {
    if formula.contains('!') || has_defined_names {
        return true;
    }
    let upper = formula.to_ascii_uppercase();
    for kw in [
        "NOW(",
        "TODAY(",
        "RAND(",
        "RANDBETWEEN(",
        "RANDARRAY(",
        "INDIRECT(",
        "OFFSET(",
        "INFO(",
        "CELL(",
    ] {
        if upper.contains(kw) {
            return true;
        }
    }
    false
}

fn rules_are_cross_sheet_or_volatile(wb: &Workbook, rules: &[PreparedCfRule]) -> bool {
    let has_names = !wb.defined_names.is_empty();
    for rule in rules {
        match &rule.kind {
            PreparedRuleKind::Formula { formula, .. } => {
                if formula_is_cross_sheet_or_volatile(formula, has_names) {
                    return true;
                }
            }
            PreparedRuleKind::CellValue { op1, op2, .. } => {
                if let Operand::Formula(f) = op1 {
                    if formula_is_cross_sheet_or_volatile(f, has_names) {
                        return true;
                    }
                }
                if let Some(Operand::Formula(f)) = op2 {
                    if formula_is_cross_sheet_or_volatile(f, has_names) {
                        return true;
                    }
                }
            }
            _ => {}
        }
    }
    false
}

/// Lets rules use formulas and keep their results between frames.
#[derive(Clone, Copy)]
pub struct RuleContext<'a> {
    pub formulas: &'a dyn RuleFormulas,
    pub cache: &'a RuleCache,
    pub clock_unix_ms: Option<f64>,
    pub tz_offset_minutes: i32,
}

/// A value that is the same for every cell of a rule, or a formula to evaluate at each.
#[derive(Clone, Debug)]
enum Operand {
    Fixed(RuleValue),
    Formula(String),
}

/// Cell value as compared by the duplicate rule.
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
enum ValueKey {
    Number(u64),
    Bool(bool),
    Text(String),
}

impl ValueKey {
    fn new(wb: &Workbook, value: &CellValue) -> Option<Self> {
        match *value {
            // Adding zero makes one key of 0 and -0.
            CellValue::Number(n) => Some(Self::Number((n + 0.0).to_bits())),
            CellValue::Bool(b) => Some(Self::Bool(b)),
            CellValue::Text(id) => Some(Self::Text(wb.strings.get(id).to_lowercase())),
            CellValue::Empty | CellValue::Error(_) => None,
        }
    }
}

#[derive(Clone, Debug)]
enum PreparedRuleKind {
    CellValue {
        operator: ComparisonOperator,
        op1: Operand,
        op2: Option<Operand>,
        dxf: DxfStyle,
    },
    Formula {
        formula: String,
        dxf: DxfStyle,
    },
    /// Closed integer Excel serial day window `[min_day, max_day]` for [`ConditionalFormatKind::TimePeriod`].
    TimePeriod {
        min_day: i64,
        max_day: i64,
        dxf: DxfStyle,
    },
    Duplicates {
        repeated: HashSet<ValueKey>,
        unique: bool,
        dxf: DxfStyle,
    },
    /// Numbers on one side of `limit`: the top or bottom ranks, above or below the average.
    Limit {
        limit: f64,
        below: bool,
        or_equal: bool,
        dxf: DxfStyle,
    },
    ColorScale2 {
        min_val: f64,
        min_argb: u32,
        max_val: f64,
        max_argb: u32,
    },
    ColorScale3 {
        min_val: f64,
        min_argb: u32,
        mid_val: f64,
        mid_argb: u32,
        max_val: f64,
        max_argb: u32,
    },
    DataBar {
        min_val: f64,
        max_val: f64,
        fill_argb: u32,
        border_argb: Option<u32>,
        negative_fill_argb: Option<u32>,
        show_value: bool,
    },
    IconSet {
        kind: IconSetKind,
        /// Thresholds in ascending order `(cutoff_value, inclusive_gte)` for icons `1..count`.
        thresholds: Vec<(f64, bool)>,
        icon_count: u8,
        reverse: bool,
        show_value: bool,
    },
}

#[derive(Clone, Debug)]
struct PreparedCfRule {
    rects: Vec<VisualRect>,
    /// Cell the formulas of the rule are written for.
    base: (u32, u32),
    stop_if_true: bool,
    kind: PreparedRuleKind,
}

/// Rows that share one list of the rules near them.
const RULE_BAND_ROWS: u32 = 64;

/// Precomputed per-frame evaluator for built-in [`ConditionalFormatRule`]s on a worksheet.
///
/// Pre-aggregates range min/max/percentiles once in `O(populated_cells_in_rules)` on construction,
/// enabling `O(matching_rules)` zero-allocation [`CellLookProvider::try_get_look`] queries per visible cell.
pub struct SheetConditionalLookEvaluator<'a> {
    wb: &'a Workbook,
    sheet: &'a SheetStore,
    rules: Rc<Vec<PreparedCfRule>>,
    /// The last band of rows asked about and the rules that touch it, in priority order. Cells are
    /// asked about row by row, and a sheet can have a rule for each of its rows.
    near: RefCell<Option<(u32, Vec<usize>)>>,
    context: Option<RuleContext<'a>>,
}

fn cfvo_is_cross_sheet_or_volatile(cfvo: &CfValueObject, has_defined_names: bool) -> bool {
    match cfvo {
        CfValueObject::Formula(expr) => formula_is_cross_sheet_or_volatile(expr, has_defined_names),
        _ => false,
    }
}

impl<'a> SheetConditionalLookEvaluator<'a> {
    /// Builds a frame-scoped conditional formatting evaluator without mutating `wb` or `sheet`.
    /// Rules that need a formula evaluated apply only when there is a `context`.
    pub fn new(wb: &'a Workbook, sheet: &'a SheetStore, context: Option<RuleContext<'a>>) -> Self {
        let rules = match context {
            _ if sheet.conditional_formats.is_empty() => Rc::default(),
            Some(context) => {
                let mut prepared = context.cache.prepared.borrow_mut();
                if let Some(existing) = prepared.get(&sheet.id) {
                    Rc::clone(existing)
                } else {
                    let built = prepare_rules(
                        wb,
                        sheet,
                        Some(context.formulas),
                        context.clock_unix_ms,
                        context.tz_offset_minutes,
                    );
                    let has_names = !wb.defined_names.is_empty();
                    let is_cv = rules_are_cross_sheet_or_volatile(wb, &built)
                        || sheet.conditional_formats.iter().any(|r| match &r.kind {
                            ConditionalFormatKind::TimePeriod { .. } => true,
                            ConditionalFormatKind::Formula { formula, .. } => {
                                formula_is_cross_sheet_or_volatile(formula, has_names)
                            }
                            ConditionalFormatKind::CellValue {
                                formula1, formula2, ..
                            } => {
                                formula_is_cross_sheet_or_volatile(formula1, has_names)
                                    || formula2.as_deref().is_some_and(|f| {
                                        formula_is_cross_sheet_or_volatile(f, has_names)
                                    })
                            }
                            ConditionalFormatKind::ColorScale { min, mid, max } => {
                                cfvo_is_cross_sheet_or_volatile(&min.0, has_names)
                                    || mid.as_ref().is_some_and(|m| {
                                        cfvo_is_cross_sheet_or_volatile(&m.0, has_names)
                                    })
                                    || cfvo_is_cross_sheet_or_volatile(&max.0, has_names)
                            }
                            ConditionalFormatKind::DataBar { min, max, .. } => {
                                cfvo_is_cross_sheet_or_volatile(min, has_names)
                                    || cfvo_is_cross_sheet_or_volatile(max, has_names)
                            }
                            ConditionalFormatKind::IconSet { thresholds, .. } => thresholds
                                .iter()
                                .any(|(t, _)| cfvo_is_cross_sheet_or_volatile(t, has_names)),
                            _ => false,
                        });
                    if is_cv {
                        context.cache.cross_or_volatile.borrow_mut().insert(sheet.id);
                    }
                    let rc = Rc::new(built);
                    prepared.insert(sheet.id, Rc::clone(&rc));
                    rc
                }
            }
            None => Rc::new(prepare_rules(wb, sheet, None, None, 0)),
        };
        Self {
            wb,
            sheet,
            rules,
            near: RefCell::new(None),
            context,
        }
    }

    /// The rules that touch the band of rows around `visual_row`.
    fn rules_near(&self, visual_row: u32) -> Ref<'_, [usize]> {
        let band = visual_row / RULE_BAND_ROWS;
        if self.near.borrow().as_ref().map(|(at, _)| *at) != Some(band) {
            let touches = |r: &VisualRect| {
                (r.top_row / RULE_BAND_ROWS..=r.bottom_row / RULE_BAND_ROWS).contains(&band)
            };
            let near = (0..self.rules.len())
                .filter(|&i| self.rules[i].rects.iter().any(touches))
                .collect();
            *self.near.borrow_mut() = Some((band, near));
        }
        Ref::map(self.near.borrow(), |near| {
            near.as_ref().map_or(&[][..], |(_, rules)| rules)
        })
    }

    /// Value of the `nth` formula of rule `index` at a cell.
    fn formula_value(&self, index: usize, nth: u8, formula: &str, at: (u32, u32)) -> RuleValue {
        let Some(context) = self.context else {
            return RuleValue::Invalid;
        };
        let key = (self.sheet.id, index, nth, at.0, at.1);
        if let Some(value) = context.cache.values.borrow().get(&key) {
            return value.clone();
        }
        let base = self.rules[index].base;
        let value = context.formulas.evaluate(self.sheet.id, formula, base, at);
        let mut values = context.cache.values.borrow_mut();
        if values.len() >= MAX_CACHED_VALUES {
            values.clear();
        }
        values.insert(key, value.clone());
        value
    }

    fn highlights(&self, index: usize, at: (u32, u32), cell: &CellValue) -> Option<&DxfStyle> {
        let (matches, dxf) = match &self.rules[index].kind {
            PreparedRuleKind::CellValue {
                operator,
                op1,
                op2,
                dxf,
            } => {
                let value = |nth, operand: &Operand| match operand {
                    Operand::Fixed(value) => value.clone(),
                    Operand::Formula(formula) => self.formula_value(index, nth, formula, at),
                };
                let (op1, op2) = (value(0, op1), op2.as_ref().map(|op2| value(1, op2)));
                let matches = matches_comparison(self.wb, cell, *operator, &op1, op2.as_ref());
                (matches, dxf)
            }
            PreparedRuleKind::Formula { formula, dxf } => {
                (self.formula_value(index, 0, formula, at).is_true(), dxf)
            }
            PreparedRuleKind::TimePeriod {
                min_day,
                max_day,
                dxf,
            } => {
                let matches = match *cell {
                    CellValue::Number(n) if n.is_finite() && (0.0..=2_958_466.0).contains(&n) => {
                        let day = n.floor() as i64;
                        (*min_day..=*max_day).contains(&day)
                    }
                    _ => false,
                };
                (matches, dxf)
            }
            PreparedRuleKind::Duplicates {
                repeated,
                unique,
                dxf,
            } => {
                let key = ValueKey::new(self.wb, cell);
                (
                    key.is_some_and(|key| repeated.contains(&key) != *unique),
                    dxf,
                )
            }
            PreparedRuleKind::Limit {
                limit,
                below,
                or_equal,
                dxf,
            } => {
                let side = if *below {
                    Ordering::Less
                } else {
                    Ordering::Greater
                };
                let matches = match cell {
                    CellValue::Number(n) => match excel_float_cmp(*n, *limit) {
                        Ordering::Equal => *or_equal,
                        found => found == side,
                    },
                    _ => false,
                };
                (matches, dxf)
            }
            _ => return None,
        };
        matches.then_some(dxf)
    }

    #[inline]
    pub fn is_empty(&self) -> bool {
        self.rules.is_empty()
    }

    /// Fast-path conditional look evaluation reusing an already-fetched [`CellValue`] so callers
    /// (such as `FrameEncoder`) avoid a duplicate `SheetStore::get_value_at` lookup per visible cell.
    #[inline]
    pub fn try_get_look_with_value(
        &self,
        visual_row: u32,
        visual_col: u32,
        cell_val: &CellValue,
    ) -> Option<CellLook> {
        if self.rules.is_empty() {
            return None;
        }
        let mut acc: Option<CellLook> = None;

        for &index in self.rules_near(visual_row).iter() {
            let rule = &self.rules[index];
            if !rule
                .rects
                .iter()
                .any(|r| r.contains(visual_row, visual_col))
            {
                continue;
            }
            let highlight = self.highlights(index, (visual_row, visual_col), cell_val);
            let Some(step_look) = highlight
                .map(dxf_to_cell_look)
                .or_else(|| evaluate_scale(cell_val, &rule.kind))
            else {
                continue;
            };
            match &mut acc {
                Some(existing) => existing.merge_lower_priority(&step_look),
                None => acc = Some(step_look),
            }
            if rule.stop_if_true {
                break;
            }
        }

        acc
    }
}

fn prepare_rules(
    wb: &Workbook,
    sheet: &SheetStore,
    formulas: Option<&dyn RuleFormulas>,
    clock_unix_ms: Option<f64>,
    tz_offset_minutes: i32,
) -> Vec<PreparedCfRule> {
    // The lowest OpenXML priority wins; tie-break deterministically by RuleId across CRDT peers.
    let mut ordered: Vec<&ConditionalFormatRule> = sheet.conditional_formats.iter().collect();
    ordered.compact_sort_by_key(|rule| (rule.priority, rule.id.0));
    ordered
        .into_iter()
        .filter_map(|rule| {
            let rects: Vec<VisualRect> = rule
                .ranges
                .iter()
                .filter_map(|sr| resolve_stable_range(sr, &sheet.rows, &sheet.cols))
                .collect();
            let base = rule_base_cell(&rule.ranges, sheet)?;
            let source = RuleSource {
                wb,
                sheet,
                rects: &rects,
                base,
                formulas,
                clock_unix_ms,
                tz_offset_minutes,
            };
            let kind = prepare_rule_kind(&source, &rule.kind)?;
            Some(PreparedCfRule {
                rects,
                base,
                stop_if_true: rule.stop_if_true,
                kind,
            })
        })
        .collect()
}

impl CellLookProvider for SheetConditionalLookEvaluator<'_> {
    fn try_get_look(&self, visual_row: u32, visual_col: u32) -> Option<CellLook> {
        if self.rules.is_empty() {
            return None;
        }
        let cell_val = self.sheet.get_value_at(visual_row, visual_col);
        self.try_get_look_with_value(visual_row, visual_col, &cell_val)
    }
}

/// What a rule is prepared from.
struct RuleSource<'a> {
    wb: &'a Workbook,
    sheet: &'a SheetStore,
    rects: &'a [VisualRect],
    base: (u32, u32),
    formulas: Option<&'a dyn RuleFormulas>,
    clock_unix_ms: Option<f64>,
    tz_offset_minutes: i32,
}

impl RuleSource<'_> {
    /// Calls `f` with every cell value, once even where the ranges overlap.
    fn for_each_value(&self, mut f: impl FnMut(&CellValue)) {
        for (nth, &rect) in self.rects.iter().enumerate() {
            self.sheet
                .for_each_cell_in_visual_rect(rect, |row, col, _, _, view| {
                    if !self.rects[..nth].iter().any(|r| r.contains(row, col)) {
                        f(&view.value);
                    }
                });
        }
    }

    fn operand(&self, formula: &str) -> Operand {
        match literal_operand(formula) {
            Some(value) => Operand::Fixed(value),
            None if self.formulas.is_some() => Operand::Formula(formula.to_string()),
            None => Operand::Fixed(reference_operand(self.wb, self.sheet, formula)),
        }
    }

    /// Value of a formula that is the same for the whole rule.
    fn value(&self, formula: &str) -> RuleValue {
        match (self.operand(formula), self.formulas) {
            (Operand::Fixed(value), _) => value,
            (Operand::Formula(formula), Some(formulas)) => {
                formulas.evaluate(self.sheet.id, &formula, self.base, self.base)
            }
            _ => RuleValue::Invalid,
        }
    }
}

struct RangeNumericStats {
    min: f64,
    max: f64,
    sorted: Vec<f64>,
}

impl RangeNumericStats {
    fn collect(source: &RuleSource<'_>, need_sorted: bool) -> Option<Self> {
        let mut min = f64::INFINITY;
        let mut max = f64::NEG_INFINITY;
        let mut count = 0usize;
        let mut sorted = Vec::new();

        source.for_each_value(|value| {
            if let CellValue::Number(n) = *value {
                if n.is_finite() {
                    min = min.min(n);
                    max = max.max(n);
                    count += 1;
                    if need_sorted {
                        sorted.push(n);
                    }
                }
            }
        });

        if count == 0 {
            return None;
        }
        if need_sorted {
            sorted.compact_sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
        }
        Some(Self { min, max, sorted })
    }

    fn percentile_inc(&self, p_0_to_100: f64) -> Option<f64> {
        if !p_0_to_100.is_finite() {
            return None;
        }
        if self.sorted.is_empty() {
            return Some(self.min);
        }
        if self.sorted.len() == 1 {
            return Some(self.sorted[0]);
        }
        let frac = (p_0_to_100.clamp(0.0, 100.0)) / 100.0;
        let pos = frac * ((self.sorted.len() - 1) as f64);
        let lo = pos.floor() as usize;
        let hi = pos.ceil() as usize;
        let val = if lo == hi || hi >= self.sorted.len() {
            self.sorted[lo.min(self.sorted.len() - 1)]
        } else {
            let t = pos - (lo as f64);
            self.sorted[lo] + (self.sorted[hi] - self.sorted[lo]) * t
        };
        Some(val)
    }

    fn resolve_cfvo(
        &self,
        source: &RuleSource<'_>,
        cfvo: &CfValueObject,
        default_bound: f64,
    ) -> f64 {
        let resolved = match cfvo {
            CfValueObject::Min => self.min,
            CfValueObject::Max => self.max,
            CfValueObject::Number(v) => {
                if v.is_finite() {
                    *v
                } else {
                    default_bound
                }
            }
            CfValueObject::Percent(p) => {
                if p.is_finite() {
                    let t = (p.clamp(0.0, 100.0)) / 100.0;
                    self.min + t * (self.max - self.min)
                } else {
                    default_bound
                }
            }
            CfValueObject::Percentile(p) => self.percentile_inc(*p).unwrap_or(default_bound),
            CfValueObject::Formula(expr) => match source.value(expr) {
                RuleValue::Number(n) if n.is_finite() => n,
                _ => default_bound,
            },
        };
        if resolved.is_finite() {
            resolved
        } else {
            default_bound
        }
    }
}

fn cfvo_needs_percentile(cfvo: &CfValueObject) -> bool {
    matches!(cfvo, CfValueObject::Percentile(_))
}

fn icon_set_count(kind: IconSetKind) -> u8 {
    match kind {
        IconSetKind::Arrows3
        | IconSetKind::TrafficLights3
        | IconSetKind::Flags3
        | IconSetKind::Symbols3 => 3,
        IconSetKind::Arrows4 | IconSetKind::Ratings4 | IconSetKind::TrafficLights4 => 4,
        IconSetKind::Arrows5 | IconSetKind::Quarters5 | IconSetKind::Ratings5 => 5,
    }
}

fn prepare_rule_kind(
    source: &RuleSource<'_>,
    kind: &ConditionalFormatKind,
) -> Option<PreparedRuleKind> {
    match kind {
        ConditionalFormatKind::CellValue {
            operator,
            formula1,
            formula2,
            style,
        } => Some(PreparedRuleKind::CellValue {
            operator: *operator,
            op1: source.operand(formula1),
            op2: formula2.as_deref().map(|f2| source.operand(f2)),
            dxf: style.clone(),
        }),
        ConditionalFormatKind::TimePeriod { period, style } => {
            let date1904 = source.wb.date_system_1904;
            let today = Today::new(source.clock_unix_ms, source.tz_offset_minutes, date1904)?;
            let (min_day, max_day) = today.time_period(*period)?;
            Some(PreparedRuleKind::TimePeriod {
                min_day,
                max_day,
                dxf: style.clone(),
            })
        }
        ConditionalFormatKind::Formula { style, .. }
        | ConditionalFormatKind::Text { style, .. }
        | ConditionalFormatKind::Blanks { style, .. }
        | ConditionalFormatKind::Errors { style, .. } => {
            source.formulas?;
            let (row, col) = source.base;
            Some(PreparedRuleKind::Formula {
                formula: kind.cell_formula(&format_a1(row, col, false, false))?,
                dxf: style.clone(),
            })
        }
        ConditionalFormatKind::Duplicates { unique, style } => {
            let (mut seen, mut repeated) = (HashSet::new(), HashSet::new());
            source.for_each_value(|value| {
                if let Some(key) = ValueKey::new(source.wb, value) {
                    if let Some(key) = seen.replace(key) {
                        repeated.insert(key);
                    }
                }
            });
            Some(PreparedRuleKind::Duplicates {
                repeated,
                unique: *unique,
                dxf: style.clone(),
            })
        }
        ConditionalFormatKind::Top {
            rank,
            percent,
            bottom,
            style,
        } => {
            if *rank == 0 {
                return None;
            }
            let sorted = RangeNumericStats::collect(source, true)?.sorted;
            let count = if *percent {
                (sorted.len() as u64 * u64::from(*rank) / 100) as usize
            } else {
                *rank as usize
            };
            let count = count.clamp(1, sorted.len());
            Some(PreparedRuleKind::Limit {
                limit: sorted[if *bottom {
                    count - 1
                } else {
                    sorted.len() - count
                }],
                below: *bottom,
                or_equal: true,
                dxf: style.clone(),
            })
        }
        ConditionalFormatKind::Average {
            below,
            or_equal,
            std_dev,
            style,
        } => {
            let numbers = RangeNumericStats::collect(source, true)?.sorted;
            let count = numbers.len() as f64;
            let mean = numbers.iter().sum::<f64>() / count;
            let variance = numbers.iter().map(|n| (n - mean).powi(2)).sum::<f64>() / count;
            let distance = f64::from(*std_dev) * variance.sqrt();
            Some(PreparedRuleKind::Limit {
                limit: if *below {
                    mean - distance
                } else {
                    mean + distance
                },
                below: *below,
                or_equal: *or_equal,
                dxf: style.clone(),
            })
        }
        ConditionalFormatKind::ColorScale { min, mid, max } => {
            let need_sorted = cfvo_needs_percentile(&min.0)
                || mid.as_ref().is_some_and(|m| cfvo_needs_percentile(&m.0))
                || cfvo_needs_percentile(&max.0);
            let stats = RangeNumericStats::collect(source, need_sorted)?;
            let min_val = stats.resolve_cfvo(source, &min.0, stats.min);
            let max_val = stats.resolve_cfvo(source, &max.0, stats.max);
            if let Some((ref mid_vo, mid_argb)) = *mid {
                let default_mid = stats.min + 0.5 * (stats.max - stats.min);
                let mid_val = stats.resolve_cfvo(source, mid_vo, default_mid);
                Some(PreparedRuleKind::ColorScale3 {
                    min_val,
                    min_argb: opaque_if_alpha_zero(min.1),
                    mid_val,
                    mid_argb: opaque_if_alpha_zero(mid_argb),
                    max_val,
                    max_argb: opaque_if_alpha_zero(max.1),
                })
            } else {
                Some(PreparedRuleKind::ColorScale2 {
                    min_val,
                    min_argb: opaque_if_alpha_zero(min.1),
                    max_val,
                    max_argb: opaque_if_alpha_zero(max.1),
                })
            }
        }
        ConditionalFormatKind::DataBar {
            min,
            max,
            fill_argb,
            border_argb,
            negative_fill_argb,
            show_value,
        } => {
            let need_sorted = cfvo_needs_percentile(min) || cfvo_needs_percentile(max);
            let stats = RangeNumericStats::collect(source, need_sorted)?;
            let min_val = stats.resolve_cfvo(source, min, stats.min);
            let max_val = stats.resolve_cfvo(source, max, stats.max);
            Some(PreparedRuleKind::DataBar {
                min_val,
                max_val,
                fill_argb: opaque_if_alpha_zero(*fill_argb),
                border_argb: border_argb.map(opaque_if_alpha_zero),
                negative_fill_argb: negative_fill_argb.map(opaque_if_alpha_zero),
                show_value: *show_value,
            })
        }
        ConditionalFormatKind::IconSet {
            kind: icon_kind,
            thresholds,
            reverse,
            show_value,
        } => {
            let need_sorted = thresholds.iter().any(|(vo, _)| cfvo_needs_percentile(vo));
            let stats = RangeNumericStats::collect(source, need_sorted)?;
            let count = icon_set_count(*icon_kind);
            let resolved_thresholds: Vec<(f64, bool)> = if thresholds.is_empty() {
                // Default Excel equal-percent splits (`33%/67%`, `25%/50%/75%`, `20%/40%/60%/80%`).
                (1..count)
                    .map(|step| {
                        let pct = ((step as f64) * 100.0) / (count as f64);
                        let fallback = stats.min + (pct / 100.0) * (stats.max - stats.min);
                        (
                            stats.resolve_cfvo(source, &CfValueObject::Percent(pct), fallback),
                            true,
                        )
                    })
                    .collect()
            } else {
                // OpenXML `<cfvo>` in `<iconSet>` often includes `count` entries where index 0 is the
                // implicit lower bound (0%) and `1..count` are the `count - 1` active step cutoffs.
                let slice = if thresholds.len() >= count as usize {
                    &thresholds[thresholds.len() - ((count - 1) as usize)..]
                } else {
                    thresholds.as_slice()
                };
                slice
                    .iter()
                    .enumerate()
                    .map(|(step_idx, (vo, gte))| {
                        let frac = ((step_idx + 1) as f64) / (count.max(1) as f64);
                        let fallback = stats.min + frac * (stats.max - stats.min);
                        (stats.resolve_cfvo(source, vo, fallback), *gte)
                    })
                    .collect()
            };

            Some(PreparedRuleKind::IconSet {
                kind: *icon_kind,
                thresholds: resolved_thresholds,
                icon_count: count,
                reverse: *reverse,
                show_value: *show_value,
            })
        }
    }
}

#[cfg(not(target_arch = "wasm32"))]
fn default_platform_unix_ms() -> f64 {
    std::time::SystemTime::now()
        .duration_since(std::time::UNIX_EPOCH)
        .map(|d| d.as_secs_f64() * 1000.0)
        .unwrap_or(1_798_156_800_000.0)
}

#[cfg(target_arch = "wasm32")]
fn default_platform_unix_ms() -> f64 {
    1_798_156_800_000.0
}

/// The current date in the date system of a workbook, which periods such as "last week" start from.
pub struct Today {
    serial: i64,
    /// Months since year 0.
    month: i32,
    date1904: bool,
}

impl Today {
    /// Uses the clock and time zone of `TODAY()`.
    pub fn new(clock_unix_ms: Option<f64>, tz_offset_minutes: i32, date1904: bool) -> Option<Self> {
        let unix_ms = match clock_unix_ms {
            Some(ms) if ms.is_finite() => ms,
            _ => default_platform_unix_ms(),
        };
        let local_ms = unix_ms + (tz_offset_minutes as f64) * 60_000.0;
        if !local_ms.is_finite() {
            return None;
        }
        let total_secs = (local_ms / 1000.0).floor() as i64;
        let (y, m, d) = civil_from_days(total_secs.div_euclid(86_400));
        Some(Self {
            serial: ymd_to_serial(y, m, d, date1904)? as i64,
            month: y * 12 + m as i32 - 1,
            date1904,
        })
    }

    fn month_start(&self, month: i32) -> Option<i64> {
        let first = ymd_to_serial(month.div_euclid(12), month.rem_euclid(12) as u32 + 1, 1, self.date1904)?;
        Some(first as i64)
    }

    /// First day of the unit `offset` units from the current one, and the day after its last.
    fn span(&self, unit: DateUnit, offset: i32) -> Option<(i64, i64)> {
        let days = |first: i64, len: i64| {
            let first = first + i64::from(offset) * len;
            Some((first, first + len))
        };
        match unit {
            DateUnit::Day => days(self.serial, 1),
            DateUnit::Week => {
                let since_sunday = self.serial + if self.date1904 { 5 } else { -1 };
                days(self.serial - since_sunday.rem_euclid(7), 7)
            }
            DateUnit::Months(len) => {
                let first = self.month - self.month.rem_euclid(len) + offset * len;
                Some((self.month_start(first)?, self.month_start(first + len)?))
            }
        }
    }

    /// First day of `period` and the day after its last, as `<dynamicFilter>` stores them. The
    /// quarters and months of any year have no such days.
    pub fn filter_window(&self, period: FilterPeriod) -> Option<(f64, f64)> {
        let (first, end) = match period.relative() {
            Some((unit, offset)) => self.span(unit, offset)?,
            None if period == FilterPeriod::YEAR_TO_DATE => {
                (self.span(DateUnit::Months(12), 0)?.0, self.serial + 1)
            }
            None => return None,
        };
        Some((first as f64, end as f64))
    }

    /// First and last day of `period`.
    fn time_period(&self, period: TimePeriod) -> Option<(i64, i64)> {
        let (unit, offset) = match period {
            TimePeriod::Last7Days => return Some((self.serial - 6, self.serial)),
            TimePeriod::Yesterday => (DateUnit::Day, -1),
            TimePeriod::Today => (DateUnit::Day, 0),
            TimePeriod::Tomorrow => (DateUnit::Day, 1),
            TimePeriod::LastWeek => (DateUnit::Week, -1),
            TimePeriod::ThisWeek => (DateUnit::Week, 0),
            TimePeriod::NextWeek => (DateUnit::Week, 1),
            TimePeriod::LastMonth => (DateUnit::Months(1), -1),
            TimePeriod::ThisMonth => (DateUnit::Months(1), 0),
            TimePeriod::NextMonth => (DateUnit::Months(1), 1),
        };
        let (first, end) = self.span(unit, offset)?;
        Some((first, end - 1))
    }
}

#[inline]
const fn opaque_if_alpha_zero(argb: u32) -> u32 {
    if (argb >> 24) == 0 {
        0xFF00_0000 | argb
    } else {
        argb
    }
}

fn is_excel_error_literal(token: &str) -> bool {
    let t = token.trim();
    t.eq_ignore_ascii_case("#NULL!")
        || t.eq_ignore_ascii_case("#DIV/0!")
        || t.eq_ignore_ascii_case("#VALUE!")
        || t.eq_ignore_ascii_case("#REF!")
        || t.eq_ignore_ascii_case("#NAME?")
        || t.eq_ignore_ascii_case("#NUM!")
        || t.eq_ignore_ascii_case("#N/A")
        || t.eq_ignore_ascii_case("#SPILL!")
        || t.eq_ignore_ascii_case("#CALC!")
        || t.eq_ignore_ascii_case("#GETTING_DATA")
}

fn cell_value_to_operand(wb: &Workbook, val: CellValue) -> RuleValue {
    match val {
        CellValue::Empty => RuleValue::Empty,
        CellValue::Number(n) => {
            if n.is_finite() {
                RuleValue::Number(n)
            } else {
                RuleValue::Invalid
            }
        }
        CellValue::Bool(b) => RuleValue::Bool(b),
        CellValue::Text(sid) => RuleValue::Text(wb.strings.get(sid).to_string()),
        CellValue::Error(_) => RuleValue::Invalid,
    }
}

/// Value of an operand that is a constant; `None` when it depends on cells.
fn literal_operand(raw: &str) -> Option<RuleValue> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return Some(RuleValue::Empty);
    }

    let expr = trimmed.strip_prefix('=').map(str::trim).unwrap_or(trimmed);
    if expr.is_empty() {
        return Some(RuleValue::Invalid);
    }

    // Quoted string literal: `"Hoàn thành"` -> `Hoàn thành`
    if expr.len() >= 2 && expr.starts_with('"') && expr.ends_with('"') {
        let inner = &expr[1..expr.len() - 1];
        return Some(RuleValue::Text(inner.replace("\"\"", "\"")));
    }

    if expr.eq_ignore_ascii_case("TRUE") {
        return Some(RuleValue::Bool(true));
    }
    if expr.eq_ignore_ascii_case("FALSE") {
        return Some(RuleValue::Bool(false));
    }

    if is_excel_error_literal(expr) {
        return Some(RuleValue::Invalid);
    }

    // Standard invariant float (`1234.5`, `-10`) or pinned `vi-VN` number (`1.234,5`).
    // Guard against Rust `f64::from_str` accepting `"NaN"` / `"inf"` / `"infinity"`.
    if let Ok(n) = expr.parse::<f64>() {
        return Some(if n.is_finite() {
            RuleValue::Number(n)
        } else {
            RuleValue::Invalid
        });
    }
    if let Some((n, is_pct)) = NumberCulture::try_parse_pinned_input(expr) {
        let v = if is_pct { n / 100.0 } else { n };
        return Some(if v.is_finite() {
            RuleValue::Number(v)
        } else {
            RuleValue::Invalid
        });
    }
    None
}

/// Value of an operand that is a cell reference, for callers without a formula engine.
fn reference_operand(wb: &Workbook, sheet: &SheetStore, raw: &str) -> RuleValue {
    let trimmed = raw.trim();
    let has_leading_eq = trimmed.starts_with('=');
    let expr = trimmed.strip_prefix('=').map(str::trim).unwrap_or(trimmed);

    // Sheet-qualified cell/error reference (`'Kho hàng'!C3`, `Sheet2!A1`, `MissingSheet!A1`, `Sheet2!#REF!`).
    if let Some((raw_sheet, cell_part)) = split_sheet_bang(expr) {
        let rhs = cell_part.trim();
        if is_excel_error_literal(rhs) {
            return RuleValue::Invalid;
        }
        if has_leading_eq || parse_a1_cell(rhs).is_some() {
            let Some(clean_name) = unquote_sheet_name(raw_sheet) else {
                return RuleValue::Invalid;
            };
            let Some(target_sheet) = wb.sheet_by_name(&clean_name) else {
                return RuleValue::Invalid;
            };
            let Some((vr, vc, _, _)) = parse_a1_cell(rhs) else {
                return RuleValue::Invalid;
            };
            return cell_value_to_operand(wb, target_sheet.get_value_at(vr, vc));
        }
    }

    // Local direct cell reference (`A1`, `$B$2`).
    if let Some((vr, vc, _, _)) = parse_a1_cell(expr) {
        return cell_value_to_operand(wb, sheet.get_value_at(vr, vc));
    }

    // Any remaining `=...` formula expression that is not a literal or resolvable cell reference
    // must not degrade into a plain text string (which would falsely match `NotEqual`).
    if has_leading_eq {
        return RuleValue::Invalid;
    }

    RuleValue::Text(expr.to_string())
}

fn split_sheet_bang(token: &str) -> Option<(&str, &str)> {
    let mut in_quotes = false;
    for (idx, ch) in token.char_indices() {
        if ch == '\'' {
            in_quotes = !in_quotes;
        } else if ch == '!' && !in_quotes {
            return Some((&token[..idx], &token[idx + 1..]));
        }
    }
    None
}

/// Look given by a colour scale, data bar or icon set.
fn evaluate_scale(cell_val: &CellValue, kind: &PreparedRuleKind) -> Option<CellLook> {
    match kind {
        PreparedRuleKind::ColorScale2 {
            min_val,
            min_argb,
            max_val,
            max_argb,
        } => {
            let CellValue::Number(v) = *cell_val else {
                return None;
            };
            if !v.is_finite() {
                return None;
            }
            let t = normalize_ratio(v, *min_val, *max_val);
            let bg = lerp_argb(*min_argb, *max_argb, t);
            Some(CellLook {
                back_argb: bg,
                ..CellLook::default()
            })
        }
        PreparedRuleKind::ColorScale3 {
            min_val,
            min_argb,
            mid_val,
            mid_argb,
            max_val,
            max_argb,
        } => {
            let CellValue::Number(v) = *cell_val else {
                return None;
            };
            if !v.is_finite() {
                return None;
            }
            let bg = if v <= *mid_val {
                let t = normalize_ratio(v, *min_val, *mid_val);
                lerp_argb(*min_argb, *mid_argb, t)
            } else {
                let t = normalize_ratio(v, *mid_val, *max_val);
                lerp_argb(*mid_argb, *max_argb, t)
            };
            Some(CellLook {
                back_argb: bg,
                ..CellLook::default()
            })
        }
        PreparedRuleKind::DataBar {
            min_val,
            max_val,
            fill_argb,
            border_argb,
            negative_fill_argb,
            show_value,
        } => {
            let CellValue::Number(v) = *cell_val else {
                return None;
            };
            if !v.is_finite() {
                return None;
            }
            let (ratio, axis_pos, is_negative, bar_color) = if *min_val < 0.0 {
                let lo = min_val.min(0.0);
                let hi = max_val.max(0.0);
                let span = hi - lo;
                let zero_axis = if span > f64::EPSILON {
                    ((-lo) / span).clamp(0.0, 1.0) as f32
                } else {
                    0.0
                };
                if excel_float_eq(v, 0.0) {
                    (0.0, zero_axis, false, *fill_argb)
                } else {
                    let vc = v.clamp(lo, hi);
                    if vc < 0.0 {
                        let r = if span > f64::EPSILON {
                            ((-vc) / span).clamp(0.0, 1.0)
                        } else {
                            0.0
                        };
                        (
                            r as f32,
                            zero_axis,
                            true,
                            negative_fill_argb.unwrap_or(*fill_argb),
                        )
                    } else {
                        let r = if span > f64::EPSILON {
                            (vc / span).clamp(0.0, 1.0)
                        } else {
                            0.0
                        };
                        (r as f32, zero_axis, false, *fill_argb)
                    }
                }
            } else if excel_float_eq(v, 0.0) || v <= 0.0 {
                // Zero (including an all-zero column `min == max == 0.0`) or sub-zero value on a
                // non-negative DataBar range renders a 0-width bar on the left baseline.
                (0.0, 0.0, false, *fill_argb)
            } else {
                let r = normalize_ratio(v, *min_val, *max_val) as f32;
                (r, 0.0, false, *fill_argb)
            };

            Some(CellLook {
                has_decoration: true,
                hide_text: !*show_value,
                data_bar: Some(DataBarLook {
                    ratio,
                    axis_pos,
                    fill_argb: bar_color,
                    border_argb: *border_argb,
                    is_negative,
                }),
                ..CellLook::default()
            })
        }
        PreparedRuleKind::IconSet {
            kind: icon_kind,
            thresholds,
            icon_count,
            reverse,
            show_value,
        } => {
            let CellValue::Number(v) = *cell_val else {
                return None;
            };
            if !v.is_finite() {
                return None;
            }
            let mut idx: u8 = 0;
            for &(cutoff, gte) in thresholds {
                let passes = if gte {
                    excel_float_eq(v, cutoff) || v > cutoff
                } else {
                    !excel_float_eq(v, cutoff) && v > cutoff
                };
                if passes {
                    idx = idx.saturating_add(1);
                }
            }
            let clamped = idx.min(icon_count.saturating_sub(1));
            let final_idx = if *reverse {
                icon_count.saturating_sub(1).saturating_sub(clamped)
            } else {
                clamped
            };
            Some(CellLook {
                has_decoration: true,
                text_indent_left_px: CellLook::DEFAULT_ICON_INDENT_PX,
                hide_text: !*show_value,
                icon: Some(IconSetBadge {
                    kind: *icon_kind,
                    icon_index: final_idx,
                }),
                ..CellLook::default()
            })
        }
        _ => None,
    }
}

fn dxf_to_cell_look(dxf: &DxfStyle) -> CellLook {
    CellLook {
        back_argb: dxf.bg_argb.map_or(0, opaque_if_alpha_zero),
        text_argb: dxf.fg_argb.map_or(0, opaque_if_alpha_zero),
        add_styles: AddedFontStyles::new(
            dxf.bold == Some(true),
            dxf.italic == Some(true),
            dxf.underline.is_some_and(|u| u.is_underlined()),
            dxf.strike == Some(true),
        ),
        borders: dxf.borders,
        ..CellLook::default()
    }
}

#[inline]
fn normalize_ratio(v: f64, lo: f64, hi: f64) -> f64 {
    if !v.is_finite() || !lo.is_finite() || !hi.is_finite() {
        return 0.0;
    }
    if hi <= lo + f64::EPSILON {
        if v >= hi {
            1.0
        } else {
            0.0
        }
    } else {
        ((v - lo) / (hi - lo)).clamp(0.0, 1.0)
    }
}

/// Linearly interpolates two `0xAARRGGBB` colors at `t` in `[0.0, 1.0]`.
#[inline]
pub fn lerp_argb(c0: u32, c1: u32, t: f64) -> u32 {
    let t = if t.is_finite() {
        t.clamp(0.0, 1.0)
    } else {
        0.0
    };
    let (a0, r0, g0, b0) = unpack_argb(c0);
    let (a1, r1, g1, b1) = unpack_argb(c1);
    let lerp_u8 = |u: u8, v: u8| -> u8 {
        ((u as f64) + ((v as f64) - (u as f64)) * t)
            .round()
            .clamp(0.0, 255.0) as u8
    };
    pack_argb(
        lerp_u8(a0, a1),
        lerp_u8(r0, r1),
        lerp_u8(g0, g1),
        lerp_u8(b0, b1),
    )
}

/// Order of a cell and an operand in Excel: numbers, then text, then booleans; a blank counts as 0,
/// as empty text or as FALSE. `None` when either is an error.
fn compare_cell_to_operand(
    wb: &Workbook,
    cell: &CellValue,
    operand: &RuleValue,
) -> Option<Ordering> {
    let text_order = |a: &str, b: &str| {
        if excel_names_eq_ignore_case(a, b) {
            return Ordering::Equal;
        }
        let lower = |text: &str| {
            text.chars()
                .flat_map(char::to_lowercase)
                .collect::<Vec<_>>()
        };
        lower(a).cmp(&lower(b))
    };
    let text = |sid| wb.strings.get(sid);
    Some(match (cell, operand) {
        (CellValue::Error(_), _) | (_, RuleValue::Invalid) => return None,
        (CellValue::Empty, RuleValue::Empty) => Ordering::Equal,

        (CellValue::Number(a), RuleValue::Number(b)) => excel_float_cmp(*a, *b),
        (CellValue::Empty, RuleValue::Number(b)) => excel_float_cmp(0.0, *b),
        (CellValue::Number(a), RuleValue::Empty) => excel_float_cmp(*a, 0.0),

        (CellValue::Text(a), RuleValue::Text(b)) => text_order(text(*a), b),
        (CellValue::Empty, RuleValue::Text(b)) => text_order("", b),
        (CellValue::Text(a), RuleValue::Empty) => text_order(text(*a), ""),

        (CellValue::Bool(a), RuleValue::Bool(b)) => a.cmp(b),
        (CellValue::Empty, RuleValue::Bool(b)) => false.cmp(b),
        (CellValue::Bool(a), RuleValue::Empty) => a.cmp(&false),

        (CellValue::Number(_), _) | (CellValue::Text(_), RuleValue::Bool(_)) => Ordering::Less,
        (CellValue::Text(_) | CellValue::Bool(_), _) => Ordering::Greater,
    })
}

fn matches_comparison(
    wb: &Workbook,
    cell: &CellValue,
    operator: ComparisonOperator,
    op1: &RuleValue,
    op2: Option<&RuleValue>,
) -> bool {
    let Some(first) = compare_cell_to_operand(wb, cell, op1) else {
        return false;
    };
    match operator {
        ComparisonOperator::Equal => first.is_eq(),
        ComparisonOperator::NotEqual => first.is_ne(),
        ComparisonOperator::GreaterThan => first.is_gt(),
        ComparisonOperator::LessThan => first.is_lt(),
        ComparisonOperator::GreaterOrEqual => first.is_ge(),
        ComparisonOperator::LessOrEqual => first.is_le(),
        ComparisonOperator::Between | ComparisonOperator::NotBetween => {
            let Some(second) = op2.and_then(|op2| compare_cell_to_operand(wb, cell, op2)) else {
                return false;
            };
            // Excel accepts the limits in either order.
            let inside = (first.is_ge() && second.is_le()) || (second.is_ge() && first.is_le());
            inside == matches!(operator, ComparisonOperator::Between)
        }
    }
}

#[cfg(test)]
mod rule_cache_tests {
    use super::*;
    use rspreadsheet_model::{RuleId, StableRange};

    struct DummyFormulas;
    impl RuleFormulas for DummyFormulas {
        fn evaluate(
            &self,
            _sheet: SheetId,
            _formula: &str,
            _base: (u32, u32),
            _at: (u32, u32),
        ) -> RuleValue {
            RuleValue::Bool(true)
        }
    }

    #[test]
    fn rule_cache_invalidates_per_sheet_and_cross_sheet_or_volatile() {
        let mut wb = Workbook::new();
        let s0 = SheetId(0);
        let s1 = wb.add_sheet("Sheet2").unwrap();
        let s2 = wb.add_sheet("Sheet3").unwrap();

        for sid in [s0, s1, s2] {
            let sh = wb.sheet_mut(sid).unwrap();
            sh.ensure_grid_size(4, 4).unwrap();
            let (r0, c0) = sh.cell_ids_at(0, 0).unwrap();
            let (r2, c2) = sh.cell_ids_at(2, 2).unwrap();
            let range = StableRange::new(r0, c0, r2, c2);
            let kind = if sid == s2 {
                ConditionalFormatKind::Formula {
                    formula: "Sheet1!$A$1>0".to_string(),
                    style: DxfStyle::default(),
                }
            } else {
                ConditionalFormatKind::CellValue {
                    operator: ComparisonOperator::GreaterThan,
                    formula1: "10".to_string(),
                    formula2: None,
                    style: DxfStyle::default(),
                }
            };
            sh.conditional_formats.push(ConditionalFormatRule {
                id: RuleId(1),
                ranges: vec![range],
                priority: 1,
                stop_if_true: false,
                kind,
            });
        }

        let cache = RuleCache::default();
        let formulas = DummyFormulas;
        let ctx = RuleContext {
            formulas: &formulas,
            cache: &cache,
            clock_unix_ms: None,
            tz_offset_minutes: 0,
        };
        let _ = SheetConditionalLookEvaluator::new(&wb, wb.sheet(s0).unwrap(), Some(ctx));
        let _ = SheetConditionalLookEvaluator::new(&wb, wb.sheet(s1).unwrap(), Some(ctx));
        let _ = SheetConditionalLookEvaluator::new(&wb, wb.sheet(s2).unwrap(), Some(ctx));
        assert!(cache.is_sheet_cached(s0));
        assert!(cache.is_sheet_cached(s1));
        assert!(cache.is_sheet_cached(s2));

        // Invalidating s0 must drop s0 AND cross-sheet s2, while keeping independent s1 warm!
        cache.invalidate_sheet(s0);
        assert!(!cache.is_sheet_cached(s0));
        assert!(cache.is_sheet_cached(s1));
        assert!(!cache.is_sheet_cached(s2));
    }
}
