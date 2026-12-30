//! Which rows an AutoFilter shows, and the filter conditions as the user reads and types them.

use std::collections::HashSet;
use std::fmt::Write as _;

use rspreadsheet_calc::WildcardMatcher;
use rspreadsheet_layout::{
    CellLookProvider, IconSetBadge, RuleContext, SheetConditionalLookEvaluator, Today,
};
use rspreadsheet_locale::serial_to_ymdhms;
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    AutoFilterState, CellView, ColumnFilterKind, ComparisonOperator, FilterCondition, FilterPeriod,
    IconSetKind, StringId, StyleId,
};

use super::ui::{
    JsonFields, SheetEdit, is_plain_text_display_style, push_css_color, push_json_str, shown_text,
};
use super::*;

/// Names of comparisons in calls from JavaScript, the same as in `<customFilter operator>`.
const COMPARISONS: [(&str, ComparisonOperator); 6] = [
    ("equal", ComparisonOperator::Equal),
    ("notEqual", ComparisonOperator::NotEqual),
    ("greaterThan", ComparisonOperator::GreaterThan),
    ("greaterThanOrEqual", ComparisonOperator::GreaterOrEqual),
    ("lessThan", ComparisonOperator::LessThan),
    ("lessThanOrEqual", ComparisonOperator::LessOrEqual),
];

/// Kind of value most cells of a column hold.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(crate) enum ColumnKind {
    Text,
    Number,
    Date,
}

impl ColumnKind {
    pub(crate) const fn name(self) -> &'static str {
        match self {
            Self::Text => "text",
            Self::Number => "number",
            Self::Date => "date",
        }
    }
}

/// A column filter prepared for testing many rows.
pub(crate) enum ColumnTest<'a> {
    Values {
        allowed: &'a HashSet<String>,
        allowed_sids: HashSet<StringId>,
        allow_bool_true: bool,
        allow_bool_false: bool,
        include_blanks: bool,
        dates: &'a [Vec<u16>],
    },
    Custom {
        tests: Vec<CellTest>,
        any: bool,
    },
    Color {
        cell_color: bool,
        color_rgb: Option<u32>,
    },
    /// Dates from the first to the last of these months, in any year.
    Months(u32, u32),
    /// Cells by the icon next to them, which only numbers have.
    Icon {
        /// Rows that pass, from row `first` on, one bit each.
        bits: Vec<u64>,
        first: u32,
        /// The numbers in these rows, ascending, to tick in the list of values.
        numbers: Vec<f64>,
        /// Whether cells without an icon pass.
        plain: bool,
    },
}

pub(crate) struct CellTest {
    operator: ComparisonOperator,
    /// The operand as a number, for cells that hold one.
    number: Option<f64>,
    text: String,
    pattern: WildcardMatcher,
}

/// Reads a stored operand as a number. Codes such as `00123` are text.
fn operand_number(value: &str) -> Option<f64> {
    let numeric = value.starts_with(|c: char| c.is_ascii_digit() || matches!(c, '-' | '.'));
    (numeric && !has_significant_leading_zero(value))
        .then(|| value.parse().ok())
        .flatten()
}

fn holds<T: PartialOrd>(operator: ComparisonOperator, a: T, b: T) -> bool {
    match operator {
        ComparisonOperator::Equal => a == b,
        ComparisonOperator::NotEqual => a != b,
        ComparisonOperator::GreaterThan => a > b,
        ComparisonOperator::GreaterOrEqual => a >= b,
        ComparisonOperator::LessThan => a < b,
        ComparisonOperator::LessOrEqual => a <= b,
        // `<customFilter>` has no ranges: they are written as two conditions.
        ComparisonOperator::Between | ComparisonOperator::NotBetween => false,
    }
}

impl CellTest {
    fn new(condition: &FilterCondition) -> Self {
        Self {
            operator: condition.operator,
            number: operand_number(&condition.value),
            text: condition.value.to_lowercase(),
            pattern: WildcardMatcher::compile(&condition.value, false),
        }
    }

    fn bound(operator: ComparisonOperator, number: f64) -> Self {
        Self {
            operator,
            number: Some(number),
            text: String::new(),
            pattern: WildcardMatcher::compile("", false),
        }
    }

    fn passes(&self, value: &CellValue, shown: &str) -> bool {
        if let (CellValue::Number(n), Some(number)) = (value, self.number) {
            return holds(self.operator, *n, number);
        }
        let is_number = matches!(value, CellValue::Number(_));
        match self.operator {
            // As in Excel, a text pattern does not look into numbers.
            ComparisonOperator::Equal => !is_number && self.pattern.matches_full(shown, false),
            ComparisonOperator::NotEqual => is_number || !self.pattern.matches_full(shown, false),
            op => {
                self.number.is_none()
                    && !is_number
                    && !shown.is_empty()
                    && holds(op, shown.to_lowercase().as_str(), self.text.as_str())
            }
        }
    }
}

impl ColumnTest<'_> {
    pub(crate) fn passes_view(
        &self,
        wb: &Workbook,
        culture: &NumberCulture,
        store: &SheetStore,
        cell_ids: (RowId, ColId),
        view: &CellView,
        sid_bits: Option<&[u64]>,
    ) -> bool {
        let (rid, cid) = cell_ids;
        if let Self::Color {
            cell_color,
            color_rgb,
        } = self
        {
            let style = wb.styles.get(view.style);
            let actual = if *cell_color {
                style.bg_argb
            } else {
                style.fg_argb
            };
            return actual.map(|c| c & 0x00FF_FFFF) == *color_rgb;
        }

        let style = wb.styles.get(view.style);
        if let Self::Months(..) = self {
            return self.passes(&view.value, style, "", wb.date_system_1904);
        }
        let plain_style = view.style == StyleId::DEFAULT || is_plain_text_display_style(style);

        match (self, &view.value) {
            (Self::Values { include_blanks, .. }, CellValue::Empty) => {
                if !view.has_extra {
                    return *include_blanks;
                }
                match store.get_extra(rid, cid).and_then(|e| e.rich_text.as_deref()) {
                    None => *include_blanks,
                    Some(_) => {
                        let shown = shown_text(wb, culture, view, store.get_extra(rid, cid));
                        self.passes(&view.value, style, &shown, wb.date_system_1904)
                    }
                }
            }
            (
                Self::Values {
                    allowed_sids,
                    include_blanks,
                    ..
                },
                CellValue::Text(sid),
            ) if plain_style => {
                let raw = wb.strings.get(*sid);
                if raw.is_empty() {
                    *include_blanks
                } else if let Some(bits) = sid_bits {
                    let idx = sid.0 as usize;
                    bits.get(idx >> 6)
                        .is_some_and(|w| ((w >> (idx & 63)) & 1) != 0)
                } else {
                    allowed_sids.contains(sid)
                }
            }
            (
                Self::Values {
                    allow_bool_true,
                    allow_bool_false,
                    ..
                },
                CellValue::Bool(b),
            ) => {
                if *b {
                    *allow_bool_true
                } else {
                    *allow_bool_false
                }
            }
            (Self::Values { allowed, .. }, CellValue::Error(err)) => {
                allowed.contains(err.as_str())
            }
            (Self::Custom { tests, any }, CellValue::Text(sid)) if plain_style => {
                let raw = wb.strings.get(*sid);
                if *any {
                    tests.iter().any(|t| t.passes(&view.value, raw))
                } else {
                    tests.iter().all(|t| t.passes(&view.value, raw))
                }
            }
            _ => {
                let extra = if view.has_extra {
                    store.get_extra(rid, cid)
                } else {
                    None
                };
                let shown = shown_text(wb, culture, view, extra);
                self.passes(&view.value, style, &shown, wb.date_system_1904)
            }
        }
    }

    pub(crate) fn passes_cell(
        &self,
        wb: &Workbook,
        culture: &NumberCulture,
        store: &SheetStore,
        row: u32,
        col: u32,
    ) -> bool {
        if let Self::Color {
            cell_color,
            color_rgb,
        } = self
        {
            let sid = store
                .cell_ids_at(row, col)
                .map_or(StyleId::DEFAULT, |(rid, cid)| store.get_style(rid, cid));
            let style = wb.styles.get(sid);
            let actual = if *cell_color {
                style.bg_argb
            } else {
                style.fg_argb
            };
            return actual.map(|c| c & 0x00FF_FFFF) == *color_rgb;
        }
        if let Self::Icon { first, bits, .. } = self {
            let idx = row.wrapping_sub(*first) as usize;
            return bits.get(idx >> 6).is_some_and(|w| ((w >> (idx & 63)) & 1) != 0);
        }

        let Some((rid, cid)) = store.cell_ids_at(row, col) else {
            return match self {
                Self::Values { include_blanks, .. } => *include_blanks,
                _ => self.passes(
                    &CellValue::Empty,
                    wb.styles.get(StyleId::DEFAULT),
                    "",
                    wb.date_system_1904,
                ),
            };
        };

        let view = store.get_cell(rid, cid);
        let style = wb.styles.get(view.style);
        let plain_style = view.style == StyleId::DEFAULT || is_plain_text_display_style(style);

        match (self, &view.value) {
            (Self::Values { include_blanks, .. }, CellValue::Empty) => {
                match store.get_extra(rid, cid).and_then(|e| e.rich_text.as_deref()) {
                    None => *include_blanks,
                    Some(_) => {
                        let shown = shown_text(wb, culture, &view, store.get_extra(rid, cid));
                        self.passes(&view.value, style, &shown, wb.date_system_1904)
                    }
                }
            }
            (
                Self::Values {
                    allowed_sids,
                    include_blanks,
                    ..
                },
                CellValue::Text(sid),
            ) if plain_style => {
                let raw = wb.strings.get(*sid);
                if raw.is_empty() {
                    *include_blanks
                } else {
                    allowed_sids.contains(sid)
                }
            }
            (
                Self::Values {
                    allow_bool_true,
                    allow_bool_false,
                    ..
                },
                CellValue::Bool(b),
            ) => {
                if *b {
                    *allow_bool_true
                } else {
                    *allow_bool_false
                }
            }
            (Self::Values { allowed, .. }, CellValue::Error(err)) => {
                allowed.contains(err.as_str())
            }
            (Self::Custom { tests, any }, CellValue::Text(sid)) if plain_style => {
                let raw = wb.strings.get(*sid);
                if *any {
                    tests.iter().any(|t| t.passes(&view.value, raw))
                } else {
                    tests.iter().all(|t| t.passes(&view.value, raw))
                }
            }
            _ => {
                let shown = shown_text(wb, culture, &view, store.get_extra(rid, cid));
                self.passes(&view.value, style, &shown, wb.date_system_1904)
            }
        }
    }

    pub(crate) fn passes(
        &self,
        value: &CellValue,
        style: &CellStyle,
        shown: &str,
        date1904: bool,
    ) -> bool {
        match self {
            Self::Values {
                allowed,
                include_blanks,
                dates,
                ..
            } => {
                if shown.is_empty() {
                    return *include_blanks;
                }
                allowed.contains(shown)
                    || match value {
                        CellValue::Number(n) if !dates.is_empty() => {
                            serial_to_ymdhms(*n, date1904).is_some_and(|(y, mo, d, h, mi, s)| {
                                let parts = [y as u16, mo as u16, d as u16, h as u16, mi as u16, s as u16];
                                dates.iter().any(|group| parts.starts_with(group))
                            })
                        }
                        _ => false,
                    }
            }
            Self::Custom { tests, any } => {
                if *any {
                    tests.iter().any(|t| t.passes(value, shown))
                } else {
                    tests.iter().all(|t| t.passes(value, shown))
                }
            }
            Self::Color {
                cell_color,
                color_rgb,
            } => {
                let actual = if *cell_color {
                    style.bg_argb
                } else {
                    style.fg_argb
                };
                actual.map(|c| c & 0x00FF_FFFF) == *color_rgb
            }
            Self::Months(from, to) => match value {
                CellValue::Number(n) => serial_to_ymdhms(n.floor(), date1904)
                    .is_some_and(|(_, month, ..)| (*from..=*to).contains(&month)),
                _ => false,
            },
            Self::Icon { numbers, plain, .. } => match value {
                CellValue::Number(n) => numbers.binary_search_by(|m| m.total_cmp(n)).is_ok(),
                _ => *plain,
            },
        }
    }
}

fn sort_numbers(numbers: &mut [f64], ascending: bool) {
    numbers.compact_sort_by(|a, b| if ascending { a.total_cmp(b) } else { b.total_cmp(a) });
}

/// The number that the `count` largest (or smallest) values reach.
fn top_bound(mut numbers: Vec<f64>, count: f64, percent: bool, bottom: bool) -> Option<f64> {
    sort_numbers(&mut numbers, bottom);
    let wanted = if percent {
        numbers.len() as f64 * count / 100.0
    } else {
        count
    };
    let last = (wanted.max(1.0) as usize).min(numbers.len()).checked_sub(1)?;
    Some(numbers[last])
}

/// Prepares one column filter condition for testing the data rows `rows`.
pub(crate) fn build_column_test<'a>(
    wb: &Workbook,
    store: &SheetStore,
    col: u32,
    kind: &'a ColumnFilterKind,
    rows: &std::ops::RangeInclusive<u32>,
    rules: Option<RuleContext<'_>>,
) -> ColumnTest<'a> {
    let numbers = |col: u32| {
        let mut found = Vec::new();
        let column = VisualRect::normalized(*rows.start(), col, *rows.end(), col);
        store.for_each_cell_in_visual_rect(column, |_, _, _, _, view| {
            if let CellValue::Number(n) = view.value {
                found.push(n);
            }
        });
        found
    };
    let bound = |operator, number: Option<f64>| ColumnTest::Custom {
        tests: number
            .map(|n| CellTest::bound(operator, n))
            .into_iter()
            .collect(),
        any: true,
    };
    match kind {
        ColumnFilterKind::Values {
            allowed,
            include_blanks,
            dates,
        } => {
            let mut allowed_sids = HashSet::with_capacity(allowed.len());
            for s in allowed {
                if let Some(sid) = wb.strings.lookup(s) {
                    allowed_sids.insert(sid);
                }
            }
            ColumnTest::Values {
                allowed,
                allowed_sids,
                allow_bool_true: allowed.contains("TRUE"),
                allow_bool_false: allowed.contains("FALSE"),
                include_blanks: *include_blanks,
                dates,
            }
        }
        ColumnFilterKind::Custom { conditions, any } => ColumnTest::Custom {
            tests: conditions.iter().map(CellTest::new).collect(),
            any: *any,
        },
        &ColumnFilterKind::Top {
            count,
            percent,
            bottom,
        } => bound(
            if bottom {
                ComparisonOperator::LessOrEqual
            } else {
                ComparisonOperator::GreaterOrEqual
            },
            top_bound(numbers(col), count, percent, bottom),
        ),
        &ColumnFilterKind::Average { above } => {
            let all = numbers(col);
            bound(
                if above {
                    ComparisonOperator::GreaterThan
                } else {
                    ComparisonOperator::LessThan
                },
                (!all.is_empty()).then(|| all.iter().sum::<f64>() / all.len() as f64),
            )
        }
        &ColumnFilterKind::Color {
            cell_color,
            color_argb,
        } => ColumnTest::Color {
            cell_color,
            color_rgb: color_argb.map(|c| c & 0x00FF_FFFF),
        },
        &ColumnFilterKind::Period { period, window } => match period.months() {
            Some((from, to)) => ColumnTest::Months(from, to),
            None => ColumnTest::Custom {
                any: window.is_none(),
                tests: window.map_or_else(Vec::new, |(first, end)| {
                    vec![
                        CellTest::bound(ComparisonOperator::GreaterOrEqual, first),
                        CellTest::bound(ComparisonOperator::LessThan, end),
                    ]
                }),
            },
        },
        &ColumnFilterKind::Icon { set, icon } => {
            let wanted = icon.map(|icon_index| IconSetBadge {
                kind: set,
                icon_index,
            });
            let looks = SheetConditionalLookEvaluator::new(wb, store, rules);
            icon_test(store, rows, col, icon.is_none(), &|row| icon_at(&looks, row, col) == wanted)
        }
        // Which cells have such an icon is not known: what the filter hid stays hidden.
        ColumnFilterKind::ForeignIcon { .. } => icon_test(store, rows, col, true, &|row| {
            let id = store.rows.id_at(row);
            !id.is_some_and(|id| store.rows.metric_of(id).hidden_by_filter)
        }),
    }
}

fn icon_test<'a>(
    store: &SheetStore,
    rows: &std::ops::RangeInclusive<u32>,
    col: u32,
    plain: bool,
    passes: &dyn Fn(u32) -> bool,
) -> ColumnTest<'a> {
    let first = *rows.start();
    let mut bits = vec![0u64; rows.clone().count().div_ceil(64)];
    let mut numbers = Vec::new();
    for row in rows.clone().filter(|row| passes(*row)) {
        let idx = (row - first) as usize;
        bits[idx >> 6] |= 1u64 << (idx & 63);
        if let CellValue::Number(n) = store.get_value_at(row, col) {
            numbers.push(n);
        }
    }
    sort_numbers(&mut numbers, true);
    ColumnTest::Icon {
        bits,
        first,
        numbers,
        plain,
    }
}

/// The icon that conditional formats show in a cell.
fn icon_at(looks: &SheetConditionalLookEvaluator<'_>, row: u32, col: u32) -> Option<IconSetBadge> {
    looks.try_get_look(row, col).and_then(|look| look.icon)
}

/// Prepares the filters of `state` for testing the data rows `rows`.
pub(crate) fn column_tests<'a>(
    wb: &Workbook,
    store: &SheetStore,
    state: &'a AutoFilterState,
    rows: &std::ops::RangeInclusive<u32>,
    rules: Option<RuleContext<'_>>,
) -> Vec<(u32, ColumnTest<'a>)> {
    let mut out = Vec::new();
    for filter in &state.column_filters {
        let Some(col) = store.cols.index_of(filter.col) else {
            continue;
        };
        out.push((col, build_column_test(wb, store, col, &filter.kind, rows, rules)));
    }
    out
}

pub(crate) fn row_passes(
    wb: &Workbook,
    culture: &NumberCulture,
    store: &SheetStore,
    tests: &[(u32, ColumnTest<'_>)],
    row: u32,
) -> bool {
    tests
        .iter()
        .all(|(col, test)| test.passes_cell(wb, culture, store, row, *col))
}

/// Evaluates a slice of `(col, ColumnTest)` filters across `start_row..=end_row` in one contiguous
/// column-chunk pass per active filter, returning a packed bitset (`bit == 1` => row passes).
pub(crate) fn evaluate_column_test_refs_mask(
    wb: &Workbook,
    culture: &NumberCulture,
    store: &SheetStore,
    tests: &[&(u32, ColumnTest<'_>)],
    start_row: u32,
    end_row: u32,
) -> Vec<u64> {
    if start_row > end_row {
        return Vec::new();
    }
    let row_count = (end_row - start_row + 1) as usize;
    let words = row_count.div_ceil(64);
    let mut pass_mask = vec![u64::MAX; words];
    let rem = row_count & 63;
    if rem != 0 {
        if let Some(last) = pass_mask.last_mut() {
            *last = (1u64 << rem) - 1;
        }
    }
    if tests.is_empty() {
        return pass_mask;
    }

    let str_len = wb.strings.len();
    let mut col_mask = vec![0u64; words];

    for &&(col, ref test) in tests {
        if let ColumnTest::Icon { .. } = test {
            for row in start_row..=end_row {
                if !test.passes_cell(wb, culture, store, row, col) {
                    let idx = (row - start_row) as usize;
                    pass_mask[idx >> 6] &= !(1u64 << (idx & 63));
                }
            }
            continue;
        }
        let blank_passes = test.passes(
            &CellValue::Empty,
            wb.styles.get(StyleId::DEFAULT),
            "",
            wb.date_system_1904,
        );
        col_mask.fill(if blank_passes { u64::MAX } else { 0u64 });
        if rem != 0 && blank_passes {
            if let Some(last) = col_mask.last_mut() {
                *last = (1u64 << rem) - 1;
            }
        }

        let sid_bits = match test {
            ColumnTest::Values { allowed_sids, .. }
                if !allowed_sids.is_empty() && str_len <= 4_000_000 =>
            {
                let mut bits = vec![0u64; str_len.div_ceil(64)];
                for &sid in allowed_sids {
                    let idx = sid.0 as usize;
                    if let Some(w) = bits.get_mut(idx >> 6) {
                        *w |= 1u64 << (idx & 63);
                    }
                }
                Some(bits)
            }
            _ => None,
        };

        if col < store.cols.len() {
            let rect = VisualRect::normalized(start_row, col, end_row, col);
            store.for_each_cell_in_visual_rect(rect, |vr, _, rid, cid, view| {
                let idx = (vr - start_row) as usize;
                let word_idx = idx >> 6;
                if ((pass_mask[word_idx] >> (idx & 63)) & 1) == 0 {
                    return;
                }
                let cell_ok = test.passes_view(
                    wb,
                    culture,
                    store,
                    (rid, cid),
                    &view,
                    sid_bits.as_deref(),
                );
                if cell_ok != blank_passes {
                    if cell_ok {
                        col_mask[word_idx] |= 1u64 << (idx & 63);
                    } else {
                        col_mask[word_idx] &= !(1u64 << (idx & 63));
                    }
                }
            });
        }

        for (dst, &src) in pass_mask.iter_mut().zip(col_mask.iter()) {
            *dst &= src;
        }
    }

    pass_mask
}

#[wasm_bindgen]
impl WorkbookEngine {
    /// Filter condition of a column as JSON `FilterCondition`, or `""` when it has none. Numbers and
    /// dates are written as the user would type them.
    #[must_use]
    pub fn filter_condition(&self, sheet: u16, col: u32) -> String {
        let rules: Vec<(&str, String)> = match self.column_filter(sheet, col) {
            Some(ColumnFilterKind::Custom { conditions, .. }) => conditions
                .iter()
                .filter_map(|c| {
                    let (name, _) = COMPARISONS.iter().find(|(_, op)| *op == c.operator)?;
                    Some((*name, self.typed_operand(sheet, col, &c.value)))
                })
                .collect(),
            Some(&ColumnFilterKind::Top {
                count,
                percent,
                bottom,
            }) => {
                let name = match (percent, bottom) {
                    (false, false) => "top",
                    (false, true) => "bottom",
                    (true, false) => "topPercent",
                    (true, true) => "bottomPercent",
                };
                vec![(name, count.to_string())]
            }
            Some(ColumnFilterKind::Average { above: true }) => vec![("aboveAverage", String::new())],
            Some(ColumnFilterKind::Average { above: false }) => vec![("belowAverage", String::new())],
            Some(ColumnFilterKind::Period { period, .. }) => vec![(period.name(), String::new())],
            Some(
                ColumnFilterKind::Values { .. }
                | ColumnFilterKind::Color { .. }
                | ColumnFilterKind::Icon { .. }
                | ColumnFilterKind::ForeignIcon { .. },
            )
            | None => {
                return String::new();
            }
        };
        let any = matches!(
            self.column_filter(sheet, col),
            Some(ColumnFilterKind::Custom { any: true, .. })
        );
        let mut out = String::new();
        let mut json = JsonFields::open(&mut out);
        json.key("any").push_str(if any { "true" } else { "false" });
        let list = json.key("rules");
        list.push('[');
        for (i, (op, value)) in rules.iter().enumerate() {
            if i > 0 {
                list.push(',');
            }
            let mut rule = JsonFields::open(list);
            push_json_str(rule.key("op"), op);
            push_json_str(rule.key("value"), value);
            rule.close();
        }
        list.push(']');
        json.close();
        out
    }

    /// Kind of value most cells of a filter column hold: `text`, `number` or `date`.
    #[must_use]
    pub fn filter_column_kind(&self, sheet: u16, col: u32) -> String {
        self.filter_kind(sheet, col).name().to_string()
    }

    /// Icons that conditional formats show in a filter column, as `set:icon` with the lowest icon
    /// `0`, separated by commas; the icon is left out for cells that show none. Rows hidden by other
    /// columns do not count. The icon of the filter in force comes first, after `!`. `""` when the
    /// column has no icon.
    #[must_use]
    pub fn column_icons(&self, sheet: u16, col: u32) -> String {
        let mut out = String::new();
        let mut push = |mark: &str, set: IconSetKind, icon: Option<u8>| {
            let comma = if out.is_empty() { "" } else { "," };
            let _ = write!(out, "{comma}{mark}{}:", set.name());
            if let Some(icon) = icon {
                let _ = write!(out, "{icon}");
            }
        };
        let active = match self.column_filter(sheet, col) {
            Some(&ColumnFilterKind::Icon { set, icon }) => Some((set, icon)),
            _ => None,
        };
        if let Some((set, icon)) = active {
            push("!", set, icon);
        }
        let (Some(rows), Some(store)) = (self.data_rows(sheet), self.wb.sheets.get(sheet as usize)) else {
            return out;
        };
        let has_icons = |rule: &rspreadsheet_model::ConditionalFormatRule| {
            matches!(rule.kind, rspreadsheet_model::ConditionalFormatKind::IconSet { .. })
        };
        if !store.conditional_formats.iter().any(has_icons) {
            return out;
        }
        let mut tests = self.filter_tests(store, store.auto_filter.as_ref(), &rows);
        tests.retain(|(c, _)| *c != col);
        let formulas = self.rule_formulas();
        let looks = SheetConditionalLookEvaluator::new(&self.wb, store, Some(self.rule_context(&formulas)));
        // The set in the high byte, the icon in the low one.
        let mut found: Vec<u32> = Vec::new();
        let mut plain = false;
        for row in rows {
            let icon = icon_at(&looks, row, col).map(|b| (b.kind as u32) << 8 | u32::from(b.icon_index));
            let known = icon.map_or(plain, |icon| found.contains(&icon));
            if known || !row_passes(&self.wb, &self.culture, store, &tests, row) {
                continue;
            }
            match icon {
                Some(icon) => found.push(icon),
                None => plain = true,
            }
        }
        found.compact_sort();
        // Cells without an icon come last, under the set of the last icon.
        for (i, code) in found.iter().enumerate() {
            if let Some(set) = IconSetKind::from_code((code >> 8) as u8) {
                push("", set, Some(*code as u8));
                if plain && i + 1 == found.len() {
                    push("", set, None);
                }
            }
        }
        out
    }

    /// Shows only the cells with icon number `icon` of the icon set called `set`, or with no icon.
    pub fn set_filter_icon(
        &mut self,
        sheet: u16,
        col: u32,
        set: &str,
        icon: Option<u8>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_filter_icon_native(sheet, col, set, icon, now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Distinct fill and font colours present in a filter column (cascading across other active
    /// column filters) together with any active colour filter on `col`, returned as JSON:
    /// `{"fills":["#rrggbb",...],"hasNoFill":bool,"fonts":["#rrggbb",...],"hasAutoFont":bool,"active":null|{"cellColor":bool,"color":"#rrggbb"|null}}`.
    #[must_use]
    pub fn column_colors(&self, sheet: u16, col: u32) -> String {
        let mut fills: Vec<u32> = Vec::new();
        let mut fonts: Vec<u32> = Vec::new();
        let mut has_no_fill = false;
        let mut has_auto_font = false;
        if let (Some(rows), Some(store)) = (
            self.data_rows(sheet),
            self.wb.sheets.get(sheet as usize),
        ) {
            let tests = self.filter_tests(store, store.auto_filter.as_ref(), &rows);
            let other_tests: Vec<&(u32, ColumnTest<'_>)> =
                tests.iter().filter(|(c, _)| *c != col).collect();
            for r in rows {
                let passes_others = other_tests
                    .iter()
                    .all(|(c, t)| t.passes_cell(&self.wb, &self.culture, store, r, *c));
                if !passes_others {
                    continue;
                }
                let sid = store
                    .cell_ids_at(r, col)
                    .map_or(rspreadsheet_model::StyleId::DEFAULT, |(rid, cid)| {
                        store.get_style(rid, cid)
                    });
                let style = self.wb.styles.get(sid);
                match style.bg_argb {
                    Some(c) => fills.push(0xFF00_0000 | (c & 0x00FF_FFFF)),
                    None => has_no_fill = true,
                }
                match style.fg_argb {
                    Some(c) => fonts.push(0xFF00_0000 | (c & 0x00FF_FFFF)),
                    None => has_auto_font = true,
                }
            }
        }
        fills.compact_sort();
        fills.dedup();
        fonts.compact_sort();
        fonts.dedup();

        let mut out = String::new();
        let mut json = JsonFields::open(&mut out);
        for (name, colors) in [("fills", &fills), ("fonts", &fonts)] {
            let list = json.key(name);
            list.push('[');
            for (i, &argb) in colors.iter().enumerate() {
                if i > 0 {
                    list.push(',');
                }
                push_css_color(list, argb);
            }
            list.push(']');
        }
        let _ = write!(json.key("hasNoFill"), "{has_no_fill}");
        let _ = write!(json.key("hasAutoFont"), "{has_auto_font}");
        let active_field = json.key("active");
        match self.column_filter(sheet, col) {
            Some(&ColumnFilterKind::Color {
                cell_color,
                color_argb,
            }) => {
                let mut act = JsonFields::open(active_field);
                let _ = write!(act.key("cellColor"), "{cell_color}");
                let col_field = act.key("color");
                match color_argb {
                    Some(argb) => push_css_color(col_field, argb),
                    None => col_field.push_str("null"),
                }
                act.close();
            }
            _ => active_field.push_str("null"),
        }
        json.close();
        out
    }

    /// Filters a column by cell fill colour (`cell_color = true`) or font colour
    /// (`cell_color = false`). Pass `color = None` (or `""`) to match cells with no fill /
    /// automatic font colour; otherwise pass a hex colour (`"#RRGGBB"` or `"#AARRGGBB"`).
    pub fn set_filter_color(
        &mut self,
        sheet: u16,
        col: u32,
        cell_color: bool,
        color: Option<String>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        let color_argb = match color.as_deref().map(str::trim).filter(|s| !s.is_empty()) {
            None => None,
            Some(hex) => Some(
                parse_filter_hex_color(hex)
                    .ok_or_else(|| JsValue::from_str(&WasmEngineError::InvalidFilterValue.to_string()))?,
            ),
        };
        self.set_filter_color_native(sheet, col, cell_color, color_argb, now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Shows only the rows that meet `rules`, each written as `operator<TAB>value`; `any` joins two
    /// comparisons with "or".
    pub fn set_filter_condition(
        &mut self,
        sheet: u16,
        col: u32,
        rules: Vec<String>,
        any: bool,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_filter_condition_native(sheet, col, &rules, any, now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Shows every row again and keeps the filter buttons.
    pub fn clear_filters(&mut self, sheet: u16, now_ms: f64) -> Result<(), JsValue> {
        self.refresh_filter_native(sheet, true, now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }

    /// Tests the rows again after their cells have changed.
    pub fn reapply_filter(&mut self, sheet: u16, now_ms: f64) -> Result<(), JsValue> {
        self.refresh_filter_native(sheet, false, now_ms)
            .map_err(|err| JsValue::from_str(&err.to_string()))
    }
}

impl WorkbookEngine {
    pub(crate) fn rule_formulas(&self) -> rules::CalcRuleFormulas<'_> {
        rules::CalcRuleFormulas {
            wb: &self.wb,
            calc: &self.calc,
            verbatim_formulas: &self.verbatim_formulas,
            verbatim_fid_to_coord: &self.verbatim_fid_to_coord,
        }
    }

    pub(crate) fn rule_context<'a>(
        &'a self,
        formulas: &'a rules::CalcRuleFormulas<'a>,
    ) -> RuleContext<'a> {
        RuleContext {
            formulas,
            cache: &self.rule_cache,
            clock_unix_ms: self.calc.clock_unix_ms(),
            tz_offset_minutes: self.calc.timezone_offset_minutes(),
        }
    }

    /// [`column_tests`] with all that icons may depend on.
    pub(crate) fn filter_tests<'a>(
        &'a self,
        store: &SheetStore,
        state: Option<&'a AutoFilterState>,
        rows: &std::ops::RangeInclusive<u32>,
    ) -> Vec<(u32, ColumnTest<'a>)> {
        let formulas = self.rule_formulas();
        let rules = self.rule_context(&formulas);
        state.map_or_else(Vec::new, |state| column_tests(&self.wb, store, state, rows, Some(rules)))
    }

    /// Moves a filter by period to the dates that today gives it.
    pub(crate) fn update_filter_window(&self, kind: &mut ColumnFilterKind) {
        if let ColumnFilterKind::Period { period, window } = kind {
            *window = Today::new(
                self.calc.clock_unix_ms(),
                self.calc.timezone_offset_minutes(),
                self.wb.date_system_1904,
            )
            .and_then(|today| today.filter_window(*period));
        }
    }

    pub fn set_filter_icon_native(
        &mut self,
        sheet: u16,
        col: u32,
        set: &str,
        icon: Option<u8>,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let set = IconSetKind::from_name(set).ok_or(WasmEngineError::InvalidFilterValue)?;
        self.set_column_filter(sheet, col, Some(ColumnFilterKind::Icon { set, icon }), now_ms)
    }

    pub fn set_filter_color_native(
        &mut self,
        sheet: u16,
        col: u32,
        cell_color: bool,
        color_argb: Option<u32>,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let normalized = color_argb.map(|c| 0xFF00_0000 | (c & 0x00FF_FFFF));
        self.set_column_filter(
            sheet,
            col,
            Some(ColumnFilterKind::Color {
                cell_color,
                color_argb: normalized,
            }),
            now_ms,
        )
    }

    pub fn set_filter_condition_native(
        &mut self,
        sheet: u16,
        col: u32,
        rules: &[String],
        any: bool,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let mut conditions = Vec::new();
        let mut kind = None;
        for rule in rules {
            let (op, value) = rule.split_once('\t').unwrap_or((rule, ""));
            if let Some(&(_, operator)) = COMPARISONS.iter().find(|(name, _)| *name == op) {
                let value = self.stored_operand(value);
                let ordered = !matches!(
                    operator,
                    ComparisonOperator::Equal | ComparisonOperator::NotEqual
                );
                if ordered
                    && operand_number(&value).is_none()
                    && self.filter_kind(sheet, col) != ColumnKind::Text
                {
                    return Err(WasmEngineError::InvalidFilterValue);
                }
                conditions.push(FilterCondition { operator, value });
                continue;
            }
            kind = Some(match op {
                "aboveAverage" | "belowAverage" => ColumnFilterKind::Average {
                    above: op == "aboveAverage",
                },
                "top" | "bottom" | "topPercent" | "bottomPercent" => {
                    let percent = op.ends_with("Percent");
                    let bottom = op.starts_with("bottom");
                    let parsed = self
                        .stored_operand(value.trim())
                        .parse::<f64>()
                        .ok()
                        .filter(|n| n.is_finite() && *n >= 1.0 && (!percent || *n <= 100.0))
                        .ok_or(WasmEngineError::InvalidFilterCount)?;
                    ColumnFilterKind::Top {
                        count: parsed,
                        percent,
                        bottom,
                    }
                }
                _ => ColumnFilterKind::Period {
                    period: FilterPeriod::from_name(op).ok_or(WasmEngineError::InvalidFilterValue)?,
                    window: None,
                },
            });
        }
        let kind = kind.unwrap_or(ColumnFilterKind::Custom { conditions, any });
        self.set_column_filter(sheet, col, Some(kind), now_ms)
    }

    pub fn refresh_filter_native(
        &mut self,
        sheet: u16,
        clear: bool,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.require_sheet_id(sheet)?;
        let Some(mut state) = self.wb.sheets[sheet as usize].auto_filter.clone() else {
            return Ok(());
        };
        if clear {
            state.column_filters.clear();
        }
        self.apply_filter_state(sheet, state, now_ms)
    }

    /// Text typed by the user as a filter operand, in the form it is stored in.
    /// Leading/trailing spaces (such as `" "` or `" abc "`) are preserved verbatim so whitespace
    /// filters remain distinct from blank cells (`""`).
    fn stored_operand(&self, typed: &str) -> String {
        if typed.is_empty() {
            return String::new();
        }
        if typed != typed.trim() {
            return typed.to_string();
        }
        match classify_user_input(typed, &self.culture, self.wb.date_system_1904, false, true) {
            ClassifiedCellInput::Number { value, .. } => value.to_string(),
            _ => typed.to_string(),
        }
    }

    fn filter_kind(&self, sheet: u16, col: u32) -> ColumnKind {
        self.data_rows(sheet)
            .map_or(ColumnKind::Text, |rows| self.column_kind(sheet, rows, col))
    }

    fn typed_operand(&self, sheet: u16, col: u32, stored: &str) -> String {
        let Some(number) = operand_number(stored) else {
            return stored.to_string();
        };
        let mut style = CellStyle::default();
        if self.filter_kind(sheet, col) == ColumnKind::Date {
            style.num_fmt_id = 14;
        }
        self.edit_text(&CellValue::Number(number), &style)
    }

    pub(crate) fn column_kind(
        &self,
        sheet: u16,
        rows: std::ops::RangeInclusive<u32>,
        col: u32,
    ) -> ColumnKind {
        let (mut text, mut number, mut date) = (0u32, 0u32, 0u32);
        if let Some(store) = self.wb.sheets.get(sheet as usize) {
            let column = VisualRect::normalized(*rows.start(), col, *rows.end(), col);
            store.for_each_cell_in_visual_rect(column, |_, _, _, _, view| match view.value {
                CellValue::Empty => {}
                CellValue::Number(_) if self.is_date_style(view.style) => date += 1,
                CellValue::Number(_) => number += 1,
                _ => text += 1,
            });
        }
        if date > 0 && date >= number.max(text) {
            ColumnKind::Date
        } else if number > text {
            ColumnKind::Number
        } else {
            ColumnKind::Text
        }
    }

    /// The filter of `sheet` after `change`, `None` when no column filter went away. Deleting what a
    /// filter hangs on has to show the rows it hides first: nothing could show them afterwards.
    pub(crate) fn filter_state_if(
        &self,
        sheet: u16,
        change: impl FnOnce(&mut AutoFilterState, RowId),
    ) -> Option<AutoFilterState> {
        let store = self.wb.sheets.get(sheet as usize)?;
        let mut state = store.auto_filter.clone()?;
        let before = state.column_filters.len();
        let rect =
            rspreadsheet_model::resolve_stable_range(&state.range, &store.rows, &store.cols)?;
        change(&mut state, store.rows.id_at(rect.top_row)?);
        (state.column_filters.len() < before).then_some(state)
    }

    /// Stores `state` and hides exactly the rows it does not let through.
    pub(crate) fn apply_filter_state(
        &mut self,
        sheet: u16,
        mut state: AutoFilterState,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        self.update_calc_clock(now_ms);
        for filter in &mut state.column_filters {
            self.update_filter_window(&mut filter.kind);
        }
        let store = &self.wb.sheets[sheet as usize];
        let sheet_id = store.id;
        let mut edits = Vec::new();
        if let Some(rect) = rspreadsheet_model::resolve_stable_range(&state.range, &store.rows, &store.cols) {
            let r_start = rect.top_row + 1;
            let r_end = rect.bottom_row.min(store.rows.len().saturating_sub(1));
            if r_start <= r_end {
                let rows = r_start..=r_end;
                let tests = self.filter_tests(store, Some(&state), &rows);
                let test_refs: Vec<&(u32, ColumnTest<'_>)> = tests.iter().collect();
                let pass_mask = evaluate_column_test_refs_mask(
                    &self.wb,
                    &self.culture,
                    store,
                    &test_refs,
                    r_start,
                    r_end,
                );
                self.push_row_visibility(&mut edits, sheet, rows, |row| {
                    let idx = (row - r_start) as usize;
                    ((pass_mask[idx >> 6] >> (idx & 63)) & 1) == 0
                });
            }
        }
        edits.push(SheetEdit::AutoFilter(sheet_id, Some(state)));
        self.apply_edits(edits, now_ms)
    }
}

/// Parses `"#RRGGBB"`, `"RRGGBB"`, `"#AARRGGBB"`, or `"AARRGGBB"` into `0xFFRRGGBB`.
fn parse_filter_hex_color(raw: &str) -> Option<u32> {
    let trimmed = raw.trim();
    let hex = trimmed.strip_prefix('#').unwrap_or(trimmed);
    if !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    match hex.len() {
        6 => u32::from_str_radix(hex, 16).ok().map(|rgb| 0xFF00_0000 | rgb),
        8 => u32::from_str_radix(hex, 16)
            .ok()
            .map(|argb| 0xFF00_0000 | (argb & 0x00FF_FFFF)),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn passes(operator: ComparisonOperator, operand: &str, value: CellValue, shown: &str) -> bool {
        CellTest::new(&FilterCondition {
            operator,
            value: operand.to_string(),
        })
        .passes(&value, shown)
    }

    #[test]
    fn comparisons_treat_numbers_text_and_blanks_as_excel_does() {
        use ComparisonOperator::{Equal, GreaterThan, LessThan, NotEqual};
        let text = || CellValue::Text(rspreadsheet_model::StringId(0));
        let number = CellValue::Number;
        for (expected, op, operand, value, shown) in [
            (true, Equal, "*nội*", text(), "Hà NỘI"),
            (false, Equal, "Hà*", number(5.0), "5"),
            (true, NotEqual, "*nội*", CellValue::Empty, ""),
            (true, NotEqual, "Hà*", number(5.0), "5"),
            (true, Equal, "1234.5", number(1234.5), "1.234,50"),
            (true, Equal, "00123", text(), "00123"),
            (false, Equal, "00123", number(123.0), "123"),
            (true, GreaterThan, "100", number(200.0), "200"),
            (false, GreaterThan, "100", text(), "abc"),
            (false, LessThan, "100", CellValue::Empty, ""),
            (true, LessThan, "b", text(), "An"),
            (true, Equal, "", CellValue::Empty, ""),
            (false, NotEqual, "", CellValue::Empty, ""),
            (true, NotEqual, "", number(0.0), "0"),
        ] {
            assert_eq!(passes(op, operand, value, shown), expected, "{shown:?} {op:?} {operand:?}");
        }
    }

    #[test]
    fn top_counts_ties_percent_and_short_columns() {
        let numbers = || vec![5.0, 9.0, 9.0, 1.0, 7.0];
        assert_eq!(top_bound(numbers(), 2.0, false, false), Some(9.0));
        assert_eq!(top_bound(numbers(), 3.0, false, false), Some(7.0));
        assert_eq!(top_bound(numbers(), 2.0, false, true), Some(5.0));
        assert_eq!(top_bound(numbers(), 1.0, true, false), Some(9.0));
        assert_eq!(top_bound(numbers(), 40.0, true, true), Some(5.0));
        assert_eq!(top_bound(numbers(), 99.0, false, false), Some(1.0));
        assert_eq!(top_bound(Vec::new(), 3.0, false, false), None);
    }

    #[test]
    fn parse_filter_hex_color_rejects_plus_sign_and_non_hex() {
        assert_eq!(parse_filter_hex_color("#FF00AA"), Some(0xFFFF_00AA));
        assert_eq!(parse_filter_hex_color("112233"), Some(0xFF11_2233));
        assert_eq!(parse_filter_hex_color("#80AABBCC"), Some(0xFFAA_BBCC));
        assert_eq!(parse_filter_hex_color("+FF000"), None);
        assert_eq!(parse_filter_hex_color("+1234567"), None);
        assert_eq!(parse_filter_hex_color("#+FF000"), None);
        assert_eq!(parse_filter_hex_color("-FF000"), None);
        assert_eq!(parse_filter_hex_color("GGGGGG"), None);
    }
}
