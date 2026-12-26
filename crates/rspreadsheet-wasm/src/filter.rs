//! Which rows an AutoFilter shows, and the filter conditions as the user reads and types them.

use std::collections::HashSet;

use rspreadsheet_calc::WildcardMatcher;
use rspreadsheet_locale::serial_to_ymdhms;
use rspreadsheet_model::{
    AutoFilterState, ColumnFilterKind, ComparisonOperator, FilterCondition,
};

use super::ui::{JsonFields, SheetEdit, push_json_str, shown_text_at};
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
        include_blanks: bool,
        dates: &'a [Vec<u16>],
    },
    Custom {
        tests: Vec<CellTest>,
        any: bool,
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
    pub(crate) fn passes(&self, value: &CellValue, shown: &str, date1904: bool) -> bool {
        match self {
            Self::Values {
                allowed,
                include_blanks,
                dates,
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
        }
    }
}

/// The number that the `count` largest (or smallest) values reach.
fn top_bound(mut numbers: Vec<f64>, count: f64, percent: bool, bottom: bool) -> Option<f64> {
    numbers.sort_by(|a, b| if bottom { a.total_cmp(b) } else { b.total_cmp(a) });
    let wanted = if percent {
        numbers.len() as f64 * count / 100.0
    } else {
        count
    };
    let last = (wanted.max(1.0) as usize).min(numbers.len()).checked_sub(1)?;
    Some(numbers[last])
}

/// Prepares the filters of `state` for testing the data rows `rows`.
pub(crate) fn column_tests<'a>(
    store: &SheetStore,
    state: &'a AutoFilterState,
    rows: &std::ops::RangeInclusive<u32>,
) -> Vec<(u32, ColumnTest<'a>)> {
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
        tests: number.map(|n| CellTest::bound(operator, n)).into_iter().collect(),
        any: true,
    };
    let mut out = Vec::new();
    for filter in &state.column_filters {
        let Some(col) = store.cols.index_of(filter.col) else {
            continue;
        };
        let test = match &filter.kind {
            ColumnFilterKind::Values {
                allowed,
                include_blanks,
                dates,
            } => ColumnTest::Values {
                allowed,
                include_blanks: *include_blanks,
                dates,
            },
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
        };
        out.push((col, test));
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
    tests.iter().all(|(col, test)| {
        let shown = shown_text_at(wb, culture, store, row, *col);
        test.passes(&store.get_value_at(row, *col), &shown, wb.date_system_1904)
    })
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
            Some(ColumnFilterKind::Values { .. }) | None => return String::new(),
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
                _ => ColumnFilterKind::Top {
                    count: self
                        .stored_operand(value)
                        .parse::<f64>()
                        .ok()
                        .filter(|n| *n >= 1.0)
                        .ok_or(WasmEngineError::InvalidFilterCount)?,
                    percent: op.ends_with("Percent"),
                    bottom: op.starts_with("bottom"),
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
    fn stored_operand(&self, typed: &str) -> String {
        match classify_user_input(typed.trim(), &self.culture, self.wb.date_system_1904, false, true) {
            ClassifiedCellInput::Number { value, .. } => value.to_string(),
            _ => typed.trim().to_string(),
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

    /// Stores `state` and hides exactly the rows it does not let through.
    pub(crate) fn apply_filter_state(
        &mut self,
        sheet: u16,
        state: AutoFilterState,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let store = &self.wb.sheets[sheet as usize];
        let sheet_id = store.id;
        let mut edits = Vec::new();
        if let Some(rect) = rspreadsheet_model::resolve_stable_range(&state.range, &store.rows, &store.cols) {
            let rows = rect.top_row + 1..=rect.bottom_row;
            let tests = column_tests(store, &state, &rows);
            self.push_row_visibility(&mut edits, sheet, rows, |row| {
                !row_passes(&self.wb, &self.culture, store, &tests, row)
            });
        }
        edits.push(SheetEdit::AutoFilter(sheet_id, Some(state)));
        self.apply_edits(edits, now_ms)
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
}
