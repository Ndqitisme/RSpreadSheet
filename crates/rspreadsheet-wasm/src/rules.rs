//! Rules and metadata attached to a sheet: data validation, conditional formatting, hyperlinks and
//! defined names, for [`WorkbookEngine`].
//!
//! Formulas and values go out and come in as the user types them, in the language of the workbook,
//! and are stored in OpenXML form. Rules are returned as JSON; the UI sends one back as flat
//! `[path, text, path, text, ...]` pairs (see `flattenFields` in `packages/core/src/backend.ts`).

use std::collections::HashMap;
use std::fmt::Write as _;

use rspreadsheet_calc::ast::BuiltinOrLambda;
use rspreadsheet_calc::{
    EvalScalar, EvalSession, EvalValue, SheetTarget, excel_scalar_cmp, excel_scalar_eq,
    parse_formula, parse_formula_with_culture,
};
use rspreadsheet_layout::{RuleFormulas, RuleValue};
use rspreadsheet_model::{
    CfValueObject, ComparisonOperator, ConditionalFormatKind, ConditionalFormatRule,
    DataValidationKind, DataValidationRule, DefinedName, DxfStyle, Hyperlink, IconSetKind, RuleId,
    StableRange, TextOperator, TimePeriod, UnderlineStyle, ValidationErrorStyle, parse_a1_cell,
    resolve_stable_range, rule_base_cell,
};
use rspreadsheet_xlsx::xlsx::translate_shared_formula;

use super::ui::{JsonFields, SheetEdit, push_css_color, push_json_str, rects_from};
use super::*;

/// Longest list of values Excel accepts in a validation rule.
const MAX_LIST_CHARS: usize = 255;
const MAX_NAME_CHARS: usize = 255;

pub(crate) type CellPos = (u32, u32);
type Named<T, const N: usize> = [(&'static str, T); N];

const OPERATORS: Named<ComparisonOperator, 8> = [
    ("between", ComparisonOperator::Between),
    ("notBetween", ComparisonOperator::NotBetween),
    ("equal", ComparisonOperator::Equal),
    ("notEqual", ComparisonOperator::NotEqual),
    ("greaterThan", ComparisonOperator::GreaterThan),
    ("lessThan", ComparisonOperator::LessThan),
    ("greaterThanOrEqual", ComparisonOperator::GreaterOrEqual),
    ("lessThanOrEqual", ComparisonOperator::LessOrEqual),
];
const TEXT_OPERATORS: Named<TextOperator, 4> = [
    ("contains", TextOperator::Contains),
    ("notContains", TextOperator::NotContains),
    ("beginsWith", TextOperator::BeginsWith),
    ("endsWith", TextOperator::EndsWith),
];
const ERROR_STYLES: Named<ValidationErrorStyle, 3> = [
    ("stop", ValidationErrorStyle::Stop),
    ("warning", ValidationErrorStyle::Warning),
    ("information", ValidationErrorStyle::Information),
];
const ICON_SETS: Named<IconSetKind, 10> = [
    ("3Arrows", IconSetKind::Arrows3),
    ("3TrafficLights1", IconSetKind::TrafficLights3),
    ("3Flags", IconSetKind::Flags3),
    ("3Symbols", IconSetKind::Symbols3),
    ("4Arrows", IconSetKind::Arrows4),
    ("4Rating", IconSetKind::Ratings4),
    ("4TrafficLights", IconSetKind::TrafficLights4),
    ("5Arrows", IconSetKind::Arrows5),
    ("5Quarters", IconSetKind::Quarters5),
    ("5Rating", IconSetKind::Ratings5),
];

fn name_of<T: PartialEq>(table: &[(&'static str, T)], value: &T) -> &'static str {
    table
        .iter()
        .find(|(_, v)| v == value)
        .map_or("", |(name, _)| name)
}

/// A rule as sent by the UI.
struct Fields(HashMap<String, String>);

impl Fields {
    /// `None` when there are no fields, which asks for the rule to be removed.
    fn new(pairs: Vec<String>) -> Option<Self> {
        let mut pairs = pairs.into_iter();
        let mut fields = HashMap::new();
        while let (Some(path), Some(text)) = (pairs.next(), pairs.next()) {
            fields.insert(path, text);
        }
        (!fields.is_empty()).then_some(Self(fields))
    }

    fn text(&self, path: &str) -> &str {
        self.0.get(path).map_or("", String::as_str)
    }

    fn non_empty(&self, path: &str) -> Option<String> {
        Some(self.text(path))
            .filter(|t| !t.trim().is_empty())
            .map(str::to_string)
    }

    fn flag(&self, path: &str) -> bool {
        self.text(path) == "true"
    }

    fn color(&self, path: &str) -> Option<u32> {
        let rgb = self.text(path).strip_prefix('#')?;
        Some(0xFF00_0000 | u32::from_str_radix(rgb, 16).ok()?)
    }

    fn choice<T: Copy>(
        &self,
        path: &str,
        table: &[(&'static str, T)],
    ) -> Result<T, WasmEngineError> {
        let name = self.text(path);
        table
            .iter()
            .find(|(n, _)| *n == name)
            .map(|&(_, value)| value)
            .ok_or_else(|| self.invalid(path))
    }

    fn number<T: std::str::FromStr>(&self, path: &str) -> Result<T, WasmEngineError> {
        self.text(path)
            .trim()
            .parse()
            .map_err(|_| self.invalid(path))
    }

    fn invalid(&self, path: &str) -> WasmEngineError {
        WasmEngineError::InvalidRule(format!("{path}={}", self.text(path)))
    }
}

/// How a rule value typed without `=` is read.
#[derive(Clone, Copy, PartialEq)]
enum ValueType {
    Number,
    Date,
    Time,
    /// Also takes text.
    Cell,
}

/// One entry of a validation list.
struct ListItem {
    label: String,
    /// What to type into a cell to get the value.
    input: String,
    value: EvalScalar,
}

/// Evaluates the formulas of rules for [`WorkbookEngine::render_viewport`].
pub(crate) struct CalcRuleFormulas<'a> {
    pub wb: &'a Workbook,
    pub calc: &'a CalcGraph,
    pub verbatim_formulas: &'a HashMap<CellCoord, VerbatimFormulaRecord>,
    pub verbatim_fid_to_coord: &'a HashMap<FormulaId, CellCoord>,
}

impl CalcRuleFormulas<'_> {
    /// Runs `read` on the value of `formula`, written for the cell `base`, at the cell `at`. Cells
    /// in `typed` have the value given there.
    fn with_value<T>(
        &self,
        formula: &str,
        base: CellPos,
        at: (CellCoord, CellPos),
        typed: &HashMap<CellCoord, EvalScalar>,
        read: impl FnOnce(&mut EvalSession<'_>, EvalValue) -> T,
    ) -> Option<T> {
        self.with_value_and_spills(formula, base, at, typed, None, read)
    }

    fn with_value_and_spills<T>(
        &self,
        formula: &str,
        base: CellPos,
        at: (CellCoord, CellPos),
        typed: &HashMap<CellCoord, EvalScalar>,
        spills: Option<&HashMap<CellCoord, Option<VisualRect>>>,
        read: impl FnOnce(&mut EvalSession<'_>, EvalValue) -> T,
    ) -> Option<T> {
        let formula = translate_shared_formula(formula, base, at.1);
        let ast = parse_formula(self.wb, at.0.sheet, &formula).ok()?;
        let mut session = self.calc.session_at_with_spills(self.wb, at.0, typed, spills);
        let value = session.eval_expr(at.0.sheet, &ast, &Default::default());
        Some(read(&mut session, value))
    }
}

impl RuleFormulas for CalcRuleFormulas<'_> {
    fn evaluate(&self, sheet: SheetId, formula: &str, base: CellPos, at: CellPos) -> RuleValue {
        let Some((row, col)) = self.wb.sheet(sheet).and_then(|s| s.cell_ids_at(at.0, at.1)) else {
            return RuleValue::Invalid;
        };
        let at = (CellCoord::new(sheet, row, col), at);
        let value = self.with_value(formula, base, at, &HashMap::new(), |session, value| {
            session.to_scalar(&value)
        });
        match value {
            Some(EvalScalar::Empty) => RuleValue::Empty,
            Some(EvalScalar::Number(n)) => RuleValue::Number(n),
            Some(EvalScalar::Bool(b)) => RuleValue::Bool(b),
            Some(EvalScalar::Text(text)) => RuleValue::Text(text.to_string()),
            Some(EvalScalar::Error(_)) | None => RuleValue::Invalid,
        }
    }

    fn formula_display(&self, formula_id: FormulaId) -> Option<String> {
        if formula_id.0 >= VERBATIM_FORMULA_ID_BASE {
            let coord = self.verbatim_fid_to_coord.get(&formula_id)?;
            return self
                .verbatim_formulas
                .get(coord)
                .map(|v| v.display_formula.clone());
        }
        let formatted = self
            .calc
            .format_formula(self.wb, formula_id, FormulaDialect::DisplayLocale);
        if formatted.is_empty() {
            None
        } else {
            Some(formatted)
        }
    }
}

/// Entries of a list written into the rule itself (`"Có,Không"`); `None` for a formula.
fn literal_list(source: &str) -> Option<Vec<&str>> {
    let inner = source.trim().strip_prefix('"')?.strip_suffix('"')?;
    (!inner.replace("\"\"", "").contains('"')).then(|| inner.split(',').map(str::trim).collect())
}

fn parse_time(text: &str) -> Option<f64> {
    super::try_parse_time(text).map(|(serial, _)| serial)
}

fn compare(a: &EvalScalar, operator: ComparisonOperator, b: &EvalScalar, c: &EvalScalar) -> bool {
    use std::cmp::Ordering::{Equal, Greater, Less};
    let (Ok(b), Ok(c)) = (excel_scalar_cmp(a, b), excel_scalar_cmp(a, c)) else {
        return false;
    };
    match operator {
        // Excel takes the two limits in either order.
        ComparisonOperator::Between => (b != Less && c != Greater) || (b != Greater && c != Less),
        ComparisonOperator::NotBetween => {
            !((b != Less && c != Greater) || (b != Greater && c != Less))
        }
        ComparisonOperator::Equal => b == Equal,
        ComparisonOperator::NotEqual => b != Equal,
        ComparisonOperator::GreaterThan => b == Greater,
        ComparisonOperator::LessThan => b == Less,
        ComparisonOperator::GreaterOrEqual => b != Less,
        ComparisonOperator::LessOrEqual => b != Greater,
    }
}

/// A name Excel accepts: letters, digits, `_`, `.` and `\`, not starting with a digit or a dot and
/// not readable as a cell.
fn is_valid_name(name: &str) -> bool {
    let is_r1c1 = |name: &str| {
        let rest = name.to_ascii_uppercase();
        let rest = rest.strip_prefix('R').map_or(rest.as_str(), |r| {
            r.trim_start_matches(|c: char| c.is_ascii_digit())
        });
        matches!(rest.strip_prefix('C').unwrap_or(rest), digits if digits.bytes().all(|b| b.is_ascii_digit()))
    };
    name.chars().count() <= MAX_NAME_CHARS
        && name.starts_with(|c: char| c.is_alphabetic() || c == '_' || c == '\\')
        && name
            .chars()
            .all(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\'))
        && parse_a1_cell(name).is_none()
        && !is_r1c1(name)
        && !["TRUE", "FALSE"].contains(&name.to_ascii_uppercase().as_str())
}

#[wasm_bindgen]
impl WorkbookEngine {
    /* ---------------------------------------------------------------- data validation */

    /// Validation rules of a sheet as JSON `DataValidation[]`. Their formulas are written for the
    /// active cell `(row, col)` where it belongs to the rule, else for the first cell of the rule.
    #[must_use]
    pub fn data_validations(&self, sheet: u16, row: u32, col: u32) -> String {
        let mut out = String::from("[");
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return "[]".to_string();
        };
        for rule in &store.data_validations {
            self.push_validation_json(&mut out, store, rule, (row, col));
        }
        out.push(']');
        out
    }

    /// Gives `ranges` the validation rule in `fields`, in place of what they had; no fields removes
    /// theirs. Formulas are written for the cell `(row, col)`.
    pub fn set_data_validation(
        &mut self,
        sheet: u16,
        ranges: &[u32],
        fields: Vec<String>,
        row: u32,
        col: u32,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_data_validation_native(sheet, ranges, fields, (row, col), now_ms)
            .map_err(js_err)
    }

    /// JSON `ValidationAlert` of the rule that `input`, typed into a cell, would break.
    #[must_use]
    pub fn validate_input(&self, sheet: u16, row: u32, col: u32, input: &str) -> Option<String> {
        let store = self.wb.sheets.get(sheet as usize)?;
        let rule = self.validation_at(sheet, row, col)?;
        if !rule.show_error_message || self.accepts(store, rule, (row, col), input) {
            return None;
        }
        let mut out = String::new();
        let mut json = JsonFields::open(&mut out);
        push_json_str(json.key("style"), name_of(&ERROR_STYLES, &rule.error_style));
        push_json_str(json.key("title"), rule.error_title.as_deref().unwrap_or(""));
        push_json_str(
            json.key("message"),
            rule.error_message.as_deref().unwrap_or(""),
        );
        json.close();
        Some(out)
    }

    /// Entries of the dropdown of a cell as JSON `ValidationListItem[]`, `None` when it has none.
    #[must_use]
    pub fn validation_list(&self, sheet: u16, row: u32, col: u32) -> Option<String> {
        let store = self.wb.sheets.get(sheet as usize)?;
        let rule = self.validation_at(sheet, row, col)?;
        let DataValidationKind::List {
            source,
            show_dropdown: true,
        } = &rule.kind
        else {
            return None;
        };
        let mut out = String::from("[");
        for item in self.list_items(store, rule, source, (row, col)) {
            open_item(&mut out);
            let mut json = JsonFields::open(&mut out);
            push_json_str(json.key("label"), &item.label);
            push_json_str(json.key("input"), &item.input);
            json.close();
        }
        out.push(']');
        Some(out)
    }

    /* ---------------------------------------------------------------- conditional formatting */

    /// Conditional formats of a sheet as JSON `ConditionalFormat[]`, the one applied first at the
    /// start. Formulas are written as in [`Self::data_validations`].
    #[must_use]
    pub fn conditional_formats(&self, sheet: u16, row: u32, col: u32) -> String {
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return "[]".to_string();
        };
        let mut rules: Vec<_> = store.conditional_formats.iter().collect();
        rules.sort_by_key(|rule| (rule.priority, rule.id.0));
        let mut out = String::from("[");
        for rule in rules {
            self.push_format_json(&mut out, store, rule, (row, col));
        }
        out.push(']');
        out
    }

    /// Replaces the conditional format `id`, or adds one above the others when `id` is empty, and
    /// returns its id. Formulas are written for the cell `(row, col)`.
    #[allow(clippy::too_many_arguments)]
    pub fn set_conditional_format(
        &mut self,
        sheet: u16,
        id: &str,
        ranges: &[u32],
        fields: Vec<String>,
        row: u32,
        col: u32,
        now_ms: f64,
    ) -> Result<String, JsValue> {
        self.set_conditional_format_native(sheet, id, ranges, fields, (row, col), now_ms)
            .map_err(js_err)
    }

    pub fn remove_conditional_format(
        &mut self,
        sheet: u16,
        id: &str,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.remove_conditional_format_native(sheet, id, now_ms)
            .map_err(js_err)
    }

    /// Applies the conditional formats in the order of `ids`.
    pub fn order_conditional_formats(
        &mut self,
        sheet: u16,
        ids: Vec<String>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.order_conditional_formats_native(sheet, &ids, now_ms)
            .map_err(js_err)
    }

    /// Takes `ranges` out of every conditional format of the sheet.
    pub fn clear_conditional_formats(
        &mut self,
        sheet: u16,
        ranges: &[u32],
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.clear_conditional_formats_native(sheet, ranges, now_ms)
            .map_err(js_err)
    }

    /* ---------------------------------------------------------------- hyperlinks */

    /// Hyperlinks of a sheet as JSON `CellHyperlink[]`.
    #[must_use]
    pub fn hyperlinks(&self, sheet: u16) -> String {
        let mut out = String::from("[");
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return "[]".to_string();
        };
        for (row, col, row_id, col_id, _) in store.iter_populated_cells() {
            let Some(link) = store.get_hyperlink(row_id, col_id) else {
                continue;
            };
            open_item(&mut out);
            let mut json = JsonFields::open(&mut out);
            let _ = write!(json.key("row"), "{row}");
            let _ = write!(json.key("col"), "{col}");
            push_link_json(json, link);
        }
        out.push(']');
        out
    }

    /// Link of a cell as JSON `HyperlinkTarget`, or `""`: its own one, or that of `=HYPERLINK(…)`.
    #[must_use]
    pub fn hyperlink_at(&self, sheet: u16, row: u32, col: u32) -> String {
        let mut out = String::new();
        let link = self.wb.sheets.get(sheet as usize).and_then(|store| {
            let (rid, cid) = store.cell_ids_at(row, col)?;
            let own = store.get_hyperlink(rid, cid).cloned();
            own.or_else(|| self.formula_link(CellCoord::new(store.id, rid, cid)))
        });
        if let Some(link) = link {
            push_link_json(JsonFields::open(&mut out), &link);
        }
        out
    }

    /// Links a cell to `target`, `location` or both; no fields removes its link.
    pub fn set_hyperlink(
        &mut self,
        sheet: u16,
        row: u32,
        col: u32,
        fields: Vec<String>,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_hyperlink_native(sheet, row, col, fields, now_ms)
            .map_err(js_err)
    }

    /* ---------------------------------------------------------------- defined names */

    /// Defined names of the workbook as JSON `DefinedName[]`.
    #[must_use]
    pub fn defined_names(&self) -> String {
        let mut names: Vec<_> = self.wb.defined_names.iter().collect();
        names.sort_by_key(|name| name.name.to_lowercase());
        let mut out = String::from("[");
        for name in names {
            let scope = name
                .scope
                .map(|id| self.wb.sheets.iter().position(|s| s.id == id));
            open_item(&mut out);
            let mut json = JsonFields::open(&mut out);
            push_json_str(json.key("name"), &name.name);
            match scope {
                Some(Some(sheet)) => {
                    let _ = write!(json.key("sheet"), "{sheet}");
                }
                _ => json.key("sheet").push_str("null"),
            }
            let home = name
                .scope
                .or_else(|| self.sheet_id_at(0))
                .unwrap_or(SheetId(0));
            push_json_str(json.key("formula"), &self.formula_out(home, &name.formula));
            push_json_str(json.key("comment"), name.comment.as_deref().unwrap_or(""));
            let _ = write!(json.key("hidden"), "{}", name.hidden);
            json.close();
        }
        out.push(']');
        out
    }

    /// Gives `name` the formula `formula` in the whole workbook, or only on `sheet`. An empty
    /// formula removes the name.
    pub fn set_defined_name(
        &mut self,
        sheet: Option<u16>,
        name: &str,
        formula: &str,
        comment: &str,
        now_ms: f64,
    ) -> Result<(), JsValue> {
        self.set_defined_name_native(sheet, name, formula, comment, now_ms)
            .map_err(js_err)
    }
}

fn push_link_json(mut json: JsonFields<'_>, link: &Hyperlink) {
    push_json_str(json.key("target"), &link.target);
    for (name, text) in [
        ("location", &link.location),
        ("tooltip", &link.tooltip),
        ("display", &link.display),
    ] {
        if let Some(text) = text {
            push_json_str(json.key(name), text);
        }
    }
    json.close();
}

/// Starts the next element of a JSON array.
fn open_item(out: &mut String) {
    if !out.ends_with('[') {
        out.push(',');
    }
}

fn js_err(err: WasmEngineError) -> JsValue {
    JsValue::from_str(&err.to_string())
}

fn rule_id(text: &str) -> Option<RuleId> {
    text.parse().ok().map(RuleId)
}

/// The cell the formulas of a rule are shown for.
fn shown_for(store: &SheetStore, ranges: &[StableRange], active: CellPos) -> Option<CellPos> {
    let base = rule_base_cell(ranges, store)?;
    let holds = |r: &StableRange| {
        resolve_stable_range(r, &store.rows, &store.cols)
            .is_some_and(|r| r.contains(active.0, active.1))
    };
    Some(if ranges.iter().any(holds) {
        active
    } else {
        base
    })
}

fn push_place_json(
    json: &mut JsonFields<'_>,
    store: &SheetStore,
    id: RuleId,
    ranges: &[StableRange],
    at: CellPos,
) {
    let _ = write!(json.key("id"), "\"{}\"", id.0);
    let out = json.key("ranges");
    out.push('[');
    for range in ranges {
        if let Some(r) = resolve_stable_range(range, &store.rows, &store.cols) {
            open_item(out);
            let _ = write!(
                out,
                "{{\"startRow\":{},\"startCol\":{},\"endRow\":{},\"endCol\":{}}}",
                r.top_row, r.left_col, r.bottom_row, r.right_col
            );
        }
    }
    out.push(']');
    let _ = write!(json.key("at"), "{{\"row\":{},\"col\":{}}}", at.0, at.1);
}

impl WorkbookEngine {
    /* ---------------------------------------------------------------- values and formulas */

    /// Localized form of an OpenXML formula, with its `=`.
    fn formula_out(&self, sheet: SheetId, formula: &str) -> String {
        parse_formula(&self.wb, sheet, formula).map_or_else(
            |_| format!("={formula}"),
            |ast| {
                format_expr_ast(
                    &self.wb,
                    sheet,
                    &ast,
                    FormulaDialect::DisplayLocale,
                    &self.culture,
                )
            },
        )
    }

    fn formula_in(&self, sheet: SheetId, formula: &str) -> Result<String, WasmEngineError> {
        let ast = parse_formula_with_culture(&self.wb, sheet, formula, &self.culture)?;
        if let Some(bad_idx) = ast.invalid_external_workbook_index(self.external_link_count) {
            return Err(WasmEngineError::InvalidExternalLink {
                index: bad_idx,
                max_links: self.external_link_count,
            });
        }
        Ok(format_expr_ast(
            &self.wb,
            sheet,
            &ast,
            FormulaDialect::OpenXmlXlfn,
            &self.culture,
        ))
    }

    /// Value of a rule as the user would type it.
    fn value_out(&self, sheet: SheetId, formula: &str, value_type: ValueType) -> String {
        if let Ok(n) = formula.parse::<f64>() {
            let text = match value_type {
                ValueType::Date => self.date_edit_text(n),
                ValueType::Time if (0.0..1.0).contains(&n) => {
                    let seconds = (n * 86_400.0).round() as u32;
                    let (h, m, s) = (seconds / 3600, seconds / 60 % 60, seconds % 60);
                    Some(if s == 0 {
                        format!("{h:02}:{m:02}")
                    } else {
                        format!("{h:02}:{m:02}:{s:02}")
                    })
                }
                _ => None,
            };
            return text.unwrap_or_else(|| self.number_edit_text(n));
        }
        if value_type == ValueType::Cell {
            let quoted = formula.strip_prefix('"').and_then(|f| f.strip_suffix('"'));
            if let Some(text) = quoted.map(|t| t.replace("\"\"", "\u{1f}")) {
                let is_text = matches!(self.classify(&text), ClassifiedCellInput::Text { .. });
                if !text.contains('"') && is_text {
                    return text.replace('\u{1f}', "\"");
                }
            }
        }
        self.formula_out(sheet, formula)
    }

    fn value_in(
        &self,
        sheet: SheetId,
        text: &str,
        value_type: ValueType,
    ) -> Result<String, WasmEngineError> {
        if text.starts_with('=') {
            return self.formula_in(sheet, text);
        }
        if let (ValueType::Time, Some(time)) = (value_type, parse_time(text)) {
            return Ok(time.to_string());
        }
        match self.classify(text) {
            ClassifiedCellInput::Number { value, .. } => Ok(value.to_string()),
            ClassifiedCellInput::Bool(b) if value_type == ValueType::Cell => {
                Ok((if b { "TRUE" } else { "FALSE" }).to_string())
            }
            ClassifiedCellInput::Text { text, .. } if value_type == ValueType::Cell => {
                Ok(format!("\"{}\"", text.replace('"', "\"\"")))
            }
            _ => Err(WasmEngineError::InvalidRuleValue(text.to_string())),
        }
    }

    fn classify(&self, text: &str) -> ClassifiedCellInput {
        classify_user_input(text, &self.culture, self.wb.date_system_1904, false, true)
    }

    /// Text typed for a list becomes `"a,b"`, as the file wants it.
    fn list_in(&self, sheet: SheetId, text: &str) -> Result<String, WasmEngineError> {
        if text.starts_with('=') {
            return self.formula_in(sheet, text);
        }
        let mut items = Vec::new();
        for item in text
            .split(self.culture.list_sep)
            .map(str::trim)
            .filter(|i| !i.is_empty())
        {
            let item = match try_parse_culture_number(item, &self.culture) {
                Some((n, None)) => n.to_string(),
                _ => item.replace('"', "\"\""),
            };
            if item.contains(',') {
                return Err(WasmEngineError::ListItemWithComma(item));
            }
            items.push(item);
        }
        let list = items.join(",");
        if list.is_empty() {
            return Err(WasmEngineError::InvalidRuleValue(text.to_string()));
        }
        if list.chars().count() > MAX_LIST_CHARS {
            return Err(WasmEngineError::ListTooLong);
        }
        Ok(format!("\"{list}\""))
    }

    /// Entry of a literal list in the language of the user.
    fn list_entry_out(&self, entry: &str) -> String {
        match entry.parse::<f64>() {
            Ok(n) if !has_significant_leading_zero(entry) => self.number_edit_text(n),
            _ => entry.replace("\"\"", "\""),
        }
    }

    /* ---------------------------------------------------------------- places */

    /// Anchors `ranges` on stable rows and columns, adding blank ones where the grid is too small.
    pub(crate) fn rule_ranges(
        &mut self,
        sheet: u16,
        rects: &[VisualRect],
    ) -> Result<Vec<StableRange>, WasmEngineError> {
        for r in rects {
            // Ranges that reach the end of the sheet stay open-ended.
            let row = if r.bottom_row == EXCEL_MAX_ROWS - 1 {
                r.top_row
            } else {
                r.bottom_row
            };
            let col = if r.right_col == EXCEL_MAX_COLS - 1 {
                r.left_col
            } else {
                r.right_col
            };
            self.coord_at(sheet, row, col)?;
        }
        let store = &self.wb.sheets[sheet as usize];
        Ok(rects
            .iter()
            .filter_map(|&r| store.stable_range(r))
            .collect())
    }

    /// `ranges` without `cuts`, when that changes them.
    pub(crate) fn cut(
        &self,
        store: &SheetStore,
        ranges: &[StableRange],
        cuts: &[VisualRect],
    ) -> Option<Vec<StableRange>> {
        let before: Vec<VisualRect> = ranges
            .iter()
            .filter_map(|r| resolve_stable_range(r, &store.rows, &store.cols))
            .collect();
        let mut after = before.clone();
        for &cut in cuts {
            after = after.into_iter().flat_map(|r| r.minus(cut)).collect();
        }
        (after != before).then(|| {
            after
                .into_iter()
                .filter_map(|r| store.stable_range(r))
                .collect()
        })
    }

    #[cfg(feature = "collab")]
    pub(crate) fn next_rule_id(&self, _sheet: &SheetStore) -> RuleId {
        self.with_collab_readonly(|c| c.next_rule_id())
    }

    #[cfg(not(feature = "collab"))]
    pub(crate) fn next_rule_id(&self, sheet: &SheetStore) -> RuleId {
        let formats = sheet.conditional_formats.iter().map(|r| r.id.0);
        let validations = sheet.data_validations.iter().map(|r| r.id.0);
        RuleId(formats.chain(validations).max().unwrap_or(0) + 1)
    }

    /// Brings `wb` up to date with the edits already made in the current edit group.
    pub(crate) fn sync_edit_group(&mut self) {
        #[cfg(feature = "collab")]
        if self.collab_bootstrapped {
            self.collab.project_if_stale(&mut self.wb);
        }
    }

    /* ---------------------------------------------------------------- data validation */

    fn validation_at(&self, sheet: u16, row: u32, col: u32) -> Option<&DataValidationRule> {
        let store = self.wb.sheets.get(sheet as usize)?;
        store.data_validations.iter().find(|rule| {
            rule.ranges.iter().any(|r| {
                resolve_stable_range(r, &store.rows, &store.cols)
                    .is_some_and(|r| r.contains(row, col))
            })
        })
    }

    fn push_validation_json(
        &self,
        out: &mut String,
        store: &SheetStore,
        rule: &DataValidationRule,
        active: CellPos,
    ) {
        let (Some(base), Some(at)) = (
            rule_base_cell(&rule.ranges, store),
            shown_for(store, &rule.ranges, active),
        ) else {
            return;
        };
        let moved = |formula: &str| translate_shared_formula(formula, base, at);
        let mut limits = None;
        open_item(out);
        let mut json = JsonFields::open(out);
        push_place_json(&mut json, store, rule.id, &rule.ranges, at);
        let kind = match &rule.kind {
            DataValidationKind::Any => "any",
            DataValidationKind::List {
                source,
                show_dropdown,
            } => {
                let text = match literal_list(source) {
                    Some(items) => items
                        .iter()
                        .map(|item| self.list_entry_out(item))
                        .collect::<Vec<_>>()
                        .join(&format!("{} ", self.culture.list_sep)),
                    None => self.formula_out(store.id, &moved(source)),
                };
                push_json_str(json.key("formula1"), &text);
                let _ = write!(json.key("dropdown"), "{show_dropdown}");
                "list"
            }
            DataValidationKind::Custom { formula } => {
                push_json_str(
                    json.key("formula1"),
                    &self.formula_out(store.id, &moved(formula)),
                );
                "custom"
            }
            DataValidationKind::Whole {
                operator,
                formula1,
                formula2,
            } => {
                limits = Some((operator, formula1, formula2, ValueType::Number));
                "whole"
            }
            DataValidationKind::Decimal {
                operator,
                formula1,
                formula2,
            } => {
                limits = Some((operator, formula1, formula2, ValueType::Number));
                "decimal"
            }
            DataValidationKind::TextLength {
                operator,
                formula1,
                formula2,
            } => {
                limits = Some((operator, formula1, formula2, ValueType::Number));
                "textLength"
            }
            DataValidationKind::Date {
                operator,
                formula1,
                formula2,
            } => {
                limits = Some((operator, formula1, formula2, ValueType::Date));
                "date"
            }
            DataValidationKind::Time {
                operator,
                formula1,
                formula2,
            } => {
                limits = Some((operator, formula1, formula2, ValueType::Time));
                "time"
            }
        };
        push_json_str(json.key("kind"), kind);
        if let Some((operator, formula1, formula2, value_type)) = limits {
            let mut value = |name, formula: &str| {
                push_json_str(
                    json.key(name),
                    &self.value_out(store.id, &moved(formula), value_type),
                );
            };
            value("formula1", formula1);
            if let Some(formula2) = formula2 {
                value("formula2", formula2);
            }
            push_json_str(json.key("operator"), name_of(&OPERATORS, operator));
        }
        for (name, on) in [
            ("allowBlank", rule.allow_blank),
            ("showInput", rule.show_input_message),
            ("showError", rule.show_error_message),
        ] {
            let _ = write!(json.key(name), "{on}");
        }
        for (name, text) in [
            ("inputTitle", &rule.prompt_title),
            ("inputMessage", &rule.prompt_message),
            ("errorTitle", &rule.error_title),
            ("errorMessage", &rule.error_message),
        ] {
            push_json_str(json.key(name), text.as_deref().unwrap_or(""));
        }
        push_json_str(
            json.key("errorStyle"),
            name_of(&ERROR_STYLES, &rule.error_style),
        );
        json.close();
    }

    /// The rule in `fields`, with its formulas as typed.
    fn validation_from(
        &self,
        fields: &Fields,
        id: RuleId,
        ranges: Vec<StableRange>,
        sheet: SheetId,
    ) -> Result<DataValidationRule, WasmEngineError> {
        let limits = |value_type| -> Result<_, WasmEngineError> {
            let operator = fields.choice("operator", &OPERATORS)?;
            let two = matches!(
                operator,
                ComparisonOperator::Between | ComparisonOperator::NotBetween
            );
            Ok((
                operator,
                self.value_in(sheet, fields.text("formula1"), value_type)?,
                two.then(|| self.value_in(sheet, fields.text("formula2"), value_type))
                    .transpose()?,
            ))
        };
        let kind = match fields.text("kind") {
            "any" => DataValidationKind::Any,
            "list" => DataValidationKind::List {
                source: self.list_in(sheet, fields.text("formula1"))?,
                show_dropdown: fields.flag("dropdown"),
            },
            "custom" => DataValidationKind::Custom {
                formula: self.formula_in(sheet, fields.text("formula1"))?,
            },
            "whole" => {
                let (operator, formula1, formula2) = limits(ValueType::Number)?;
                DataValidationKind::Whole {
                    operator,
                    formula1,
                    formula2,
                }
            }
            "decimal" => {
                let (operator, formula1, formula2) = limits(ValueType::Number)?;
                DataValidationKind::Decimal {
                    operator,
                    formula1,
                    formula2,
                }
            }
            "textLength" => {
                let (operator, formula1, formula2) = limits(ValueType::Number)?;
                DataValidationKind::TextLength {
                    operator,
                    formula1,
                    formula2,
                }
            }
            "date" => {
                let (operator, formula1, formula2) = limits(ValueType::Date)?;
                DataValidationKind::Date {
                    operator,
                    formula1,
                    formula2,
                }
            }
            "time" => {
                let (operator, formula1, formula2) = limits(ValueType::Time)?;
                DataValidationKind::Time {
                    operator,
                    formula1,
                    formula2,
                }
            }
            _ => return Err(fields.invalid("kind")),
        };
        Ok(DataValidationRule {
            id,
            ranges,
            kind,
            allow_blank: fields.flag("allowBlank"),
            show_input_message: fields.flag("showInput"),
            prompt_title: fields.non_empty("inputTitle"),
            prompt_message: fields.non_empty("inputMessage"),
            show_error_message: fields.flag("showError"),
            error_style: fields.choice("errorStyle", &ERROR_STYLES)?,
            error_title: fields.non_empty("errorTitle"),
            error_message: fields.non_empty("errorMessage"),
        })
    }

    /// Pure-Rust native equivalent of [`Self::set_data_validation`].
    pub fn set_data_validation_native(
        &mut self,
        sheet: u16,
        ranges: &[u32],
        fields: Vec<String>,
        at: CellPos,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        self.sync_edit_group();
        let rects = rects_from(ranges);
        let new_ranges = self.rule_ranges(sheet, &rects)?;
        let store = &self.wb.sheets[sheet as usize];

        let mut edits = Vec::new();
        let mut replaced = None;
        for rule in &store.data_validations {
            let Some(ranges) = self.cut(store, &rule.ranges, &rects) else {
                continue;
            };
            let next = match (
                rule_base_cell(&rule.ranges, store),
                rule_base_cell(&ranges, store),
            ) {
                (Some(from), Some(to)) => {
                    let mut next = DataValidationRule {
                        ranges,
                        ..rule.clone()
                    };
                    move_formulas(next.kind.formulas_mut(), from, to);
                    Some(next)
                }
                // Changing a whole rule keeps it the same rule for everyone editing it.
                _ => {
                    replaced = replaced.or(Some(rule.id));
                    None
                }
            };
            edits.push(SheetEdit::Validation(sheet_id, rule.id, next));
        }
        if let (Some(fields), Some(base)) =
            (Fields::new(fields), rule_base_cell(&new_ranges, store))
        {
            let id = replaced.unwrap_or_else(|| self.next_rule_id(store));
            let mut rule = self.validation_from(&fields, id, new_ranges, sheet_id)?;
            move_formulas(rule.kind.formulas_mut(), at, base);
            edits.retain(|edit| !matches!(edit, SheetEdit::Validation(_, old, None) if *old == id));
            edits.push(SheetEdit::Validation(sheet_id, id, Some(rule)));
        }
        self.apply_edits(edits, now_ms)
    }

    /// Whether `input` typed into the cell `at` satisfies `rule`.
    fn accepts(
        &self,
        store: &SheetStore,
        rule: &DataValidationRule,
        at: CellPos,
        input: &str,
    ) -> bool {
        let (Some((row, col)), Some(base)) = (
            store.cell_ids_at(at.0, at.1),
            rule_base_cell(&rule.ranges, store),
        ) else {
            return true;
        };
        let coord = CellCoord::new(store.id, row, col);
        let place = (coord, at);
        let formulas = CalcRuleFormulas {
            wb: &self.wb,
            calc: &self.calc,
            verbatim_formulas: &self.verbatim_formulas,
            verbatim_fid_to_coord: &self.verbatim_fid_to_coord,
        };
        let none = HashMap::new();

        let is_text = is_explicit_text_style(self.wb.styles.get(store.get_cell(row, col).style));
        let value = match classify_user_input(
            input,
            &self.culture,
            self.wb.date_system_1904,
            is_text,
            true,
        ) {
            ClassifiedCellInput::Empty => EvalScalar::Empty,
            ClassifiedCellInput::Number { value, .. } => EvalScalar::Number(value),
            ClassifiedCellInput::Bool(b) => EvalScalar::Bool(b),
            ClassifiedCellInput::Error(e) => EvalScalar::Error(e),
            ClassifiedCellInput::Text { text, .. } => match (&rule.kind, parse_time(&text)) {
                (DataValidationKind::Time { .. }, Some(time)) => EvalScalar::Number(time),
                _ => EvalScalar::Text(text.into()),
            },
            ClassifiedCellInput::Formula(formula) => {
                let Ok(formula) = self.formula_in(store.id, &formula) else {
                    // The formula itself is reported when it is stored.
                    return true;
                };
                formulas
                    .with_value(&formula, at, place, &none, |s, value| {
                        let value = s.finalize_top_level(value);
                        s.to_scalar(&value)
                    })
                    .unwrap_or_default()
            }
        };
        if value.is_empty() {
            return rule.allow_blank || rule.kind == DataValidationKind::Any;
        }

        let within = |value: EvalScalar, operator, formula1: &str, formula2: &Option<String>| {
            let limit = |formula: &str| {
                formulas
                    .with_value(formula, base, place, &none, |s, v| s.to_scalar(&v))
                    .unwrap_or(EvalScalar::Error(CellError::Value))
            };
            let first = limit(formula1);
            let second = formula2.as_deref().map_or_else(|| first.clone(), limit);
            // As in Excel, a limit taken from a blank cell does not limit when blanks are ignored.
            (rule.allow_blank && (first.is_empty() || second.is_empty()))
                || compare(&value, operator, &first, &second)
        };
        match &rule.kind {
            DataValidationKind::Any => true,
            DataValidationKind::List { source, .. } => {
                let literal = literal_list(source).is_some();
                self.list_items(store, rule, source, at).iter().any(|item| {
                    let same = if literal {
                        item.value == value
                    } else {
                        excel_scalar_eq(&item.value, &value) == Ok(true)
                    };
                    same || item.label == input.trim()
                })
            }
            DataValidationKind::Custom { formula } => {
                let (typed, spills) = self
                    .calc
                    .eval_overlay_dependents_with_spills(&self.wb, coord, value);
                let result = formulas.with_value_and_spills(
                    formula,
                    base,
                    place,
                    &typed,
                    Some(&spills),
                    |s, v| s.to_scalar(&v),
                );
                match result {
                    Some(EvalScalar::Bool(b)) => b,
                    Some(EvalScalar::Number(n)) => n != 0.0,
                    _ => false,
                }
            }
            DataValidationKind::Whole {
                operator,
                formula1,
                formula2,
            } => {
                matches!(value, EvalScalar::Number(n) if n.fract() == 0.0)
                    && within(value, *operator, formula1, formula2)
            }
            DataValidationKind::Decimal {
                operator,
                formula1,
                formula2,
            }
            | DataValidationKind::Date {
                operator,
                formula1,
                formula2,
            }
            | DataValidationKind::Time {
                operator,
                formula1,
                formula2,
            } => {
                matches!(value, EvalScalar::Number(_))
                    && within(value, *operator, formula1, formula2)
            }
            DataValidationKind::TextLength {
                operator,
                formula1,
                formula2,
            } => value.to_text(&self.culture).is_ok_and(|text| {
                let length = EvalScalar::Number(text.encode_utf16().count() as f64);
                within(length, *operator, formula1, formula2)
            }),
        }
    }

    /// Entries of a validation list, without blank ones.
    fn list_items(
        &self,
        store: &SheetStore,
        rule: &DataValidationRule,
        source: &str,
        at: CellPos,
    ) -> Vec<ListItem> {
        if let Some(entries) = literal_list(source) {
            return entries
                .into_iter()
                .filter(|entry| !entry.is_empty())
                .map(|entry| self.typed_item(self.list_entry_out(entry)))
                .collect();
        }
        let (Some((row, col)), Some(base)) = (
            store.cell_ids_at(at.0, at.1),
            rule_base_cell(&rule.ranges, store),
        ) else {
            return Vec::new();
        };
        let formulas = CalcRuleFormulas {
            wb: &self.wb,
            calc: &self.calc,
            verbatim_formulas: &self.verbatim_formulas,
            verbatim_fid_to_coord: &self.verbatim_fid_to_coord,
        };
        let place = (CellCoord::new(store.id, row, col), at);
        let value = formulas.with_value(source, base, place, &HashMap::new(), |_, value| value);
        match value {
            Some(EvalValue::Reference(reference)) => {
                let mut items = Vec::new();
                for area in &reference.areas {
                    let SheetTarget::Local(id) = area.target else {
                        continue;
                    };
                    let Some(source) = self.wb.sheet(id) else {
                        continue;
                    };
                    source.for_each_cell_in_visual_rect(area.rect, |_, _, row, col, view| {
                        let value = EvalScalar::from_cell_value(&view.value, &self.wb.strings);
                        if !value.is_empty() {
                            let style = self.wb.styles.get(view.style);
                            items.push(ListItem {
                                label: self.display_text(&view, source.get_extra(row, col)),
                                input: self.edit_text(&view.value, style),
                                value,
                            });
                        }
                    });
                }
                items
            }
            Some(EvalValue::Array(array)) => self.typed_items(&array.values),
            Some(EvalValue::Scalar(value)) => self.typed_items(&[value]),
            _ => Vec::new(),
        }
    }

    fn typed_items(&self, values: &[EvalScalar]) -> Vec<ListItem> {
        values
            .iter()
            .filter_map(|value| value.to_text(&self.culture).ok())
            .filter(|text| !text.is_empty())
            .map(|text| self.typed_item(text))
            .collect()
    }

    fn typed_item(&self, text: String) -> ListItem {
        ListItem {
            value: match self.classify(&text) {
                ClassifiedCellInput::Number { value, .. } => EvalScalar::Number(value),
                ClassifiedCellInput::Bool(b) => EvalScalar::Bool(b),
                _ => EvalScalar::Text(text.as_str().into()),
            },
            input: text.clone(),
            label: text,
        }
    }

    /* ---------------------------------------------------------------- conditional formatting */

    fn push_format_json(
        &self,
        out: &mut String,
        store: &SheetStore,
        rule: &ConditionalFormatRule,
        active: CellPos,
    ) {
        let (Some(base), Some(at)) = (
            rule_base_cell(&rule.ranges, store),
            shown_for(store, &rule.ranges, active),
        ) else {
            return;
        };
        let moved = |formula: &str| translate_shared_formula(formula, base, at);
        open_item(out);
        let mut json = JsonFields::open(out);
        push_place_json(&mut json, store, rule.id, &rule.ranges, at);
        let _ = write!(json.key("stopIfTrue"), "{}", rule.stop_if_true);
        let mut points: Vec<(&CfValueObject, Option<u32>, bool)> = Vec::new();
        let kind = match &rule.kind {
            ConditionalFormatKind::CellValue {
                operator,
                formula1,
                formula2,
                ..
            } => {
                push_json_str(json.key("operator"), name_of(&OPERATORS, operator));
                for (name, formula) in [
                    ("formula1", Some(formula1)),
                    ("formula2", formula2.as_ref()),
                ] {
                    if let Some(formula) = formula {
                        let text = self.value_out(store.id, &moved(formula), ValueType::Cell);
                        push_json_str(json.key(name), &text);
                    }
                }
                "cellValue"
            }
            ConditionalFormatKind::Formula { formula, .. } => {
                push_json_str(
                    json.key("formula1"),
                    &self.formula_out(store.id, &moved(formula)),
                );
                "formula"
            }
            ConditionalFormatKind::Text { operator, text, .. } => {
                push_json_str(json.key("operator"), name_of(&TEXT_OPERATORS, operator));
                push_json_str(json.key("text"), text);
                "text"
            }
            ConditionalFormatKind::Blanks { blank: true, .. } => "blanks",
            ConditionalFormatKind::Blanks { .. } => "noBlanks",
            ConditionalFormatKind::Errors { error: true, .. } => "errors",
            ConditionalFormatKind::Errors { .. } => "noErrors",
            ConditionalFormatKind::Duplicates { unique: false, .. } => "duplicates",
            ConditionalFormatKind::Duplicates { .. } => "unique",
            ConditionalFormatKind::Top {
                rank,
                percent,
                bottom,
                ..
            } => {
                let _ = write!(json.key("rank"), "{rank}");
                let _ = write!(json.key("percent"), "{percent}");
                let _ = write!(json.key("bottom"), "{bottom}");
                "top"
            }
            ConditionalFormatKind::Average {
                below,
                or_equal,
                std_dev,
                ..
            } => {
                let _ = write!(json.key("below"), "{below}");
                let _ = write!(json.key("orEqual"), "{or_equal}");
                let _ = write!(json.key("stdDev"), "{std_dev}");
                "average"
            }
            ConditionalFormatKind::TimePeriod { period, .. } => {
                push_json_str(json.key("period"), period.name());
                "timePeriod"
            }
            ConditionalFormatKind::ColorScale { min, mid, max } => {
                points.extend(
                    [Some(min), mid.as_ref(), Some(max)]
                        .into_iter()
                        .flatten()
                        .map(|(point, argb)| (point, Some(*argb), true)),
                );
                "colorScale"
            }
            ConditionalFormatKind::DataBar {
                min,
                max,
                fill_argb,
                show_value,
                ..
            } => {
                points.extend([(min, None, true), (max, None, true)]);
                push_css_color(json.key("color"), *fill_argb);
                let _ = write!(json.key("showValue"), "{show_value}");
                "dataBar"
            }
            ConditionalFormatKind::IconSet {
                kind,
                thresholds,
                reverse,
                show_value,
            } => {
                points.extend(
                    thresholds
                        .iter()
                        .map(|(point, or_equal)| (point, None, *or_equal)),
                );
                push_json_str(json.key("icons"), name_of(&ICON_SETS, kind));
                let _ = write!(json.key("reverse"), "{reverse}");
                let _ = write!(json.key("showValue"), "{show_value}");
                "iconSet"
            }
        };
        push_json_str(json.key("kind"), kind);
        if let Some(style) = rule.kind.style() {
            let mut fields = JsonFields::open(json.key("style"));
            for (name, on) in [
                ("bold", style.bold),
                ("italic", style.italic),
                (
                    "underline",
                    style.underline.map(UnderlineStyle::is_underlined),
                ),
                ("strike", style.strike),
            ] {
                if let Some(on) = on {
                    let _ = write!(fields.key(name), "{on}");
                }
            }
            for (name, argb) in [("fgColor", style.fg_argb), ("bgColor", style.bg_argb)] {
                if let Some(argb) = argb {
                    push_css_color(fields.key(name), argb);
                }
            }
            fields.close();
        }
        if !points.is_empty() {
            json.key("points").push('[');
            for (point, argb, or_equal) in points {
                let out = json.out();
                open_item(out);
                let mut fields = JsonFields::open(out);
                let (name, value) = match point {
                    CfValueObject::Min => ("min", None),
                    CfValueObject::Max => ("max", None),
                    CfValueObject::Number(n) => ("number", Some(self.number_edit_text(*n))),
                    CfValueObject::Percent(n) => ("percent", Some(self.number_edit_text(*n))),
                    CfValueObject::Percentile(n) => ("percentile", Some(self.number_edit_text(*n))),
                    CfValueObject::Formula(f) => {
                        ("formula", Some(self.formula_out(store.id, &moved(f))))
                    }
                };
                push_json_str(fields.key("type"), name);
                if let Some(value) = value {
                    push_json_str(fields.key("value"), &value);
                }
                if let Some(argb) = argb {
                    push_css_color(fields.key("color"), argb);
                }
                let _ = write!(fields.key("orEqual"), "{or_equal}");
                fields.close();
            }
            json.out().push(']');
        }
        json.close();
    }

    /// The rule body in `fields`. What the UI does not show of the rule it replaces is kept.
    fn format_from(
        &self,
        fields: &Fields,
        old: Option<&ConditionalFormatKind>,
        sheet: SheetId,
    ) -> Result<ConditionalFormatKind, WasmEngineError> {
        let style = || {
            let flag = |path| fields.non_empty(path).map(|on| on == "true");
            let old = old
                .and_then(ConditionalFormatKind::style)
                .cloned()
                .unwrap_or_default();
            DxfStyle {
                bold: flag("style.bold"),
                italic: flag("style.italic"),
                underline: match (flag("style.underline"), old.underline) {
                    (Some(true), Some(kind)) if kind.is_underlined() => Some(kind),
                    (on, _) => on.map(|on| {
                        if on {
                            UnderlineStyle::Single
                        } else {
                            UnderlineStyle::None
                        }
                    }),
                },
                strike: flag("style.strike"),
                fg_argb: fields.color("style.fgColor"),
                bg_argb: fields.color("style.bgColor"),
                ..old
            }
        };
        let point = |nth: usize| -> Result<CfValueObject, WasmEngineError> {
            let path = format!("points.{nth}.value");
            let text = fields.text(&path);
            let number = || {
                try_parse_culture_number(text, &self.culture)
                    .map(|(n, _)| n)
                    .ok_or_else(|| WasmEngineError::InvalidRuleValue(text.to_string()))
            };
            Ok(match fields.text(&format!("points.{nth}.type")) {
                "min" => CfValueObject::Min,
                "max" => CfValueObject::Max,
                "percent" => CfValueObject::Percent(number()?),
                "percentile" => CfValueObject::Percentile(number()?),
                "number" => CfValueObject::Number(number()?),
                "formula" => CfValueObject::Formula(self.formula_in(sheet, text)?),
                _ => return Err(fields.invalid(&format!("points.{nth}.type"))),
            })
        };
        let point_count = (0..)
            .take_while(|n| fields.0.contains_key(&format!("points.{n}.type")))
            .count();
        let colored = |nth: usize| -> Result<(CfValueObject, u32), WasmEngineError> {
            let path = format!("points.{nth}.color");
            Ok((
                point(nth)?,
                fields.color(&path).ok_or_else(|| fields.invalid(&path))?,
            ))
        };
        Ok(match fields.text("kind") {
            "cellValue" => {
                let operator = fields.choice("operator", &OPERATORS)?;
                let two = matches!(
                    operator,
                    ComparisonOperator::Between | ComparisonOperator::NotBetween
                );
                ConditionalFormatKind::CellValue {
                    operator,
                    formula1: self.value_in(sheet, fields.text("formula1"), ValueType::Cell)?,
                    formula2: two
                        .then(|| self.value_in(sheet, fields.text("formula2"), ValueType::Cell))
                        .transpose()?,
                    style: style(),
                }
            }
            "formula" => ConditionalFormatKind::Formula {
                formula: self.formula_in(sheet, fields.text("formula1"))?,
                style: style(),
            },
            "text" => ConditionalFormatKind::Text {
                operator: fields.choice("operator", &TEXT_OPERATORS)?,
                text: fields.text("text").to_string(),
                style: style(),
            },
            kind @ ("blanks" | "noBlanks") => ConditionalFormatKind::Blanks {
                blank: kind == "blanks",
                style: style(),
            },
            kind @ ("errors" | "noErrors") => ConditionalFormatKind::Errors {
                error: kind == "errors",
                style: style(),
            },
            kind @ ("duplicates" | "unique") => ConditionalFormatKind::Duplicates {
                unique: kind == "unique",
                style: style(),
            },
            "top" => {
                let rank: u32 = fields.number("rank")?;
                let percent = fields.flag("percent");
                if rank == 0 || (percent && rank > 100) {
                    return Err(fields.invalid("rank"));
                }
                ConditionalFormatKind::Top {
                    rank,
                    percent,
                    bottom: fields.flag("bottom"),
                    style: style(),
                }
            }
            "average" => ConditionalFormatKind::Average {
                below: fields.flag("below"),
                or_equal: fields.flag("orEqual"),
                std_dev: fields.number("stdDev")?,
                style: style(),
            },
            "timePeriod" => ConditionalFormatKind::TimePeriod {
                period: TimePeriod::from_name(fields.text("period"))
                    .ok_or_else(|| fields.invalid("period"))?,
                style: style(),
            },
            "colorScale" => ConditionalFormatKind::ColorScale {
                min: colored(0)?,
                mid: (point_count > 2).then(|| colored(1)).transpose()?,
                max: colored(point_count.max(2) - 1)?,
            },
            "dataBar" => {
                let (border_argb, negative_fill_argb) = match old {
                    Some(&ConditionalFormatKind::DataBar {
                        border_argb,
                        negative_fill_argb,
                        ..
                    }) => (border_argb, negative_fill_argb),
                    _ => (None, None),
                };
                ConditionalFormatKind::DataBar {
                    min: point(0)?,
                    max: point(1)?,
                    fill_argb: fields
                        .color("color")
                        .ok_or_else(|| fields.invalid("color"))?,
                    border_argb,
                    negative_fill_argb,
                    show_value: fields.flag("showValue"),
                }
            }
            "iconSet" => ConditionalFormatKind::IconSet {
                kind: fields.choice("icons", &ICON_SETS)?,
                thresholds: (0..point_count)
                    .map(|n| Ok((point(n)?, fields.flag(&format!("points.{n}.orEqual")))))
                    .collect::<Result<_, WasmEngineError>>()?,
                reverse: fields.flag("reverse"),
                show_value: fields.flag("showValue"),
            },
            _ => return Err(fields.invalid("kind")),
        })
    }

    /// Pure-Rust native equivalent of [`Self::set_conditional_format`].
    pub fn set_conditional_format_native(
        &mut self,
        sheet: u16,
        id: &str,
        ranges: &[u32],
        fields: Vec<String>,
        at: CellPos,
        now_ms: f64,
    ) -> Result<String, WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        self.sync_edit_group();
        let ranges = self.rule_ranges(sheet, &rects_from(ranges))?;
        let store = &self.wb.sheets[sheet as usize];
        let (Some(fields), Some(base)) = (Fields::new(fields), rule_base_cell(&ranges, store))
        else {
            return Err(WasmEngineError::InvalidRule("ranges".to_string()));
        };
        let old = store
            .conditional_formats
            .iter()
            .find(|rule| Some(rule.id) == rule_id(id));
        let mut edits = Vec::new();
        let priority = if let Some(existing) = old {
            existing.priority
        } else {
            let mut existing_rules: Vec<_> = store.conditional_formats.iter().collect();
            existing_rules.sort_by_key(|rule| (rule.priority, rule.id.0));
            for (idx, existing) in existing_rules.into_iter().enumerate() {
                let target_priority = (idx as i32).saturating_add(2);
                if existing.priority != target_priority {
                    let mut bumped = existing.clone();
                    bumped.priority = target_priority;
                    edits.push(SheetEdit::ConditionalFormat(
                        sheet_id,
                        bumped.id,
                        Some(bumped),
                    ));
                }
            }
            1
        };
        let mut rule = ConditionalFormatRule {
            id: rule_id(id).unwrap_or_else(|| self.next_rule_id(store)),
            ranges,
            priority,
            stop_if_true: false,
            kind: self.format_from(&fields, old.map(|rule| &rule.kind), sheet_id)?,
        };
        // Colour scales, data bars and icon sets do not have the option.
        rule.stop_if_true = fields.flag("stopIfTrue") && rule.kind.style().is_some();
        move_formulas(rule.kind.formulas_mut(), at, base);
        let id = rule.id;
        edits.push(SheetEdit::ConditionalFormat(sheet_id, id, Some(rule)));
        self.apply_edits(edits, now_ms)?;
        Ok(id.0.to_string())
    }

    /// Pure-Rust native equivalent of [`Self::remove_conditional_format`].
    pub fn remove_conditional_format_native(
        &mut self,
        sheet: u16,
        id: &str,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        let edits = rule_id(id).map(|id| SheetEdit::ConditionalFormat(sheet_id, id, None));
        self.apply_edits(edits.into_iter().collect(), now_ms)
    }

    /// Pure-Rust native equivalent of [`Self::order_conditional_formats`].
    pub fn order_conditional_formats_native(
        &mut self,
        sheet: u16,
        ids: &[String],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        self.sync_edit_group();
        let rules = &self.wb.sheets[sheet as usize].conditional_formats;
        let mut ordered: Vec<&ConditionalFormatRule> = Vec::with_capacity(rules.len());
        let mut seen = HashSet::with_capacity(rules.len());
        for id in ids {
            if let Some(rule) = rules.iter().find(|rule| Some(rule.id) == rule_id(id)) {
                if seen.insert(rule.id) {
                    ordered.push(rule);
                }
            }
        }
        let mut rest: Vec<&ConditionalFormatRule> = rules
            .iter()
            .filter(|rule| !seen.contains(&rule.id))
            .collect();
        rest.sort_by_key(|rule| (rule.priority, rule.id.0));
        ordered.extend(rest);
        let edits = ordered
            .into_iter()
            .zip(1..)
            .filter(|(rule, priority)| rule.priority != *priority)
            .map(|(rule, priority)| {
                let rule = ConditionalFormatRule {
                    priority,
                    ..rule.clone()
                };
                SheetEdit::ConditionalFormat(sheet_id, rule.id, Some(rule))
            })
            .collect();
        self.apply_edits(edits, now_ms)
    }

    /// Pure-Rust native equivalent of [`Self::clear_conditional_formats`].
    pub fn clear_conditional_formats_native(
        &mut self,
        sheet: u16,
        ranges: &[u32],
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let sheet_id = self.require_sheet_id(sheet)?;
        self.sync_edit_group();
        let rects = rects_from(ranges);
        self.rule_ranges(sheet, &rects)?;
        let store = &self.wb.sheets[sheet as usize];
        let edits = store
            .conditional_formats
            .iter()
            .filter_map(|rule| {
                let ranges = self.cut(store, &rule.ranges, &rects)?;
                let next = match (
                    rule_base_cell(&rule.ranges, store),
                    rule_base_cell(&ranges, store),
                ) {
                    (Some(from), Some(to)) => {
                        let mut next = ConditionalFormatRule {
                            ranges,
                            ..rule.clone()
                        };
                        move_formulas(next.kind.formulas_mut(), from, to);
                        Some(next)
                    }
                    _ => None,
                };
                Some(SheetEdit::ConditionalFormat(sheet_id, rule.id, next))
            })
            .collect();
        self.apply_edits(edits, now_ms)
    }

    /* ---------------------------------------------------------------- hyperlinks and names */

    /// Address given to `HYPERLINK`. One that starts with `#` is a place in this workbook.
    fn formula_link(&self, at: CellCoord) -> Option<Hyperlink> {
        let fid = self.bound_formulas.get(&at)?.fid;
        let ExprAst::FuncCall {
            func: BuiltinOrLambda::Named(name),
            args,
        } = self.calc.ast_of(fid)?
        else {
            return None;
        };
        if !name.eq_ignore_ascii_case("HYPERLINK") {
            return None;
        }
        let typed = HashMap::new();
        let mut session = self.calc.session_at(&self.wb, at, &typed);
        let address = session.eval_expr(at.sheet, args.first()?, &Default::default());
        let EvalScalar::Text(address) = session.to_scalar(&address) else {
            return None;
        };
        Some(match address.strip_prefix('#') {
            Some(place) => Hyperlink {
                location: Some(place.to_string()),
                ..Hyperlink::default()
            },
            None => Hyperlink {
                target: address.to_string(),
                ..Hyperlink::default()
            },
        })
    }

    /// Pure-Rust native equivalent of [`Self::set_hyperlink`].
    pub fn set_hyperlink_native(
        &mut self,
        sheet: u16,
        row: u32,
        col: u32,
        fields: Vec<String>,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let at = self.coord_at(sheet, row, col)?;
        let link = Fields::new(fields).map(|fields| Hyperlink {
            target: fields.text("target").trim().to_string(),
            location: fields.non_empty("location"),
            tooltip: fields.non_empty("tooltip"),
            display: fields.non_empty("display"),
        });
        self.apply_edits(vec![SheetEdit::Hyperlink(at, link)], now_ms)
    }

    /// Pure-Rust native equivalent of [`Self::set_defined_name`].
    pub fn set_defined_name_native(
        &mut self,
        sheet: Option<u16>,
        name: &str,
        formula: &str,
        comment: &str,
        now_ms: f64,
    ) -> Result<(), WasmEngineError> {
        let scope = sheet
            .map(|sheet| self.require_sheet_id(sheet))
            .transpose()?;
        let name = name.trim();
        let old = self
            .wb
            .defined_names
            .iter()
            .find(|n| n.scope == scope && n.name.to_lowercase() == name.to_lowercase());
        let defined = if formula.trim().is_empty() {
            None
        } else {
            if !is_valid_name(name) {
                return Err(WasmEngineError::InvalidName(name.to_string()));
            }
            let home = scope.or_else(|| self.sheet_id_at(0)).unwrap_or(SheetId(0));
            Some(DefinedName {
                comment: Some(comment.to_string()).filter(|c| !c.is_empty()),
                hidden: old.is_some_and(|n| n.hidden),
                ..DefinedName::new(name, scope, self.formula_in(home, formula)?)
            })
        };
        self.apply_edits(
            vec![SheetEdit::Name(scope, name.to_string(), defined)],
            now_ms,
        )?;
        // Formulas that use the name now depend on other cells.
        self.reproject_all_live_formulas();
        self.recalculate();
        Ok(())
    }
}

/// Rewrites formulas written for the cell `from` for the cell `to`.
pub(crate) fn move_formulas(formulas: Vec<&mut String>, from: CellPos, to: CellPos) {
    for formula in formulas {
        *formula = translate_shared_formula(formula, from, to);
    }
}
