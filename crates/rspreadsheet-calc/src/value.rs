//! Runtime evaluation values (`EvalScalar`, `Array2D`, `ResolvedRef`, `LambdaCallable`, `EvalValue`),
//! Excel IEEE 754 15-digit coercion/comparison semantics, 2D array broadcasting, and `CustomFunction` SDK trait.

use std::cmp::Ordering;
use std::collections::HashMap;
use std::sync::Arc;

use rspreadsheet_locale::{
    NumberCulture, excel_float_cmp, excel_float_eq, format_general, parse_date_input,
    round_15_significant,
};
use rspreadsheet_model::{
    CellCoord, CellError, CellValue, EXCEL_MAX_COLS, EXCEL_MAX_ROWS, SheetId, SheetStore,
    StringInterner, VisualRect, Workbook,
};

use crate::ast::ExprAst;

/// Maximum string length (in Unicode scalar values / characters) allowed for a single Excel cell
/// string result (`32,767` chars). Operations exceeding this ceiling return `#VALUE!`.
pub const MAX_EXCEL_TEXT_CHARS: usize = 32_767;

/// Worksheet source for a resolved reference (either inside the local [`Workbook`] or an external
/// sheet supplied by [`crate::SheetReferenceResolver`]).
#[derive(Clone, PartialEq, Eq, Debug)]
pub enum SheetTarget {
    Local(SheetId),
    External(Box<str>),
}

/// Single rectangular reference area on a worksheet.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct ResolvedArea {
    pub target: SheetTarget,
    pub rect: VisualRect,
    /// True when created from a full-column (`D:D`) or full-row (`5:5`) reference so array
    /// materialization can clamp safely when needed while aggregation iterates the full span sparsely.
    pub whole_row_span: bool,
    pub whole_col_span: bool,
}

/// Single-area or multi-area (`(A1:B2, C3:D4)`) worksheet reference preserved lazily before value decay.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct ResolvedRef {
    pub areas: Vec<ResolvedArea>,
}

impl ResolvedRef {
    #[inline]
    pub fn single(
        target: SheetTarget,
        rect: VisualRect,
        whole_row_span: bool,
        whole_col_span: bool,
    ) -> Self {
        Self {
            areas: vec![ResolvedArea {
                target,
                rect,
                whole_row_span,
                whole_col_span,
            }],
        }
    }

    #[inline]
    pub fn first_area(&self) -> Option<&ResolvedArea> {
        self.areas.first()
    }

    #[inline]
    pub fn area_count(&self) -> usize {
        self.areas.len()
    }
}

/// Runtime scalar value (keeps text as `Arc<str>` during intermediate calculations so temporary
/// string operations never bloat `Workbook::strings` or require `&mut Workbook`).
#[derive(Clone, Debug, Default)]
pub enum EvalScalar {
    #[default]
    Empty,
    Number(f64),
    Bool(bool),
    Text(Arc<str>),
    Error(CellError),
}

impl PartialEq for EvalScalar {
    fn eq(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::Empty, Self::Empty) => true,
            (Self::Number(a), Self::Number(b)) => excel_float_eq(*a, *b),
            (Self::Bool(a), Self::Bool(b)) => a == b,
            (Self::Text(a), Self::Text(b)) => a == b,
            (Self::Error(a), Self::Error(b)) => a == b,
            _ => false,
        }
    }
}

impl EvalScalar {
    #[inline]
    pub fn from_f64(n: f64) -> Self {
        if !n.is_finite() {
            Self::Error(CellError::Num)
        } else if n == 0.0 {
            Self::Number(0.0)
        } else {
            Self::Number(n)
        }
    }

    #[inline]
    pub fn text(s: impl Into<Arc<str>>) -> Self {
        Self::Text(s.into())
    }

    /// Converts a stored [`CellValue`] into an [`EvalScalar`] using `strings` (`O(1)` `Arc::clone`
    /// for interned text with zero heap copy).
    #[inline]
    pub fn from_cell_value(val: &CellValue, strings: &StringInterner) -> Self {
        match *val {
            CellValue::Empty => Self::Empty,
            CellValue::Number(n) => Self::from_f64(n),
            CellValue::Bool(b) => Self::Bool(b),
            CellValue::Text(sid) => Self::Text(Arc::from(strings.get(sid))),
            CellValue::Error(e) => Self::Error(e),
        }
    }

    /// Interns any text payload into `wb.strings` to produce a model [`CellValue`].
    #[inline]
    pub fn into_cell_value(self, wb: &mut Workbook) -> CellValue {
        match self {
            Self::Empty => CellValue::Empty,
            Self::Number(n) => CellValue::from_f64(n),
            Self::Bool(b) => CellValue::Bool(b),
            Self::Text(s) => CellValue::Text(wb.strings.intern(&s)),
            Self::Error(e) => CellValue::Error(e),
        }
    }

    #[inline]
    pub const fn is_empty(&self) -> bool {
        matches!(self, Self::Empty)
    }

    #[inline]
    pub const fn as_error(&self) -> Option<CellError> {
        match *self {
            Self::Error(e) => Some(e),
            _ => None,
        }
    }

    /// Coerces a direct scalar operand/argument to `f64` following Excel rules:
    /// - `Empty` -> `0.0`
    /// - `Number(n)` -> `n`
    /// - `Bool(true)` -> `1.0`, `Bool(false)` -> `0.0`
    /// - `Text(s)` -> parses invariant/pinned numeric or trailing `%` or ISO/`dd/mm/yyyy` date; else `#VALUE!`
    /// - `Error(e)` -> `Err(e)`
    pub fn to_number(&self, date1904: bool) -> Result<f64, CellError> {
        match self {
            Self::Error(e) => Err(*e),
            Self::Empty => Ok(0.0),
            Self::Number(n) => {
                if n.is_finite() {
                    Ok(*n)
                } else {
                    Err(CellError::Num)
                }
            }
            Self::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
            Self::Text(s) => parse_scalar_text_to_number(s, date1904).ok_or(CellError::Value),
        }
    }

    /// Coerces to an integer via truncation (`trunc`), matching Excel integer argument truncation.
    #[inline]
    pub fn to_i64_trunc(&self, date1904: bool) -> Result<i64, CellError> {
        let n = self.to_number(date1904)?;
        let t = n.trunc();
        if t < (i64::MIN as f64) || t > (i64::MAX as f64) {
            Err(CellError::Num)
        } else {
            Ok(t as i64)
        }
    }

    /// Coerces a direct scalar operand/argument to `bool` following Excel rules:
    /// - `Empty` -> `false`
    /// - `Bool(b)` -> `b`
    /// - `Number(n)` -> `!excel_float_eq(n, 0.0)`
    /// - `Text("TRUE")` -> `true`, `Text("FALSE")` -> `false` (case-insensitive), else `#VALUE!`
    /// - `Error(e)` -> `Err(e)`
    pub fn to_bool(&self) -> Result<bool, CellError> {
        match self {
            Self::Error(e) => Err(*e),
            Self::Empty => Ok(false),
            Self::Bool(b) => Ok(*b),
            Self::Number(n) => Ok(!excel_float_eq(*n, 0.0)),
            Self::Text(s) => {
                let t = s.trim();
                if t.eq_ignore_ascii_case("TRUE") {
                    Ok(true)
                } else if t.eq_ignore_ascii_case("FALSE") {
                    Ok(false)
                } else {
                    Err(CellError::Value)
                }
            }
        }
    }

    /// Coerces a scalar value to text using `culture` (`Empty -> ""`, `Bool(true) -> "TRUE"`).
    pub fn to_text(&self, culture: &NumberCulture) -> Result<String, CellError> {
        match self {
            Self::Error(e) => Err(*e),
            Self::Empty => Ok(String::new()),
            Self::Text(s) => Ok(s.to_string()),
            Self::Bool(b) => Ok(if *b {
                "TRUE".to_string()
            } else {
                "FALSE".to_string()
            }),
            Self::Number(n) => Ok(format_general(*n, culture)),
        }
    }
}

/// Parses a standalone Excel time string (`"12:30"`, `"24:00:00"`, `"23:60:00"`, `"3:30 PM"`,
/// `"12:00:30.5 AM"`) into its numeric serial fraction (may be `>= 1.0` for overflowed hours such as
/// `"25:30"` -> `1.0625`, matching Excel coercion and `TIMEVALUE`).
pub fn parse_standalone_time_serial(s: &str) -> Option<f64> {
    let trimmed = s.trim();
    if trimmed.is_empty() || !trimmed.contains(':') {
        return None;
    }
    let (core, am_pm) = {
        let lower = trimmed.to_ascii_lowercase();
        if let Some(prefix) = lower.strip_suffix("am") {
            let cut = prefix.len();
            (&trimmed[..cut], Some(false))
        } else if let Some(prefix) = lower.strip_suffix("pm") {
            let cut = prefix.len();
            (&trimmed[..cut], Some(true))
        } else {
            (trimmed, None)
        }
    };
    let core = core.trim();
    let parts: Vec<&str> = core.split(':').collect();
    if parts.len() < 2 || parts.len() > 3 {
        return None;
    }
    if parts[0].is_empty()
        || !parts[0].bytes().all(|b| b.is_ascii_digit())
        || parts[1].is_empty()
        || !parts[1].bytes().all(|b| b.is_ascii_digit())
    {
        return None;
    }
    let mut hours: u64 = parts[0].parse().ok()?;
    let mins: u64 = parts[1].parse().ok()?;
    let secs: f64 = if let Some(sp) = parts.get(2) {
        if sp.is_empty() || sp.starts_with('+') || sp.starts_with('-') {
            return None;
        }
        let v: f64 = sp.parse().ok()?;
        if !v.is_finite() || v < 0.0 {
            return None;
        }
        v
    } else {
        0.0
    };
    if hours > 9999 || mins > 9999 || secs > 9999.0 {
        return None;
    }
    if let Some(is_pm) = am_pm {
        if hours > 12 {
            return None;
        }
        if is_pm {
            if hours < 12 {
                hours += 12;
            }
        } else if hours == 12 {
            hours = 0;
        }
    }
    let total_secs = (hours as f64) * 3600.0 + (mins as f64) * 60.0 + secs;
    if !total_secs.is_finite() || total_secs < 0.0 {
        return None;
    }
    Some(total_secs / 86_400.0)
}

/// Strips optional currency symbol (`$`, `€`, `£`, `¥`, `₫`), optional accounting parentheses
/// `($1,234.50)`, and strictly valid US 3-digit thousands separators (`1,234,567.89`).
fn try_parse_currency_or_grouped_number(trimmed: &str) -> Option<f64> {
    let mut s = trimmed;
    let mut negative = false;
    if s.starts_with('(') && s.ends_with(')') && s.len() >= 3 {
        negative = true;
        s = s[1..s.len() - 1].trim();
    }
    if let Some(rest) = s.strip_prefix('-') {
        negative = !negative;
        s = rest.trim();
    } else if let Some(rest) = s.strip_prefix('+') {
        s = rest.trim();
    }
    let is_currency = |ch: char| matches!(ch, '$' | '€' | '£' | '¥' | '₫');
    let mut had_currency = false;
    if let Some(first) = s.chars().next() {
        if is_currency(first) {
            had_currency = true;
            s = s[first.len_utf8()..].trim();
        }
    }
    if !had_currency {
        if let Some(last) = s.chars().next_back() {
            if is_currency(last) {
                had_currency = true;
                s = s[..s.len() - last.len_utf8()].trim();
            }
        }
    }
    if !had_currency && !s.contains(',') {
        return None;
    }
    if let Some(rest) = s.strip_prefix('-') {
        negative = !negative;
        s = rest.trim();
    } else if let Some(rest) = s.strip_prefix('+') {
        s = rest.trim();
    }
    let (int_part, frac_and_exp) = match s.find(['.', 'e', 'E']) {
        Some(idx) => (&s[..idx], &s[idx..]),
        None => (s, ""),
    };
    if int_part.is_empty() && frac_and_exp.is_empty() {
        return None;
    }
    let mut cleaned = String::with_capacity(s.len() + 1);
    if negative {
        cleaned.push('-');
    }
    if int_part.contains(',') {
        let groups: Vec<&str> = int_part.split(',').collect();
        if groups.len() < 2
            || groups[0].is_empty()
            || groups[0].len() > 3
            || !groups[0].bytes().all(|b| b.is_ascii_digit())
            || groups[1..]
                .iter()
                .any(|g| g.len() != 3 || !g.bytes().all(|b| b.is_ascii_digit()))
        {
            return None;
        }
        for g in groups {
            cleaned.push_str(g);
        }
    } else {
        if !int_part.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        cleaned.push_str(int_part);
    }
    if frac_and_exp.contains(',') {
        return None;
    }
    cleaned.push_str(frac_and_exp);
    let v = cleaned.parse::<f64>().ok()?;
    if v.is_finite() {
        Some(if v == 0.0 { 0.0 } else { v })
    } else {
        None
    }
}

/// Parses a formula text value (`"12.5"`, `" -3.5e2 "`, `"25%"`, `"$1,234.50"`, `"12:30"`,
/// `"2026-12-25"`) into `f64`.
pub fn parse_scalar_text_to_number(s: &str, date1904: bool) -> Option<f64> {
    let trimmed = s.trim();
    if trimmed.is_empty() {
        return None;
    }
    if let Some(without_pct) = trimmed.strip_suffix('%') {
        let base_str = without_pct.trim();
        let base = base_str
            .parse::<f64>()
            .ok()
            .or_else(|| try_parse_currency_or_grouped_number(base_str))?;
        if base.is_finite() {
            return Some(round_15_significant(base / 100.0));
        }
    }
    if let Ok(v) = trimmed.parse::<f64>() {
        if v.is_finite() {
            return Some(if v == 0.0 { 0.0 } else { v });
        }
    }
    if let Some((v, _)) = NumberCulture::try_parse_pinned_input(trimmed) {
        if v.is_finite() {
            return Some(v);
        }
    }
    if let Some(v) = try_parse_currency_or_grouped_number(trimmed) {
        return Some(v);
    }
    if let Some(t) = parse_standalone_time_serial(trimmed) {
        return Some(t);
    }
    parse_date_input(trimmed, date1904)
}

/// Excel equality test (`=` and `<>`) with exact 15-digit IEEE 754 float precision,
/// case-insensitive Unicode text equality, and `Empty` equivalence (`Empty == 0`, `Empty == ""`, `Empty == FALSE`).
pub fn excel_scalar_eq(a: &EvalScalar, b: &EvalScalar) -> Result<bool, CellError> {
    if let Some(e) = a.as_error() {
        return Err(e);
    }
    if let Some(e) = b.as_error() {
        return Err(e);
    }
    let eq = match (a, b) {
        (EvalScalar::Empty, EvalScalar::Empty) => true,
        (EvalScalar::Empty, EvalScalar::Number(n)) | (EvalScalar::Number(n), EvalScalar::Empty) => {
            excel_float_eq(*n, 0.0)
        }
        (EvalScalar::Empty, EvalScalar::Text(s)) | (EvalScalar::Text(s), EvalScalar::Empty) => {
            s.is_empty()
        }
        (EvalScalar::Empty, EvalScalar::Bool(v)) | (EvalScalar::Bool(v), EvalScalar::Empty) => !*v,
        (EvalScalar::Number(x), EvalScalar::Number(y)) => excel_float_eq(*x, *y),
        (EvalScalar::Bool(x), EvalScalar::Bool(y)) => x == y,
        (EvalScalar::Text(x), EvalScalar::Text(y)) => unicode_eq_ignore_case(x, y),
        // Cross-type non-empty values (`1 = "1"`, `0 = ""`, `1 = TRUE`) are strictly FALSE in Excel!
        _ => false,
    };
    Ok(eq)
}

/// Excel relational comparison (`<`, `<=`, `>`, `>=`):
/// - Propagates errors.
/// - Coerces `Empty` to the counterpart's zero value (`0.0` vs Number, `""` vs Text, `false` vs Bool).
/// - Cross-type rank: `Number < Text < Bool(false < true)`.
pub fn excel_scalar_cmp(a: &EvalScalar, b: &EvalScalar) -> Result<Ordering, CellError> {
    if let Some(e) = a.as_error() {
        return Err(e);
    }
    if let Some(e) = b.as_error() {
        return Err(e);
    }
    let ord = match (a, b) {
        (EvalScalar::Empty, EvalScalar::Empty) => Ordering::Equal,
        (EvalScalar::Empty, EvalScalar::Number(y)) => excel_float_cmp(0.0, *y),
        (EvalScalar::Number(x), EvalScalar::Empty) => excel_float_cmp(*x, 0.0),
        (EvalScalar::Empty, EvalScalar::Text(y)) => unicode_cmp_ignore_case("", y),
        (EvalScalar::Text(x), EvalScalar::Empty) => unicode_cmp_ignore_case(x, ""),
        (EvalScalar::Empty, EvalScalar::Bool(y)) => false.cmp(y),
        (EvalScalar::Bool(x), EvalScalar::Empty) => x.cmp(&false),

        (EvalScalar::Number(x), EvalScalar::Number(y)) => excel_float_cmp(*x, *y),
        (EvalScalar::Text(x), EvalScalar::Text(y)) => unicode_cmp_ignore_case(x, y),
        (EvalScalar::Bool(x), EvalScalar::Bool(y)) => x.cmp(y),

        // Cross-type ordering in Excel: Number (1) < Text (2) < Bool (3)
        (EvalScalar::Number(_), EvalScalar::Text(_) | EvalScalar::Bool(_)) => Ordering::Less,
        (EvalScalar::Text(_), EvalScalar::Number(_)) => Ordering::Greater,
        (EvalScalar::Text(_), EvalScalar::Bool(_)) => Ordering::Less,
        (EvalScalar::Bool(_), EvalScalar::Number(_) | EvalScalar::Text(_)) => Ordering::Greater,
        (EvalScalar::Error(_), _) | (_, EvalScalar::Error(_)) => unreachable!(),
    };
    Ok(ord)
}

/// Total ordering used by `SORT` / `SORTBY`:
/// In Excel `SORT`, `Empty` cells ALWAYS sort to the very end (after ascending AND after descending!),
/// while non-empty values order `Number < Text < Bool < Error`.
pub fn excel_sort_cmp(a: &EvalScalar, b: &EvalScalar, ascending: bool) -> Ordering {
    match (a.is_empty(), b.is_empty()) {
        (true, true) => return Ordering::Equal,
        (true, false) => return Ordering::Greater,
        (false, true) => return Ordering::Less,
        (false, false) => {}
    }
    let base = match (a, b) {
        (EvalScalar::Error(e1), EvalScalar::Error(e2)) => e1.code().cmp(&e2.code()),
        (EvalScalar::Error(_), _) => Ordering::Greater,
        (_, EvalScalar::Error(_)) => Ordering::Less,
        _ => excel_scalar_cmp(a, b).unwrap_or(Ordering::Equal),
    };
    if ascending {
        base
    } else {
        base.reverse()
    }
}

#[inline]
pub(crate) fn fold_unicode_lowercase(s: &str) -> String {
    if s.is_ascii() {
        s.to_ascii_lowercase()
    } else {
        let mut out = String::with_capacity(s.len());
        for ch in s.chars() {
            for lc in ch.to_lowercase() {
                out.push(lc);
            }
        }
        out
    }
}

/// Canonical hashable key for exact Excel scalar equality (`15`-digit IEEE 754 floats,
/// case-insensitive Unicode text matching [`unicode_eq_ignore_case`], distinct `Empty` vs `0`).
#[derive(Clone, PartialEq, Eq, Hash, Debug)]
pub(crate) enum ScalarKey {
    Empty,
    Number(u64),
    Bool(bool),
    Text(String),
    Error(CellError),
}

impl ScalarKey {
    #[inline]
    pub(crate) fn from_scalar(sc: &EvalScalar) -> Self {
        match sc {
            EvalScalar::Empty => Self::Empty,
            EvalScalar::Number(n) => {
                let r = round_15_significant(*n);
                Self::Number(if r == 0.0 {
                    0.0f64.to_bits()
                } else {
                    r.to_bits()
                })
            }
            EvalScalar::Bool(b) => Self::Bool(*b),
            EvalScalar::Text(s) => Self::Text(fold_unicode_lowercase(s)),
            EvalScalar::Error(e) => Self::Error(*e),
        }
    }
}

#[inline]
pub fn unicode_eq_ignore_case(a: &str, b: &str) -> bool {
    if a.is_ascii() && b.is_ascii() {
        return a.eq_ignore_ascii_case(b);
    }
    a.chars()
        .flat_map(char::to_lowercase)
        .eq(b.chars().flat_map(char::to_lowercase))
}

#[inline]
pub fn unicode_cmp_ignore_case(a: &str, b: &str) -> Ordering {
    if a.is_ascii() && b.is_ascii() {
        return a
            .bytes()
            .map(|c| c.to_ascii_lowercase())
            .cmp(b.bytes().map(|c| c.to_ascii_lowercase()));
    }
    a.chars()
        .flat_map(char::to_lowercase)
        .cmp(b.chars().flat_map(char::to_lowercase))
}

/// Row-major 2D dynamic array (`rows >= 1`, `cols >= 1`, `values.len() == rows * cols`).
#[derive(Clone, PartialEq, Debug)]
pub struct Array2D {
    pub rows: usize,
    pub cols: usize,
    pub values: Vec<EvalScalar>,
}

impl Array2D {
    pub fn new(rows: usize, cols: usize, values: Vec<EvalScalar>) -> Self {
        assert!(
            rows >= 1 && cols >= 1 && values.len() == rows * cols,
            "invalid Array2D shape ({rows}x{cols}) for len {}",
            values.len()
        );
        Self { rows, cols, values }
    }

    pub fn filled(rows: usize, cols: usize, fill: EvalScalar) -> Self {
        assert!(rows >= 1 && cols >= 1);
        Self {
            rows,
            cols,
            values: vec![fill; rows * cols],
        }
    }

    #[inline]
    pub fn single(val: EvalScalar) -> Self {
        Self {
            rows: 1,
            cols: 1,
            values: vec![val],
        }
    }

    #[inline]
    pub fn get(&self, r: usize, c: usize) -> &EvalScalar {
        &self.values[r * self.cols + c]
    }

    #[inline]
    pub fn set(&mut self, r: usize, c: usize, val: EvalScalar) {
        self.values[r * self.cols + c] = val;
    }

    #[inline]
    pub fn is_single(&self) -> bool {
        self.rows == 1 && self.cols == 1
    }

    /// Rows and columns of an operation on `arrays`: the longest of each. A range like `B:B` is read only
    /// up to the used area, so next to it the numbers of all rows (`(B:B<>"")*ROW(B:B)`) stop there too.
    pub(crate) fn broadcast_shape(arrays: &[&Array2D]) -> (usize, usize) {
        let longest = |len: fn(&Array2D) -> usize, whole: u32| {
            let max = arrays.iter().map(|a| len(a)).max().unwrap_or(0);
            if max < whole as usize {
                return max;
            }
            let cut = arrays.iter().map(|a| len(a)).filter(|&n| n > 1 && n < max).max();
            cut.unwrap_or(max)
        };
        (longest(|a| a.rows, EXCEL_MAX_ROWS), longest(|a| a.cols, EXCEL_MAX_COLS))
    }

    /// Broadcasts `self` at `(r, c)` following Excel 365 rules (`1`-sized axis repeats;
    /// out-of-range index on `>1`-sized axis yields `#N/A`).
    #[inline]
    pub fn get_broadcast(&self, r: usize, c: usize) -> EvalScalar {
        let rr = if self.rows == 1 { 0 } else { r };
        let cc = if self.cols == 1 { 0 } else { c };
        if rr >= self.rows || cc >= self.cols {
            EvalScalar::Error(CellError::NA)
        } else {
            self.get(rr, cc).clone()
        }
    }
}

/// Lexical scope binding map for `LET` and `LAMBDA` closures (case-insensitive keys normalized to lowercase).
pub type LexicalEnv = Arc<HashMap<String, EvalValue>>;

/// First-class `LAMBDA` closure or Eta-reduced builtin function value (`GROUPBY(..., SUM)`).
#[derive(Clone, Debug)]
pub enum LambdaCallable {
    Closure {
        params: Vec<String>,
        body: Arc<ExprAst>,
        env: LexicalEnv,
        owner_sheet: SheetId,
    },
    EtaBuiltin(String),
    /// Several aggregations side by side: `HSTACK(SUM, AVERAGE)` as the function of `GROUPBY` / `PIVOTBY`,
    /// each with the label of its result column.
    Row(Vec<(Arc<str>, LambdaCallable)>),
}

/// Splits a `LAMBDA` parameter as kept in the AST into its name and whether it is optional (`[b]`).
pub(crate) fn split_lambda_param(declared: &str) -> (&str, bool) {
    match declared.strip_prefix('[').and_then(|p| p.strip_suffix(']')) {
        Some(name) => (name, true),
        None => (declared, false),
    }
}

impl LambdaCallable {
    /// Whether a call with `count` arguments fits the parameters.
    pub(crate) fn accepts(&self, count: usize) -> bool {
        match self {
            Self::Closure { params, .. } => {
                count <= params.len()
                    && params[count..].iter().all(|declared| split_lambda_param(declared).1)
            }
            Self::EtaBuiltin(_) => true,
            Self::Row(_) => false,
        }
    }

    /// Scope of a call of this closure's body: every parameter bound to its argument, or to
    /// [`EvalValue::Omitted`] for an optional one that was left out. `#VALUE!` for a missing required
    /// argument or one too many.
    pub(crate) fn bind_args(
        params: &[String],
        args: &[EvalValue],
        env: &LexicalEnv,
    ) -> Result<LexicalEnv, CellError> {
        if args.len() > params.len() {
            return Err(CellError::Value);
        }
        let mut scope = (**env).clone();
        for (idx, declared) in params.iter().enumerate() {
            let (name, optional) = split_lambda_param(declared);
            let val = match args.get(idx) {
                Some(v) => v.clone(),
                None if optional => EvalValue::Omitted,
                None => return Err(CellError::Value),
            };
            scope.insert(name.to_lowercase(), val);
        }
        Ok(Arc::new(scope))
    }
}

impl PartialEq for LambdaCallable {
    fn eq(&self, other: &Self) -> bool {
        match (self, other) {
            (Self::EtaBuiltin(a), Self::EtaBuiltin(b)) => a == b,
            (Self::Row(a), Self::Row(b)) => a == b,
            (
                Self::Closure {
                    params: p1,
                    body: b1,
                    owner_sheet: s1,
                    ..
                },
                Self::Closure {
                    params: p2,
                    body: b2,
                    owner_sheet: s2,
                    ..
                },
            ) => p1 == p2 && b1 == b2 && s1 == s2,
            _ => false,
        }
    }
}

/// Polymorphic runtime value flowing through the Excel 365 evaluator.
#[derive(Clone, PartialEq, Debug)]
pub enum EvalValue {
    /// Omitted optional argument (`f(a, , c)`). `ISOMITTED` returns `TRUE`; decays to `Empty` otherwise.
    Omitted,
    Scalar(EvalScalar),
    Array(Array2D),
    Reference(ResolvedRef),
    Callable(LambdaCallable),
}

impl EvalValue {
    #[inline]
    pub const fn number(n: f64) -> Self {
        Self::Scalar(EvalScalar::Number(n))
    }

    #[inline]
    pub const fn boolean(b: bool) -> Self {
        Self::Scalar(EvalScalar::Bool(b))
    }

    #[inline]
    pub fn text(s: impl Into<Arc<str>>) -> Self {
        Self::Scalar(EvalScalar::Text(s.into()))
    }

    #[inline]
    pub const fn error(e: CellError) -> Self {
        Self::Scalar(EvalScalar::Error(e))
    }

    #[inline]
    pub const fn is_omitted(&self) -> bool {
        matches!(self, Self::Omitted)
    }
}

/// Read-only context exposed to [`CustomFunction`] plugins.
pub struct CustomEvalContext<'a> {
    pub workbook: &'a Workbook,
    pub caller: CellCoord,
    pub culture: &'a NumberCulture,
}

impl<'a> CustomEvalContext<'a> {
    /// Reads a scalar value from any local worksheet cell.
    pub fn read_cell(&self, sheet: SheetId, visual_row: u32, visual_col: u32) -> EvalScalar {
        let Some(st) = self.workbook.sheet(sheet) else {
            return EvalScalar::Error(CellError::Ref);
        };
        EvalScalar::from_cell_value(&st.get_value_at(visual_row, visual_col), &self.workbook.strings)
    }

    /// Materializes a [`ResolvedArea`] on a local worksheet into an [`Array2D`].
    pub fn materialize_local_area(&self, sheet: &SheetStore, rect: VisualRect) -> Array2D {
        let rows = (rect.row_span() as usize).max(1);
        let cols = (rect.col_span() as usize).max(1);
        let mut arr = Array2D::filled(rows, cols, EvalScalar::Empty);
        sheet.for_each_cell_in_visual_rect(rect, |vr, vc, _, _, view| {
            let r = (vr - rect.top_row) as usize;
            let c = (vc - rect.left_col) as usize;
            if r < rows && c < cols {
                arr.set(
                    r,
                    c,
                    EvalScalar::from_cell_value(&view.value, &self.workbook.strings),
                );
            }
        });
        arr
    }
}

/// Extension hook allowing Rust, WASM/JS, or Desktop C# hosts to register custom Excel functions.
pub trait CustomFunction: Send + Sync {
    fn call(&self, args: &[EvalValue], ctx: &CustomEvalContext<'_>) -> EvalValue;
}

impl<F> CustomFunction for F
where
    F: Fn(&[EvalValue], &CustomEvalContext<'_>) -> EvalValue + Send + Sync,
{
    fn call(&self, args: &[EvalValue], ctx: &CustomEvalContext<'_>) -> EvalValue {
        (self)(args, ctx)
    }
}
