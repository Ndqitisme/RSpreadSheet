//! Pure-Rust Smart Data Engine for [`WorkbookEngine`]:
//! - **Flash Fill (`Ctrl+E`)**: chooses the source columns, the examples and the rows to fill, and
//!   writes what the program learned by [`super::flash_fill`] gives for them.
//! - **Smart Data Cleanup**: `trim_whitespace`, `change_case` (Unicode/Vietnamese-aware),
//!   `convert_text_to_numbers`, `remove_blank_rows`, `inspect_cleanup_suggestions`.
//! - **Column Stats & Randomize**: `column_stats` (summary metrics + top 10 values) and
//!   deterministic Fisher-Yates `randomize_range`.
//! - **Fill Down / Fill Right**: Excel `Ctrl+D` / `Ctrl+R` with relative formula shifting.
//! - **Local Filter Views**: strictly local per-viewer filter views applied directly to
//!   `ViewportSpatialIndex` without mutating CRDT `AutoFilter` or emitting any CRDT ops.

use std::collections::hash_map::DefaultHasher;
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::hash::{Hash, Hasher};

use rspreadsheet_locale::{
    LocaleId, NumberCulture, format_excel_value, round_15_significant, try_read_strict,
};
use rspreadsheet_layout::RuleContext;
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{
    CellCoord, CellStyle, CellValue, ColId, ColumnFilterKind, ComparisonOperator, EXCEL_MAX_COLS,
    EXCEL_MAX_ROWS, FilterCondition, FilterPeriod, RowId, SheetId, SheetStore, StableRange, StyleId, VisualRect,
};
use wasm_bindgen::prelude::*;

use super::flash_fill::{Effort, Hints, Learned, learn, learn_simple};
use super::filter::{ColumnTest, build_column_test, row_passes};
use super::ui::{JsonFields, effective_num_fmt_code, flat_rect, push_json_str};
use super::{
    ClassifiedCellInput, WorkbookEngine, classify_user_input, exceeds_15_significant_digits,
    has_significant_leading_zero, is_explicit_text_style,
};

const MAX_FLASH_SOURCE_COLS: usize = 16;
const MAX_FLASH_SEED_COLS: usize = 32;
const MAX_FLASH_SEEDS_PER_COL: usize = 64;
/// Rows still to fill that take part in choosing the program.
const MAX_FLASH_SAMPLES: usize = 48;
const MAX_FLASH_EXAMPLES: usize = 64;
/// Rows of a fill that can be corrected and filled again without typing the examples anew.
const MAX_REMEMBERED_FILL: usize = 200_000;

/// Tracks, per `(SheetId, ColId)`, the cells typed by hand and the cells written by Flash Fill, so
/// that `Ctrl+E` knows which rows are examples even in a column that is already full.
#[derive(Default)]
pub(crate) struct RecentFlashSeeds {
    by_col: HashMap<(SheetId, ColId), Vec<RowId>>,
    /// Hash of the text Flash Fill wrote. A cell that shows something else was changed since.
    filled: HashMap<(SheetId, ColId), HashMap<RowId, u64>>,
}

fn text_hash(text: &str) -> u64 {
    let mut hasher = DefaultHasher::new();
    text.hash(&mut hasher);
    hasher.finish()
}

impl RecentFlashSeeds {
    pub(crate) fn record(&mut self, coord: CellCoord) {
        let key = (coord.sheet, coord.col);
        if !self.by_col.contains_key(&key) && self.by_col.len() >= MAX_FLASH_SEED_COLS {
            if let Some(evict) = self.by_col.keys().next().copied() {
                self.by_col.remove(&evict);
            }
        }
        let rows = self.by_col.entry(key).or_default();
        if let Some(pos) = rows.iter().position(|&r| r == coord.row) {
            rows.remove(pos);
        }
        rows.push(coord.row);
        if rows.len() > MAX_FLASH_SEEDS_PER_COL {
            rows.remove(0);
        }
    }

    pub(crate) fn remove(&mut self, coord: CellCoord) {
        let key = (coord.sheet, coord.col);
        if let Some(rows) = self.by_col.get_mut(&key) {
            if let Some(pos) = rows.iter().position(|&r| r == coord.row) {
                rows.remove(pos);
            }
            if rows.is_empty() {
                self.by_col.remove(&key);
            }
        }
    }

    /// Remembers a finished fill, for the user to correct a row and fill again.
    fn remember_fill(
        &mut self,
        key: (SheetId, ColId),
        examples: Vec<RowId>,
        filled: HashMap<RowId, u64>,
    ) {
        self.by_col.insert(key, examples);
        if self.filled.len() >= MAX_FLASH_SEED_COLS {
            self.filled.clear();
        }
        if filled.len() <= MAX_REMEMBERED_FILL {
            self.filled.entry(key).or_default().extend(filled);
        }
    }

    pub(crate) fn clear_sheet(&mut self, sheet: SheetId) {
        self.by_col.retain(|&(s, _), _| s != sheet);
        self.filled.retain(|&(s, _), _| s != sheet);
    }

    #[cfg(not(feature = "collab"))]
    pub(crate) fn clear_all(&mut self) {
        self.by_col.clear();
        self.filled.clear();
    }

    fn rows_for_col(&self, sheet: SheetId, col: ColId) -> Option<&[RowId]> {
        self.by_col.get(&(sheet, col)).map(Vec::as_slice)
    }
}

/* ============================================================================
 * Local Filter View State (strictly local — never serialized into CRDT ops)
 * ============================================================================ */

#[derive(Clone, Debug)]
struct ParsedFilterCriterion {
    col: u32,
    kind: ColumnFilterKind,
}

#[derive(Clone, Debug)]
pub(crate) struct LocalFilterCriterion {
    pub(crate) col: ColId,
    pub(crate) kind: ColumnFilterKind,
}

#[derive(Clone, Debug)]
pub(crate) struct LocalFilterView {
    pub(crate) id: String,
    pub(crate) name: String,
    pub(crate) range: StableRange,
    pub(crate) criteria: Vec<LocalFilterCriterion>,
    pub(crate) hidden_count: u32,
}

#[derive(Default)]
pub(crate) struct LocalFilterViewsState {
    next_id: u32,
    by_sheet: HashMap<SheetId, Vec<LocalFilterView>>,
    active: HashMap<SheetId, String>,
}

impl LocalFilterViewsState {
    pub(crate) fn has_any_active(&self) -> bool {
        !self.active.is_empty()
    }

    pub(crate) fn active_view_for(&self, sheet_id: SheetId) -> Option<&LocalFilterView> {
        let active_id = self.active.get(&sheet_id)?;
        self.by_sheet
            .get(&sheet_id)?
            .iter()
            .find(|v| v.id == *active_id)
    }

    pub(crate) fn set_hidden_count(&mut self, sheet_id: SheetId, view_id: &str, hidden: u32) {
        if let Some(views) = self.by_sheet.get_mut(&sheet_id) {
            if let Some(view) = views.iter_mut().find(|v| v.id == view_id) {
                view.hidden_count = hidden;
            }
        }
    }

    pub(crate) fn remove_sheet(&mut self, sheet_id: SheetId) {
        self.by_sheet.remove(&sheet_id);
        self.active.remove(&sheet_id);
    }
}

/* ============================================================================
 * Text & Number Cleanup Helpers (Unicode / Vietnamese aware)
 * ============================================================================ */

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum CaseMode {
    Upper,
    Lower,
    Title,
    Sentence,
}

impl CaseMode {
    fn parse(raw: &str) -> Option<Self> {
        match raw.trim().to_ascii_lowercase().as_str() {
            "upper" | "uppercase" => Some(Self::Upper),
            "lower" | "lowercase" => Some(Self::Lower),
            "title" | "titlecase" | "proper" => Some(Self::Title),
            "sentence" | "sentencecase" => Some(Self::Sentence),
            _ => None,
        }
    }
}

/// Trims leading/trailing whitespace and collapses internal horizontal whitespace runs into a
/// single ASCII space `' '`, preserving explicit `\n` line breaks (with each line trimmed).
fn clean_whitespace_text(raw: &str) -> String {
    let trimmed_outer = raw.trim();
    if trimmed_outer.is_empty() {
        return String::new();
    }
    if !trimmed_outer.contains(['\n', '\r']) {
        return collapse_horizontal_spaces(trimmed_outer);
    }
    let normalized = trimmed_outer.replace("\r\n", "\n").replace('\r', "\n");
    let mut out = String::with_capacity(normalized.len());
    for (i, line) in normalized.split('\n').enumerate() {
        if i > 0 {
            out.push('\n');
        }
        out.push_str(&collapse_horizontal_spaces(line.trim()));
    }
    out
}

fn collapse_horizontal_spaces(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut prev_space = false;
    for ch in s.chars() {
        if ch.is_whitespace() {
            if !prev_space {
                out.push(' ');
                prev_space = true;
            }
        } else {
            out.push(ch);
            prev_space = false;
        }
    }
    out
}

fn apply_case_mode(raw: &str, mode: CaseMode) -> String {
    match mode {
        CaseMode::Upper => raw.to_uppercase(),
        CaseMode::Lower => raw.to_lowercase(),
        CaseMode::Title => to_title_case(raw),
        CaseMode::Sentence => to_sentence_case(raw),
    }
}

pub(crate) fn to_title_case(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len());
    let mut in_word = false;
    for ch in raw.chars() {
        if ch.is_alphabetic() {
            if !in_word {
                for up in ch.to_uppercase() {
                    out.push(up);
                }
                in_word = true;
            } else {
                for lo in ch.to_lowercase() {
                    out.push(lo);
                }
            }
        } else if ch.is_numeric() {
            out.push(ch);
            in_word = true;
        } else {
            out.push(ch);
            in_word = false;
        }
    }
    out
}

pub(crate) fn to_sentence_case(raw: &str) -> String {
    let mut out = String::with_capacity(raw.len());
    let mut cap_next = true;
    for ch in raw.chars() {
        if ch.is_alphabetic() {
            if cap_next {
                for up in ch.to_uppercase() {
                    out.push(up);
                }
                cap_next = false;
            } else {
                for lo in ch.to_lowercase() {
                    out.push(lo);
                }
            }
        } else {
            out.push(ch);
            if matches!(ch, '.' | '!' | '?' | '\n') {
                cap_next = true;
            }
        }
    }
    out
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum ParsedTextNumberKind {
    Plain,
    Percent { has_decimal: bool },
    Currency { fmt_code: &'static str },
}

/// Parses a text cell string (including thousands/decimal separators, accounting parentheses,
/// percent, and currency symbols/codes) into `(value, kind)` using `culture`.
///
/// Rejects leading-zero identifiers (`"00123"`, `"0901234567"`), strings exceeding 15 significant
/// digits, and mixed alphanumeric text.
fn parse_text_as_number(
    raw: &str,
    culture: &NumberCulture,
) -> Option<(f64, ParsedTextNumberKind)> {
    let mut s = raw.trim();
    if s.is_empty() || s.starts_with('=') {
        return None;
    }

    // Accounting negative parentheses: "(1.234,50)" or "($1,250.00)"
    let mut neg_parens = false;
    if s.starts_with('(') && s.ends_with(')') && s.len() > 2 {
        neg_parens = true;
        s = s[1..s.len() - 1].trim();
    }

    // Leading/trailing sign (may appear before or after currency symbol: "-$100" or "$-100")
    let mut explicit_sign: Option<char> = None;
    if let Some(rest) = s.strip_prefix('-') {
        explicit_sign = Some('-');
        s = rest.trim_start();
    } else if let Some(rest) = s.strip_prefix('+') {
        explicit_sign = Some('+');
        s = rest.trim_start();
    }

    // Trailing percent
    let mut is_percent = false;
    if let Some(rest) = s.strip_suffix('%') {
        is_percent = true;
        s = rest.trim_end();
    }

    // Currency prefix/suffix (ordered longest-first so "VNĐ" matches before "đ")
    let mut currency_fmts: Option<(&'static str, &'static str)> = None;
    if !is_percent {
        const CURRENCY_TOKENS: [(&str, &str, &str); 12] = [
            ("₫", "#,##0\\ \"₫\"", "#,##0.00\\ \"₫\""),
            ("$", "\"$\"#,##0", "\"$\"#,##0.00"),
            ("€", "\"€\"#,##0", "\"€\"#,##0.00"),
            ("£", "\"£\"#,##0", "\"£\"#,##0.00"),
            ("¥", "\"¥\"#,##0", "\"¥\"#,##0.00"),
            ("VNĐ", "#,##0\\ \"₫\"", "#,##0.00\\ \"₫\""),
            ("VND", "#,##0\\ \"₫\"", "#,##0.00\\ \"₫\""),
            ("USD", "\"$\"#,##0", "\"$\"#,##0.00"),
            ("EUR", "\"€\"#,##0", "\"€\"#,##0.00"),
            ("GBP", "\"£\"#,##0", "\"£\"#,##0.00"),
            ("JPY", "\"¥\"#,##0", "\"¥\"#,##0.00"),
            ("đ", "#,##0\\ \"₫\"", "#,##0.00\\ \"₫\""),
        ];
        for (tok, plain_fmt, dec_fmt) in CURRENCY_TOKENS {
            if let Some(rest) = strip_prefix_ci_boundary(s, tok) {
                currency_fmts = Some((plain_fmt, dec_fmt));
                s = rest.trim_start();
                break;
            }
        }
        if currency_fmts.is_none() {
            for (tok, plain_fmt, dec_fmt) in CURRENCY_TOKENS {
                if let Some(rest) = strip_suffix_ci_boundary(s, tok) {
                    currency_fmts = Some((plain_fmt, dec_fmt));
                    s = rest.trim_end();
                    break;
                }
            }
        }
    }

    // Sign immediately after leading currency symbol: "$-1,250.50"
    if explicit_sign.is_none() {
        if let Some(rest) = s.strip_prefix('-') {
            explicit_sign = Some('-');
            s = rest.trim_start();
        } else if let Some(rest) = s.strip_prefix('+') {
            explicit_sign = Some('+');
            s = rest.trim_start();
        }
    }

    // Reject double negation like "(-100)"
    if neg_parens && explicit_sign == Some('-') {
        return None;
    }

    let core = s.trim();
    if core.is_empty()
        || !core.bytes().any(|b| b.is_ascii_digit())
        || has_significant_leading_zero(core)
        || exceeds_15_significant_digits(core)
    {
        return None;
    }

    let parsed = if culture.decimal_sep == ',' {
        try_read_strict(core, ',', '.').or_else(|| try_read_strict(core, '.', ','))?
    } else {
        try_read_strict(core, '.', ',').or_else(|| {
            // Only accept comma-decimal in en-US if there is no dot and comma isn't 3-digit grouping
            if !core.contains('.') && core.matches(',').count() == 1 {
                let after = core.split_once(',').map_or("", |(_, r)| r);
                if after.len() != 3 {
                    return try_read_strict(core, ',', '.');
                }
            }
            None
        })?
    };

    if !parsed.is_finite() {
        return None;
    }

    let signed = if neg_parens || explicit_sign == Some('-') {
        -parsed.abs()
    } else {
        parsed
    };

    let (value, kind) = if is_percent {
        let has_decimal = core.contains(culture.decimal_sep) || core.contains('.');
        (
            round_15_significant(signed / 100.0),
            ParsedTextNumberKind::Percent { has_decimal },
        )
    } else if let Some((plain_fmt, dec_fmt)) = currency_fmts {
        let rounded = round_15_significant(signed);
        let fmt_code = if rounded.fract() != 0.0 {
            dec_fmt
        } else {
            plain_fmt
        };
        (rounded, ParsedTextNumberKind::Currency { fmt_code })
    } else {
        (round_15_significant(signed), ParsedTextNumberKind::Plain)
    };

    Some((value, kind))
}

#[inline]
fn chars_eq_unicode_ci(a: char, b: char) -> bool {
    a.to_lowercase().eq(b.to_lowercase())
}

fn strip_prefix_ci_boundary<'a>(s: &'a str, token: &str) -> Option<&'a str> {
    let is_word = token.chars().all(char::is_alphabetic);
    if is_word {
        let mut s_iter = s.char_indices();
        let mut split = 0usize;
        for tc in token.chars() {
            let (idx, sc) = s_iter.next()?;
            if !chars_eq_unicode_ci(sc, tc) {
                return None;
            }
            split = idx + sc.len_utf8();
        }
        let rest = &s[split..];
        if !rest.is_empty()
            && rest.starts_with(|c: char| {
                c.is_whitespace() || c.is_ascii_digit() || c == '-' || c == '+'
            })
        {
            return Some(rest);
        }
        None
    } else {
        s.strip_prefix(token)
    }
}

fn strip_suffix_ci_boundary<'a>(s: &'a str, token: &str) -> Option<&'a str> {
    let is_word = token.chars().all(char::is_alphabetic);
    if is_word {
        let mut s_iter = s.char_indices().rev();
        let mut split = s.len();
        for tc in token.chars().rev() {
            let (idx, sc) = s_iter.next()?;
            if !chars_eq_unicode_ci(sc, tc) {
                return None;
            }
            split = idx;
        }
        let rest = &s[..split];
        if !rest.is_empty()
            && rest.ends_with(|c: char| c.is_whitespace() || c.is_ascii_digit())
        {
            return Some(rest);
        }
        None
    } else {
        s.strip_suffix(token)
    }
}

/* ============================================================================
 * Minimal Zero-Dependency JSON Parser (for `save_local_filter_view`)
 * ============================================================================ */

#[derive(Clone, Debug)]
pub(crate) enum JsonVal {
    Null,
    Bool(bool),
    Num(f64),
    Str(String),
    Arr(Vec<JsonVal>),
    Obj(Vec<(String, JsonVal)>),
}

impl JsonVal {
    pub(crate) fn get(&self, key: &str) -> Option<&JsonVal> {
        match self {
            Self::Obj(pairs) => pairs.iter().find(|(k, _)| k == key).map(|(_, v)| v),
            _ => None,
        }
    }

    pub(crate) fn as_str(&self) -> Option<&str> {
        match self {
            Self::Str(s) => Some(s.as_str()),
            _ => None,
        }
    }

    pub(crate) fn as_bool(&self) -> Option<bool> {
        match self {
            Self::Bool(b) => Some(*b),
            _ => None,
        }
    }

    pub(crate) fn as_u32(&self) -> Option<u32> {
        match self {
            Self::Num(n) if n.is_finite() && *n >= 0.0 && *n <= f64::from(u32::MAX) => {
                Some(*n as u32)
            }
            Self::Str(s) => s.trim().parse().ok(),
            _ => None,
        }
    }

    pub(crate) fn as_f64(&self) -> Option<f64> {
        match self {
            Self::Num(n) if n.is_finite() => Some(*n),
            Self::Str(s) => s.trim().parse::<f64>().ok().filter(|n| n.is_finite()),
            _ => None,
        }
    }

    fn to_string_value(&self) -> String {
        match self {
            Self::Null => String::new(),
            Self::Bool(b) => (if *b { "TRUE" } else { "FALSE" }).to_string(),
            Self::Num(n) => {
                if n.fract() == 0.0 && n.abs() < 1e15 {
                    format!("{}", *n as i64)
                } else {
                    n.to_string()
                }
            }
            Self::Str(s) => s.clone(),
            Self::Arr(_) | Self::Obj(_) => String::new(),
        }
    }
}

pub(crate) fn parse_json_str(input: &str) -> Option<JsonVal> {
    JsonParser::parse(input)
}

struct JsonParser<'a> {
    bytes: &'a [u8],
    pos: usize,
    depth: usize,
}

impl<'a> JsonParser<'a> {
    const MAX_DEPTH: usize = 32;

    fn parse(input: &'a str) -> Option<JsonVal> {
        let mut p = Self {
            bytes: input.as_bytes(),
            pos: 0,
            depth: 0,
        };
        let val = p.parse_value()?;
        p.skip_ws();
        (p.pos == p.bytes.len()).then_some(val)
    }

    fn skip_ws(&mut self) {
        while self.pos < self.bytes.len() && self.bytes[self.pos].is_ascii_whitespace() {
            self.pos += 1;
        }
    }

    fn peek(&self) -> Option<u8> {
        self.bytes.get(self.pos).copied()
    }

    fn parse_value(&mut self) -> Option<JsonVal> {
        self.skip_ws();
        if self.depth >= Self::MAX_DEPTH {
            return None;
        }
        match self.peek()? {
            b'"' => self.parse_string().map(JsonVal::Str),
            b'[' => self.parse_array(),
            b'{' => self.parse_object(),
            b't' => self.consume_literal(b"true").then_some(JsonVal::Bool(true)),
            b'f' => self
                .consume_literal(b"false")
                .then_some(JsonVal::Bool(false)),
            b'n' => self.consume_literal(b"null").then_some(JsonVal::Null),
            b'-' | b'0'..=b'9' => self.parse_number().map(JsonVal::Num),
            _ => None,
        }
    }

    fn consume_literal(&mut self, lit: &[u8]) -> bool {
        if self.bytes.get(self.pos..self.pos + lit.len()) == Some(lit) {
            self.pos += lit.len();
            true
        } else {
            false
        }
    }

    fn parse_string(&mut self) -> Option<String> {
        if self.peek() != Some(b'"') {
            return None;
        }
        self.pos += 1;
        let mut out = String::new();
        while self.pos < self.bytes.len() {
            let b = self.bytes[self.pos];
            if b == b'"' {
                self.pos += 1;
                return Some(out);
            }
            if b == b'\\' {
                self.pos += 1;
                let esc = *self.bytes.get(self.pos)?;
                self.pos += 1;
                match esc {
                    b'"' => out.push('"'),
                    b'\\' => out.push('\\'),
                    b'/' => out.push('/'),
                    b'b' => out.push('\u{0008}'),
                    b'f' => out.push('\u{000C}'),
                    b'n' => out.push('\n'),
                    b'r' => out.push('\r'),
                    b't' => out.push('\t'),
                    b'u' => {
                        let code = self.parse_hex4()?;
                        if (0xD800..=0xDBFF).contains(&code)
                            && self.bytes.get(self.pos..self.pos + 2) == Some(b"\\u")
                        {
                            self.pos += 2;
                            let low = self.parse_hex4()?;
                            if !(0xDC00..=0xDFFF).contains(&low) {
                                return None;
                            }
                            let combined = 0x10000
                                + (((u32::from(code) - 0xD800) << 10)
                                    | (u32::from(low) - 0xDC00));
                            out.push(char::from_u32(combined)?);
                        } else {
                            out.push(char::from_u32(u32::from(code))?);
                        }
                    }
                    _ => return None,
                }
            } else {
                let rest = std::str::from_utf8(&self.bytes[self.pos..]).ok()?;
                let ch = rest.chars().next()?;
                out.push(ch);
                self.pos += ch.len_utf8();
            }
        }
        None
    }

    fn parse_hex4(&mut self) -> Option<u16> {
        let slice = self.bytes.get(self.pos..self.pos + 4)?;
        let s = std::str::from_utf8(slice).ok()?;
        let val = u16::from_str_radix(s, 16).ok()?;
        self.pos += 4;
        Some(val)
    }

    fn parse_number(&mut self) -> Option<f64> {
        let start = self.pos;
        if self.peek() == Some(b'-') {
            self.pos += 1;
        }
        while self.peek().is_some_and(|b| b.is_ascii_digit()) {
            self.pos += 1;
        }
        if self.peek() == Some(b'.') {
            self.pos += 1;
            while self.peek().is_some_and(|b| b.is_ascii_digit()) {
                self.pos += 1;
            }
        }
        if matches!(self.peek(), Some(b'e' | b'E')) {
            self.pos += 1;
            if matches!(self.peek(), Some(b'+' | b'-')) {
                self.pos += 1;
            }
            while self.peek().is_some_and(|b| b.is_ascii_digit()) {
                self.pos += 1;
            }
        }
        let s = std::str::from_utf8(&self.bytes[start..self.pos]).ok()?;
        s.parse::<f64>().ok().filter(|n| n.is_finite())
    }

    fn parse_array(&mut self) -> Option<JsonVal> {
        self.pos += 1; // '['
        self.depth += 1;
        let mut items = Vec::new();
        self.skip_ws();
        if self.peek() == Some(b']') {
            self.pos += 1;
            self.depth -= 1;
            return Some(JsonVal::Arr(items));
        }
        loop {
            items.push(self.parse_value()?);
            self.skip_ws();
            match self.peek()? {
                b',' => self.pos += 1,
                b']' => {
                    self.pos += 1;
                    self.depth -= 1;
                    return Some(JsonVal::Arr(items));
                }
                _ => return None,
            }
        }
    }

    fn parse_object(&mut self) -> Option<JsonVal> {
        self.pos += 1; // '{'
        self.depth += 1;
        let mut pairs = Vec::new();
        self.skip_ws();
        if self.peek() == Some(b'}') {
            self.pos += 1;
            self.depth -= 1;
            return Some(JsonVal::Obj(pairs));
        }
        loop {
            self.skip_ws();
            let key = self.parse_string()?;
            self.skip_ws();
            if self.peek() != Some(b':') {
                return None;
            }
            self.pos += 1;
            let val = self.parse_value()?;
            pairs.push((key, val));
            self.skip_ws();
            match self.peek()? {
                b',' => self.pos += 1,
                b'}' => {
                    self.pos += 1;
                    self.depth -= 1;
                    return Some(JsonVal::Obj(pairs));
                }
                _ => return None,
            }
        }
    }
}

/* ============================================================================
 * Filter Criteria JSON Parsing & Evaluation Helpers
 * ============================================================================ */

fn parse_filter_criteria_json(
    raw: &str,
    culture: &NumberCulture,
) -> Option<Vec<ParsedFilterCriterion>> {
    let trimmed = raw.trim();
    if trimmed.is_empty() {
        return None;
    }
    if trimmed == "null" {
        return Some(Vec::new());
    }
    let val = JsonParser::parse(trimmed)?;
    match &val {
        JsonVal::Arr(arr) => {
            let mut out = Vec::new();
            for item in arr {
                if let Some(c) = parse_criterion_object(item, None, culture) {
                    out.push(c);
                }
            }
            Some(out)
        }
        JsonVal::Obj(pairs) if pairs.is_empty() => Some(Vec::new()),
        JsonVal::Obj(pairs) => {
            if let Some(JsonVal::Arr(arr)) = val.get("criteria").or_else(|| val.get("filters")) {
                let mut out = Vec::new();
                for item in arr {
                    if let Some(c) = parse_criterion_object(item, None, culture) {
                        out.push(c);
                    }
                }
                return Some(out);
            }
            if val.get("col").is_some()
                || val.get("column").is_some()
                || val.get("colIndex").is_some()
            {
                return parse_criterion_object(&val, None, culture).map(|c| vec![c]);
            }
            // Column-keyed object: `{"0": ["A", "B"], "1": {"op": "greaterThan", "value": "10"}}`
            let mut out = Vec::new();
            for (k, v) in pairs {
                let Ok(col) = k.trim().parse::<u32>() else {
                    continue;
                };
                match v {
                    JsonVal::Arr(vals) => {
                        let (allowed, include_blanks) = extract_allowed_values(vals);
                        out.push(ParsedFilterCriterion {
                            col,
                            kind: ColumnFilterKind::Values {
                                allowed,
                                include_blanks,
                                dates: Vec::new(),
                            },
                        });
                    }
                    JsonVal::Obj(_) => {
                        if let Some(c) = parse_criterion_object(v, Some(col), culture) {
                            out.push(c);
                        }
                    }
                    _ => {}
                }
            }
            Some(out)
        }
        _ => None,
    }
}

fn extract_allowed_values(arr: &[JsonVal]) -> (HashSet<String>, bool) {
    let mut allowed = HashSet::new();
    let mut include_blanks = false;
    for item in arr {
        let s = item.to_string_value();
        if s.is_empty() {
            include_blanks = true;
        } else {
            allowed.insert(s);
        }
    }
    (allowed, include_blanks)
}

fn parse_condition_op_and_value(
    op_raw: &str,
    val_raw: &str,
    culture: &NumberCulture,
) -> Option<FilterCondition> {
    let op_norm = op_raw.trim().to_ascii_lowercase();
    let stored_val = || {
        if let Some((num, _)) = parse_text_as_number(val_raw, culture) {
            num.to_string()
        } else {
            val_raw.to_string()
        }
    };
    let (operator, value) = match op_norm.as_str() {
        "equal" | "eq" | "=" | "==" | "equals" => (ComparisonOperator::Equal, stored_val()),
        "notequal" | "neq" | "!=" | "<>" | "not_equal" => {
            (ComparisonOperator::NotEqual, stored_val())
        }
        "greaterthan" | "gt" | ">" | "greater_than" => {
            (ComparisonOperator::GreaterThan, stored_val())
        }
        "greaterthanorequal" | "gte" | ">=" | "greater_or_equal" => {
            (ComparisonOperator::GreaterOrEqual, stored_val())
        }
        "lessthan" | "lt" | "<" | "less_than" => (ComparisonOperator::LessThan, stored_val()),
        "lessthanorequal" | "lte" | "<=" | "less_or_equal" => {
            (ComparisonOperator::LessOrEqual, stored_val())
        }
        "contains" => (ComparisonOperator::Equal, format!("*{val_raw}*")),
        "notcontains" | "not_contains" => (ComparisonOperator::NotEqual, format!("*{val_raw}*")),
        "beginswith" | "startswith" | "begins_with" | "starts_with" => {
            (ComparisonOperator::Equal, format!("{val_raw}*"))
        }
        "endswith" | "ends_with" => (ComparisonOperator::Equal, format!("*{val_raw}")),
        _ => return None,
    };
    Some(FilterCondition { operator, value })
}

fn parse_criterion_object(
    obj: &JsonVal,
    fallback_col: Option<u32>,
    culture: &NumberCulture,
) -> Option<ParsedFilterCriterion> {
    let col = obj
        .get("col")
        .or_else(|| obj.get("column"))
        .or_else(|| obj.get("colIndex"))
        .and_then(JsonVal::as_u32)
        .or(fallback_col)?;

    // 1. Values list: `"values"` or `"allowed"`
    if let Some(JsonVal::Arr(vals)) = obj.get("values").or_else(|| obj.get("allowed")) {
        let (allowed, mut include_blanks) = extract_allowed_values(vals);
        if obj.get("includeBlanks").and_then(JsonVal::as_bool) == Some(true) {
            include_blanks = true;
        }
        return Some(ParsedFilterCriterion {
            col,
            kind: ColumnFilterKind::Values {
                allowed,
                include_blanks,
                dates: Vec::new(),
            },
        });
    }

    // 2. Color filter: `"color"` / `"bgColor"` / `"fgColor"`
    if obj.get("kind").and_then(JsonVal::as_str) == Some("color")
        || obj.get("bgColor").is_some()
        || obj.get("fgColor").is_some()
    {
        let (cell_color, hex_opt) = if let Some(v) = obj.get("bgColor") {
            (true, v.as_str())
        } else if let Some(v) = obj.get("fgColor") {
            (false, v.as_str())
        } else {
            (
                obj.get("cellColor")
                    .and_then(JsonVal::as_bool)
                    .unwrap_or(true),
                obj.get("color").and_then(JsonVal::as_str),
            )
        };
        let color_argb = hex_opt.and_then(parse_hex_rgb);
        return Some(ParsedFilterCriterion {
            col,
            kind: ColumnFilterKind::Color {
                cell_color,
                color_argb,
            },
        });
    }

    // 3. Conditions array: `"conditions"` or `"rules"`
    if let Some(JsonVal::Arr(conds)) = obj.get("conditions").or_else(|| obj.get("rules")) {
        let any = obj.get("any").and_then(JsonVal::as_bool).unwrap_or(false);
        let mut parsed = Vec::new();
        for c in conds {
            let op = c
                .get("op")
                .or_else(|| c.get("operator"))
                .and_then(JsonVal::as_str)?;
            let val = c
                .get("value")
                .map(JsonVal::to_string_value)
                .unwrap_or_default();
            if let Some(fc) = parse_condition_op_and_value(op, &val, culture) {
                parsed.push(fc);
            }
        }
        if !parsed.is_empty() {
            return Some(ParsedFilterCriterion {
                col,
                kind: ColumnFilterKind::Custom {
                    conditions: parsed,
                    any,
                },
            });
        }
    }

    // 4. Single `"op"` / `"operator"` / `"kind"`
    if let Some(op) = obj
        .get("op")
        .or_else(|| obj.get("operator"))
        .or_else(|| obj.get("kind"))
        .and_then(JsonVal::as_str)
    {
        let op_low = op.trim().to_ascii_lowercase();
        if op_low == "aboveaverage" || op_low == "above_average" {
            return Some(ParsedFilterCriterion {
                col,
                kind: ColumnFilterKind::Average { above: true },
            });
        }
        if op_low == "belowaverage" || op_low == "below_average" {
            return Some(ParsedFilterCriterion {
                col,
                kind: ColumnFilterKind::Average { above: false },
            });
        }
        if matches!(
            op_low.as_str(),
            "top" | "bottom" | "toppercent" | "bottompercent"
        ) {
            let count = obj
                .get("count")
                .or_else(|| obj.get("value"))
                .and_then(JsonVal::as_f64)
                .unwrap_or(10.0)
                .max(1.0);
            let percent = op_low.ends_with("percent")
                || obj
                    .get("percent")
                    .and_then(JsonVal::as_bool)
                    .unwrap_or(false);
            let bottom = op_low.starts_with("bottom");
            return Some(ParsedFilterCriterion {
                col,
                kind: ColumnFilterKind::Top {
                    count: if percent { count.min(100.0) } else { count },
                    percent,
                    bottom,
                },
            });
        }
        if let Some(period) = FilterPeriod::from_name(op.trim()) {
            return Some(ParsedFilterCriterion {
                col,
                kind: ColumnFilterKind::Period {
                    period,
                    window: None,
                },
            });
        }
        let val = obj
            .get("value")
            .map(JsonVal::to_string_value)
            .unwrap_or_default();
        if let Some(fc) = parse_condition_op_and_value(op, &val, culture) {
            return Some(ParsedFilterCriterion {
                col,
                kind: ColumnFilterKind::Custom {
                    conditions: vec![fc],
                    any: false,
                },
            });
        }
    }

    // 5. Shorthand text filters: `"contains"`, `"equals"`, `"text"`
    if let Some(sub) = obj.get("contains").and_then(JsonVal::as_str) {
        return Some(ParsedFilterCriterion {
            col,
            kind: ColumnFilterKind::Custom {
                conditions: vec![FilterCondition {
                    operator: ComparisonOperator::Equal,
                    value: format!("*{sub}*"),
                }],
                any: false,
            },
        });
    }
    if let Some(eq) = obj
        .get("equals")
        .or_else(|| obj.get("text"))
        .and_then(JsonVal::as_str)
    {
        return Some(ParsedFilterCriterion {
            col,
            kind: ColumnFilterKind::Custom {
                conditions: vec![FilterCondition {
                    operator: ComparisonOperator::Equal,
                    value: eq.to_string(),
                }],
                any: false,
            },
        });
    }

    None
}

fn parse_hex_rgb(raw: &str) -> Option<u32> {
    let hex = raw.trim().strip_prefix('#').unwrap_or(raw.trim());
    if !hex.bytes().all(|b| b.is_ascii_hexdigit()) {
        return None;
    }
    match hex.len() {
        6 => u32::from_str_radix(hex, 16)
            .ok()
            .map(|rgb| 0xFF00_0000 | rgb),
        8 => u32::from_str_radix(hex, 16)
            .ok()
            .map(|argb| 0xFF00_0000 | (argb & 0x00FF_FFFF)),
        _ => None,
    }
}

fn local_stable_range_from_visual(store: &SheetStore, rect: VisualRect) -> StableRange {
    let whole_cols = rect.bottom_row >= EXCEL_MAX_ROWS - 1;
    let whole_rows = rect.right_col >= EXCEL_MAX_COLS - 1;
    let start_row = if rect.top_row == 0 && whole_cols {
        RowId::FIRST
    } else {
        store.rows.id_at(rect.top_row).unwrap_or(RowId::LAST)
    };
    let end_row = if whole_cols || rect.bottom_row >= store.rows.len() {
        RowId::LAST
    } else {
        store.rows.id_at(rect.bottom_row).unwrap_or(RowId::LAST)
    };
    let start_col = if rect.left_col == 0 && whole_rows {
        ColId::FIRST
    } else {
        store.cols.id_at(rect.left_col).unwrap_or(ColId::LAST)
    };
    let end_col = if whole_rows || rect.right_col >= store.cols.len() {
        ColId::LAST
    } else {
        store.cols.id_at(rect.right_col).unwrap_or(ColId::LAST)
    };
    StableRange::new(start_row, start_col, end_row, end_col)
}

fn build_local_column_tests<'a>(
    wb: &rspreadsheet_model::Workbook,
    store: &SheetStore,
    criteria: &'a [LocalFilterCriterion],
    rows: &std::ops::RangeInclusive<u32>,
    rules: RuleContext<'_>,
) -> Vec<(u32, ColumnTest<'a>)> {
    criteria
        .iter()
        .filter_map(|crit| {
            let col = store.cols.index_of(crit.col)?;
            Some((col, build_column_test(wb, store, col, &crit.kind, rows, Some(rules))))
        })
        .collect()
}

fn push_filter_view_json(out: &mut String, view: &LocalFilterView, active: bool) {
    let mut json = JsonFields::open(out);
    push_json_str(json.key("id"), &view.id);
    push_json_str(json.key("name"), &view.name);
    let _ = write!(json.key("active"), "{active}");
    let _ = write!(json.key("criteriaCount"), "{}", view.criteria.len());
    let _ = write!(json.key("hiddenCount"), "{}", view.hidden_count);
    json.close();
}

/* ============================================================================
 * Deterministic SplitMix64 PRNG (for `randomize_range`)
 * ============================================================================ */

fn seed_to_splitmix_state(seed: f64) -> u64 {
    let bits = if seed.is_finite() {
        (seed + 0.0).to_bits()
    } else {
        0x9E37_79B9_7F4A_7C15
    };
    bits ^ 0xA076_1D64_78BD_642F
}

fn splitmix64_next(state: &mut u64) -> u64 {
    *state = state.wrapping_add(0x9E37_79B9_7F4A_7C15);
    let mut z = *state;
    z = (z ^ (z >> 30)).wrapping_mul(0xBF58_476D_1CE4_E5B9);
    z = (z ^ (z >> 27)).wrapping_mul(0x94D0_49BB_1331_11EB);
    z ^ (z >> 31)
}

/* ============================================================================
 * Range & Case-Style Inspection Helpers
 * ============================================================================ */

fn normalized_clamped_rect(r1: u32, c1: u32, r2: u32, c2: u32) -> VisualRect {
    VisualRect::normalized(
        r1.min(EXCEL_MAX_ROWS - 1),
        c1.min(EXCEL_MAX_COLS - 1),
        r2.min(EXCEL_MAX_ROWS - 1),
        c2.min(EXCEL_MAX_COLS - 1),
    )
}

fn clamp_rect_to_used(req: VisualRect, store: &SheetStore) -> Option<VisualRect> {
    let used = store.used_visual_bounds()?;
    if !req.intersects(used) {
        return None;
    }
    Some(VisualRect::normalized(
        req.top_row.max(used.top_row),
        req.left_col.max(used.left_col),
        req.bottom_row.min(used.bottom_row),
        req.right_col.min(used.right_col),
    ))
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum TextCaseStyle {
    AllLower,
    AllUpper,
    Capitalized,
}

fn classify_alpha_case_style(s: &str) -> Option<TextCaseStyle> {
    let trimmed = s.trim();
    let mut alpha_count = 0usize;
    let mut has_lower = false;
    let mut has_upper = false;
    let mut first_is_upper = false;
    for ch in trimmed.chars() {
        if ch.is_numeric() {
            // Skip codes/IDs like "SP01" or "NV002" so style-mix check never false-triggers.
            return None;
        }
        if ch.is_alphabetic() {
            if alpha_count == 0 {
                first_is_upper = ch.is_uppercase();
            }
            alpha_count += 1;
            if ch.is_lowercase() {
                has_lower = true;
            }
            if ch.is_uppercase() {
                has_upper = true;
            }
        }
    }
    if alpha_count < 2 {
        return None;
    }
    if has_lower && !has_upper {
        Some(TextCaseStyle::AllLower)
    } else if has_upper && !has_lower {
        Some(TextCaseStyle::AllUpper)
    } else if first_is_upper && has_lower {
        Some(TextCaseStyle::Capitalized)
    } else {
        None
    }
}

fn write_opt_f64_json(out: &mut String, value: Option<f64>) {
    match value {
        Some(v) if v.is_finite() => {
            let clean = if v == 0.0 { 0.0 } else { v };
            let _ = write!(out, "{clean}");
        }
        _ => out.push_str("null"),
    }
}

/* ============================================================================
 * Exported `WorkbookEngine` WASM & Pure-Rust Smart Data API
 * ============================================================================ */

/// Up to [`MAX_FLASH_SAMPLES`] rows spread evenly over `rows`.
fn sample_rows(rows: &[u32]) -> Vec<u32> {
    let n = rows.len();
    if n <= MAX_FLASH_SAMPLES {
        return rows.to_vec();
    }
    (0..MAX_FLASH_SAMPLES)
        .map(|i| rows[i * (n - 1) / (MAX_FLASH_SAMPLES - 1)])
        .collect()
}

/// Uncertain rows listed in the answer of Flash Fill; past these, only their number is given.
const MAX_UNCERTAIN_ROWS: usize = 1_000;

const NO_FLASH_FILL: &str = "{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}";

/// What `Ctrl+E` is going to do.
struct FlashPlan {
    learned: Learned,
    /// Rows the program was learned from.
    examples: Vec<u32>,
    targets: Vec<u32>,
}

#[wasm_bindgen]
impl WorkbookEngine {
    /// Pure-Rust Flash Fill (`Ctrl+E`): locates adjacent source column(s) and 1+ example cells,
    /// synthesizes a transformation program verified against all examples, and fills all remaining
    /// contiguous rows inside a single atomic Undo + Collab edit group.
    ///
    /// Returns JSON:
    /// `{"filled": number, "pattern": string, "appliedRange": {"startRow": number, "startCol": number, "endRow": number, "endCol": number} | null}`,
    /// and after a fill also `"skipped"` (rows left as they were because they lack what the
    /// pattern needs), `"uncertain"` (filled rows for which the examples also allow another
    /// value), `"uncertainRows"` (the first thousand of these) and `"checkRow"` (the first one, or
    /// `null`).
    pub fn flash_fill(
        &mut self,
        sheet: u32,
        start_row: u32,
        start_col: u32,
        end_row: u32,
        end_col: u32,
    ) -> String {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return NO_FLASH_FILL.to_string();
        };
        let Some(sheet_id) = self.sheet_id_at(sheet_u16) else {
            return NO_FLASH_FILL.to_string();
        };
        let req = normalized_clamped_rect(start_row, start_col, end_row, end_col);
        let store = &self.wb.sheets[sheet_u16 as usize];
        let Some(used) = store.used_visual_bounds() else {
            return NO_FLASH_FILL.to_string();
        };
        if req.top_row > used.bottom_row.saturating_add(1)
            || req.bottom_row < used.top_row
            || req.left_col > used.right_col
            || req.right_col < used.left_col
        {
            return NO_FLASH_FILL.to_string();
        }
        let sel = {
            let (top, bottom) = if req.top_row == req.bottom_row {
                (req.top_row, req.bottom_row)
            } else {
                let t = req.top_row.max(used.top_row);
                let b = req.bottom_row.min(used.bottom_row);
                if t > b {
                    return NO_FLASH_FILL.to_string();
                }
                (t, b)
            };
            let (left, right) = if req.left_col == req.right_col {
                (req.left_col, req.right_col)
            } else {
                let l = req.left_col.max(used.left_col);
                let r = req.right_col.min(used.right_col);
                if l > r {
                    return NO_FLASH_FILL.to_string();
                }
                (l, r)
            };
            VisualRect::normalized(top, left, bottom, right)
        };

        let active_merges = store.active_merges();
        let is_merged_slave = |r: u32, c: u32| -> bool {
            active_merges
                .iter()
                .any(|(_, m)| m.contains(r, c) && !(r == m.top_row && c == m.left_col))
        };

        let cell_non_empty_fast = |s: &SheetStore, r: u32, c: u32| -> bool {
            match s.get_value_at(r, c) {
                CellValue::Empty => false,
                CellValue::Text(sid) => !self.wb.strings.get(sid).is_empty(),
                _ => true,
            }
        };
        let row_has_any_fast = |s: &SheetStore, r: u32, cols: &[u32]| -> bool {
            cols.iter().any(|&c| cell_non_empty_fast(s, r, c))
        };
        let cell_text = |s: &SheetStore, r: u32, c: u32| -> String { self.display_at(s, r, c) };
        let is_protected_target = |s: &SheetStore, r: u32, c: u32| -> bool {
            if is_merged_slave(r, c) {
                return true;
            }
            if let Some((rid, cid)) = s.cell_ids_at(r, c) {
                let coord = CellCoord::new(sheet_id, rid, cid);
                if s.get_formula(rid, cid).is_some()
                    || self.calc.is_spill_ghost((sheet_id, rid, cid)).is_some()
                    || self.pending_loaded_spill_ghosts.contains(&coord)
                {
                    return true;
                }
            }
            false
        };

        // 1. Determine target column.
        let target_col = if sel.left_col == sel.right_col {
            sel.left_col
        } else {
            let probe_end = sel.bottom_row.min(sel.top_row.saturating_add(512));
            let count_non_empty = |c: u32| -> u32 {
                (sel.top_row..=probe_end)
                    .filter(|&r| cell_non_empty_fast(store, r, c))
                    .count() as u32
            };
            let left_n = count_non_empty(sel.left_col);
            let right_n = count_non_empty(sel.right_col);
            if left_n < right_n {
                sel.left_col
            } else {
                sel.right_col
            }
        };

        // 2. Locate source columns on BOTH left and right of `target_col` (allowing up to 1 blank
        //    column gap), interleaved by proximity to `target_col` (left preferred on ties).
        let probe_top = sel.top_row.saturating_sub(1);
        let probe_bottom = sel
            .bottom_row
            .min(sel.top_row.saturating_add(64))
            .min(used.bottom_row);
        let col_has_data_in_probe = |c: u32| -> bool {
            probe_top <= probe_bottom
                && (probe_top..=probe_bottom).any(|r| cell_non_empty_fast(store, r, c))
        };

        let mut left_cols: Vec<u32> = Vec::new();
        if target_col > 0 {
            let mut c = target_col - 1;
            let mut blank_streak = 0u8;
            loop {
                if col_has_data_in_probe(c) {
                    left_cols.push(c);
                    blank_streak = 0;
                    if left_cols.len() >= 8 {
                        break;
                    }
                } else {
                    blank_streak += 1;
                    if blank_streak > 1 {
                        break;
                    }
                }
                if c == 0 {
                    break;
                }
                c -= 1;
            }
        }
        let mut right_cols: Vec<u32> = Vec::new();
        if target_col < used.right_col {
            let mut c = target_col + 1;
            let mut blank_streak = 0u8;
            while c <= used.right_col && right_cols.len() < 8 {
                if col_has_data_in_probe(c) {
                    right_cols.push(c);
                    blank_streak = 0;
                } else {
                    blank_streak += 1;
                    if blank_streak > 1 {
                        break;
                    }
                }
                c += 1;
            }
        }
        let mut source_cols: Vec<u32> = Vec::with_capacity(MAX_FLASH_SOURCE_COLS);
        // If multi-column selection, include any non-empty columns inside `sel` first.
        if sel.left_col < sel.right_col {
            for c in sel.left_col..=sel.right_col {
                if c != target_col && col_has_data_in_probe(c) && !source_cols.contains(&c) {
                    source_cols.push(c);
                }
            }
        }
        let max_side = left_cols.len().max(right_cols.len());
        for i in 0..max_side {
            if let Some(&lc) = left_cols.get(i) {
                if !source_cols.contains(&lc) && source_cols.len() < 10 {
                    source_cols.push(lc);
                }
            }
            if let Some(&rc) = right_cols.get(i) {
                if !source_cols.contains(&rc) && source_cols.len() < 10 {
                    source_cols.push(rc);
                }
            }
        }
        if source_cols.is_empty() {
            return NO_FLASH_FILL.to_string();
        }

        let max_used_row = used.bottom_row;
        let read_sources = |s: &SheetStore, r: u32| -> Vec<String> {
            source_cols.iter().map(|&c| cell_text(s, r, c)).collect()
        };

        // Resolve any recently manually typed seed rows in `target_col` to current visual indices.
        let mut recent_seed_vrows: HashSet<u32> = HashSet::new();
        if let Some(target_cid) = store.cols.id_at(target_col) {
            if let Some(rids) = self.recent_flash_seeds.rows_for_col(sheet_id, target_cid) {
                for &rid in rids {
                    if let Some(vr) = store.rows.index_of(rid) {
                        if cell_non_empty_fast(store, vr, target_col)
                            && !is_protected_target(store, vr, target_col)
                            && row_has_any_fast(store, vr, &source_cols)
                        {
                            recent_seed_vrows.insert(vr);
                        }
                    }
                }
            }
        }

        // Rows this feature filled before and nobody changed since: they are filled again when the
        // user corrects one of them, and are never taken for examples.
        let filled_before = store
            .cols
            .id_at(target_col)
            .and_then(|cid| self.recent_flash_seeds.filled.get(&(sheet_id, cid)));
        let is_open = |r: u32| -> bool {
            !cell_non_empty_fast(store, r, target_col)
                || filled_before
                    .and_then(|rows| rows.get(&store.rows.id_at(r)?))
                    .is_some_and(|&hash| hash == text_hash(&cell_text(store, r, target_col)))
        };
        let effort = Effort::default();
        let hints = Hints {
            month_first: self.culture.locale == LocaleId::EnUs,
            comma_decimal: self.culture.decimal_sep == ',',
            positions: &source_cols,
            effort: &effort,
        };
        let sources_of = |rows: &[u32]| -> Vec<Vec<String>> {
            rows.iter().map(|&r| read_sources(store, r)).collect()
        };
        let pairs_of = |rows: &[u32]| -> Vec<(Vec<String>, String)> {
            rows.iter()
                .map(|&r| (read_sources(store, r), cell_text(store, r, target_col)))
                .collect()
        };
        // Whether filling `rows` would change anything, judged on a sample of them.
        let changes_any = |learned: &Learned, rows: &[u32]| -> bool {
            sample_rows(rows).iter().any(|&r| {
                learned
                    .run(&read_sources(store, r))
                    .is_some_and(|text| text != cell_text(store, r, target_col))
            })
        };

        let expand_band_down = |from_row: u32| -> u32 {
            let mut b = from_row;
            while b < max_used_row && row_has_any_fast(store, b + 1, &source_cols) {
                b += 1;
            }
            b
        };
        let expand_band_up = |from_row: u32| -> u32 {
            let mut t = from_row;
            while t > 0 && row_has_any_fast(store, t - 1, &source_cols) {
                t -= 1;
            }
            t
        };

        // 3. Choose the examples and the rows to fill, and learn from them.
        let mut chosen: Option<FlashPlan> = None;

        // Blank cells of the target column are filled from the ones that hold something.
        let try_blank_mode = |b_top: u32, b_bot: u32| -> Option<FlashPlan> {
            let mut examples: Vec<u32> = Vec::new();
            let mut targets: Vec<u32> = Vec::new();
            for r in b_top..=b_bot {
                if is_protected_target(store, r, target_col)
                    || !row_has_any_fast(store, r, &source_cols)
                {
                    continue;
                }
                if is_open(r) {
                    targets.push(r);
                } else if examples.len() < MAX_FLASH_EXAMPLES {
                    examples.push(r);
                }
            }
            if examples.is_empty() {
                let above = (0..b_top).rev().take_while(|&r| {
                    !is_merged_slave(r, target_col)
                        && row_has_any_fast(store, r, &source_cols)
                        && cell_non_empty_fast(store, r, target_col)
                });
                examples = above.take(32).filter(|&r| !is_open(r)).collect();
                examples.reverse();
            }
            if examples.is_empty() || targets.is_empty() {
                return None;
            }
            let on_top = examples[0] == b_top;
            let learned = learn(
                &pairs_of(&examples),
                &sources_of(&sample_rows(&targets)),
                hints,
                on_top,
            )?;
            Some(FlashPlan {
                learned,
                examples,
                targets,
            })
        };

        // The rows typed by hand are the examples, and the others are written over.
        let try_seed_overwrite = |seeds: &[u32], targets: Vec<u32>| -> Option<FlashPlan> {
            if seeds.is_empty() || targets.is_empty() {
                return None;
            }
            let examples = seeds[..seeds.len().min(32)].to_vec();
            let learned = learn(
                &pairs_of(&examples),
                &sources_of(&sample_rows(&targets)),
                hints,
                false,
            )?;
            changes_any(&learned, &targets).then_some(FlashPlan {
                learned,
                examples,
                targets,
            })
        };

        // In a full column with no typing to go by, the longest run of first rows that one pattern
        // explains are the examples.
        let try_prefix_overwrite = |rows: &[u32]| -> Option<FlashPlan> {
            const MAX_PREFIX: usize = 16;
            let typed = |rows: &[u32]| rows.iter().any(|r| recent_seed_vrows.contains(r));
            // One of the examples copied down the rest of the column only holds the place.
            let placeholders = |examples: &[u32], rows: &[u32]| {
                let text = |&r: &u32| cell_text(store, r, target_col);
                let Some(held) = rows.first().map(text) else {
                    return false;
                };
                rows.len() >= 2
                    && examples.iter().any(|r| text(r) == held)
                    && rows.iter().all(|r| text(r) == held)
            };
            for offset in 0..=usize::from(rows.len() >= 3) {
                let rows = &rows[offset..];
                if rows.len() < 2 {
                    continue;
                }
                let texts = pairs_of(&rows[..rows.len().min(MAX_PREFIX + 1)]);
                let learn_from = |k: usize| {
                    learn_simple(&texts[..k], &sources_of(&sample_rows(&rows[k..])), hints)
                };
                let explained = |learned: &Learned, from: usize| {
                    from + texts[from..]
                        .iter()
                        .take_while(|(sources, text)| learned.run(sources).as_ref() == Some(text))
                        .count()
                };
                let mut k = 2;
                let mut learned = None;
                while k < rows.len() && k <= MAX_PREFIX {
                    let Some(next) = learn_from(k) else {
                        break;
                    };
                    k = explained(&next, k);
                    learned = Some((next, k));
                    k += 1;
                }
                if let Some((learned, k)) = learned {
                    let targets = &rows[k.min(rows.len())..];
                    if (!typed(targets) || placeholders(&rows[..k.min(rows.len())], targets))
                        && changes_any(&learned, targets)
                    {
                        return Some(FlashPlan {
                            learned,
                            examples: rows[..k].to_vec(),
                            targets: targets.to_vec(),
                        });
                    }
                }
                // A single example has to work for every row, and to give different values.
                let targets = &rows[1..];
                if typed(targets) {
                    continue;
                }
                let Some(learned) = learn_from(1) else {
                    continue;
                };
                let values: Option<HashSet<String>> = sample_rows(targets)
                    .iter()
                    .map(|&r| learned.run(&read_sources(store, r)))
                    .collect();
                if values.is_some_and(|v| v.len() >= 2 || targets.len() == 1)
                    && changes_any(&learned, targets)
                {
                    return Some(FlashPlan {
                        learned,
                        examples: rows[..1].to_vec(),
                        targets: targets.to_vec(),
                    });
                }
            }
            None
        };

        if sel.top_row == sel.bottom_row {
            // Single-row cursor: expand along contiguous non-empty source rows above & below.
            let seed_row = if row_has_any_fast(store, sel.top_row, &source_cols) {
                sel.top_row
            } else if sel.top_row > 0 && row_has_any_fast(store, sel.top_row - 1, &source_cols) {
                sel.top_row - 1
            } else {
                return NO_FLASH_FILL.to_string();
            };
            let b_top = expand_band_up(seed_row);
            let b_bot = expand_band_down(seed_row);

            // First try classic blank-target mode if any blank target rows exist in the band.
            chosen = try_blank_mode(b_top, b_bot);

            // If target column is already populated, use recent manual seeds or prefix cutpoint!
            if chosen.is_none() {
                let mut seeds_in_band: Vec<u32> = recent_seed_vrows
                    .iter()
                    .copied()
                    .filter(|&r| r >= b_top && r <= b_bot)
                    .collect();
                seeds_in_band.compact_sort();
                if !seeds_in_band.is_empty() {
                    let first_seed = seeds_in_band[0];
                    let target_vrows: Vec<u32> = (first_seed..=b_bot)
                        .filter(|&r| {
                            !recent_seed_vrows.contains(&r)
                                && !is_protected_target(store, r, target_col)
                                && row_has_any_fast(store, r, &source_cols)
                        })
                        .collect();
                    chosen = try_seed_overwrite(&seeds_in_band, target_vrows);
                }
            }
            // Values are written over without typing to go by only when there was nothing to fill.
            let nothing_open = (b_top..=b_bot).all(|r| {
                !is_open(r)
                    || is_protected_target(store, r, target_col)
                    || !row_has_any_fast(store, r, &source_cols)
            });
            if chosen.is_none() && nothing_open {
                let win_rows: Vec<u32> = (b_top..=b_bot)
                    .filter(|&r| {
                        !is_protected_target(store, r, target_col)
                            && row_has_any_fast(store, r, &source_cols)
                            && cell_non_empty_fast(store, r, target_col)
                    })
                    .collect();
                chosen = try_prefix_overwrite(&win_rows);
            }
        } else {
            // Multi-row selection: respect selection bounds whenever `sel` contains target rows to fill/overwrite!
            let has_blank_in_sel = (sel.top_row..=sel.bottom_row).any(|r| {
                !is_protected_target(store, r, target_col)
                    && row_has_any_fast(store, r, &source_cols)
                    && is_open(r)
            });

            if has_blank_in_sel {
                // Classic blank-target fill STRICTLY inside `sel`.
                chosen = try_blank_mode(sel.top_row, sel.bottom_row);
            } else {
                // Every eligible row inside `sel` is already populated.
                let eligible_in_sel: Vec<u32> = (sel.top_row..=sel.bottom_row)
                    .filter(|&r| {
                        !is_protected_target(store, r, target_col)
                            && row_has_any_fast(store, r, &source_cols)
                    })
                    .collect();
                let mut seeds_in_sel: Vec<u32> = eligible_in_sel
                    .iter()
                    .copied()
                    .filter(|r| recent_seed_vrows.contains(r))
                    .collect();
                seeds_in_sel.compact_sort();

                // (a) Partial manual seeds inside `sel` (e.g. H2:H4 typed, user selected H2:H17) -> overwrite ONLY H5:H17!
                if !seeds_in_sel.is_empty() && seeds_in_sel.len() < eligible_in_sel.len() {
                    let first_seed = seeds_in_sel[0];
                    let target_vrows: Vec<u32> = eligible_in_sel
                        .iter()
                        .copied()
                        .filter(|&r| r >= first_seed && !recent_seed_vrows.contains(&r))
                        .collect();
                    chosen = try_seed_overwrite(&seeds_in_sel, target_vrows);
                }

                // (b) No partial manual seeds -> try automatic prefix cutpoint STRICTLY inside `sel`
                //     (unless every row in `sel` is a freshly typed seed like H2:H4!).
                if chosen.is_none()
                    && (seeds_in_sel.is_empty() || seeds_in_sel.len() < eligible_in_sel.len())
                {
                    chosen = try_prefix_overwrite(&eligible_in_sel);
                }

                // (c) User selected ONLY the example cells (e.g. H2:H4) -> expand downward along contiguous source rows!
                if chosen.is_none() {
                    let b_bot = expand_band_down(sel.bottom_row);
                    if b_bot > sel.bottom_row {
                        // First try filling blank rows below `sel` (classic `select examples -> Ctrl+E`).
                        chosen = try_blank_mode(sel.top_row, b_bot);
                        // If rows below `sel` are also populated (e.g. old `"0001"`), overwrite them using `sel` as examples!
                        if chosen.is_none() && !eligible_in_sel.is_empty() {
                            let target_vrows: Vec<u32> = (sel.bottom_row + 1..=b_bot)
                                .filter(|&r| {
                                    !is_protected_target(store, r, target_col)
                                        && row_has_any_fast(store, r, &source_cols)
                                })
                                .collect();
                            chosen = try_seed_overwrite(&eligible_in_sel, target_vrows);
                        }
                    }
                }
            }
        }

        let Some(plan) = chosen else {
            return NO_FLASH_FILL.to_string();
        };
        let examples_are_numeric = plan
            .examples
            .iter()
            .all(|&r| matches!(store.get_value_at(r, target_col), CellValue::Number(_)));
        // Number format of the examples (a date, a currency) for the cells that have none.
        let example_format = plan
            .examples
            .last()
            .filter(|_| examples_are_numeric)
            .and_then(|&r| store.cell_ids_at(r, target_col))
            .map(|(rid, cid)| self.effective_cell_style(store.get_style(rid, cid)))
            .and_then(|style| Some((style.num_fmt_id, effective_num_fmt_code(style)?.to_string())))
            .filter(|(_, code)| !code.trim().eq_ignore_ascii_case("General"));

        // 4. Compute the outputs row by row, reading only the source columns that the program uses
        //    (fast even on 227,704 rows).
        let used = plan.learned.columns();
        let mut to_fill: Vec<(u32, String)> = Vec::with_capacity(plan.targets.len().min(65_536));
        let mut sources: Vec<String> = vec![String::new(); source_cols.len()];
        let mut skipped = 0u32;
        let mut uncertain = 0u32;
        let mut check_row = None;
        let mut uncertain_rows: Vec<u32> = Vec::new();
        for &r in &plan.targets {
            for &i in &used {
                sources[i] = cell_text(store, r, source_cols[i]);
            }
            let Some(filled) = plan.learned.fill(&sources) else {
                skipped += 1;
                continue;
            };
            if filled.uncertain {
                uncertain += 1;
                check_row.get_or_insert(r);
                if uncertain_rows.len() < MAX_UNCERTAIN_ROWS {
                    uncertain_rows.push(r);
                }
            }
            let same_kind = match store.get_value_at(r, target_col) {
                CellValue::Number(_) => examples_are_numeric,
                CellValue::Text(_) => !examples_are_numeric,
                _ => false,
            };
            if same_kind && filled.text == cell_text(store, r, target_col) {
                continue;
            }
            to_fill.push((r, filled.text));
        }
        let (Some(&(first_filled, _)), Some(&(last_filled, _))) = (to_fill.first(), to_fill.last())
        else {
            return NO_FLASH_FILL.to_string();
        };
        let example_ids: Vec<RowId> = plan
            .examples
            .iter()
            .filter_map(|&r| store.rows.id_at(r))
            .collect();
        let filled_count = to_fill.len() as u32;
        let now_ms = self.last_now_ms;

        let area = VisualRect::normalized(first_filled, target_col, last_filled, target_col);
        if self.make_room(sheet_u16, area, now_ms).is_err() {
            return NO_FLASH_FILL.to_string();
        }

        let write_res = self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::with_capacity(to_fill.len());
            for (row, text) in &to_fill {
                let coord = engine.coord_at(sheet_u16, *row, target_col)?;
                let number = if examples_are_numeric && !text.starts_with('=') {
                    engine.flash_number(coord, text, example_format.as_ref())
                } else {
                    None
                };
                let (value, style) = number.unwrap_or_else(|| {
                    (CellValue::Text(engine.wb.strings.intern(text)), None)
                });
                engine.write_plain_cell_value(coord, value, style, now)?;
                touched.push(coord);
            }
            Ok(touched)
        });

        if write_res.is_err() {
            return NO_FLASH_FILL.to_string();
        }
        let store = &self.wb.sheets[sheet_u16 as usize];
        if let Some(target_cid) = store.cols.id_at(target_col) {
            let filled = to_fill
                .iter()
                .filter_map(|(r, text)| Some((store.rows.id_at(*r)?, text_hash(text))))
                .collect();
            self.recent_flash_seeds
                .remember_fill((sheet_id, target_cid), example_ids, filled);
        }

        let mut out = String::new();
        let mut json = JsonFields::open(&mut out);
        let _ = write!(json.key("filled"), "{filled_count}");
        push_json_str(json.key("pattern"), plan.learned.label());
        let mut range_obj = JsonFields::open(json.key("appliedRange"));
        let _ = write!(range_obj.key("startRow"), "{first_filled}");
        let _ = write!(range_obj.key("startCol"), "{target_col}");
        let _ = write!(range_obj.key("endRow"), "{last_filled}");
        let _ = write!(range_obj.key("endCol"), "{target_col}");
        range_obj.close();
        let rows: Vec<String> = uncertain_rows.iter().map(u32::to_string).collect();
        let _ = write!(json.key("uncertainRows"), "[{}]", rows.join(","));
        let _ = write!(json.key("skipped"), "{skipped}");
        let _ = write!(json.key("uncertain"), "{uncertain}");
        let _ = match check_row {
            Some(r) => write!(json.key("checkRow"), "{r}"),
            None => write!(json.key("checkRow"), "null"),
        };
        json.close();
        out
    }

    /// Trims leading/trailing whitespace and collapses internal horizontal spaces on text cells
    /// in `[r1..=r2, c1..=c2]` (skipping formulas & non-text cells). Atomic 1-step Undo + Collab.
    ///
    /// Returns JSON: `{"trimmedCells": number}`.
    pub fn trim_whitespace(
        &mut self,
        sheet: u32,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> String {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return String::from("{\"trimmedCells\":0}");
        };
        let Some(sheet_id) = self.sheet_id_at(sheet_u16) else {
            return String::from("{\"trimmedCells\":0}");
        };
        let rect = normalized_clamped_rect(r1, c1, r2, c2);
        let store = &self.wb.sheets[sheet_u16 as usize];

        let mut updates: Vec<(CellCoord, String)> = Vec::new();
        store.for_each_cell_in_visual_rect(rect, |_, _, rid, cid, view| {
            let coord = CellCoord::new(sheet_id, rid, cid);
            if view.formula.is_some()
                || self.calc.is_spill_ghost((sheet_id, rid, cid)).is_some()
                || self.pending_loaded_spill_ghosts.contains(&coord)
            {
                return;
            }
            if let CellValue::Text(sid) = view.value {
                let raw = self.wb.strings.get(sid);
                let cleaned = clean_whitespace_text(raw);
                if cleaned != raw {
                    updates.push((coord, cleaned));
                }
            }
        });

        if updates.is_empty() {
            return String::from("{\"trimmedCells\":0}");
        }
        let count = updates.len() as u32;
        let now_ms = self.last_now_ms;
        let res = self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::with_capacity(updates.len());
            for (coord, cleaned) in updates {
                let val = if cleaned.is_empty() {
                    CellValue::Empty
                } else {
                    CellValue::Text(engine.wb.strings.intern(&cleaned))
                };
                engine.write_plain_cell_value(coord, val, None, now)?;
                touched.push(coord);
            }
            Ok(touched)
        });
        let applied = if res.is_ok() { count } else { 0 };
        format!("{{\"trimmedCells\":{applied}}}")
    }

    /// Changes letter casing (`"upper"|"lower"|"title"|"sentence"`, Unicode/Vietnamese aware) on
    /// text cells in `[r1..=r2, c1..=c2]` (skipping formulas & non-text cells). Atomic Undo + Collab.
    ///
    /// Returns JSON: `{"changedCells": number}`.
    pub fn change_case(
        &mut self,
        sheet: u32,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
        mode: &str,
    ) -> String {
        let Some(case_mode) = CaseMode::parse(mode) else {
            return String::from("{\"changedCells\":0}");
        };
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return String::from("{\"changedCells\":0}");
        };
        let Some(sheet_id) = self.sheet_id_at(sheet_u16) else {
            return String::from("{\"changedCells\":0}");
        };
        let rect = normalized_clamped_rect(r1, c1, r2, c2);
        let store = &self.wb.sheets[sheet_u16 as usize];

        let mut updates: Vec<(CellCoord, String)> = Vec::new();
        store.for_each_cell_in_visual_rect(rect, |_, _, rid, cid, view| {
            let coord = CellCoord::new(sheet_id, rid, cid);
            if view.formula.is_some()
                || self.calc.is_spill_ghost((sheet_id, rid, cid)).is_some()
                || self.pending_loaded_spill_ghosts.contains(&coord)
            {
                return;
            }
            if let CellValue::Text(sid) = view.value {
                let raw = self.wb.strings.get(sid);
                let next = apply_case_mode(raw, case_mode);
                if next != raw {
                    updates.push((coord, next));
                }
            }
        });

        if updates.is_empty() {
            return String::from("{\"changedCells\":0}");
        }
        let count = updates.len() as u32;
        let now_ms = self.last_now_ms;
        let res = self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::with_capacity(updates.len());
            for (coord, next) in updates {
                let sid = engine.wb.strings.intern(&next);
                engine.write_plain_cell_value(coord, CellValue::Text(sid), None, now)?;
                touched.push(coord);
            }
            Ok(touched)
        });
        let applied = if res.is_ok() { count } else { 0 };
        format!("{{\"changedCells\":{applied}}}")
    }

    /// Converts numeric text cells (including locale thousands/decimal, accounting parentheses,
    /// percent, and currency strings) in `[r1..=r2, c1..=c2]` into `CellValue::Number` (skipping
    /// formulas). Atomic 1-step Undo + Collab.
    ///
    /// Returns JSON: `{"convertedCells": number}`.
    pub fn convert_text_to_numbers(
        &mut self,
        sheet: u32,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> String {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return String::from("{\"convertedCells\":0}");
        };
        let Some(sheet_id) = self.sheet_id_at(sheet_u16) else {
            return String::from("{\"convertedCells\":0}");
        };
        let rect = normalized_clamped_rect(r1, c1, r2, c2);
        let store = &self.wb.sheets[sheet_u16 as usize];

        let mut updates: Vec<(CellCoord, f64, Option<CellStyle>)> = Vec::new();
        store.for_each_cell_in_visual_rect(rect, |_, _, rid, cid, view| {
            let coord = CellCoord::new(sheet_id, rid, cid);
            if view.formula.is_some()
                || self.calc.is_spill_ghost((sheet_id, rid, cid)).is_some()
                || self.pending_loaded_spill_ghosts.contains(&coord)
            {
                return;
            }
            if let CellValue::Text(sid) = view.value {
                let raw = self.wb.strings.get(sid);
                if let Some((num, kind)) = parse_text_as_number(raw, &self.culture) {
                    let cur_style = self.wb.styles.get(view.style);
                    let was_text_fmt = is_explicit_text_style(cur_style);
                    let is_default_or_text_fmt = was_text_fmt
                        || (cur_style.num_fmt_id == 0 && cur_style.num_fmt_code.is_none());
                    let style_override = match kind {
                        ParsedTextNumberKind::Percent { has_decimal } if is_default_or_text_fmt => {
                            let mut next = cur_style.clone();
                            next.num_fmt_id = if has_decimal { 10 } else { 9 };
                            next.num_fmt_code = None;
                            Some(next)
                        }
                        ParsedTextNumberKind::Currency { fmt_code } if is_default_or_text_fmt => {
                            let mut next = cur_style.clone();
                            next.num_fmt_id = 164;
                            next.num_fmt_code = Some(fmt_code.to_string());
                            Some(next)
                        }
                        _ if was_text_fmt => {
                            let mut next = cur_style.clone();
                            next.num_fmt_id = 0;
                            next.num_fmt_code = None;
                            Some(next)
                        }
                        _ => None,
                    };
                    updates.push((coord, num, style_override));
                }
            }
        });

        if updates.is_empty() {
            return String::from("{\"convertedCells\":0}");
        }
        let count = updates.len() as u32;
        let now_ms = self.last_now_ms;
        let res = self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::with_capacity(updates.len());
            for (coord, num, style_override) in updates {
                engine.write_plain_cell_value(
                    coord,
                    CellValue::from_f64(num),
                    style_override,
                    now,
                )?;
                touched.push(coord);
            }
            Ok(touched)
        });
        let applied = if res.is_ok() { count } else { 0 };
        format!("{{\"convertedCells\":{applied}}}")
    }

    /// Removes completely blank rows within `[r1..=r2, c1..=c2]` by shifting remaining non-blank
    /// rows up cleanly (preserving values, shifted formulas, styles, comments, hyperlinks).
    /// Atomic 1-step Undo + Collab.
    ///
    /// Returns JSON: `{"removedRows": number}`.
    pub fn remove_blank_rows(
        &mut self,
        sheet: u32,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> String {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return String::from("{\"removedRows\":0}");
        };
        if self.sheet_id_at(sheet_u16).is_none() {
            return String::from("{\"removedRows\":0}");
        }
        let req = normalized_clamped_rect(r1, c1, r2, c2);
        let store = &self.wb.sheets[sheet_u16 as usize];
        let Some(rect) = clamp_rect_to_used(req, store) else {
            return String::from("{\"removedRows\":0}");
        };
        if self.refuse_merges(sheet_u16, rect).is_err() {
            return String::from("{\"removedRows\":0}");
        }

        let store = &self.wb.sheets[sheet_u16 as usize];
        let mut non_blank_rows: HashSet<u32> = HashSet::new();
        let mut min_touched_col = u32::MAX;
        let mut max_touched_col = 0u32;
        store.for_each_cell_in_visual_rect(rect, |row, col, _, _, view| {
            min_touched_col = min_touched_col.min(col);
            max_touched_col = max_touched_col.max(col);
            let non_blank = match view.value {
                CellValue::Empty => view.formula.is_some(),
                CellValue::Text(sid) => {
                    view.formula.is_some() || !self.wb.strings.get(sid).is_empty()
                }
                _ => true,
            };
            if non_blank {
                non_blank_rows.insert(row);
            }
        });

        let Some(&last_non_blank) = non_blank_rows.iter().max() else {
            return String::from("{\"removedRows\":0}");
        };
        if min_touched_col > max_touched_col {
            return String::from("{\"removedRows\":0}");
        }

        let mut kept: Vec<u32> = (rect.top_row..=last_non_blank)
            .filter(|r| non_blank_rows.contains(r))
            .collect();
        let span = last_non_blank - rect.top_row + 1;
        let removed = span.saturating_sub(kept.len() as u32);
        if removed == 0 {
            return String::from("{\"removedRows\":0}");
        }

        let mut moves = Vec::new();
        let mut sources = kept.drain(..);
        for to in rect.top_row..=last_non_blank {
            let from = sources.next();
            if from != Some(to) {
                for col in min_touched_col..=max_touched_col {
                    moves.push(((to, col), from.map(|r| (r, col))));
                }
            }
        }

        let filtering = self.is_filtering(sheet_u16);
        let now_ms = self.last_now_ms;
        self.begin_edit_group();
        let mut res = self.rearrange_cells(sheet_u16, &moves, now_ms);
        if filtering && res.is_ok() {
            res = self.refresh_filter_native(sheet_u16, false, now_ms);
        }
        self.end_edit_group();

        let applied = if res.is_ok() { removed } else { 0 };
        format!("{{\"removedRows\":{applied}}}")
    }

    /// Deterministically shuffles the rows of `[r1..=r2, c1..=c2]` using Fisher-Yates seeded by
    /// `seed`, keeping each row's cell values, shifted formulas, styles, comments, and hyperlinks
    /// intact. Atomic 1-step Undo + Collab.
    ///
    /// Returns JSON: `{"shuffledRows": number}`.
    pub fn randomize_range(
        &mut self,
        sheet: u32,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
        seed: f64,
    ) -> String {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return String::from("{\"shuffledRows\":0}");
        };
        if self.sheet_id_at(sheet_u16).is_none() {
            return String::from("{\"shuffledRows\":0}");
        }
        let req = normalized_clamped_rect(r1, c1, r2, c2);
        let store = &self.wb.sheets[sheet_u16 as usize];
        let Some(rect) = clamp_rect_to_used(req, store) else {
            return String::from("{\"shuffledRows\":0}");
        };
        let row_count = rect.row_span();
        if row_count <= 1 || self.refuse_merges(sheet_u16, rect).is_err() {
            return String::from("{\"shuffledRows\":0}");
        }

        let mut perm: Vec<u32> = (rect.top_row..=rect.bottom_row).collect();
        let mut rng_state = seed_to_splitmix_state(seed);
        for i in (1..perm.len()).rev() {
            let j = (splitmix64_next(&mut rng_state) % ((i + 1) as u64)) as usize;
            perm.swap(i, j);
        }

        let mut moves = Vec::new();
        for (offset, &from_row) in perm.iter().enumerate() {
            let to_row = rect.top_row + offset as u32;
            if to_row != from_row {
                for col in rect.left_col..=rect.right_col {
                    moves.push(((to_row, col), Some((from_row, col))));
                }
            }
        }

        if !moves.is_empty() {
            let filtering = self.is_filtering(sheet_u16);
            let now_ms = self.last_now_ms;
            self.begin_edit_group();
            let mut res = self.rearrange_cells(sheet_u16, &moves, now_ms);
            if filtering && res.is_ok() {
                res = self.refresh_filter_native(sheet_u16, false, now_ms);
            }
            self.end_edit_group();
            if res.is_err() {
                return String::from("{\"shuffledRows\":0}");
            }
        }

        format!("{{\"shuffledRows\":{row_count}}}")
    }

    /// Scans `[r1..=r2, c1..=c2]` for data cleanup opportunities without mutating the workbook.
    ///
    /// Returns JSON:
    /// `{"duplicateRows": number, "whitespaceCells": number, "textNumberCells": number, "blankRows": number, "inconsistentCaseCols": number, "inconsistentCaseColIndices": number[], "scannedRows": number, "scannedCols": number}`.
    #[must_use]
    pub fn inspect_cleanup_suggestions(
        &self,
        sheet: u32,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
    ) -> String {
        let zero = "{\"duplicateRows\":0,\"whitespaceCells\":0,\"textNumberCells\":0,\"blankRows\":0,\"inconsistentCaseCols\":0,\"inconsistentCaseColIndices\":[],\"scannedRows\":0,\"scannedCols\":0}";
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return String::from(zero);
        };
        let Some(store) = self.wb.sheets.get(sheet_u16 as usize) else {
            return String::from(zero);
        };
        let req = normalized_clamped_rect(r1, c1, r2, c2);
        let Some(rect) = clamp_rect_to_used(req, store) else {
            return String::from(zero);
        };

        let mut whitespace_cells = 0u32;
        let mut text_number_cells = 0u32;
        let mut non_blank_rows: HashSet<u32> = HashSet::new();
        // Per column: exact lowercase->exact set (case conflict) & alpha case style set.
        let mut col_case_forms: HashMap<u32, HashMap<String, String>> = HashMap::new();
        let mut col_case_conflict: HashSet<u32> = HashSet::new();
        let mut col_case_styles: HashMap<u32, u8> = HashMap::new();

        // Detect if top row is likely a styled/text header so we don't flag a header's casing
        // against its data rows when checking style consistency (sparse O(populated) scan).
        let skip_header_for_style = rect.row_span() >= 2 && {
            let mut top_is_text = false;
            let mut style_differs = false;
            let top_strip = VisualRect::normalized(
                rect.top_row,
                rect.left_col,
                rect.top_row,
                rect.right_col,
            );
            store.for_each_cell_in_visual_rect(top_strip, |_, c, _, _, view| {
                if matches!(view.value, CellValue::Text(_)) {
                    top_is_text = true;
                }
                if !style_differs {
                    let s1 = store
                        .cell_ids_at(rect.top_row + 1, c)
                        .map_or(StyleId::DEFAULT, |(r, col)| store.get_style(r, col));
                    if view.style != s1 {
                        style_differs = true;
                    }
                }
            });
            if top_is_text && !style_differs {
                let row1_strip = VisualRect::normalized(
                    rect.top_row + 1,
                    rect.left_col,
                    rect.top_row + 1,
                    rect.right_col,
                );
                store.for_each_cell_in_visual_rect(row1_strip, |_, c, _, _, view| {
                    if !style_differs {
                        let s0 = store
                            .cell_ids_at(rect.top_row, c)
                            .map_or(StyleId::DEFAULT, |(r, col)| store.get_style(r, col));
                        if view.style != s0 {
                            style_differs = true;
                        }
                    }
                });
            }
            top_is_text && style_differs
        };

        // Stream sparse row duplicate keys `(col, lowercase_display)` directly inside the single
        // ascending `(row, col)` pass (O(populated), zero dense `left_col..=right_col` blowup).
        let mut seen_rows: HashSet<Vec<(u32, String)>> = HashSet::new();
        let mut duplicate_rows = 0u32;
        let mut cur_row: Option<u32> = None;
        let mut cur_key: Vec<(u32, String)> = Vec::new();

        let sheet_id = store.id;
        store.for_each_cell_in_visual_rect(rect, |row, col, rid, cid, view| {
            if cur_row != Some(row) {
                if !cur_key.is_empty() && !seen_rows.insert(std::mem::take(&mut cur_key)) {
                    duplicate_rows += 1;
                }
                cur_row = Some(row);
            }

            let extra = if view.has_extra {
                store.get_extra(rid, cid)
            } else {
                None
            };
            let disp = self.display_text(&view, extra);
            if !disp.is_empty() {
                cur_key.push((col, disp.to_lowercase()));
            }

            let coord = CellCoord::new(sheet_id, rid, cid);
            let is_non_blank = match view.value {
                CellValue::Empty => view.formula.is_some(),
                CellValue::Text(sid) => {
                    view.formula.is_some() || !self.wb.strings.get(sid).is_empty()
                }
                _ => true,
            };
            if is_non_blank {
                non_blank_rows.insert(row);
            }

            let is_formula = view.formula.is_some()
                || self.calc.is_spill_ghost((sheet_id, rid, cid)).is_some()
                || self.pending_loaded_spill_ghosts.contains(&coord);
            if is_formula {
                return;
            }

            if let CellValue::Text(sid) = view.value {
                let raw = self.wb.strings.get(sid);
                if clean_whitespace_text(raw) != raw {
                    whitespace_cells += 1;
                }
                if parse_text_as_number(raw, &self.culture).is_some() {
                    text_number_cells += 1;
                }
                let trimmed = raw.trim();
                if !trimmed.is_empty() && !(skip_header_for_style && row == rect.top_row) {
                    let lower = trimmed.to_lowercase();
                    let forms = col_case_forms.entry(col).or_default();
                    if let Some(first_form) = forms.get(&lower) {
                        if first_form != trimmed {
                            col_case_conflict.insert(col);
                        }
                    } else {
                        forms.insert(lower, trimmed.to_string());
                    }
                    if let Some(style) = classify_alpha_case_style(trimmed) {
                        let bit = match style {
                            TextCaseStyle::AllLower => 1u8,
                            TextCaseStyle::AllUpper => 2u8,
                            TextCaseStyle::Capitalized => 4u8,
                        };
                        *col_case_styles.entry(col).or_insert(0) |= bit;
                    }
                }
            }
        });
        if !cur_key.is_empty() && !seen_rows.insert(cur_key) {
            duplicate_rows += 1;
        }

        let blank_rows = match non_blank_rows.iter().max().copied() {
            Some(last_non_blank) => {
                let span = last_non_blank.saturating_sub(rect.top_row) + 1;
                span.saturating_sub(
                    non_blank_rows
                        .iter()
                        .filter(|&&r| r >= rect.top_row && r <= last_non_blank)
                        .count() as u32,
                )
            }
            None => 0,
        };

        let mut inconsistent_cols: HashSet<u32> = col_case_conflict;
        for (col, mask) in col_case_styles {
            if mask.count_ones() >= 2 {
                inconsistent_cols.insert(col);
            }
        }
        let mut inconsistent_col_indices: Vec<u32> = inconsistent_cols.into_iter().collect();
        inconsistent_col_indices.compact_sort();
        let inconsistent_case_cols = inconsistent_col_indices.len() as u32;

        let scanned_rows = rect.row_span();
        let scanned_cols = rect.col_span();

        let mut out = String::new();
        let mut json = JsonFields::open(&mut out);
        let _ = write!(json.key("duplicateRows"), "{duplicate_rows}");
        let _ = write!(json.key("whitespaceCells"), "{whitespace_cells}");
        let _ = write!(json.key("textNumberCells"), "{text_number_cells}");
        let _ = write!(json.key("blankRows"), "{blank_rows}");
        let _ = write!(json.key("inconsistentCaseCols"), "{inconsistent_case_cols}");
        let idx_arr = json.key("inconsistentCaseColIndices");
        idx_arr.push('[');
        for (i, col) in inconsistent_col_indices.iter().enumerate() {
            if i > 0 {
                idx_arr.push(',');
            }
            let _ = write!(idx_arr, "{col}");
        }
        idx_arr.push(']');
        let _ = write!(json.key("scannedRows"), "{scanned_rows}");
        let _ = write!(json.key("scannedCols"), "{scanned_cols}");
        json.close();
        out
    }

    /// Computes column distribution and summary statistics over `(col, r1..=r2)`.
    ///
    /// Returns JSON:
    /// `{"totalRows": number, "nonEmpty": number, "empty": number, "uniqueCount": number, "numericCount": number, "textCount": number, "boolCount": number, "errorCount": number, "sum": number|null, "average": number|null, "median": number|null, "min": number|null, "max": number|null, "topValues": [{"value": string, "count": number, "pct": number}]}`.
    #[must_use]
    pub fn column_stats(&self, sheet: u32, col: u32, r1: u32, r2: u32) -> String {
        let top_row = r1.min(r2).min(EXCEL_MAX_ROWS - 1);
        let bottom_row = r1.max(r2).min(EXCEL_MAX_ROWS - 1);
        let total_rows = (bottom_row - top_row) + 1;

        let mut non_empty = 0u32;
        let mut numeric_count = 0u32;
        let mut text_count = 0u32;
        let mut bool_count = 0u32;
        let mut error_count = 0u32;
        let mut numbers: Vec<f64> = Vec::new();
        let mut freq: HashMap<String, u32> = HashMap::new();

        if let Some(store) = u16::try_from(sheet)
            .ok()
            .and_then(|s| self.wb.sheets.get(s as usize))
        {
            if col < EXCEL_MAX_COLS {
                let col_rect = VisualRect::normalized(top_row, col, bottom_row, col);
                store.for_each_cell_in_visual_rect(col_rect, |_, _, rid, cid, view| {
                    let extra = store.get_extra(rid, cid);
                    match view.value {
                        CellValue::Empty => {
                            let disp = self.display_text(&view, extra);
                            if disp.is_empty() {
                                return;
                            }
                            non_empty += 1;
                            text_count += 1;
                            *freq.entry(disp).or_default() += 1;
                        }
                        CellValue::Number(n) => {
                            non_empty += 1;
                            numeric_count += 1;
                            if n.is_finite() {
                                numbers.push(n);
                            }
                            let disp = self.display_text(&view, extra);
                            *freq.entry(disp).or_default() += 1;
                        }
                        CellValue::Text(_) => {
                            non_empty += 1;
                            text_count += 1;
                            let disp = self.display_text(&view, extra);
                            *freq.entry(disp).or_default() += 1;
                        }
                        CellValue::Bool(_) => {
                            non_empty += 1;
                            bool_count += 1;
                            let disp = self.display_text(&view, extra);
                            *freq.entry(disp).or_default() += 1;
                        }
                        CellValue::Error(_) => {
                            non_empty += 1;
                            error_count += 1;
                            let disp = self.display_text(&view, extra);
                            *freq.entry(disp).or_default() += 1;
                        }
                    }
                });
            }
        }

        let empty = total_rows.saturating_sub(non_empty);
        let unique_count = freq.len() as u32;

        let (sum_opt, avg_opt, median_opt, min_opt, max_opt) = if numbers.is_empty() {
            (None, None, None, None, None)
        } else {
            let sum_raw: f64 = numbers.iter().copied().sum();
            let sum = round_15_significant(sum_raw);
            let avg = round_15_significant(sum_raw / (numbers.len() as f64));
            numbers.compact_sort_by(f64::total_cmp);
            let min = numbers[0];
            let max = numbers[numbers.len() - 1];
            let mid = numbers.len() / 2;
            let median = if numbers.len() % 2 == 1 {
                numbers[mid]
            } else {
                round_15_significant((numbers[mid - 1] + numbers[mid]) / 2.0)
            };
            (Some(sum), Some(avg), Some(median), Some(min), Some(max))
        };

        let mut ranked: Vec<(String, u32)> = freq.into_iter().collect();
        ranked.compact_sort_by(|a, b| b.1.cmp(&a.1).then_with(|| a.0.cmp(&b.0)));
        ranked.truncate(10);

        let mut out = String::new();
        let mut json = JsonFields::open(&mut out);
        let _ = write!(json.key("totalRows"), "{total_rows}");
        let _ = write!(json.key("nonEmpty"), "{non_empty}");
        let _ = write!(json.key("empty"), "{empty}");
        let _ = write!(json.key("uniqueCount"), "{unique_count}");
        let _ = write!(json.key("numericCount"), "{numeric_count}");
        let _ = write!(json.key("textCount"), "{text_count}");
        let _ = write!(json.key("boolCount"), "{bool_count}");
        let _ = write!(json.key("errorCount"), "{error_count}");
        write_opt_f64_json(json.key("sum"), sum_opt);
        write_opt_f64_json(json.key("average"), avg_opt);
        write_opt_f64_json(json.key("median"), median_opt);
        write_opt_f64_json(json.key("min"), min_opt);
        write_opt_f64_json(json.key("max"), max_opt);

        let top_arr = json.key("topValues");
        top_arr.push('[');
        for (i, (val, count)) in ranked.iter().enumerate() {
            if i > 0 {
                top_arr.push(',');
            }
            let pct = if non_empty > 0 {
                ((f64::from(*count) * 10_000.0) / f64::from(non_empty)).round() / 100.0
            } else {
                0.0
            };
            let mut item = JsonFields::open(top_arr);
            push_json_str(item.key("value"), val);
            let _ = write!(item.key("count"), "{count}");
            let _ = write!(item.key("pct"), "{pct}");
            item.close();
        }
        top_arr.push(']');
        json.close();
        out
    }

    /// Excel Fill Down (`Ctrl+D`): copies the top row of `[r1..=r2, c1..=c2]` down into all
    /// remaining rows (or, when a single row `r1 == r2 > 0` is selected, copies from `r1 - 1` into
    /// `r1`), shifting relative formula references cleanly in one atomic Undo + Collab step.
    ///
    /// Returns the number of filled cells.
    pub fn fill_down(&mut self, sheet: u32, r1: u32, c1: u32, r2: u32, c2: u32) -> u32 {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return 0;
        };
        if self.sheet_id_at(sheet_u16).is_none() {
            return 0;
        }
        let mut rect = normalized_clamped_rect(r1, c1, r2, c2);
        let was_multi_row = rect.top_row < rect.bottom_row;
        let whole_col = rect.bottom_row >= EXCEL_MAX_ROWS - 1;
        let whole_row = rect.right_col >= EXCEL_MAX_COLS - 1;
        if whole_col || whole_row {
            let store = &self.wb.sheets[sheet_u16 as usize];
            let Some(used) = store.used_visual_bounds() else {
                return 0;
            };
            if whole_col {
                if rect.top_row > used.bottom_row {
                    return 0;
                }
                rect.bottom_row = rect.bottom_row.min(used.bottom_row);
            }
            if whole_row {
                if rect.left_col > used.right_col || rect.right_col < used.left_col {
                    return 0;
                }
                rect.left_col = rect.left_col.max(used.left_col);
                rect.right_col = rect.right_col.min(used.right_col);
            }
        }
        if was_multi_row && rect.top_row >= rect.bottom_row {
            return 0;
        }
        let (src, dst) = if rect.top_row < rect.bottom_row {
            (
                VisualRect::normalized(rect.top_row, rect.left_col, rect.top_row, rect.right_col),
                rect,
            )
        } else if rect.top_row > 0 {
            (
                VisualRect::normalized(
                    rect.top_row - 1,
                    rect.left_col,
                    rect.top_row - 1,
                    rect.right_col,
                ),
                VisualRect::normalized(
                    rect.top_row - 1,
                    rect.left_col,
                    rect.top_row,
                    rect.right_col,
                ),
            )
        } else {
            return 0;
        };

        let store = &self.wb.sheets[sheet_u16 as usize];
        let filtering = self.is_filtering(sheet_u16);
        let dest_rows = (src.bottom_row + 1..=dst.bottom_row)
            .filter(|&r| {
                !filtering
                    || !store
                        .rows
                        .id_at(r)
                        .is_some_and(|id| store.rows.metric_of(id).hidden)
            })
            .count() as u32;
        if dest_rows == 0 {
            return 0;
        }

        let now_ms = self.last_now_ms;
        if self
            .fill_range_native(sheet_u16, &flat_rect(src), &flat_rect(dst), "copy", now_ms)
            .is_ok()
        {
            dest_rows.saturating_mul(dst.col_span())
        } else {
            0
        }
    }

    /// Excel Fill Right (`Ctrl+R`): copies the leftmost column of `[r1..=r2, c1..=c2]` right into
    /// all remaining columns (or, when a single column `c1 == c2 > 0` is selected, copies from
    /// `c1 - 1` into `c1`), shifting relative formula references cleanly in one atomic Undo + Collab step.
    ///
    /// Returns the number of filled cells.
    pub fn fill_right(&mut self, sheet: u32, r1: u32, c1: u32, r2: u32, c2: u32) -> u32 {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return 0;
        };
        if self.sheet_id_at(sheet_u16).is_none() {
            return 0;
        }
        let mut rect = normalized_clamped_rect(r1, c1, r2, c2);
        let was_multi_col = rect.left_col < rect.right_col;
        let whole_row = rect.right_col >= EXCEL_MAX_COLS - 1;
        let whole_col = rect.bottom_row >= EXCEL_MAX_ROWS - 1;
        if whole_row || whole_col {
            let store = &self.wb.sheets[sheet_u16 as usize];
            let Some(used) = store.used_visual_bounds() else {
                return 0;
            };
            if whole_row {
                if rect.left_col > used.right_col {
                    return 0;
                }
                rect.right_col = rect.right_col.min(used.right_col);
            }
            if whole_col {
                if rect.top_row > used.bottom_row || rect.bottom_row < used.top_row {
                    return 0;
                }
                rect.top_row = rect.top_row.max(used.top_row);
                rect.bottom_row = rect.bottom_row.min(used.bottom_row);
            }
        }
        if was_multi_col && rect.left_col >= rect.right_col {
            return 0;
        }
        let (src, dst) = if rect.left_col < rect.right_col {
            (
                VisualRect::normalized(rect.top_row, rect.left_col, rect.bottom_row, rect.left_col),
                rect,
            )
        } else if rect.left_col > 0 {
            (
                VisualRect::normalized(
                    rect.top_row,
                    rect.left_col - 1,
                    rect.bottom_row,
                    rect.left_col - 1,
                ),
                VisualRect::normalized(
                    rect.top_row,
                    rect.left_col - 1,
                    rect.bottom_row,
                    rect.left_col,
                ),
            )
        } else {
            return 0;
        };

        let store = &self.wb.sheets[sheet_u16 as usize];
        let filtering = self.is_filtering(sheet_u16);
        let visible_rows = (dst.top_row..=dst.bottom_row)
            .filter(|&r| {
                !filtering
                    || !store
                        .rows
                        .id_at(r)
                        .is_some_and(|id| store.rows.metric_of(id).hidden)
            })
            .count() as u32;
        let dest_cols = dst.right_col.saturating_sub(src.right_col);
        if visible_rows == 0 || dest_cols == 0 {
            return 0;
        }

        let now_ms = self.last_now_ms;
        if self
            .fill_range_native(sheet_u16, &flat_rect(src), &flat_rect(dst), "copy", now_ms)
            .is_ok()
        {
            visible_rows.saturating_mul(dest_cols)
        } else {
            0
        }
    }


    /// Lists all local filter views saved on `sheet` as JSON:
    /// `[{"id": string, "name": string, "active": bool, "criteriaCount": number, "hiddenCount": number}]`.
    #[must_use]
    pub fn list_filter_views(&self, sheet: u32) -> String {
        let Some(sheet_id) = u16::try_from(sheet).ok().and_then(|s| self.sheet_id_at(s)) else {
            return String::from("[]");
        };
        let active_id = self.filter_views.active.get(&sheet_id).map(String::as_str);
        let Some(views) = self.filter_views.by_sheet.get(&sheet_id) else {
            return String::from("[]");
        };
        let mut out = String::from("[");
        for (i, view) in views.iter().enumerate() {
            if i > 0 {
                out.push(',');
            }
            push_filter_view_json(&mut out, view, active_id == Some(view.id.as_str()));
        }
        out.push(']');
        out
    }

    /// Saves a local per-viewer filter view on `sheet` WITHOUT emitting any CRDT operation.
    ///
    /// When `criteria_json` is empty (`""`), snapshots the current sheet's `AutoFilter` criteria
    /// (if present); `"[]"` explicitly saves an unfiltered view. Returns the created view JSON.
    #[allow(clippy::too_many_arguments)]
    pub fn save_local_filter_view(
        &mut self,
        sheet: u32,
        name: &str,
        r1: u32,
        c1: u32,
        r2: u32,
        c2: u32,
        criteria_json: &str,
    ) -> String {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return String::from("{}");
        };
        let Some(sheet_id) = self.sheet_id_at(sheet_u16) else {
            return String::from("{}");
        };
        let visual_range = normalized_clamped_rect(r1, c1, r2, c2);
        let store = &self.wb.sheets[sheet_u16 as usize];

        let (range, criteria) =
            if let Some(parsed) = parse_filter_criteria_json(criteria_json, &self.culture) {
                let stable_range = local_stable_range_from_visual(store, visual_range);
                let stable_criteria = parsed
                    .into_iter()
                    .filter_map(|c| {
                        let col = store.cols.id_at(c.col)?;
                        Some(LocalFilterCriterion { col, kind: c.kind })
                    })
                    .collect();
                (stable_range, stable_criteria)
            } else if let Some(af) = store.auto_filter.as_ref() {
                let stable_range = if visual_range.is_single_cell() {
                    af.range
                } else {
                    local_stable_range_from_visual(store, visual_range)
                };
                let stable_criteria = af
                    .column_filters
                    .iter()
                    .map(|cf| LocalFilterCriterion {
                        col: cf.col,
                        kind: cf.kind.clone(),
                    })
                    .collect();
                (stable_range, stable_criteria)
            } else {
                (local_stable_range_from_visual(store, visual_range), Vec::new())
            };

        let hidden_count = self.count_hidden_rows_for_local_view(sheet_u16, &range, &criteria);

        self.filter_views.next_id = self.filter_views.next_id.saturating_add(1);
        let id = format!("fv-{}", self.filter_views.next_id);
        let trimmed_name = name.trim();
        let display_name = if trimmed_name.is_empty() {
            format!("Filter View {}", self.filter_views.next_id)
        } else {
            trimmed_name.to_string()
        };

        let view = LocalFilterView {
            id,
            name: display_name,
            range,
            criteria,
            hidden_count,
        };
        let mut out = String::new();
        push_filter_view_json(&mut out, &view, false);
        self.filter_views
            .by_sheet
            .entry(sheet_id)
            .or_default()
            .push(view);
        out
    }

    /// Activates a saved local filter view on `sheet`, applying its row visibility mask directly
    /// to `ViewportSpatialIndex` without mutating CRDT `AutoFilter` or emitting any CRDT op.
    pub fn apply_local_filter_view(&mut self, sheet: u32, view_id: &str) -> bool {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return false;
        };
        let Some(sheet_id) = self.sheet_id_at(sheet_u16) else {
            return false;
        };
        let exists = self
            .filter_views
            .by_sheet
            .get(&sheet_id)
            .is_some_and(|views| views.iter().any(|v| v.id == view_id));
        if !exists {
            return false;
        }
        self.filter_views
            .active
            .insert(sheet_id, view_id.to_string());
        self.ensure_spatials_synced();
        self.apply_active_local_filter_view_to_spatial(sheet_u16 as usize);
        true
    }

    /// Exits any active local filter view on `sheet` and restores the sheet's true row visibility.
    pub fn exit_local_filter_view(&mut self, sheet: u32) -> bool {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return false;
        };
        let Some(sheet_id) = self.sheet_id_at(sheet_u16) else {
            return false;
        };
        if self.filter_views.active.remove(&sheet_id).is_none() {
            return false;
        }
        let idx = sheet_u16 as usize;
        if let (Some(spatial), Some(store)) = (self.spatials.get_mut(idx), self.wb.sheets.get(idx))
        {
            spatial.rebuild_from_sheet(store);
        }
        true
    }

    /// Deletes a saved local filter view from `sheet` (automatically exiting it and restoring true
    /// row visibility if it was currently active).
    pub fn delete_local_filter_view(&mut self, sheet: u32, view_id: &str) -> bool {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return false;
        };
        let Some(sheet_id) = self.sheet_id_at(sheet_u16) else {
            return false;
        };
        let removed = if let Some(views) = self.filter_views.by_sheet.get_mut(&sheet_id) {
            let before = views.len();
            views.retain(|v| v.id != view_id);
            views.len() < before
        } else {
            false
        };
        if !removed {
            return false;
        }
        if self
            .filter_views
            .active
            .get(&sheet_id)
            .is_some_and(|active_id| active_id == view_id)
        {
            self.filter_views.active.remove(&sheet_id);
            let idx = sheet_u16 as usize;
            if let (Some(spatial), Some(store)) =
                (self.spatials.get_mut(idx), self.wb.sheets.get(idx))
            {
                spatial.rebuild_from_sheet(store);
            }
        }
        true
    }
}

/* ============================================================================
 * Internal Local Filter View Spatial Mask Helpers
 * ============================================================================ */

impl WorkbookEngine {
    /// The number that shows as `text`, with the examples' number format when they have one and
    /// the cell does not. `None` when there is no such number, so that the text itself is kept.
    fn flash_number(
        &self,
        coord: CellCoord,
        text: &str,
        format: Option<&(u16, String)>,
    ) -> Option<(CellValue, Option<CellStyle>)> {
        let Some((id, code)) = format else {
            return match parse_text_as_number(text, &self.culture)? {
                (value, ParsedTextNumberKind::Plain) => Some((CellValue::from_f64(value), None)),
                _ => None,
            };
        };
        let date1904 = self.wb.date_system_1904;
        let ClassifiedCellInput::Number { value, .. } =
            classify_user_input(text, &self.culture, date1904, false, true)
        else {
            return None;
        };
        if format_excel_value(value, code, &self.culture, date1904).text != text {
            return None;
        }
        let sid = self
            .wb
            .sheet(coord.sheet)
            .map(|store| store.get_style(coord.row, coord.col))?;
        let style = self.effective_cell_style(sid);
        let plain = style.num_fmt_id == 0 && style.num_fmt_code.is_none();
        let style = plain.then(|| CellStyle {
            num_fmt_id: *id,
            num_fmt_code: Some(code.clone()),
            ..style.clone()
        });
        Some((CellValue::from_f64(value), style))
    }

    fn count_hidden_rows_for_local_view(
        &self,
        sheet: u16,
        range: &StableRange,
        criteria: &[LocalFilterCriterion],
    ) -> u32 {
        if criteria.is_empty() {
            return 0;
        }
        let criteria = &self.criteria_today(criteria);
        let Some(store) = self.wb.sheets.get(sheet as usize) else {
            return 0;
        };
        let Some(resolved) =
            rspreadsheet_model::resolve_stable_range(range, &store.rows, &store.cols)
        else {
            return 0;
        };
        if resolved.bottom_row <= resolved.top_row {
            return 0;
        }
        let max_row = store.rows.len().saturating_sub(1);
        let first = resolved.top_row + 1;
        let last = resolved.bottom_row.min(max_row);
        if first > last {
            return 0;
        }
        let rows = first..=last;
        let formulas = self.rule_formulas();
        let rules = self.rule_context(&formulas);
        let tests = build_local_column_tests(&self.wb, store, criteria, &rows, rules);
        if tests.is_empty() {
            return 0;
        }
        let mut hidden = 0u32;
        for r in rows {
            let hidden_by_hand = store
                .rows
                .id_at(r)
                .is_some_and(|rid| store.rows.metric_of(rid).hidden_by_hand);
            if hidden_by_hand {
                continue;
            }
            if !row_passes(&self.wb, &self.culture, store, &tests, r) {
                hidden += 1;
            }
        }
        hidden
    }

    /// `criteria` with the dates that today gives their periods.
    fn criteria_today(&self, criteria: &[LocalFilterCriterion]) -> Vec<LocalFilterCriterion> {
        let mut criteria = criteria.to_vec();
        for criterion in &mut criteria {
            self.update_filter_window(&mut criterion.kind);
        }
        criteria
    }

    /// Re-applies the active local filter view (if any) onto `self.spatials[sheet_idx]` without
    /// modifying `self.wb` or CRDT state.
    pub(crate) fn apply_active_local_filter_view_to_spatial(&mut self, sheet_idx: usize) {
        let Some(sheet_id) = self.wb.sheets.get(sheet_idx).map(|s| s.id) else {
            return;
        };
        let Some(view) = self.filter_views.active_view_for(sheet_id).cloned() else {
            return;
        };
        let Some(store) = self.wb.sheets.get(sheet_idx) else {
            return;
        };
        let criteria = self.criteria_today(&view.criteria);
        let tested = rspreadsheet_model::resolve_stable_range(&view.range, &store.rows, &store.cols)
            .and_then(|resolved| {
                let last = resolved.bottom_row.min(store.rows.len().saturating_sub(1));
                let rows = resolved.top_row + 1..=last;
                if rows.is_empty() {
                    return None;
                }
                let formulas = self.rule_formulas();
                let rules = self.rule_context(&formulas);
                let tests = build_local_column_tests(&self.wb, store, &criteria, &rows, rules);
                Some((rows, tests))
            });
        let Some(spatial) = self.spatials.get_mut(sheet_idx) else {
            return;
        };

        // Start from true sheet visibility, then override rows inside the local filter view's data
        // rows (preserving rows hidden by hand, while letting the local view override shared
        // AutoFilter row hiding).
        spatial.rebuild_from_sheet(store);

        let mut hidden_count = 0u32;
        if let Some((rows, tests)) = tested {
            for r in rows {
                let hidden_by_hand = store
                    .rows
                    .id_at(r)
                    .is_some_and(|rid| store.rows.metric_of(rid).hidden_by_hand);
                if hidden_by_hand {
                    spatial.set_row_hidden(r, true);
                    continue;
                }
                let passes = row_passes(&self.wb, &self.culture, store, &tests, r);
                spatial.set_row_hidden(r, !passes);
                if !passes {
                    hidden_count += 1;
                }
            }
        }
        self.filter_views
            .set_hidden_count(sheet_id, &view.id, hidden_count);
    }

    /// Re-applies active local filter views across all sheets that currently have one active.
    pub(crate) fn reapply_all_active_local_filter_views(&mut self) {
        if !self.filter_views.has_any_active() {
            return;
        }
        for idx in 0..self.wb.sheets.len() {
            let sid = self.wb.sheets[idx].id;
            if self.filter_views.active.contains_key(&sid) {
                self.apply_active_local_filter_view_to_spatial(idx);
            }
        }
    }
}
