//! Pure-Rust Smart Data Engine for [`WorkbookEngine`]:
//! - **Flash Fill (`Ctrl+E`)**: multi-tier transformation synthesis verified against all examples
//!   (whole-cell trim/case, email user/domain, digits-only, Unicode initials, delimited tokens &
//!   Vietnamese name splits, affix strip/wrap, multi-column beam-DP template synthesis, fixed char slice).
//! - **Smart Data Cleanup**: `trim_whitespace`, `change_case` (Unicode/Vietnamese-aware),
//!   `convert_text_to_numbers`, `remove_blank_rows`, `inspect_cleanup_suggestions`.
//! - **Column Stats & Randomize**: `column_stats` (summary metrics + top 10 values) and
//!   deterministic Fisher-Yates `randomize_range`.
//! - **Fill Down / Fill Right**: Excel `Ctrl+D` / `Ctrl+R` with relative formula shifting.
//! - **Local Filter Views**: strictly local per-viewer filter views applied directly to
//!   `ViewportSpatialIndex` without mutating CRDT `AutoFilter` or emitting any CRDT ops.

use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;

use rspreadsheet_locale::{NumberCulture, round_15_significant, try_read_strict};
use rspreadsheet_model::{
    CellCoord, CellStyle, CellValue, ColId, ColumnFilterKind, ComparisonOperator, EXCEL_MAX_COLS,
    EXCEL_MAX_ROWS, FilterCondition, RowId, SheetId, SheetStore, StableRange, StyleId, VisualRect,
};
use wasm_bindgen::prelude::*;

use super::filter::{ColumnTest, build_column_test, row_passes};
use super::ui::{JsonFields, flat_rect, push_json_str};
use super::{
    WorkbookEngine, exceeds_15_significant_digits, has_significant_leading_zero,
    is_explicit_text_style,
};

const MAX_FLASH_SOURCE_COLS: usize = 16;
const MAX_FLASH_SEED_COLS: usize = 32;
const MAX_FLASH_SEEDS_PER_COL: usize = 64;
const MAX_TEMPLATE_TARGET_BYTES: usize = 256;
const MAX_VERIFY_UNFILLED_SAMPLES: usize = 64;
const FLASH_DELIMITERS: [char; 8] = [' ', '-', '_', '/', '.', ',', '@', ':'];
const FLASH_BRACKET_PAIRS: [(char, char); 8] = [
    ('(', ')'),
    ('[', ']'),
    ('<', '>'),
    ('{', '}'),
    ('"', '"'),
    ('/', '/'),
    ('-', '-'),
    ('_', '_'),
];

/// Tracks recently manually typed non-formula cells per `(SheetId, ColId)` so Flash Fill (`Ctrl+E`)
/// knows which rows are user-entered examples even when overwriting an already-populated column.
#[derive(Default)]
pub(crate) struct RecentFlashSeeds {
    by_col: HashMap<(SheetId, ColId), Vec<RowId>>,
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

    pub(crate) fn clear_col(&mut self, sheet: SheetId, col: ColId) {
        self.by_col.remove(&(sheet, col));
    }

    pub(crate) fn clear_sheet(&mut self, sheet: SheetId) {
        self.by_col.retain(|&(s, _), _| s != sheet);
    }

    #[cfg(not(feature = "collab"))]
    pub(crate) fn clear_all(&mut self) {
        self.by_col.clear();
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

fn to_title_case(raw: &str) -> String {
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

fn to_sentence_case(raw: &str) -> String {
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

/// Folds common Vietnamese diacritics and Latin accented characters to plain ASCII letters
/// (used only as a lower-priority Flash Fill fallback, e.g. `"Nguyễn Văn An"` -> `"an.nguyen@..."`).
fn fold_vietnamese_ascii(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        let mapped = match ch {
            'á' | 'à' | 'ả' | 'ã' | 'ạ' | 'ă' | 'ắ' | 'ằ' | 'ẳ' | 'ẵ' | 'ặ' | 'â' | 'ấ' | 'ầ'
            | 'ẩ' | 'ẫ' | 'ậ' => 'a',
            'Á' | 'À' | 'Ả' | 'Ã' | 'Ạ' | 'Ă' | 'Ắ' | 'Ằ' | 'Ẳ' | 'Ẵ' | 'Ặ' | 'Â' | 'Ấ' | 'Ầ'
            | 'Ẩ' | 'Ẫ' | 'Ậ' => 'A',
            'é' | 'è' | 'ẻ' | 'ẽ' | 'ẹ' | 'ê' | 'ế' | 'ề' | 'ể' | 'ễ' | 'ệ' => 'e',
            'É' | 'È' | 'Ẻ' | 'Ẽ' | 'Ẹ' | 'Ê' | 'Ế' | 'Ề' | 'Ể' | 'Ễ' | 'Ệ' => 'E',
            'í' | 'ì' | 'ỉ' | 'ĩ' | 'ị' => 'i',
            'Í' | 'Ì' | 'Ỉ' | 'Ĩ' | 'Ị' => 'I',
            'ó' | 'ò' | 'ỏ' | 'õ' | 'ọ' | 'ô' | 'ố' | 'ồ' | 'ổ' | 'ỗ' | 'ộ' | 'ơ' | 'ớ' | 'ờ'
            | 'ở' | 'ỡ' | 'ợ' => 'o',
            'Ó' | 'Ò' | 'Ỏ' | 'Õ' | 'Ọ' | 'Ô' | 'Ố' | 'Ồ' | 'Ổ' | 'Ỗ' | 'Ộ' | 'Ơ' | 'Ớ' | 'Ờ'
            | 'Ở' | 'Ỡ' | 'Ợ' => 'O',
            'ú' | 'ù' | 'ủ' | 'ũ' | 'ụ' | 'ư' | 'ứ' | 'ừ' | 'ử' | 'ữ' | 'ự' => 'u',
            'Ú' | 'Ù' | 'Ủ' | 'Ũ' | 'Ụ' | 'Ư' | 'Ứ' | 'Ừ' | 'Ử' | 'Ữ' | 'Ự' => 'U',
            'ý' | 'ỳ' | 'ỷ' | 'ỹ' | 'ỵ' => 'y',
            'Ý' | 'Ỳ' | 'Ỷ' | 'Ỹ' | 'Ỵ' => 'Y',
            'đ' => 'd',
            'Đ' => 'D',
            other => other,
        };
        out.push(mapped);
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
 * Flash Fill (`Ctrl+E`) Synthesis Engine
 * ============================================================================ */

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum FlashCase {
    Preserve,
    Upper,
    Lower,
    Title,
    Sentence,
    AsciiLower,
    AsciiUpper,
}

impl FlashCase {
    fn apply(self, s: &str) -> String {
        match self {
            Self::Preserve => s.to_string(),
            Self::Upper => s.to_uppercase(),
            Self::Lower => s.to_lowercase(),
            Self::Title => to_title_case(s),
            Self::Sentence => to_sentence_case(s),
            Self::AsciiLower => fold_vietnamese_ascii(s).to_lowercase(),
            Self::AsciiUpper => fold_vietnamese_ascii(s).to_uppercase(),
        }
    }

    const fn cost_penalty(self) -> u32 {
        match self {
            Self::Preserve => 0,
            Self::Upper | Self::Lower | Self::Title | Self::Sentence => 5,
            Self::AsciiLower | Self::AsciiUpper => 14,
        }
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum TokenRangeKind {
    AllBeforeLast,
    AllAfterFirst,
    MiddleWords,
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum DateParseOrder {
    Iso,
    Dmy,
    Mdy,
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum DateFormatKind {
    YyMmDd,
    YyyyMmDd,
    YyyyDashMmDashDd,
    YyyySlashMmSlashDd,
    YyyyUnderMmUnderDd,
    DdSlashMmSlashYyyy,
    DdDashMmDashYyyy,
    MmSlashDdSlashYyyy,
    MmDashDdDashYyyy,
    YyyyDashMm,
    MmSlashYyyy,
    MmDashYyyy,
    DdSlashMm,
    DdMmYyyy,
    DdMmYy,
    Yyyy,
    Yy,
    Mm,
    Dd,
}

impl DateFormatKind {
    const ALL: [Self; 19] = [
        Self::YyMmDd,
        Self::YyyyMmDd,
        Self::YyyyDashMmDashDd,
        Self::YyyySlashMmSlashDd,
        Self::YyyyUnderMmUnderDd,
        Self::DdSlashMmSlashYyyy,
        Self::DdDashMmDashYyyy,
        Self::MmSlashDdSlashYyyy,
        Self::MmDashDdDashYyyy,
        Self::YyyyDashMm,
        Self::MmSlashYyyy,
        Self::MmDashYyyy,
        Self::DdSlashMm,
        Self::DdMmYyyy,
        Self::DdMmYy,
        Self::Yyyy,
        Self::Yy,
        Self::Mm,
        Self::Dd,
    ];

    fn format(self, y: u32, m: u32, d: u32) -> String {
        let yy = y % 100;
        match self {
            Self::YyMmDd => format!("{yy:02}{m:02}{d:02}"),
            Self::YyyyMmDd => format!("{y:04}{m:02}{d:02}"),
            Self::YyyyDashMmDashDd => format!("{y:04}-{m:02}-{d:02}"),
            Self::YyyySlashMmSlashDd => format!("{y:04}/{m:02}/{d:02}"),
            Self::YyyyUnderMmUnderDd => format!("{y:04}_{m:02}_{d:02}"),
            Self::DdSlashMmSlashYyyy => format!("{d:02}/{m:02}/{y:04}"),
            Self::DdDashMmDashYyyy => format!("{d:02}-{m:02}-{y:04}"),
            Self::MmSlashDdSlashYyyy => format!("{m:02}/{d:02}/{y:04}"),
            Self::MmDashDdDashYyyy => format!("{m:02}-{d:02}-{y:04}"),
            Self::YyyyDashMm => format!("{y:04}-{m:02}"),
            Self::MmSlashYyyy => format!("{m:02}/{y:04}"),
            Self::MmDashYyyy => format!("{m:02}-{y:04}"),
            Self::DdSlashMm => format!("{d:02}/{m:02}"),
            Self::DdMmYyyy => format!("{d:02}{m:02}{y:04}"),
            Self::DdMmYy => format!("{d:02}{m:02}{yy:02}"),
            Self::Yyyy => format!("{y:04}"),
            Self::Yy => format!("{yy:02}"),
            Self::Mm => format!("{m:02}"),
            Self::Dd => format!("{d:02}"),
        }
    }
}

fn parse_flash_date_ymd(raw: &str, order: DateParseOrder) -> Option<(u32, u32, u32)> {
    let trimmed = raw.trim();
    // Strip optional time portion (`2026-11-30 14:30:00` or `2026-11-30T14:30:00`)
    let date_part = trimmed
        .split([' ', 'T'])
        .next()
        .unwrap_or(trimmed);
    let sep = if date_part.contains('-') {
        '-'
    } else if date_part.contains('/') {
        '/'
    } else if date_part.contains('.') {
        '.'
    } else {
        return None;
    };
    let mut parts = date_part.split(sep);
    let p0 = parts.next()?;
    let p1 = parts.next()?;
    let p2 = parts.next()?;
    if parts.next().is_some() {
        return None;
    }
    if !p0.bytes().all(|b| b.is_ascii_digit())
        || !p1.bytes().all(|b| b.is_ascii_digit())
        || !p2.bytes().all(|b| b.is_ascii_digit())
    {
        return None;
    }
    let a: u32 = p0.parse().ok()?;
    let b: u32 = p1.parse().ok()?;
    let c: u32 = p2.parse().ok()?;
    let (y, m, d) = match order {
        DateParseOrder::Iso => {
            if p0.len() != 4 || !(1..=2).contains(&p1.len()) || !(1..=2).contains(&p2.len()) {
                return None;
            }
            (a, b, c)
        }
        DateParseOrder::Dmy => {
            if !(1..=2).contains(&p0.len()) || !(1..=2).contains(&p1.len()) || p2.len() != 4 {
                return None;
            }
            (c, b, a)
        }
        DateParseOrder::Mdy => {
            if !(1..=2).contains(&p0.len()) || !(1..=2).contains(&p1.len()) || p2.len() != 4 {
                return None;
            }
            (c, a, b)
        }
    };
    if !(1900..=2999).contains(&y) || !(1..=12).contains(&m) || !(1..=31).contains(&d) {
        return None;
    }
    Some((y, m, d))
}

fn extract_digit_runs(s: &str) -> Vec<&str> {
    let mut runs = Vec::new();
    let bytes = s.as_bytes();
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i].is_ascii_digit() {
            let start = i;
            while i < bytes.len() && bytes[i].is_ascii_digit() {
                i += 1;
            }
            runs.push(&s[start..i]);
        } else {
            i += 1;
        }
    }
    runs
}

fn extract_alpha_runs(s: &str) -> Vec<&str> {
    let mut runs = Vec::new();
    let mut start: Option<usize> = None;
    for (idx, ch) in s.char_indices() {
        if ch.is_alphabetic() {
            if start.is_none() {
                start = Some(idx);
            }
        } else if let Some(st) = start.take() {
            runs.push(&s[st..idx]);
        }
    }
    if let Some(st) = start {
        runs.push(&s[st..]);
    }
    runs
}

fn extract_between_delimiters(s: &str, open: char, close: char) -> Option<&str> {
    let start_idx = s.find(open)?;
    let after_open = &s[start_idx + open.len_utf8()..];
    let end_rel = after_open.find(close)?;
    let inner = after_open[..end_rel].trim();
    (!inner.is_empty()).then_some(inner)
}

#[derive(Clone, PartialEq, Eq, Debug)]
enum AtomicExtractor {
    WholeCol {
        col: usize,
        trim: bool,
        case: FlashCase,
    },
    EmailUser {
        col: usize,
        case: FlashCase,
    },
    EmailDomain {
        col: usize,
        case: FlashCase,
    },
    EmailDomainHost {
        col: usize,
        case: FlashCase,
    },
    DigitsOnly {
        col: usize,
    },
    DateReformat {
        col: usize,
        order: DateParseOrder,
        format: DateFormatKind,
    },
    NumericPadOrUnpad {
        col: usize,
        min_width: Option<usize>,
    },
    BetweenDelimiters {
        col: usize,
        open: char,
        close: char,
        case: FlashCase,
    },
    DigitRunSlice {
        col: usize,
        run_index: i32,
        start: i32,
        len: usize,
    },
    AlphaRun {
        col: usize,
        run_index: i32,
        case: FlashCase,
    },
    Initials {
        col: usize,
        sep: String,
        trailing_sep: bool,
        case: FlashCase,
    },
    Token {
        col: usize,
        delim: char,
        index: i32,
        case: FlashCase,
    },
    TokenRange {
        col: usize,
        delim: char,
        kind: TokenRangeKind,
        case: FlashCase,
    },
    TokenCharSlice {
        col: usize,
        delim: char,
        index: i32,
        start: i32,
        len: usize,
        case: FlashCase,
    },
    FirstChar {
        col: usize,
        case: FlashCase,
    },
    TokenFirstChar {
        col: usize,
        delim: char,
        index: i32,
        case: FlashCase,
    },
    StripAffix {
        col: usize,
        prefix: String,
        suffix: String,
        case: FlashCase,
    },
    WrapAffix {
        col: usize,
        prefix: String,
        suffix: String,
        case: FlashCase,
    },
    CharSlice {
        col: usize,
        start: i32,
        len: usize,
        case: FlashCase,
    },
}

fn split_tokens(s: &str, delim: char) -> Vec<&str> {
    if delim == ' ' {
        s.split_whitespace().collect()
    } else {
        s.split(delim)
            .map(str::trim)
            .filter(|part| !part.is_empty())
            .collect()
    }
}

fn pick_token<'a>(tokens: &[&'a str], index: i32) -> Option<&'a str> {
    if tokens.is_empty() {
        return None;
    }
    let resolved = if index >= 0 {
        usize::try_from(index).ok()?
    } else {
        let from_end = usize::try_from(index.unsigned_abs()).ok()?;
        tokens.len().checked_sub(from_end)?
    };
    tokens.get(resolved).copied()
}

fn extract_initials(s: &str, sep: &str, trailing_sep: bool, case: FlashCase) -> Option<String> {
    let words: Vec<&str> = s.split_whitespace().collect();
    if words.len() < 2 {
        return None;
    }
    let mut out = String::new();
    let mut count = 0usize;
    for w in words {
        let Some(first) = w.chars().find(|c| c.is_alphanumeric()) else {
            continue;
        };
        if count > 0 {
            out.push_str(sep);
        }
        out.push(first);
        count += 1;
    }
    if count < 2 {
        return None;
    }
    if trailing_sep {
        out.push_str(sep);
    }
    Some(case.apply(&out))
}

impl AtomicExtractor {
    #[inline]
    fn used_col(&self) -> usize {
        match *self {
            Self::WholeCol { col, .. }
            | Self::EmailUser { col, .. }
            | Self::EmailDomain { col, .. }
            | Self::EmailDomainHost { col, .. }
            | Self::DigitsOnly { col }
            | Self::DateReformat { col, .. }
            | Self::NumericPadOrUnpad { col, .. }
            | Self::BetweenDelimiters { col, .. }
            | Self::DigitRunSlice { col, .. }
            | Self::AlphaRun { col, .. }
            | Self::Initials { col, .. }
            | Self::Token { col, .. }
            | Self::TokenRange { col, .. }
            | Self::TokenCharSlice { col, .. }
            | Self::FirstChar { col, .. }
            | Self::TokenFirstChar { col, .. }
            | Self::StripAffix { col, .. }
            | Self::WrapAffix { col, .. }
            | Self::CharSlice { col, .. } => col,
        }
    }

    fn eval(&self, sources: &[String]) -> Option<String> {
        match self {
            Self::WholeCol { col, trim, case } => {
                let raw = sources.get(*col)?;
                let base = if *trim {
                    clean_whitespace_text(raw)
                } else {
                    raw.clone()
                };
                Some(case.apply(&base))
            }
            Self::EmailUser { col, case } => {
                let raw = sources.get(*col)?.trim();
                let (user, _) = raw.split_once('@')?;
                (!user.is_empty()).then(|| case.apply(user))
            }
            Self::EmailDomain { col, case } => {
                let raw = sources.get(*col)?.trim();
                let (_, domain) = raw.split_once('@')?;
                (!domain.is_empty()).then(|| case.apply(domain))
            }
            Self::EmailDomainHost { col, case } => {
                let raw = sources.get(*col)?.trim();
                let (_, domain) = raw.split_once('@')?;
                let host = domain.split('.').next()?;
                (!host.is_empty()).then(|| case.apply(host))
            }
            Self::DigitsOnly { col } => {
                let raw = sources.get(*col)?;
                let digits: String = raw.chars().filter(char::is_ascii_digit).collect();
                (!digits.is_empty()).then_some(digits)
            }
            Self::DateReformat { col, order, format } => {
                let raw = sources.get(*col)?;
                let (y, m, d) = parse_flash_date_ymd(raw, *order)?;
                Some(format.format(y, m, d))
            }
            Self::NumericPadOrUnpad { col, min_width } => {
                let raw = sources.get(*col)?.trim();
                if raw.is_empty() || !raw.bytes().all(|b| b.is_ascii_digit()) {
                    return None;
                }
                let stripped = raw.trim_start_matches('0');
                let canonical = if stripped.is_empty() { "0" } else { stripped };
                match *min_width {
                    None => Some(canonical.to_string()),
                    Some(w) => {
                        if canonical.len() >= w {
                            Some(canonical.to_string())
                        } else {
                            let mut out = String::with_capacity(w);
                            for _ in 0..(w - canonical.len()) {
                                out.push('0');
                            }
                            out.push_str(canonical);
                            Some(out)
                        }
                    }
                }
            }
            Self::BetweenDelimiters {
                col,
                open,
                close,
                case,
            } => {
                let raw = sources.get(*col)?;
                let inner = extract_between_delimiters(raw, *open, *close)?;
                Some(case.apply(inner))
            }
            Self::DigitRunSlice {
                col,
                run_index,
                start,
                len,
            } => {
                let raw = sources.get(*col)?;
                let runs = extract_digit_runs(raw);
                let run = pick_token(&runs, *run_index)?;
                if *len == 0 {
                    return Some(run.to_string());
                }
                let rlen = run.len();
                let begin = if *start >= 0 {
                    usize::try_from(*start).ok()?
                } else {
                    let back = usize::try_from(start.unsigned_abs()).ok()?;
                    rlen.checked_sub(back)?
                };
                let end = begin.checked_add(*len)?;
                if end > rlen {
                    return None;
                }
                Some(run[begin..end].to_string())
            }
            Self::AlphaRun {
                col,
                run_index,
                case,
            } => {
                let raw = sources.get(*col)?;
                let runs = extract_alpha_runs(raw);
                let run = pick_token(&runs, *run_index)?;
                Some(case.apply(run))
            }
            Self::Initials {
                col,
                sep,
                trailing_sep,
                case,
            } => {
                let raw = sources.get(*col)?;
                extract_initials(raw, sep, *trailing_sep, *case)
            }
            Self::Token {
                col,
                delim,
                index,
                case,
            } => {
                let raw = sources.get(*col)?;
                let tokens = split_tokens(raw, *delim);
                let tok = pick_token(&tokens, *index)?;
                Some(case.apply(tok))
            }
            Self::TokenRange {
                col,
                delim,
                kind,
                case,
            } => {
                let raw = sources.get(*col)?;
                let tokens = split_tokens(raw, *delim);
                let slice: &[&str] = match kind {
                    TokenRangeKind::AllBeforeLast if tokens.len() >= 2 => {
                        &tokens[..tokens.len() - 1]
                    }
                    TokenRangeKind::AllAfterFirst if tokens.len() >= 2 => &tokens[1..],
                    TokenRangeKind::MiddleWords if tokens.len() >= 3 => {
                        &tokens[1..tokens.len() - 1]
                    }
                    _ => return None,
                };
                let join_str = delim.to_string();
                Some(case.apply(&slice.join(&join_str)))
            }
            Self::TokenCharSlice {
                col,
                delim,
                index,
                start,
                len,
                case,
            } => {
                let raw = sources.get(*col)?;
                let tokens = split_tokens(raw, *delim);
                let tok = pick_token(&tokens, *index)?;
                let chars: Vec<char> = tok.chars().collect();
                let begin = if *start >= 0 {
                    usize::try_from(*start).ok()?
                } else {
                    let back = usize::try_from(start.unsigned_abs()).ok()?;
                    chars.len().checked_sub(back)?
                };
                let end = begin.checked_add(*len)?;
                if end > chars.len() {
                    return None;
                }
                let sliced: String = chars[begin..end].iter().collect();
                Some(case.apply(&sliced))
            }
            Self::FirstChar { col, case } => {
                let raw = sources.get(*col)?.trim();
                let ch = raw.chars().next()?;
                Some(case.apply(&ch.to_string()))
            }
            Self::TokenFirstChar {
                col,
                delim,
                index,
                case,
            } => {
                let raw = sources.get(*col)?;
                let tokens = split_tokens(raw, *delim);
                let tok = pick_token(&tokens, *index)?;
                let ch = tok.chars().next()?;
                Some(case.apply(&ch.to_string()))
            }
            Self::StripAffix {
                col,
                prefix,
                suffix,
                case,
            } => {
                let raw = sources.get(*col)?;
                let rest = raw.strip_prefix(prefix.as_str())?;
                let inner = rest.strip_suffix(suffix.as_str())?;
                Some(case.apply(inner))
            }
            Self::WrapAffix {
                col,
                prefix,
                suffix,
                case,
            } => {
                let raw = sources.get(*col)?;
                let mid = case.apply(raw);
                Some(format!("{prefix}{mid}{suffix}"))
            }
            Self::CharSlice {
                col,
                start,
                len,
                case,
            } => {
                let raw = sources.get(*col)?;
                let chars: Vec<char> = raw.chars().collect();
                let begin = if *start >= 0 {
                    usize::try_from(*start).ok()?
                } else {
                    let back = usize::try_from(start.unsigned_abs()).ok()?;
                    chars.len().checked_sub(back)?
                };
                let end = begin.checked_add(*len)?;
                if end > chars.len() {
                    return None;
                }
                let sliced: String = chars[begin..end].iter().collect();
                Some(case.apply(&sliced))
            }
        }
    }

    fn base_cost(&self) -> u32 {
        match self {
            Self::WholeCol { trim, case, .. } => {
                10 + u32::from(*trim) * 2 + case.cost_penalty()
            }
            Self::EmailUser { case, .. }
            | Self::EmailDomain { case, .. }
            | Self::EmailDomainHost { case, .. } => 14 + case.cost_penalty(),
            Self::DateReformat { .. } => 16,
            Self::Token { index, case, .. } => {
                let idx_pen = if matches!(*index, 0 | -1) { 0 } else { 6 };
                18 + idx_pen + case.cost_penalty()
            }
            Self::TokenRange { case, .. } => 20 + case.cost_penalty(),
            Self::BetweenDelimiters { case, .. } => 21 + case.cost_penalty(),
            Self::Initials { case, .. } => 22 + case.cost_penalty(),
            Self::NumericPadOrUnpad { .. } => 22,
            Self::DigitsOnly { .. } => 24,
            Self::DigitRunSlice { len, .. } => if *len == 0 { 26 } else { 30 },
            Self::AlphaRun { case, .. } => 28 + case.cost_penalty(),
            Self::FirstChar { case, .. } => 34 + case.cost_penalty(),
            Self::TokenFirstChar { index, case, .. } => {
                let idx_pen = if matches!(*index, 0 | -1) { 0 } else { 4 };
                38 + idx_pen + case.cost_penalty()
            }
            Self::StripAffix { case, .. } | Self::WrapAffix { case, .. } => {
                26 + case.cost_penalty()
            }
            Self::CharSlice { case, .. } => 45 + case.cost_penalty(),
            Self::TokenCharSlice { case, .. } => 48 + case.cost_penalty(),
        }
    }

    const fn pattern_label(&self) -> &'static str {
        match self {
            Self::WholeCol {
                trim: true,
                case: FlashCase::Preserve,
                ..
            } => "trim",
            Self::WholeCol {
                case: FlashCase::Preserve,
                ..
            } => "copy",
            Self::WholeCol { .. } => "case",
            Self::EmailUser { .. } => "email-user",
            Self::EmailDomain { .. } | Self::EmailDomainHost { .. } => "email-domain",
            Self::DateReformat { .. } => "date-reformat",
            Self::NumericPadOrUnpad { .. } => "number-format",
            Self::BetweenDelimiters { .. } => "between",
            Self::DigitsOnly { .. } | Self::DigitRunSlice { .. } => "digits",
            Self::AlphaRun { .. } => "letters",
            Self::Initials { .. }
            | Self::FirstChar { .. }
            | Self::TokenFirstChar { .. } => "initials",
            Self::Token { .. } | Self::TokenRange { .. } => "split",
            Self::StripAffix { .. }
            | Self::CharSlice { .. }
            | Self::TokenCharSlice { .. } => "extract",
            Self::WrapAffix { .. } => "wrap",
        }
    }
}

#[derive(Clone, Debug)]
enum TemplatePart {
    Literal(String),
    Dynamic(AtomicExtractor),
}

#[derive(Clone, Debug)]
enum FlashProgram {
    Single(AtomicExtractor),
    Template(Vec<TemplatePart>),
}

impl FlashProgram {
    fn apply(&self, sources: &[String]) -> Option<String> {
        match self {
            Self::Single(ext) => ext.eval(sources),
            Self::Template(parts) => {
                let mut out = String::new();
                for part in parts {
                    match part {
                        TemplatePart::Literal(lit) => out.push_str(lit),
                        TemplatePart::Dynamic(ext) => {
                            out.push_str(&ext.eval(sources)?);
                        }
                    }
                }
                Some(out)
            }
        }
    }

    const fn pattern_label(&self) -> &'static str {
        match self {
            Self::Single(ext) => ext.pattern_label(),
            Self::Template(_) => "combine",
        }
    }

    fn used_cols(&self) -> Vec<usize> {
        let mut cols = Vec::new();
        match self {
            Self::Single(ext) => cols.push(ext.used_col()),
            Self::Template(parts) => {
                for p in parts {
                    if let TemplatePart::Dynamic(ext) = p {
                        let c = ext.used_col();
                        if !cols.contains(&c) {
                            cols.push(c);
                        }
                    }
                }
            }
        }
        cols
    }
}

fn sample_row_indices(rows: &[u32]) -> Vec<u32> {
    let n = rows.len();
    if n <= MAX_VERIFY_UNFILLED_SAMPLES {
        return rows.to_vec();
    }
    let denom = MAX_VERIFY_UNFILLED_SAMPLES - 1;
    (0..MAX_VERIFY_UNFILLED_SAMPLES)
        .map(|i| rows[(i * (n - 1)) / denom])
        .collect()
}

fn verify_program(
    program: &FlashProgram,
    examples: &[(Vec<String>, String)],
    unfilled_sources: &[Vec<String>],
    require_all_unfilled: bool,
) -> bool {
    if examples.is_empty()
        || !examples
            .iter()
            .all(|(srcs, expected)| program.apply(srcs).as_deref() == Some(expected.as_str()))
    {
        return false;
    }
    let n = unfilled_sources.len();
    if n == 0 {
        return true;
    }
    let ok_at = |idx: usize| program.apply(&unfilled_sources[idx]).is_some_and(|v| !v.is_empty());
    if n <= MAX_VERIFY_UNFILLED_SAMPLES {
        if require_all_unfilled {
            (0..n).all(ok_at)
        } else {
            (0..n).any(ok_at)
        }
    } else {
        let denom = MAX_VERIFY_UNFILLED_SAMPLES - 1;
        if require_all_unfilled {
            (0..MAX_VERIFY_UNFILLED_SAMPLES).all(|i| ok_at((i * (n - 1)) / denom))
        } else {
            (0..MAX_VERIFY_UNFILLED_SAMPLES).any(|i| ok_at((i * (n - 1)) / denom))
        }
    }
}

fn synthesize_flash_program(
    examples: &[(Vec<String>, String)],
    unfilled_sources: &[Vec<String>],
) -> Option<FlashProgram> {
    synthesize_flash_program_pass(examples, unfilled_sources, true).or_else(|| {
        if unfilled_sources.is_empty() {
            None
        } else {
            synthesize_flash_program_pass(examples, unfilled_sources, false)
        }
    })
}

fn synthesize_flash_program_pass(
    examples: &[(Vec<String>, String)],
    unfilled_sources: &[Vec<String>],
    require_all_unfilled: bool,
) -> Option<FlashProgram> {
    if examples.is_empty() {
        return None;
    }
    let num_cols = examples[0].0.len();
    if num_cols == 0 {
        return None;
    }
    let matches = |prog: &FlashProgram| {
        verify_program(prog, examples, unfilled_sources, require_all_unfilled)
    };

    let std_cases = [
        FlashCase::Preserve,
        FlashCase::Upper,
        FlashCase::Lower,
        FlashCase::Title,
        FlashCase::Sentence,
    ];
    let all_cases = [
        FlashCase::Preserve,
        FlashCase::Upper,
        FlashCase::Lower,
        FlashCase::Title,
        FlashCase::Sentence,
        FlashCase::AsciiLower,
        FlashCase::AsciiUpper,
    ];

    // Tier 1: Direct whole-column transforms (copy, trim, case)
    for col in 0..num_cols {
        for trim in [false, true] {
            for case in all_cases {
                let prog = FlashProgram::Single(AtomicExtractor::WholeCol { col, trim, case });
                if matches(&prog) {
                    return Some(prog);
                }
            }
        }
    }

    // Tier 2: Email user/domain/host, Digits-only, Initials
    for col in 0..num_cols {
        if examples.iter().all(|(s, _)| s[col].contains('@')) {
            for case in std_cases {
                for ext in [
                    AtomicExtractor::EmailUser { col, case },
                    AtomicExtractor::EmailDomain { col, case },
                    AtomicExtractor::EmailDomainHost { col, case },
                ] {
                    let prog = FlashProgram::Single(ext);
                    if matches(&prog) {
                        return Some(prog);
                    }
                }
            }
        }

        let digits_prog = FlashProgram::Single(AtomicExtractor::DigitsOnly { col });
        if matches(&digits_prog) {
            return Some(digits_prog);
        }

        for sep in ["", ".", "-", " ", ". "] {
            for trailing_sep in [false, true] {
                if sep.is_empty() && trailing_sep {
                    continue;
                }
                for case in [
                    FlashCase::Upper,
                    FlashCase::Lower,
                    FlashCase::Preserve,
                    FlashCase::AsciiUpper,
                    FlashCase::AsciiLower,
                ] {
                    let prog = FlashProgram::Single(AtomicExtractor::Initials {
                        col,
                        sep: sep.to_string(),
                        trailing_sep,
                        case,
                    });
                    if matches(&prog) {
                        return Some(prog);
                    }
                }
            }
        }
    }

    // Tier 2.5: Date reformat (`2026-11-30` -> `261130`, `30/11/2026`, `20261130`, `2026`, ...)
    for col in 0..num_cols {
        for order in [DateParseOrder::Iso, DateParseOrder::Dmy, DateParseOrder::Mdy] {
            if examples
                .iter()
                .all(|(s, _)| parse_flash_date_ymd(&s[col], order).is_some())
            {
                for format in DateFormatKind::ALL {
                    let prog = FlashProgram::Single(AtomicExtractor::DateReformat {
                        col,
                        order,
                        format,
                    });
                    if matches(&prog) {
                        return Some(prog);
                    }
                }
            }
        }
    }

    // Tier 3: Delimited token extraction (prioritize 0 & -1 over 1, -2, ...) and token ranges
    let token_indices = [0i32, -1, 1, -2, 2, -3, 3, -4];
    for &delim in &FLASH_DELIMITERS {
        for &index in &token_indices {
            for col in 0..num_cols {
                for case in all_cases {
                    let prog = FlashProgram::Single(AtomicExtractor::Token {
                        col,
                        delim,
                        index,
                        case,
                    });
                    if matches(&prog) {
                        return Some(prog);
                    }
                }
            }
        }
        for kind in [
            TokenRangeKind::AllBeforeLast,
            TokenRangeKind::AllAfterFirst,
            TokenRangeKind::MiddleWords,
        ] {
            for col in 0..num_cols {
                for case in std_cases {
                    let prog = FlashProgram::Single(AtomicExtractor::TokenRange {
                        col,
                        delim,
                        kind,
                        case,
                    });
                    if matches(&prog) {
                        return Some(prog);
                    }
                }
            }
        }
    }

    // Tier 3.5: BetweenDelimiters (`(...)`, `[...]`, `<...>`, `"..."`) & Numeric zero-pad/unpad
    for col in 0..num_cols {
        for &(open, close) in &FLASH_BRACKET_PAIRS {
            if examples
                .iter()
                .all(|(s, _)| extract_between_delimiters(&s[col], open, close).is_some())
            {
                for case in std_cases {
                    let prog = FlashProgram::Single(AtomicExtractor::BetweenDelimiters {
                        col,
                        open,
                        close,
                        case,
                    });
                    if matches(&prog) {
                        return Some(prog);
                    }
                }
            }
        }
        if examples.iter().all(|(s, _)| {
            let t = s[col].trim();
            !t.is_empty() && t.bytes().all(|b| b.is_ascii_digit())
        }) {
            let unpad = FlashProgram::Single(AtomicExtractor::NumericPadOrUnpad {
                col,
                min_width: None,
            });
            if matches(&unpad) {
                return Some(unpad);
            }
            let target_w = examples[0].1.len();
            if (2..=16).contains(&target_w) && examples[0].1.bytes().all(|b| b.is_ascii_digit()) {
                let pad = FlashProgram::Single(AtomicExtractor::NumericPadOrUnpad {
                    col,
                    min_width: Some(target_w),
                });
                if matches(&pad) {
                    return Some(pad);
                }
            }
        }
    }

    // Tier 4: Prefix/Suffix strip on a single column
    for col in 0..num_cols {
        if let Some(prog) = try_synthesize_strip_affix(
            col,
            examples,
            unfilled_sources,
            require_all_unfilled,
            &std_cases,
        ) {
            return Some(prog);
        }
    }

    // Tier 4.5: Digit-run slice (`SO26113000375` -> `261130`) & Alpha-run (`SO26113000375` -> `SO`)
    for col in 0..num_cols {
        if let Some(prog) =
            try_synthesize_digit_run_slice(col, examples, unfilled_sources, require_all_unfilled)
        {
            return Some(prog);
        }
        for run_index in [0i32, -1, 1, -2] {
            for case in std_cases {
                let prog = FlashProgram::Single(AtomicExtractor::AlphaRun {
                    col,
                    run_index,
                    case,
                });
                if matches(&prog) {
                    return Some(prog);
                }
            }
        }
    }

    // Tier 5: Multi-column & single-column beam-DP template synthesis (runs BEFORE single-column
    // WrapAffix so a second source column is never swallowed into a literal suffix!).
    if let Some(prog) =
        synthesize_template_program(examples, unfilled_sources, require_all_unfilled, num_cols)
    {
        return Some(prog);
    }

    // Tier 6: Prefix/Suffix wrap fallback (e.g. for targets longer than `MAX_TEMPLATE_TARGET_BYTES`)
    for col in 0..num_cols {
        if let Some(prog) = try_synthesize_wrap_affix(
            col,
            examples,
            unfilled_sources,
            require_all_unfilled,
            &std_cases,
        ) {
            return Some(prog);
        }
    }

    // Tier 7: Fixed character slice (whole cell or inside a delimited token)
    for col in 0..num_cols {
        if let Some(prog) = try_synthesize_char_slice(
            col,
            examples,
            unfilled_sources,
            require_all_unfilled,
            &std_cases,
        ) {
            return Some(prog);
        }
        if let Some(prog) = try_synthesize_token_char_slice(
            col,
            examples,
            unfilled_sources,
            require_all_unfilled,
            &std_cases,
        ) {
            return Some(prog);
        }
    }

    None
}

fn try_synthesize_digit_run_slice(
    col: usize,
    examples: &[(Vec<String>, String)],
    unfilled_sources: &[Vec<String>],
    require_all_unfilled: bool,
) -> Option<FlashProgram> {
    let (srcs0, target0) = &examples[0];
    if target0.is_empty() || !target0.bytes().all(|b| b.is_ascii_digit()) {
        return None;
    }
    let runs0 = extract_digit_runs(&srcs0[col]);
    if runs0.is_empty() {
        return None;
    }
    let tlen = target0.len();
    for run_index in [0i32, -1, 1, -2] {
        let Some(run0) = pick_token(&runs0, run_index) else {
            continue;
        };
        // Full digit run
        if run0 == target0.as_str() {
            let prog = FlashProgram::Single(AtomicExtractor::DigitRunSlice {
                col,
                run_index,
                start: 0,
                len: 0,
            });
            if verify_program(&prog, examples, unfilled_sources, require_all_unfilled) {
                return Some(prog);
            }
        }
        if tlen >= run0.len() {
            continue;
        }
        // Prefix of run, suffix of run, then interior offsets (interior requires >= 2 examples or tlen >= 2)
        let mut starts = vec![0i32, -(tlen as i32)];
        if examples.len() >= 2 || tlen >= 2 {
            for off in 1..=(run0.len() - tlen) {
                if &run0[off..off + tlen] == target0.as_str() {
                    starts.push(off as i32);
                }
            }
        }
        for start in starts {
            let prog = FlashProgram::Single(AtomicExtractor::DigitRunSlice {
                col,
                run_index,
                start,
                len: tlen,
            });
            if verify_program(&prog, examples, unfilled_sources, require_all_unfilled) {
                return Some(prog);
            }
        }
    }
    None
}

fn try_synthesize_token_char_slice(
    col: usize,
    examples: &[(Vec<String>, String)],
    unfilled_sources: &[Vec<String>],
    require_all_unfilled: bool,
    cases: &[FlashCase],
) -> Option<FlashProgram> {
    let (srcs0, target0) = &examples[0];
    let target_len = target0.chars().count();
    if target_len < 2 {
        return None;
    }
    for &delim in &FLASH_DELIMITERS {
        let toks0 = split_tokens(&srcs0[col], delim);
        if toks0.len() < 2 {
            continue;
        }
        for index in [0i32, -1, 1, -2] {
            let Some(tok0) = pick_token(&toks0, index) else {
                continue;
            };
            let tchars: Vec<char> = tok0.chars().collect();
            if target_len >= tchars.len() {
                continue;
            }
            let mut starts = vec![0i32, -(target_len as i32)];
            for off in 1..=(tchars.len() - target_len) {
                starts.push(off as i32);
            }
            for start in starts {
                for &case in cases {
                    let prog = FlashProgram::Single(AtomicExtractor::TokenCharSlice {
                        col,
                        delim,
                        index,
                        start,
                        len: target_len,
                        case,
                    });
                    if verify_program(&prog, examples, unfilled_sources, require_all_unfilled) {
                        return Some(prog);
                    }
                }
            }
        }
    }
    None
}

fn try_synthesize_wrap_affix(
    col: usize,
    examples: &[(Vec<String>, String)],
    unfilled_sources: &[Vec<String>],
    require_all_unfilled: bool,
    cases: &[FlashCase],
) -> Option<FlashProgram> {
    let (srcs0, target0) = &examples[0];
    let src0 = &srcs0[col];
    if src0.is_empty() || target0.is_empty() {
        return None;
    }

    // Wrap: `target0 = prefix + case(src0) + suffix`
    for &case in cases {
        let transformed = case.apply(src0);
        if transformed.is_empty() {
            continue;
        }
        if let Some(pos) = target0.find(&transformed) {
            let prefix = target0[..pos].to_string();
            let suffix = target0[pos + transformed.len()..].to_string();
            if !prefix.is_empty() || !suffix.is_empty() {
                let prog = FlashProgram::Single(AtomicExtractor::WrapAffix {
                    col,
                    prefix,
                    suffix,
                    case,
                });
                if verify_program(&prog, examples, unfilled_sources, require_all_unfilled) {
                    return Some(prog);
                }
            }
        }
    }
    None
}

fn try_synthesize_strip_affix(
    col: usize,
    examples: &[(Vec<String>, String)],
    unfilled_sources: &[Vec<String>],
    require_all_unfilled: bool,
    cases: &[FlashCase],
) -> Option<FlashProgram> {
    let (srcs0, target0) = &examples[0];
    let src0 = &srcs0[col];
    if src0.is_empty() || target0.is_empty() {
        return None;
    }

    // Strip: `src0 = prefix + inner + suffix` where `case(inner) == target0`
    let src0_lower = src0.to_lowercase();
    let target0_lower = target0.to_lowercase();
    if let Some(pos_lo) = src0_lower.find(&target0_lower) {
        // Map matched char span safely back onto `src0` (Unicode char-indexed).
        let char_start = src0_lower[..pos_lo].chars().count();
        let char_len = target0_lower.chars().count();
        let src_chars: Vec<char> = src0.chars().collect();
        if char_start + char_len <= src_chars.len() {
            let prefix: String = src_chars[..char_start].iter().collect();
            let suffix: String = src_chars[char_start + char_len..].iter().collect();
            if !prefix.is_empty() || !suffix.is_empty() {
                for &case in cases {
                    let prog = FlashProgram::Single(AtomicExtractor::StripAffix {
                        col,
                        prefix: prefix.clone(),
                        suffix: suffix.clone(),
                        case,
                    });
                    if verify_program(&prog, examples, unfilled_sources, require_all_unfilled) {
                        return Some(prog);
                    }
                }
            }
        }
    }
    None
}

fn try_synthesize_char_slice(
    col: usize,
    examples: &[(Vec<String>, String)],
    unfilled_sources: &[Vec<String>],
    require_all_unfilled: bool,
    cases: &[FlashCase],
) -> Option<FlashProgram> {
    let (srcs0, target0) = &examples[0];
    let src_chars: Vec<char> = srcs0[col].chars().collect();
    let target_len = target0.chars().count();
    if target_len == 0 || target_len >= src_chars.len() {
        return None;
    }

    // Try from start (start = 0) and from end (start = -(len)) first, then arbitrary offsets.
    let mut candidate_starts: Vec<i32> = vec![0, -(target_len as i32)];
    if examples.len() >= 2 || target_len >= 2 {
        for offset in 1..=(src_chars.len() - target_len) {
            candidate_starts.push(offset as i32);
        }
    }
    for &start in &candidate_starts {
        for &case in cases {
            let prog = FlashProgram::Single(AtomicExtractor::CharSlice {
                col,
                start,
                len: target_len,
                case,
            });
            if verify_program(&prog, examples, unfilled_sources, require_all_unfilled) {
                return Some(prog);
            }
        }
    }
    None
}

fn synthesize_template_program(
    examples: &[(Vec<String>, String)],
    unfilled_sources: &[Vec<String>],
    require_all_unfilled: bool,
    num_cols: usize,
) -> Option<FlashProgram> {
    let (srcs0, target0) = &examples[0];
    if target0.is_empty() || target0.len() > MAX_TEMPLATE_TARGET_BYTES {
        return None;
    }

    let cases = [
        FlashCase::Preserve,
        FlashCase::Upper,
        FlashCase::Lower,
        FlashCase::Title,
        FlashCase::Sentence,
        FlashCase::AsciiLower,
        FlashCase::AsciiUpper,
    ];

    // 1. Collect candidate atomic extractors across all source columns that produce a non-empty
    //    substring present in EVERY example's target.
    let mut candidates: Vec<AtomicExtractor> = Vec::new();
    for col in 0..num_cols {
        for &case in &cases {
            candidates.push(AtomicExtractor::WholeCol {
                col,
                trim: true,
                case,
            });
        }
        if examples.iter().all(|(s, _)| s[col].contains('@')) {
            for case in [FlashCase::Preserve, FlashCase::Upper, FlashCase::Lower] {
                candidates.push(AtomicExtractor::EmailUser { col, case });
                candidates.push(AtomicExtractor::EmailDomain { col, case });
                candidates.push(AtomicExtractor::EmailDomainHost { col, case });
            }
        }
        candidates.push(AtomicExtractor::DigitsOnly { col });
        for run_index in [0i32, -1] {
            candidates.push(AtomicExtractor::DigitRunSlice {
                col,
                run_index,
                start: 0,
                len: 0,
            });
            for case in [FlashCase::Preserve, FlashCase::Upper, FlashCase::Lower] {
                candidates.push(AtomicExtractor::AlphaRun {
                    col,
                    run_index,
                    case,
                });
            }
        }
        for &(open, close) in &FLASH_BRACKET_PAIRS[..5] {
            if examples
                .iter()
                .all(|(s, _)| extract_between_delimiters(&s[col], open, close).is_some())
            {
                candidates.push(AtomicExtractor::BetweenDelimiters {
                    col,
                    open,
                    close,
                    case: FlashCase::Preserve,
                });
            }
        }
        for sep in ["", "."] {
            for trailing_sep in [false, true] {
                if sep.is_empty() && trailing_sep {
                    continue;
                }
                for case in [FlashCase::Upper, FlashCase::Lower] {
                    candidates.push(AtomicExtractor::Initials {
                        col,
                        sep: sep.to_string(),
                        trailing_sep,
                        case,
                    });
                }
            }
        }
        for &delim in &FLASH_DELIMITERS {
            let present_in_all = examples
                .iter()
                .all(|(s, _)| split_tokens(&s[col], delim).len() >= 2);
            if !present_in_all {
                continue;
            }
            for index in [0i32, -1, 1, -2, 2] {
                for &case in &cases {
                    candidates.push(AtomicExtractor::Token {
                        col,
                        delim,
                        index,
                        case,
                    });
                }
                for case in [FlashCase::Upper, FlashCase::Lower, FlashCase::Preserve] {
                    candidates.push(AtomicExtractor::TokenFirstChar {
                        col,
                        delim,
                        index,
                        case,
                    });
                }
            }
            for kind in [
                TokenRangeKind::AllBeforeLast,
                TokenRangeKind::AllAfterFirst,
                TokenRangeKind::MiddleWords,
            ] {
                for case in [
                    FlashCase::Preserve,
                    FlashCase::Upper,
                    FlashCase::Lower,
                    FlashCase::Title,
                ] {
                    candidates.push(AtomicExtractor::TokenRange {
                        col,
                        delim,
                        kind,
                        case,
                    });
                }
            }
        }
        for case in [FlashCase::Upper, FlashCase::Lower, FlashCase::Preserve] {
            candidates.push(AtomicExtractor::FirstChar { col, case });
        }
    }

    // Filter extractors that evaluate cleanly and appear as a substring in EVERY example target.
    // Index edges by `(start_byte, end_byte)` in `target0`, keeping up to 3 lowest-cost extractors
    // per span so multi-example disambiguation can pick alternatives if needed.
    let mut edges_by_start: HashMap<usize, Vec<(usize, AtomicExtractor, u32)>> = HashMap::new();
    let mut span_counts: HashMap<(usize, usize), usize> = HashMap::new();
    let mut ranked_candidates: Vec<(u32, AtomicExtractor)> = candidates
        .into_iter()
        .enumerate()
        .map(|(ord, ext)| (ord as u32, ext))
        .collect();
    ranked_candidates.sort_unstable_by_key(|(ord, ext)| (ext.base_cost(), *ord));

    for (_, ext) in ranked_candidates {
        let Some(val0) = ext.eval(srcs0) else {
            continue;
        };
        if val0.is_empty() || val0.len() > target0.len() {
            continue;
        }
        if !target0.contains(&val0) {
            continue;
        }
        let valid_for_rest = examples[1..].iter().all(|(srcs, target)| {
            ext.eval(srcs)
                .is_some_and(|v| !v.is_empty() && target.contains(&v))
        });
        if !valid_for_rest {
            continue;
        }
        let base_cost = ext.base_cost();
        for (start, _) in target0.match_indices(&val0) {
            let end = start + val0.len();
            let count = span_counts.entry((start, end)).or_insert(0);
            if *count >= 4 {
                continue;
            }
            *count += 1;
            let left_boundary = start == 0
                || target0[..start]
                    .chars()
                    .next_back()
                    .is_some_and(|c| !c.is_alphanumeric());
            let right_boundary = end == target0.len()
                || target0[end..]
                    .chars()
                    .next()
                    .is_some_and(|c| !c.is_alphanumeric());
            let is_single_char_ext = matches!(
                ext,
                AtomicExtractor::FirstChar { .. } | AtomicExtractor::TokenFirstChar { .. }
            );
            // On a single example, 1-char initial extractors must stand alone (non-alnum on both
            // sides, e.g. `"Nguyễn, A."`) so they never hijack letters inside literal words like
            // `".vn"` or `"@company"`.
            if is_single_char_ext && examples.len() == 1 && !(left_boundary && right_boundary) {
                continue;
            }
            // Strongly penalize short matches strictly embedded inside an alphanumeric literal
            // (e.g. `"an"` inside `"company"` in `"an.nguyen@company.vn"`).
            let embed_penalty = if !left_boundary && !right_boundary {
                220
            } else {
                0
            };
            edges_by_start.entry(start).or_default().push((
                end,
                ext.clone(),
                base_cost.saturating_add(embed_penalty),
            ));
        }
    }

    if edges_by_start.is_empty() {
        return None;
    }

    // 2. Beam-DP over char boundaries of `target0` (beam width K = 6 per byte offset).
    let boundaries: Vec<usize> = target0
        .char_indices()
        .map(|(idx, _)| idx)
        .chain(std::iter::once(target0.len()))
        .collect();
    let mut index_of_byte: HashMap<usize, usize> = HashMap::with_capacity(boundaries.len());
    for (i, &b) in boundaries.iter().enumerate() {
        index_of_byte.insert(b, i);
    }

    const BEAM_WIDTH: usize = 6;
    // Each beam entry: `(cost, has_dynamic, parts)`
    let mut dp: Vec<Vec<(u32, bool, Vec<TemplatePart>)>> = vec![Vec::new(); boundaries.len()];
    dp[0].push((0, false, Vec::new()));

    for i in 0..boundaries.len().saturating_sub(1) {
        if dp[i].is_empty() {
            continue;
        }
        let cur_byte = boundaries[i];
        let next_byte = boundaries[i + 1];
        let cur_states = dp[i].clone();

        // Dynamic extractor transitions
        if let Some(edges) = edges_by_start.get(&cur_byte) {
            for &(end_byte, ref ext, edge_cost) in edges {
                let Some(&end_idx) = index_of_byte.get(&end_byte) else {
                    continue;
                };
                for (cost, _, parts) in &cur_states {
                    let new_cost = cost.saturating_add(edge_cost);
                    let mut next_parts = parts.clone();
                    next_parts.push(TemplatePart::Dynamic(ext.clone()));
                    push_beam(&mut dp[end_idx], (new_cost, true, next_parts), BEAM_WIDTH);
                }
            }
        }

        // Literal character transition
        let lit_slice = &target0[cur_byte..next_byte];
        for (cost, has_dyn, parts) in &cur_states {
            let continuing_lit = matches!(parts.last(), Some(TemplatePart::Literal(_)));
            let step_cost = if continuing_lit { 90 } else { 115 };
            let new_cost = cost.saturating_add(step_cost);
            let mut next_parts = parts.clone();
            if let Some(TemplatePart::Literal(existing)) = next_parts.last_mut() {
                existing.push_str(lit_slice);
            } else {
                next_parts.push(TemplatePart::Literal(lit_slice.to_string()));
            }
            push_beam(
                &mut dp[i + 1],
                (new_cost, *has_dyn, next_parts),
                BEAM_WIDTH,
            );
        }
    }

    let final_states = dp.last()?;
    for &(_, has_dyn, ref parts) in final_states {
        if !has_dyn {
            continue;
        }
        let mut normalized = parts.clone();
        propagate_ascii_fold_in_template(&mut normalized);
        let prog = FlashProgram::Template(normalized);
        if verify_program(&prog, examples, unfilled_sources, require_all_unfilled) {
            return Some(prog);
        }
        let raw_prog = FlashProgram::Template(parts.clone());
        if verify_program(&raw_prog, examples, unfilled_sources, require_all_unfilled) {
            return Some(raw_prog);
        }
    }
    None
}

/// If any dynamic extractor in a template required Vietnamese/diacritic ASCII folding
/// (`AsciiLower` / `AsciiUpper`), propagate that folding to sibling `Lower` / `Upper` extractors
/// whose example token happened to be diacritic-free (e.g. `"An"` alongside `"Nguyễn"` in
/// `"an.nguyen@company.vn"` -> `"binh.tran@company.vn"`).
fn propagate_ascii_fold_in_template(parts: &mut [TemplatePart]) {
    let has_ascii_lower = parts.iter().any(|p| {
        matches!(
            p,
            TemplatePart::Dynamic(
                AtomicExtractor::WholeCol {
                    case: FlashCase::AsciiLower,
                    ..
                } | AtomicExtractor::Token {
                    case: FlashCase::AsciiLower,
                    ..
                }
            )
        )
    });
    let has_ascii_upper = parts.iter().any(|p| {
        matches!(
            p,
            TemplatePart::Dynamic(
                AtomicExtractor::WholeCol {
                    case: FlashCase::AsciiUpper,
                    ..
                } | AtomicExtractor::Token {
                    case: FlashCase::AsciiUpper,
                    ..
                }
            )
        )
    });
    if !has_ascii_lower && !has_ascii_upper {
        return;
    }
    for part in parts.iter_mut() {
        if let TemplatePart::Dynamic(
            AtomicExtractor::WholeCol { case, .. }
            | AtomicExtractor::Token { case, .. }
            | AtomicExtractor::TokenRange { case, .. }
            | AtomicExtractor::Initials { case, .. }
            | AtomicExtractor::FirstChar { case, .. }
            | AtomicExtractor::TokenFirstChar { case, .. },
        ) = part
        {
            if has_ascii_lower && *case == FlashCase::Lower {
                *case = FlashCase::AsciiLower;
            } else if has_ascii_upper && *case == FlashCase::Upper {
                *case = FlashCase::AsciiUpper;
            }
        }
    }
}

fn push_beam(
    slot: &mut Vec<(u32, bool, Vec<TemplatePart>)>,
    item: (u32, bool, Vec<TemplatePart>),
    width: usize,
) {
    if slot.len() >= width && slot.last().is_some_and(|last| item.0 >= last.0) {
        return;
    }
    let pos = slot.partition_point(|existing| existing.0 <= item.0);
    slot.insert(pos, item);
    if slot.len() > width {
        slot.truncate(width);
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
) -> Vec<(u32, ColumnTest<'a>)> {
    criteria
        .iter()
        .filter_map(|crit| {
            let col = store.cols.index_of(crit.col)?;
            Some((col, build_column_test(wb, store, col, &crit.kind, rows)))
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

#[wasm_bindgen]
impl WorkbookEngine {
    /// Pure-Rust Flash Fill (`Ctrl+E`): locates adjacent source column(s) and 1+ example cells,
    /// synthesizes a transformation program verified against all examples, and fills all remaining
    /// contiguous rows inside a single atomic Undo + Collab edit group.
    ///
    /// Returns JSON:
    /// `{"filled": number, "pattern": string, "appliedRange": {"startRow": number, "startCol": number, "endRow": number, "endCol": number} | null}`.
    pub fn flash_fill(
        &mut self,
        sheet: u32,
        start_row: u32,
        start_col: u32,
        end_row: u32,
        end_col: u32,
    ) -> String {
        let Some(sheet_u16) = u16::try_from(sheet).ok() else {
            return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
        };
        let Some(sheet_id) = self.sheet_id_at(sheet_u16) else {
            return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
        };
        let req = normalized_clamped_rect(start_row, start_col, end_row, end_col);
        let store = &self.wb.sheets[sheet_u16 as usize];
        let Some(used) = store.used_visual_bounds() else {
            return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
        };
        if req.top_row > used.bottom_row.saturating_add(1)
            || req.bottom_row < used.top_row
            || req.left_col > used.right_col
            || req.right_col < used.left_col
        {
            return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
        }
        let sel = {
            let (top, bottom) = if req.top_row == req.bottom_row {
                (req.top_row, req.bottom_row)
            } else {
                let t = req.top_row.max(used.top_row);
                let b = req.bottom_row.min(used.bottom_row);
                if t > b {
                    return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
                }
                (t, b)
            };
            let (left, right) = if req.left_col == req.right_col {
                (req.left_col, req.right_col)
            } else {
                let l = req.left_col.max(used.left_col);
                let r = req.right_col.min(used.right_col);
                if l > r {
                    return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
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
            return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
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

        // 3. Determine `(program, target_rows, examples_are_numeric, overwrite_mode)`.
        let mut chosen: Option<(FlashProgram, Vec<u32>, bool, bool)> = None;

        // Helper: try blank-target synthesis on `[b_top..=b_bot]`.
        let try_blank_mode = |b_top: u32, b_bot: u32| -> Option<(FlashProgram, Vec<u32>, bool, bool)> {
            let mut example_rows: Vec<(u32, Vec<String>, String)> = Vec::new();
            let mut unfilled_vrows: Vec<u32> = Vec::new();
            for r in b_top..=b_bot {
                if is_protected_target(store, r, target_col)
                    || !row_has_any_fast(store, r, &source_cols)
                {
                    continue;
                }
                if cell_non_empty_fast(store, r, target_col) {
                    if example_rows.len() < 64 {
                        example_rows.push((r, read_sources(store, r), cell_text(store, r, target_col)));
                    }
                } else {
                    unfilled_vrows.push(r);
                }
            }
            if example_rows.is_empty() && b_top > 0 {
                let mut r = b_top - 1;
                loop {
                    if is_merged_slave(r, target_col) || !row_has_any_fast(store, r, &source_cols) {
                        break;
                    }
                    if !cell_non_empty_fast(store, r, target_col) {
                        break;
                    }
                    example_rows.push((r, read_sources(store, r), cell_text(store, r, target_col)));
                    if r == 0 || example_rows.len() >= 32 {
                        break;
                    }
                    r -= 1;
                }
                example_rows.reverse();
            }
            if example_rows.is_empty() || unfilled_vrows.is_empty() {
                return None;
            }
            let sample_indices = sample_row_indices(&unfilled_vrows);
            let unfilled_samples: Vec<Vec<String>> = sample_indices
                .iter()
                .map(|&r| read_sources(store, r))
                .collect();
            let pairs_all: Vec<(Vec<String>, String)> = example_rows
                .iter()
                .map(|(_, s, t)| (s.clone(), t.clone()))
                .collect();
            let (program, used_ex) =
                if let Some(p) = synthesize_flash_program(&pairs_all, &unfilled_samples) {
                    (p, &example_rows[..])
                } else if example_rows.len() >= 2 && example_rows[0].0 == b_top {
                    let pairs_no_hdr: Vec<(Vec<String>, String)> = example_rows[1..]
                        .iter()
                        .map(|(_, s, t)| (s.clone(), t.clone()))
                        .collect();
                    let p = synthesize_flash_program(&pairs_no_hdr, &unfilled_samples)?;
                    (p, &example_rows[1..])
                } else {
                    return None;
                };
            let examples_are_numeric = used_ex.iter().all(|&(r, _, _)| {
                matches!(store.get_value_at(r, target_col), CellValue::Number(_))
            });
            Some((program, unfilled_vrows, examples_are_numeric, false))
        };

        // Helper: try overwrite synthesis using explicit seed rows + target rows.
        let try_seed_overwrite =
            |seed_vrows: &[u32], target_vrows: Vec<u32>| -> Option<(FlashProgram, Vec<u32>, bool, bool)> {
                if seed_vrows.is_empty() || target_vrows.is_empty() {
                    return None;
                }
                let take_n = seed_vrows.len().min(32);
                let ex_rows: Vec<(u32, Vec<String>, String)> = seed_vrows[..take_n]
                    .iter()
                    .map(|&r| (r, read_sources(store, r), cell_text(store, r, target_col)))
                    .collect();
                let sample_indices = sample_row_indices(&target_vrows);
                let samples: Vec<Vec<String>> = sample_indices
                    .iter()
                    .map(|&r| read_sources(store, r))
                    .collect();
                let pairs: Vec<(Vec<String>, String)> =
                    ex_rows.iter().map(|(_, s, t)| (s.clone(), t.clone())).collect();
                let prog = synthesize_flash_program(&pairs, &samples)?;
                let any_differs = sample_indices.iter().zip(samples.iter()).any(|(&r, srcs)| {
                    prog.apply(srcs)
                        .is_some_and(|v| !v.is_empty() && v != cell_text(store, r, target_col))
                });
                if !any_differs {
                    return None;
                }
                let examples_are_numeric = ex_rows.iter().all(|&(r, _, _)| {
                    matches!(store.get_value_at(r, target_col), CellValue::Number(_))
                });
                Some((prog, target_vrows, examples_are_numeric, true))
            };

        // Helper: automatic prefix cutpoint inference on a populated row window (no typing history needed).
        let try_prefix_overwrite = |win_rows: &[u32]| -> Option<(FlashProgram, Vec<u32>, bool, bool)> {
            if win_rows.len() < 2 {
                return None;
            }
            let max_offset = if win_rows.len() >= 3 { 1usize } else { 0usize };
            for offset in 0..=max_offset {
                let slice = &win_rows[offset..];
                let avail = slice.len();
                if avail < 2 {
                    continue;
                }
                let max_k = avail.saturating_sub(1).min(16);
                // Prefer largest valid prefix k >= 2 so all consecutive examples (e.g. H2:H4) are used.
                for k in (2..=max_k).rev() {
                    let ex_vrows = &slice[..k];
                    let rest_vrows = &slice[k..];
                    let sample_indices = sample_row_indices(rest_vrows);
                    let samples: Vec<Vec<String>> = sample_indices
                        .iter()
                        .map(|&r| read_sources(store, r))
                        .collect();
                    let pairs: Vec<(Vec<String>, String)> = ex_vrows
                        .iter()
                        .map(|&r| (read_sources(store, r), cell_text(store, r, target_col)))
                        .collect();
                    let Some(prog) = synthesize_flash_program(&pairs, &samples) else {
                        continue;
                    };
                    let any_differs = sample_indices.iter().zip(samples.iter()).any(|(&r, srcs)| {
                        prog.apply(srcs)
                            .is_some_and(|v| !v.is_empty() && v != cell_text(store, r, target_col))
                    });
                    if !any_differs {
                        continue;
                    }
                    let examples_are_numeric = ex_vrows.iter().all(|&r| {
                        matches!(store.get_value_at(r, target_col), CellValue::Number(_))
                    });
                    return Some((prog, rest_vrows.to_vec(), examples_are_numeric, true));
                }
                // High-confidence k = 1 fallback (must match all sampled rows & produce non-constant differing values).
                {
                    let ex_r = slice[0];
                    let rest_vrows = &slice[1..];
                    let sample_indices = sample_row_indices(rest_vrows);
                    let samples: Vec<Vec<String>> = sample_indices
                        .iter()
                        .map(|&r| read_sources(store, r))
                        .collect();
                    let pairs = vec![(read_sources(store, ex_r), cell_text(store, ex_r, target_col))];
                    if let Some(prog) = synthesize_flash_program_pass(&pairs, &samples, true) {
                        let mut outputs = HashSet::new();
                        let mut any_differs = false;
                        for (&r, srcs) in sample_indices.iter().zip(samples.iter()) {
                            if let Some(v) = prog.apply(srcs) {
                                if !v.is_empty() {
                                    if v != cell_text(store, r, target_col) {
                                        any_differs = true;
                                    }
                                    outputs.insert(v);
                                }
                            }
                        }
                        if any_differs && (outputs.len() >= 2 || rest_vrows.len() == 1) {
                            let examples_are_numeric = matches!(
                                store.get_value_at(ex_r, target_col),
                                CellValue::Number(_)
                            );
                            return Some((prog, rest_vrows.to_vec(), examples_are_numeric, true));
                        }
                    }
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
                return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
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
                seeds_in_band.sort_unstable();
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
            if chosen.is_none() {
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
                    && !cell_non_empty_fast(store, r, target_col)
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
                seeds_in_sel.sort_unstable();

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

        let Some((program, target_vrows, examples_are_numeric, overwrite_mode)) = chosen else {
            return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
        };

        // 4. Compute outputs streaming over `target_vrows`, reading ONLY the source column(s)
        //    actually referenced by `program` (fast even on 227,704 rows).
        let used_src_indices = program.used_cols();
        let mut to_fill: Vec<(u32, String)> = Vec::with_capacity(target_vrows.len().min(65_536));
        let mut row_srcs: Vec<String> = vec![String::new(); source_cols.len()];
        for &r in &target_vrows {
            for &si in &used_src_indices {
                row_srcs[si] = cell_text(store, r, source_cols[si]);
            }
            if let Some(val) = program.apply(&row_srcs) {
                if !val.is_empty() {
                    if overwrite_mode && val == cell_text(store, r, target_col) {
                        let same_kind = if examples_are_numeric {
                            matches!(store.get_value_at(r, target_col), CellValue::Number(_))
                        } else {
                            matches!(store.get_value_at(r, target_col), CellValue::Text(_))
                        };
                        if same_kind {
                            continue;
                        }
                    }
                    to_fill.push((r, val));
                }
            }
        }

        if to_fill.is_empty() {
            return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
        }

        let first_filled = to_fill.first().map_or(sel.top_row, |&(r, _)| r);
        let last_filled = to_fill.last().map_or(sel.bottom_row, |&(r, _)| r);
        let filled_count = to_fill.len() as u32;
        let pattern_desc = program.pattern_label();
        let now_ms = self.last_now_ms;

        let area = VisualRect::normalized(first_filled, target_col, last_filled, target_col);
        if self.make_room(sheet_u16, area, now_ms).is_err() {
            return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
        }

        let write_res = self.edit_cells(now_ms, |engine, now| {
            let mut touched = Vec::with_capacity(to_fill.len());
            for (row, text) in &to_fill {
                let coord = engine.coord_at(sheet_u16, *row, target_col)?;
                let cell_val = if examples_are_numeric && !text.starts_with('=') {
                    if let Some((num, ParsedTextNumberKind::Plain)) =
                        parse_text_as_number(text, &engine.culture)
                    {
                        CellValue::from_f64(num)
                    } else {
                        CellValue::Text(engine.wb.strings.intern(text))
                    }
                } else {
                    CellValue::Text(engine.wb.strings.intern(text))
                };
                engine.write_plain_cell_value(coord, cell_val, None, now)?;
                touched.push(coord);
            }
            Ok(touched)
        });

        if write_res.is_err() {
            return String::from("{\"filled\":0,\"pattern\":\"\",\"appliedRange\":null}");
        }
        if let Some(target_cid) = self.wb.sheets[sheet_u16 as usize].cols.id_at(target_col) {
            self.recent_flash_seeds.clear_col(sheet_id, target_cid);
        }

        let mut out = String::new();
        let mut json = JsonFields::open(&mut out);
        let _ = write!(json.key("filled"), "{filled_count}");
        push_json_str(json.key("pattern"), pattern_desc);
        let mut range_obj = JsonFields::open(json.key("appliedRange"));
        let _ = write!(range_obj.key("startRow"), "{first_filled}");
        let _ = write!(range_obj.key("startCol"), "{target_col}");
        let _ = write!(range_obj.key("endRow"), "{last_filled}");
        let _ = write!(range_obj.key("endCol"), "{target_col}");
        range_obj.close();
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
        inconsistent_col_indices.sort_unstable();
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
            numbers.sort_unstable_by(f64::total_cmp);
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
        ranked.sort_unstable_by(|a, b| b.1.cmp(&a.1).then_with(|| a.0.cmp(&b.0)));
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
    fn count_hidden_rows_for_local_view(
        &self,
        sheet: u16,
        range: &StableRange,
        criteria: &[LocalFilterCriterion],
    ) -> u32 {
        if criteria.is_empty() {
            return 0;
        }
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
        let tests = build_local_column_tests(&self.wb, store, criteria, &rows);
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
        let Some(spatial) = self.spatials.get_mut(sheet_idx) else {
            return;
        };

        // Start from true sheet visibility, then override rows inside the local filter view's data
        // rows (preserving rows hidden by hand, while letting the local view override shared
        // AutoFilter row hiding).
        spatial.rebuild_from_sheet(store);

        let mut hidden_count = 0u32;
        if let Some(resolved) =
            rspreadsheet_model::resolve_stable_range(&view.range, &store.rows, &store.cols)
        {
            if resolved.bottom_row > resolved.top_row {
                let max_row = store.rows.len().saturating_sub(1);
                let first = resolved.top_row + 1;
                let last = resolved.bottom_row.min(max_row);
                if first <= last {
                    let rows = first..=last;
                    let tests = build_local_column_tests(&self.wb, store, &view.criteria, &rows);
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
