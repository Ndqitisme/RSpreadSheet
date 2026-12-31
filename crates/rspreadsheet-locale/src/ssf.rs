//! Compact Excel SSF (Spreadsheet Number Format) engine supporting:
//! - `General`
//! - Number (`#,##0`, `#,##0.00`, `0.###`, trailing scaling commas `#,##0,`, scientific `0.00E+00`)
//! - Percent (`0%`, `0.0%`, `#,##0.00%`)
//! - Currency (`#,##0 ₫`, `$#,##0.00`, `[$₫-42a]#,##0`, `[Red]($#,##0.00)`)
//! - Date & Time (`dd/mm/yyyy`, `yyyy-mm-dd`, `hh:mm:ss`, `h:mm AM/PM`, `[h]:mm:ss` with exact month vs minute disambiguation)
//! - Up to 4 sections (`pos;neg;zero;text`), conditional brackets (`[>=1000]`), section colors (`[Red]`, `[Blue]`, ...), and `@` text placeholder.

use std::fmt;

use crate::culture::{LocaleId, NumberCulture};
use crate::date::{max_serial_exclusive, serial_day_to_ymd_and_weekday};
use crate::math::excel_float_eq;
use crate::ssf_number::{general_display, number_as_text, try_format_numeric_tokens};

/// Result of formatting a numeric or text value through an Excel SSF format string.
#[derive(Clone, PartialEq, Eq, Debug, Default)]
pub struct FormattedText {
    pub text: String,
    /// Optional section override foreground color (`0xAARRGGBB`, e.g. `[Red]` -> `Some(0xFFFF0000)`).
    pub color_argb: Option<u32>,
}

impl FormattedText {
    #[inline]
    pub fn plain(text: impl Into<String>) -> Self {
        Self {
            text: text.into(),
            color_argb: None,
        }
    }

    #[inline]
    pub fn with_color(text: impl Into<String>, color_argb: Option<u32>) -> Self {
        Self {
            text: text.into(),
            color_argb,
        }
    }

    #[inline]
    pub fn as_str(&self) -> &str {
        &self.text
    }
}

impl fmt::Display for FormattedText {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.text)
    }
}

/// Maps ECMA-376 built-in `numFmtId` (`0..=49`) to canonical SSF format strings
/// (using `dd/mm/yyyy` for locale-dependent short date ID `14` per Vietnamese standard).
pub const fn builtin_num_fmt_code(num_fmt_id: u16) -> Option<&'static str> {
    match num_fmt_id {
        0 => Some("General"),
        1 => Some("0"),
        2 => Some("0.00"),
        3 => Some("#,##0"),
        4 => Some("#,##0.00"),
        5 => Some("$#,##0;($#,##0)"),
        6 => Some("$#,##0;[Red]($#,##0)"),
        7 => Some("$#,##0.00;($#,##0.00)"),
        8 => Some("$#,##0.00;[Red]($#,##0.00)"),
        9 => Some("0%"),
        10 => Some("0.00%"),
        11 => Some("0.00E+00"),
        12 => Some("# ?/?"),
        13 => Some("# ??/??"),
        14 => Some("dd/mm/yyyy"),
        15 => Some("dd-mmm-yy"),
        16 => Some("dd-mmm"),
        17 => Some("mmm-yy"),
        18 => Some("h:mm AM/PM"),
        19 => Some("h:mm:ss AM/PM"),
        20 => Some("h:mm"),
        21 => Some("h:mm:ss"),
        22 => Some("dd/mm/yyyy h:mm"),
        27 | 36 | 50 | 52 | 57 => Some("yyyy\"年\"m\"月\""),
        28 | 29 | 51 | 53 | 54 | 58 => Some("m\"月\"d\"日\""),
        30 => Some("m-d-yy"),
        31 => Some("yyyy\"年\"m\"月\"d\"日\""),
        32 => Some("h\"时\"mm\"分\""),
        33 => Some("h\"时\"mm\"分\"ss\"秒\""),
        34 | 55 => Some("AM/PM h\"时\"mm\"分\""),
        35 | 56 => Some("AM/PM h\"时\"mm\"分\"ss\"秒\""),
        37 => Some("#,##0;(#,##0)"),
        38 => Some("#,##0;[Red](#,##0)"),
        39 => Some("#,##0.00;(#,##0.00)"),
        40 => Some("#,##0.00;[Red](#,##0.00)"),
        45 => Some("mm:ss"),
        46 => Some("[h]:mm:ss"),
        47 => Some("mm:ss.0"),
        48 => Some("##0.0E+0"),
        49 => Some("@"),
        _ => None,
    }
}

/// Maps ECMA-376 built-in `numFmtId` (`0..=58`) to locale-aware canonical SSF format strings.
///
/// Respects locale short date/datetime defaults (`vi-VN`: `dd/mm/yyyy`, `en-US`: `m/d/yyyy`,
/// `zh-CN`: `yyyy/m/d`) while preserving all CJK built-in date/time IDs (`27..=36`, `50..=58`).
pub const fn builtin_num_fmt_code_for_locale(
    num_fmt_id: u16,
    locale: LocaleId,
) -> Option<&'static str> {
    match num_fmt_id {
        14 => Some(match locale {
            LocaleId::EnUs | LocaleId::FilPh => "m/d/yyyy",
            _ => locale.short_date_format(),
        }),
        22 => Some(match locale {
            LocaleId::EnUs | LocaleId::FilPh => "m/d/yyyy h:mm",
            _ => locale.short_datetime_format(),
        }),
        _ => builtin_num_fmt_code(num_fmt_id),
    }
}

/// Formats an `f64` value using the default [`NumberCulture`] for `locale`.
pub fn format_excel_value_for_locale(
    val: f64,
    num_fmt_code: &str,
    locale: LocaleId,
    date1904: bool,
) -> FormattedText {
    let culture = locale.culture();
    format_excel_value(val, num_fmt_code, &culture, date1904)
}

/// Returns `true` if `(num_fmt_id, num_fmt_code)` represents a date or time format.
pub fn is_date_num_fmt(num_fmt_id: u16, num_fmt_code: Option<&str>) -> bool {
    if let Some(code) = num_fmt_code.map(str::trim).filter(|c| !c.is_empty()) {
        let sections = split_sections(code);
        if let Some(first) = sections.first() {
            let parsed = parse_section_tokens(first);
            return section_is_datetime(&parsed.tokens);
        }
    }
    matches!(num_fmt_id, 14..=22 | 27..=36 | 45..=47 | 50..=58)
}

/// Formats an `f64` value according to an Excel SSF format string (`num_fmt_code`),
/// localized separators (`culture`), and workbook date system (`date1904`), enforcing
/// [`MAX_SSF_OUTPUT_CHARS`] (`32,767`) across all branches.
pub fn format_excel_value(
    val: f64,
    num_fmt_code: &str,
    culture: &NumberCulture,
    date1904: bool,
) -> FormattedText {
    match try_format_excel_value_inner(
        val,
        num_fmt_code,
        culture,
        date1904,
        MAX_SSF_OUTPUT_CHARS,
        false,
    ) {
        Ok(ft) => ft,
        Err(failure) => FormattedText::with_color(failure.shown, failure.color_argb),
    }
}

/// Why a number cannot be formatted, as a cell shows it.
struct Unformattable {
    shown: &'static str,
    color_argb: Option<u32>,
}

impl Unformattable {
    fn too_long(color_argb: Option<u32>) -> Self {
        Self {
            shown: "#VALUE!",
            color_argb,
        }
    }

    /// A date before the first or after the last day of the date system.
    fn no_such_date(color_argb: Option<u32>) -> Self {
        Self {
            shown: "########",
            color_argb,
        }
    }
}

/// Maximum number of Unicode scalar characters produced by SSF formatting (Excel's 32,767 cell limit).
pub const MAX_SSF_OUTPUT_CHARS: usize = 32_767;

/// Formats a numeric value through an Excel SSF format string as `TEXT` does. Returns `None`, where
/// `TEXT` returns `#VALUE!`, if the output would exceed `max_chars` Unicode characters, if a date
/// format gets a number that is no date, or if a section mixes date parts with digit placeholders.
pub fn try_format_excel_value(
    val: f64,
    num_fmt_code: &str,
    culture: &NumberCulture,
    date1904: bool,
    max_chars: usize,
) -> Option<FormattedText> {
    try_format_excel_value_inner(val, num_fmt_code, culture, date1904, max_chars, true).ok()
}

fn try_format_excel_value_inner(
    val: f64,
    num_fmt_code: &str,
    culture: &NumberCulture,
    date1904: bool,
    max_chars: usize,
    reject_mixed_sections: bool,
) -> Result<FormattedText, Unformattable> {
    if !val.is_finite() {
        let s = if val.is_nan() { "#NUM!" } else { "#DIV/0!" };
        return if s.len() > max_chars {
            Err(Unformattable::too_long(None))
        } else {
            Ok(FormattedText::plain(s))
        };
    }

    let trimmed = num_fmt_code.trim();
    if trimmed.is_empty() || trimmed.eq_ignore_ascii_case("General") || trimmed == "@" {
        let s = format_general(val, culture);
        return if s.chars().count() > max_chars {
            Err(Unformattable::too_long(None))
        } else {
            Ok(FormattedText::plain(s))
        };
    }

    let mut sections = split_sections(num_fmt_code);
    if has_own_text_section(&sections) {
        // A number has nothing to do with the text section: `"No. "@` shows it as `General`.
        sections.pop();
        if sections.is_empty() {
            sections.push("General");
        }
    }
    let is_zero = excel_float_eq(val, 0.0);
    let clean_val = if is_zero { 0.0 } else { val };

    // Evaluate conditional sections `[>100]`, `[<0]` if present, otherwise use Excel's pos;neg;zero rules.
    let (chosen_raw, auto_minus, target_val) = select_numeric_section(&sections, clean_val);

    let parsed = parse_section_tokens(chosen_raw);
    if parsed.tokens.is_empty() {
        // Empty section (e.g. third section in `0;-0;;@`) intentionally hides the value!
        return Ok(FormattedText::with_color(String::new(), parsed.color_argb));
    }

    if is_general_tokens(&parsed.tokens) {
        let mut s = format_general(target_val, culture);
        if auto_minus && clean_val < 0.0 && s != "0" && !s.starts_with('-') {
            s.insert(0, '-');
        }
        return if s.chars().count() > max_chars {
            Err(Unformattable::too_long(parsed.color_argb))
        } else {
            Ok(FormattedText::with_color(s, parsed.color_argb))
        };
    }

    if reject_mixed_sections && parsed.mixes_date_and_digits {
        return Err(Unformattable::no_such_date(parsed.color_argb));
    }

    if section_is_datetime(&parsed.tokens) {
        // The 1900 system has no negative dates. The 1904 system formats the magnitude, with a
        // leading minus unless the section is the one for negative numbers.
        if clean_val < 0.0 && !date1904 {
            return Err(Unformattable::no_such_date(parsed.color_argb));
        }
        let Some(date) = SplitSerial::new(&parsed.tokens, clean_val.abs(), date1904) else {
            return Err(Unformattable::no_such_date(parsed.color_argb));
        };
        let negative = clean_val < 0.0 && auto_minus;
        let text = try_format_datetime_tokens(
            &parsed.tokens,
            &date,
            culture,
            parsed.locale,
            max_chars.saturating_sub(usize::from(negative)),
        )
        .ok_or(Unformattable::too_long(parsed.color_argb))?;
        let text = if negative { format!("-{text}") } else { text };
        return Ok(FormattedText::with_color(text, parsed.color_argb));
    }

    if parsed.tokens.iter().any(|t| matches!(t, SsfToken::General)) {
        let mut out = BoundedOut::with_capacity(32, max_chars);
        let written = parsed.tokens.iter().try_for_each(|tok| match tok {
            SsfToken::General => out.push_str(&format_general(target_val, culture)),
            other => out.push_literal_token(other),
        });
        written.ok_or(Unformattable::too_long(parsed.color_argb))?;
        let mut text = out.into_string();
        if auto_minus && clean_val < 0.0 {
            text.insert(0, '-');
        }
        return Ok(FormattedText::with_color(text, parsed.color_argb));
    }

    let text = try_format_numeric_tokens(
        &parsed.tokens,
        target_val,
        auto_minus && clean_val < 0.0,
        culture,
        max_chars,
    )
    .ok_or(Unformattable::too_long(parsed.color_argb))?;
    Ok(FormattedText::with_color(text, parsed.color_argb))
}

/// Formats a text cell through an Excel SSF format string, returning `None` if the output would
/// exceed `max_chars` Unicode characters (e.g., repeated `@` tokens).
pub fn try_format_excel_text(
    text: &str,
    num_fmt_code: &str,
    max_chars: usize,
) -> Option<FormattedText> {
    let trimmed = num_fmt_code.trim();
    if trimmed.is_empty() || trimmed.eq_ignore_ascii_case("General") || trimmed == "@" {
        return if text.chars().count() > max_chars {
            None
        } else {
            Some(FormattedText::plain(text))
        };
    }
    let sections = split_sections(num_fmt_code);
    let chosen_opt = if sections.len() >= 4 {
        Some(sections[3])
    } else if has_own_text_section(&sections) {
        sections.last().copied()
    } else {
        None
    };

    match chosen_opt {
        Some(sec) => {
            let parsed = parse_section_tokens(sec);
            if parsed.tokens.is_empty() {
                Some(FormattedText::with_color(String::new(), parsed.color_argb))
            } else {
                let rendered = try_render_text_tokens(&parsed.tokens, text, max_chars)?;
                Some(FormattedText::with_color(rendered, parsed.color_argb))
            }
        }
        None => {
            if text.chars().count() > max_chars {
                None
            } else {
                Some(FormattedText::plain(text))
            }
        }
    }
}

/// Formats a text cell through an Excel SSF format string (applying the 4th section in
/// `pos;neg;zero;text` or a single `@` section such as `[Blue]"Mã: "@`).
pub fn format_excel_text(text: &str, num_fmt_code: &str) -> FormattedText {
    try_format_excel_text(text, num_fmt_code, MAX_SSF_OUTPUT_CHARS)
        .unwrap_or_else(|| FormattedText::plain("#VALUE!"))
}

fn non_finite_text(val: f64) -> Option<String> {
    if val.is_finite() {
        None
    } else if val.is_nan() {
        Some("#NUM!".to_string())
    } else {
        Some("#DIV/0!".to_string())
    }
}

/// Formats a number as Excel's `General` format shows it in a cell and in `TEXT(n, "General")`:
/// up to 11 characters besides the sign (`0.333333333`, `1.23457E+11`), with `culture.decimal_sep`.
///
/// Use [`format_number_as_text`] for the text that `&` and the text functions make of a number.
pub fn format_general(val: f64, culture: &NumberCulture) -> String {
    non_finite_text(val).unwrap_or_else(|| general_display(val, culture.decimal_sep))
}

/// Converts a number to text as Excel does for `&`, `CONCAT`, `LEN` and the other text functions:
/// all 15 significant digits (`0.333333333333333`, `123456789012`), and scientific notation only
/// when decimal notation takes more than 20 characters (`1E+20`, `1.19209289550781E-07`).
pub fn format_number_as_text(val: f64, culture: &NumberCulture) -> String {
    non_finite_text(val).unwrap_or_else(|| number_as_text(val, culture.decimal_sep))
}

/// `true` when the last of fewer than four sections is the one for text because it has an `@`.
fn has_own_text_section(sections: &[&str]) -> bool {
    sections.len() < 4
        && sections.last().is_some_and(|last| {
            last.contains('@')
                && parse_section_tokens(last)
                    .tokens
                    .iter()
                    .any(|t| matches!(t, SsfToken::At))
        })
}

fn split_sections(code: &str) -> Vec<&str> {
    let mut out = Vec::with_capacity(4);
    let mut start = 0usize;
    let mut in_quotes = false;
    let mut in_brackets = false;
    let mut escaped = false;

    for (idx, ch) in code.char_indices() {
        if escaped {
            escaped = false;
            continue;
        }
        if in_quotes {
            if ch == '"' {
                in_quotes = false;
            }
            continue;
        }
        if in_brackets {
            if ch == ']' {
                in_brackets = false;
            }
            continue;
        }
        match ch {
            '\\' | '_' | '*' => escaped = true,
            '"' => in_quotes = true,
            '[' => in_brackets = true,
            ';' => {
                out.push(&code[start..idx]);
                start = idx + 1;
            }
            _ => {}
        }
    }
    out.push(&code[start..]);
    out
}

#[derive(Clone, Copy, PartialEq, Debug)]
enum SectionCond {
    Lt(f64),
    Le(f64),
    Gt(f64),
    Ge(f64),
    Eq(f64),
    Ne(f64),
}

impl SectionCond {
    fn matches(self, val: f64) -> bool {
        match self {
            Self::Lt(x) => !excel_float_eq(val, x) && val < x,
            Self::Le(x) => excel_float_eq(val, x) || val < x,
            Self::Gt(x) => !excel_float_eq(val, x) && val > x,
            Self::Ge(x) => excel_float_eq(val, x) || val > x,
            Self::Eq(x) => excel_float_eq(val, x),
            Self::Ne(x) => !excel_float_eq(val, x),
        }
    }

    /// Returns `true` when this condition exclusively targets negative (or non-positive) numbers,
    /// meaning the section syntax itself formats negative values (like `[<0][Red](#,##0)`).
    fn is_negative_only(self) -> bool {
        match self {
            Self::Lt(x) | Self::Le(x) | Self::Eq(x) => x <= 0.0,
            Self::Gt(_) | Self::Ge(_) | Self::Ne(_) => false,
        }
    }
}

fn conds_cover_non_negative(conds: &[Option<SectionCond>]) -> bool {
    let covers_zero = conds.iter().flatten().any(|c| c.matches(0.0));
    let covers_all_pos = conds.iter().flatten().any(|c| match *c {
        SectionCond::Ge(x) | SectionCond::Gt(x) | SectionCond::Ne(x) => x <= 0.0,
        _ => false,
    });
    covers_zero && covers_all_pos
}

fn extract_section_condition(section: &str) -> Option<SectionCond> {
    let mut in_quotes = false;
    let mut escaped = false;
    let mut iter = section.char_indices();
    while let Some((i, ch)) = iter.next() {
        if escaped {
            escaped = false;
            continue;
        }
        match ch {
            '\\' | '_' | '*' if !in_quotes => {
                escaped = true;
            }
            '"' => {
                in_quotes = !in_quotes;
            }
            '[' if !in_quotes => {
                let after_open = i + 1;
                if let Some(end_rel) = section[after_open..].find(']') {
                    let inner = section[after_open..after_open + end_rel].trim();
                    if let Some(cond) = parse_cond_expr(inner) {
                        return Some(cond);
                    }
                    let skip_until = after_open + end_rel + 1;
                    while let Some((next_idx, _)) = iter.clone().next() {
                        if next_idx < skip_until {
                            iter.next();
                        } else {
                            break;
                        }
                    }
                } else {
                    break;
                }
            }
            _ => {}
        }
    }
    None
}

fn parse_cond_expr(inner: &str) -> Option<SectionCond> {
    if let Some(rest) = inner.strip_prefix(">=") {
        Some(SectionCond::Ge(rest.trim().parse().ok()?))
    } else if let Some(rest) = inner.strip_prefix("<=") {
        Some(SectionCond::Le(rest.trim().parse().ok()?))
    } else if let Some(rest) = inner.strip_prefix("<>") {
        Some(SectionCond::Ne(rest.trim().parse().ok()?))
    } else if let Some(rest) = inner.strip_prefix('>') {
        Some(SectionCond::Gt(rest.trim().parse().ok()?))
    } else if let Some(rest) = inner.strip_prefix('<') {
        Some(SectionCond::Lt(rest.trim().parse().ok()?))
    } else if let Some(rest) = inner.strip_prefix('=') {
        Some(SectionCond::Eq(rest.trim().parse().ok()?))
    } else {
        None
    }
}

/// Returns `(chosen_section_str, auto_prepend_minus, magnitude_or_signed_value)`.
fn select_numeric_section<'a>(sections: &[&'a str], val: f64) -> (&'a str, bool, f64) {
    let num_secs = &sections[..sections.len().min(3)];
    let conds: Vec<Option<SectionCond>> = num_secs
        .iter()
        .map(|s| extract_section_condition(s))
        .collect();

    if conds.iter().any(Option::is_some) {
        for (sec, cond_opt) in num_secs.iter().zip(conds.iter()) {
            if let Some(cond) = cond_opt {
                if cond.matches(val) {
                    let auto_minus = val < 0.0 && !cond.is_negative_only();
                    return (sec, auto_minus, val.abs());
                }
            }
        }
        // First unconditional section acts as the explicit "else" fallback.
        for (sec, cond_opt) in num_secs.iter().zip(conds.iter()) {
            if cond_opt.is_none() {
                let neg_only_fallback = conds_cover_non_negative(&conds);
                let auto_minus = val < 0.0 && !neg_only_fallback;
                return (sec, auto_minus, val.abs());
            }
        }
        // All present sections carried explicit conditions and none matched -> fallback to General!
        return ("General", val < 0.0, val.abs());
    }

    match num_secs.len() {
        0 => ("General", val < 0.0, val.abs()),
        1 => (num_secs[0], val < 0.0, val.abs()),
        2 => {
            if val < 0.0 {
                // Section 1 explicitly formats negative numbers, so do NOT auto-prepend '-'!
                (num_secs[1], false, val.abs())
            } else {
                (num_secs[0], false, val.abs())
            }
        }
        _ => {
            if val > 0.0 {
                (num_secs[0], false, val)
            } else if val < 0.0 {
                (num_secs[1], false, val.abs())
            } else {
                (num_secs[2], false, 0.0)
            }
        }
    }
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub(crate) enum SsfToken {
    Literal(String),
    QuotedLiteral(String),
    Slash,
    General,
    Placeholder(char), // '0', '#', '?'
    DecimalPoint,
    Comma,
    Percent,
    Exponent { upper: bool, always_sign: bool },
    At,
    Year(String),
    MonthOrMinute(String),
    MonthResolved(usize),
    MinuteResolved(usize),
    Day(String),
    CjkWeekday(String),
    Hour(String),
    Second(String),
    ElapsedHours(usize),
    ElapsedMinutes(usize),
    ElapsedSeconds(usize),
    AmPm {
        raw: String,
        upper: bool,
        short: bool,
    },
}

struct ParsedSection {
    color_argb: Option<u32>,
    locale: Option<LocaleId>,
    tokens: Vec<SsfToken>,
    /// Date parts next to digit placeholders (`mm###`), which Excel does not accept as a format.
    mixes_date_and_digits: bool,
}

fn parse_excel_lcid(loc: &str) -> Option<LocaleId> {
    let trimmed = loc.trim();
    if trimmed.is_empty() {
        return None;
    }
    if let Ok(raw) = u32::from_str_radix(trimmed, 16) {
        return LocaleId::from_lcid((raw & 0xFFFF) as u16);
    }
    LocaleId::from_locale_tag(trimmed)
}

/// Standard ECMA-376 Part 1 §18.8.27 64-entry indexed color table (`0xAARRGGBB`).
///
/// Entries `0..=7` duplicate the 8 legacy EGA colors; entries `8..=63` are the 56 indexed
/// workbook palette colors referenced by `[Color1]` through `[Color56]` in number formats.
pub const STANDARD_INDEXED_COLORS: [u32; 64] = [
    0xFF00_0000, 0xFFFF_FFFF, 0xFFFF_0000, 0xFF00_FF00, 0xFF00_00FF, 0xFFFF_FF00, 0xFFFF_00FF,
    0xFF00_FFFF, 0xFF00_0000, 0xFFFF_FFFF, 0xFFFF_0000, 0xFF00_FF00, 0xFF00_00FF, 0xFFFF_FF00,
    0xFFFF_00FF, 0xFF00_FFFF, 0xFF80_0000, 0xFF00_8000, 0xFF00_0080, 0xFF80_8000, 0xFF80_0080,
    0xFF00_8080, 0xFFC0_C0C0, 0xFF80_8080, 0xFF99_99FF, 0xFF99_3366, 0xFFFF_FFCC, 0xFFCC_FFFF,
    0xFF66_0066, 0xFFFF_8080, 0xFF00_66CC, 0xFFCC_CCFF, 0xFF00_0080, 0xFFFF_00FF, 0xFFFF_FF00,
    0xFF00_FFFF, 0xFF80_0080, 0xFF80_0000, 0xFF00_8080, 0xFF00_00FF, 0xFF00_CCFF, 0xFFCC_FFFF,
    0xFFCC_FFCC, 0xFFFF_FF99, 0xFF99_CCFF, 0xFFFF_99CC, 0xFFCC_99FF, 0xFFFF_CC99, 0xFF33_66FF,
    0xFF33_CCCC, 0xFF99_CC00, 0xFFFF_CC00, 0xFFFF_9900, 0xFFFF_6600, 0xFF66_6699, 0xFF96_9696,
    0xFF00_3366, 0xFF33_9966, 0xFF00_3300, 0xFF33_3300, 0xFF99_3300, 0xFF99_3366, 0xFF33_3399,
    0xFF33_3333,
];

fn parse_named_color(inner: &str) -> Option<u32> {
    let t = inner.trim();
    if t.eq_ignore_ascii_case("Black") {
        Some(0xFF00_0000)
    } else if t.eq_ignore_ascii_case("White") {
        Some(0xFFFF_FFFF)
    } else if t.eq_ignore_ascii_case("Red") {
        Some(0xFFFF_0000)
    } else if t.eq_ignore_ascii_case("Green") {
        Some(0xFF00_8000)
    } else if t.eq_ignore_ascii_case("Blue") {
        Some(0xFF00_00FF)
    } else if t.eq_ignore_ascii_case("Yellow") {
        Some(0xFFFF_FF00)
    } else if t.eq_ignore_ascii_case("Magenta") {
        Some(0xFFFF_00FF)
    } else if t.eq_ignore_ascii_case("Cyan") {
        Some(0xFF00_FFFF)
    } else if t
        .as_bytes()
        .get(..5)
        .is_some_and(|head| head.eq_ignore_ascii_case(b"Color"))
        && t.len() > 5
    {
        let idx: u8 = t[5..].trim().parse().ok()?;
        if (1..=56).contains(&idx) {
            Some(STANDARD_INDEXED_COLORS[7 + usize::from(idx)])
        } else {
            None
        }
    } else {
        None
    }
}

fn push_literal_char(tokens: &mut Vec<SsfToken>, ch: char) {
    if let Some(SsfToken::Literal(ref mut s)) = tokens.last_mut() {
        s.push(ch);
    } else {
        tokens.push(SsfToken::Literal(ch.to_string()));
    }
}

fn push_literal_str(tokens: &mut Vec<SsfToken>, text: &str) {
    if text.is_empty() {
        return;
    }
    if let Some(SsfToken::Literal(ref mut s)) = tokens.last_mut() {
        s.push_str(text);
    } else {
        tokens.push(SsfToken::Literal(text.to_string()));
    }
}

fn push_quoted_literal_char(tokens: &mut Vec<SsfToken>, ch: char) {
    if let Some(SsfToken::QuotedLiteral(ref mut s)) = tokens.last_mut() {
        s.push(ch);
    } else {
        tokens.push(SsfToken::QuotedLiteral(ch.to_string()));
    }
}

fn push_quoted_literal_str(tokens: &mut Vec<SsfToken>, text: &str) {
    if text.is_empty() {
        return;
    }
    if let Some(SsfToken::QuotedLiteral(ref mut s)) = tokens.last_mut() {
        s.push_str(text);
    } else {
        tokens.push(SsfToken::QuotedLiteral(text.to_string()));
    }
}

fn parse_section_tokens(section: &str) -> ParsedSection {
    let mut color_argb = None;
    let mut locale = None;
    let mut tokens: Vec<SsfToken> = Vec::new();
    let chars: Vec<char> = section.chars().collect();
    let mut i = 0usize;

    while i < chars.len() {
        let ch = chars[i];
        match ch {
            '"' => {
                i += 1;
                while i < chars.len() && chars[i] != '"' {
                    push_quoted_literal_char(&mut tokens, chars[i]);
                    i += 1;
                }
                if i < chars.len() {
                    i += 1;
                }
            }
            '\\' => {
                i += 1;
                if i < chars.len() {
                    push_quoted_literal_char(&mut tokens, chars[i]);
                    i += 1;
                }
            }
            '_' => {
                // `_x` pads by the width of character `x` in Excel accounting formats (`_)` -> `' '`).
                i += 1;
                if i < chars.len() {
                    push_quoted_literal_char(&mut tokens, ' ');
                    i += 1;
                }
            }
            '*' => {
                // `*x` repeats `x` to fill column width; omit fill char in plain string output.
                i += 2.min(chars.len() - i);
            }
            '[' => {
                let start = i + 1;
                let mut end = start;
                while end < chars.len() && chars[end] != ']' {
                    end += 1;
                }
                let inner: String = chars[start..end].iter().collect();
                let inner_trim = inner.trim();
                if let Some(c) = parse_named_color(inner_trim) {
                    color_argb = Some(c);
                } else if let Some(rest) = inner_trim.strip_prefix('$') {
                    // `[$₫-42a]`, `[$-409]`, `[$-804]`, `[$¥-804]`: currency sits before `'-'`, LCID after.
                    let (sym, lcid_part) = match rest.split_once('-') {
                        Some((currency, loc)) => (currency, Some(loc)),
                        None => (rest, None),
                    };
                    push_quoted_literal_str(&mut tokens, sym);
                    if let Some(loc_str) = lcid_part {
                        if let Some(parsed_loc) = parse_excel_lcid(loc_str) {
                            locale = Some(parsed_loc);
                        }
                    }
                } else if !inner_trim.is_empty()
                    && inner_trim.chars().all(|c| matches!(c, 'h' | 'H'))
                {
                    tokens.push(SsfToken::ElapsedHours(inner_trim.len()));
                } else if !inner_trim.is_empty()
                    && inner_trim.chars().all(|c| matches!(c, 'm' | 'M'))
                {
                    tokens.push(SsfToken::ElapsedMinutes(inner_trim.len()));
                } else if !inner_trim.is_empty()
                    && inner_trim.chars().all(|c| matches!(c, 's' | 'S'))
                {
                    tokens.push(SsfToken::ElapsedSeconds(inner_trim.len()));
                } else {
                    // Condition `[>=1000]` or locale metadata -> stripped from display tokens.
                }
                i = (end + 1).min(chars.len());
            }
            'G' | 'g' if matches_word_ci(&chars[i..], "general") => {
                tokens.push(SsfToken::General);
                i += 7;
            }
            'A' | 'a' if matches_word_ci(&chars[i..], "am/pm") => {
                let raw: String = chars[i..i + 5].iter().collect();
                tokens.push(SsfToken::AmPm {
                    raw,
                    upper: chars[i].is_ascii_uppercase(),
                    short: false,
                });
                i += 5;
            }
            'A' | 'a' if matches_word_ci(&chars[i..], "a/p") => {
                let raw: String = chars[i..i + 3].iter().collect();
                tokens.push(SsfToken::AmPm {
                    raw,
                    upper: chars[i].is_ascii_uppercase(),
                    short: true,
                });
                i += 3;
            }
            'A' | 'a' if count_run(&chars[i..], 'a', 'A') >= 3 => {
                let n = count_run(&chars[i..], 'a', 'A');
                let raw: String = chars[i..i + n].iter().collect();
                tokens.push(SsfToken::CjkWeekday(raw));
                i += n;
            }
            'E' | 'e' if i + 1 < chars.len() && matches!(chars[i + 1], '+' | '-') => {
                tokens.push(SsfToken::Exponent {
                    upper: ch == 'E',
                    always_sign: chars[i + 1] == '+',
                });
                i += 2;
            }
            '0' | '#' | '?' => {
                tokens.push(SsfToken::Placeholder(ch));
                i += 1;
            }
            '.' => {
                tokens.push(SsfToken::DecimalPoint);
                i += 1;
            }
            ',' => {
                tokens.push(SsfToken::Comma);
                i += 1;
            }
            '%' => {
                tokens.push(SsfToken::Percent);
                i += 1;
            }
            '@' => {
                tokens.push(SsfToken::At);
                i += 1;
            }
            '/' => {
                tokens.push(SsfToken::Slash);
                i += 1;
            }
            'y' | 'Y' => {
                let n = count_run(&chars[i..], 'y', 'Y');
                let raw: String = chars[i..i + n].iter().collect();
                tokens.push(SsfToken::Year(raw));
                i += n;
            }
            'm' | 'M' => {
                let n = count_run(&chars[i..], 'm', 'M');
                let raw: String = chars[i..i + n].iter().collect();
                tokens.push(SsfToken::MonthOrMinute(raw));
                i += n;
            }
            'd' | 'D' => {
                let n = count_run(&chars[i..], 'd', 'D');
                let raw: String = chars[i..i + n].iter().collect();
                tokens.push(SsfToken::Day(raw));
                i += n;
            }
            'h' | 'H' => {
                let n = count_run(&chars[i..], 'h', 'H');
                let raw: String = chars[i..i + n].iter().collect();
                tokens.push(SsfToken::Hour(raw));
                i += n;
            }
            's' | 'S' => {
                let n = count_run(&chars[i..], 's', 'S');
                let raw: String = chars[i..i + n].iter().collect();
                tokens.push(SsfToken::Second(raw));
                i += n;
            }
            other => {
                push_literal_char(&mut tokens, other);
                i += 1;
            }
        }
    }

    let mut mixes_date_and_digits = false;
    if section_is_datetime(&tokens) {
        resolve_month_vs_minute(&mut tokens);
        resolve_elapsed_units(&mut tokens);
    } else {
        mixes_date_and_digits = tokens.iter().any(is_date_part)
            && tokens.iter().any(|t| matches!(t, SsfToken::Placeholder(_)));
        demote_datetime_tokens_to_literals(&mut tokens);
    }

    ParsedSection {
        color_argb,
        locale,
        tokens,
        mixes_date_and_digits,
    }
}

/// Next to `[h]`, a plain `h` counts elapsed hours too; the same goes for minutes and seconds.
fn resolve_elapsed_units(tokens: &mut [SsfToken]) {
    let has = |tokens: &[SsfToken], wanted: fn(&SsfToken) -> bool| tokens.iter().any(wanted);
    let hours = has(tokens, |t| matches!(t, SsfToken::ElapsedHours(_)));
    let minutes = has(tokens, |t| matches!(t, SsfToken::ElapsedMinutes(_)));
    let seconds = has(tokens, |t| matches!(t, SsfToken::ElapsedSeconds(_)));
    for tok in tokens {
        *tok = match tok {
            SsfToken::Hour(raw) if hours => SsfToken::ElapsedHours(raw.len()),
            SsfToken::MinuteResolved(n) if minutes => SsfToken::ElapsedMinutes(*n),
            SsfToken::Second(raw) if seconds => SsfToken::ElapsedSeconds(raw.len()),
            _ => continue,
        };
    }
}

fn demote_datetime_tokens_to_literals(tokens: &mut Vec<SsfToken>) {
    let old = std::mem::take(tokens);
    for tok in old {
        match tok {
            SsfToken::Year(raw)
            | SsfToken::MonthOrMinute(raw)
            | SsfToken::Day(raw)
            | SsfToken::CjkWeekday(raw)
            | SsfToken::Hour(raw)
            | SsfToken::Second(raw)
            | SsfToken::AmPm { raw, .. } => push_literal_str(tokens, &raw),
            SsfToken::Literal(raw) => push_literal_str(tokens, &raw),
            other => tokens.push(other),
        }
    }
}

fn matches_word_ci(slice: &[char], target_lower: &str) -> bool {
    if slice.len() < target_lower.len() {
        return false;
    }
    slice
        .iter()
        .zip(target_lower.chars())
        .all(|(&c, t)| c.to_ascii_lowercase() == t)
}

fn count_run(slice: &[char], lo: char, hi: char) -> usize {
    slice.iter().take_while(|&&c| c == lo || c == hi).count()
}

fn is_subsecond_zero(tokens: &[SsfToken], idx: usize) -> bool {
    let mut start = idx;
    while start > 0 && matches!(tokens[start - 1], SsfToken::Placeholder('0')) {
        start -= 1;
    }
    start >= 2
        && matches!(tokens[start - 1], SsfToken::DecimalPoint)
        && matches!(
            tokens[start - 2],
            SsfToken::Second(_) | SsfToken::ElapsedSeconds(_)
        )
}

fn is_date_part(tok: &SsfToken) -> bool {
    matches!(
        tok,
        SsfToken::Year(_)
            | SsfToken::MonthOrMinute(_)
            | SsfToken::MonthResolved(_)
            | SsfToken::MinuteResolved(_)
            | SsfToken::Day(_)
            | SsfToken::CjkWeekday(_)
            | SsfToken::Hour(_)
            | SsfToken::Second(_)
            | SsfToken::ElapsedHours(_)
            | SsfToken::ElapsedMinutes(_)
            | SsfToken::ElapsedSeconds(_)
            | SsfToken::AmPm { .. }
    )
}

fn section_is_datetime(tokens: &[SsfToken]) -> bool {
    let has_dt = tokens.iter().any(is_date_part);
    let forbidden = tokens.iter().enumerate().any(|(idx, t)| match t {
        SsfToken::At
        | SsfToken::General
        | SsfToken::Exponent { .. }
        | SsfToken::Placeholder('#')
        | SsfToken::Placeholder('?') => true,
        SsfToken::Placeholder('0') => !is_subsecond_zero(tokens, idx),
        _ => false,
    });
    has_dt && !forbidden
}

/// ECMA-376 Excel rule: `m` or `mm` (1–2 chars) is **minute** if and only if the immediately
/// preceding date/time unit is `h` / `[h]` or `s` / `[s]`, or the following one is `s` / `[s]`;
/// otherwise (or if `mmm` / `mmmm`) it is **month**.
fn resolve_month_vs_minute(tokens: &mut [SsfToken]) {
    for idx in 0..tokens.len() {
        let n = match &tokens[idx] {
            SsfToken::MonthOrMinute(raw) => raw.len(),
            _ => continue,
        };
        if n >= 3 {
            tokens[idx] = SsfToken::MonthResolved(n);
            continue;
        }
        let prev_is_time = tokens[..idx]
            .iter()
            .rev()
            .find_map(|t| match t {
                SsfToken::Hour(_)
                | SsfToken::ElapsedHours(_)
                | SsfToken::Second(_)
                | SsfToken::ElapsedSeconds(_) => Some(true),
                SsfToken::Year(_)
                | SsfToken::Day(_)
                | SsfToken::ElapsedMinutes(_)
                | SsfToken::MonthResolved(_)
                | SsfToken::MinuteResolved(_)
                | SsfToken::MonthOrMinute(_) => Some(false),
                _ => None,
            })
            .unwrap_or(false);

        let next_is_second = tokens[idx + 1..]
            .iter()
            .find_map(|t| match t {
                SsfToken::Second(_) | SsfToken::ElapsedSeconds(_) => Some(true),
                SsfToken::Year(_)
                | SsfToken::Day(_)
                | SsfToken::CjkWeekday(_)
                | SsfToken::Hour(_)
                | SsfToken::ElapsedHours(_)
                | SsfToken::ElapsedMinutes(_)
                | SsfToken::MonthOrMinute(_) => Some(false),
                _ => None,
            })
            .unwrap_or(false);

        tokens[idx] = if prev_is_time || next_is_second {
            SsfToken::MinuteResolved(n)
        } else {
            SsfToken::MonthResolved(n)
        };
    }
}

fn is_general_tokens(tokens: &[SsfToken]) -> bool {
    tokens.len() == 1 && matches!(tokens[0], SsfToken::General)
}

fn try_render_text_tokens(tokens: &[SsfToken], text: &str, max_chars: usize) -> Option<String> {
    let text_chars = text.chars().count();
    let mut out = String::new();
    let mut total_chars: usize = 0;
    for tok in tokens {
        match tok {
            SsfToken::Literal(s) | SsfToken::QuotedLiteral(s) => {
                let add = s.chars().count();
                total_chars = total_chars.checked_add(add)?;
                if total_chars > max_chars {
                    return None;
                }
                out.push_str(s);
            }
            SsfToken::Slash => {
                total_chars = total_chars.checked_add(1)?;
                if total_chars > max_chars {
                    return None;
                }
                out.push('/');
            }
            SsfToken::At => {
                total_chars = total_chars.checked_add(text_chars)?;
                if total_chars > max_chars {
                    return None;
                }
                out.push_str(text);
            }
            SsfToken::Percent => {
                total_chars = total_chars.checked_add(1)?;
                if total_chars > max_chars {
                    return None;
                }
                out.push('%');
            }
            SsfToken::DecimalPoint => {
                total_chars = total_chars.checked_add(1)?;
                if total_chars > max_chars {
                    return None;
                }
                out.push('.');
            }
            SsfToken::Comma => {
                total_chars = total_chars.checked_add(1)?;
                if total_chars > max_chars {
                    return None;
                }
                out.push(',');
            }
            _ => {}
        }
    }
    Some(out)
}

const MONTH_ABBR_EN: [&str; 12] = [
    "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
];

const MONTH_FULL_EN: [&str; 12] = [
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
];

const WEEKDAY_ABBR_EN: [&str; 7] = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];

const WEEKDAY_FULL_EN: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];

const MONTH_ABBR_ZH: [&str; 12] = [
    "1月", "2月", "3月", "4月", "5月", "6月", "7月", "8月", "9月", "10月", "11月", "12月",
];

const MONTH_FULL_ZH: [&str; 12] = [
    "一月",
    "二月",
    "三月",
    "四月",
    "五月",
    "六月",
    "七月",
    "八月",
    "九月",
    "十月",
    "十一月",
    "十二月",
];

const WEEKDAY_ABBR_ZH: [&str; 7] = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"];

const WEEKDAY_FULL_ZH: [&str; 7] = [
    "星期日",
    "星期一",
    "星期二",
    "星期三",
    "星期四",
    "星期五",
    "星期六",
];

fn max_subsecond_zeros(tokens: &[SsfToken]) -> usize {
    let mut max_zeros = 0usize;
    for idx in 1..tokens.len() {
        if matches!(tokens[idx], SsfToken::DecimalPoint)
            && matches!(
                tokens[idx - 1],
                SsfToken::Second(_) | SsfToken::ElapsedSeconds(_)
            )
        {
            let mut zeros = 0usize;
            while idx + 1 + zeros < tokens.len()
                && matches!(tokens[idx + 1 + zeros], SsfToken::Placeholder('0'))
            {
                zeros += 1;
            }
            if zeros > max_zeros {
                max_zeros = zeros;
            }
        }
    }
    max_zeros
}

pub(crate) struct BoundedOut {
    buf: String,
    chars: usize,
    max_chars: usize,
}

impl BoundedOut {
    pub(crate) fn with_capacity(cap: usize, max_chars: usize) -> Self {
        Self {
            buf: String::with_capacity(cap.min(max_chars).min(4096)),
            chars: 0,
            max_chars,
        }
    }

    #[inline]
    pub(crate) fn push_char(&mut self, ch: char) -> Option<()> {
        if self.chars >= self.max_chars {
            return None;
        }
        self.buf.push(ch);
        self.chars += 1;
        Some(())
    }

    #[inline]
    pub(crate) fn push_str(&mut self, s: &str) -> Option<()> {
        let add = s.chars().count();
        if self.chars.saturating_add(add) > self.max_chars {
            return None;
        }
        self.buf.push_str(s);
        self.chars += add;
        Some(())
    }

    pub(crate) fn push_repeated(&mut self, ch: char, count: usize) -> Option<()> {
        if self.chars.saturating_add(count) > self.max_chars {
            return None;
        }
        for _ in 0..count {
            self.buf.push(ch);
        }
        self.chars += count;
        Some(())
    }

    /// Writes `tok` when it shows as itself in a numeric section.
    pub(crate) fn push_literal_token(&mut self, tok: &SsfToken) -> Option<()> {
        match tok {
            SsfToken::Literal(s) | SsfToken::QuotedLiteral(s) => self.push_str(s),
            SsfToken::Slash => self.push_char('/'),
            SsfToken::Percent => self.push_char('%'),
            _ => Some(()),
        }
    }

    pub(crate) fn push_literal_tokens(&mut self, slice: &[SsfToken]) -> Option<()> {
        slice.iter().try_for_each(|tok| self.push_literal_token(tok))
    }

    pub(crate) fn into_string(self) -> String {
        self.buf
    }
}

/// A date serial split into the calendar and clock fields that a date section shows.
struct SplitSerial {
    year: i32,
    month: u32,
    day: u32,
    weekday_sun0: usize,
    hour24: u32,
    minute: u32,
    second: u32,
    /// Fraction of the second in units of `10^-subsecond_digits`.
    subsecond: u64,
    subsecond_digits: u32,
    elapsed_seconds: i64,
}

impl SplitSerial {
    /// `None` when `serial` is not in the date system.
    fn new(tokens: &[SsfToken], serial: f64, date1904: bool) -> Option<Self> {
        if !serial.is_finite() || serial < 0.0 || serial >= max_serial_exclusive(date1904) {
            return None;
        }

        // Round total seconds at `10^(-prec)` BEFORE splitting day/hour/minute/second/subsecond
        // so `1.6s` on `hh:mm:ss.000` formats as `00:00:01,600` (not `00:00:02,600`) and
        // `59.9996s` rolls cleanly into `00:01:00,000`.
        let subsecond_digits = max_subsecond_zeros(tokens).min(9) as u32;
        let scale = 10_i128.pow(subsecond_digits);
        let ticks_per_day = 86_400_i128 * scale;

        let mut day_serial = serial.floor() as i64;
        let frac = serial - (day_serial as f64);
        let mut day_ticks = (frac * (ticks_per_day as f64)).round() as i128;
        if day_ticks >= ticks_per_day {
            day_serial += 1;
            day_ticks -= ticks_per_day;
        }

        let (year, month, day, weekday_sun0) = serial_day_to_ymd_and_weekday(day_serial, date1904)?;
        let seconds_in_day = (day_ticks / scale) as u32;
        let elapsed_ticks = (day_serial as i128) * ticks_per_day + day_ticks;
        Some(Self {
            year,
            month,
            day,
            weekday_sun0,
            hour24: seconds_in_day / 3600,
            minute: (seconds_in_day % 3600) / 60,
            second: seconds_in_day % 60,
            subsecond: (day_ticks % scale) as u64,
            subsecond_digits,
            elapsed_seconds: (elapsed_ticks / scale) as i64,
        })
    }
}

fn try_format_datetime_tokens(
    tokens: &[SsfToken],
    date: &SplitSerial,
    culture: &NumberCulture,
    section_locale: Option<LocaleId>,
    max_chars: usize,
) -> Option<String> {
    let is_zh = matches!(section_locale.unwrap_or(culture.locale), LocaleId::ZhCn);
    let &SplitSerial {
        year,
        month,
        day,
        weekday_sun0,
        hour24,
        minute,
        second,
        subsecond,
        subsecond_digits,
        elapsed_seconds,
    } = date;
    let has_ampm = tokens.iter().any(|t| matches!(t, SsfToken::AmPm { .. }));

    let mut out = BoundedOut::with_capacity(24, max_chars);
    let mut idx = 0usize;
    while idx < tokens.len() {
        match &tokens[idx] {
            SsfToken::Literal(s) | SsfToken::QuotedLiteral(s) => out.push_str(s)?,
            SsfToken::Slash => out.push_char('/')?,
            SsfToken::Comma => out.push_char(',')?,
            SsfToken::Percent => out.push_char('%')?,
            SsfToken::DecimalPoint => {
                // Fractional seconds pattern `ss.000`
                let prev_is_sec = idx > 0
                    && matches!(
                        tokens[idx - 1],
                        SsfToken::Second(_) | SsfToken::ElapsedSeconds(_)
                    );
                if prev_is_sec {
                    let mut zeros = 0usize;
                    while idx + 1 + zeros < tokens.len()
                        && matches!(tokens[idx + 1 + zeros], SsfToken::Placeholder('0'))
                    {
                        zeros += 1;
                    }
                    if zeros > 0 {
                        if zeros > max_chars {
                            return None;
                        }
                        let eff_zeros = zeros.min(9) as u32;
                        let divisor = 10u64.pow(subsecond_digits - eff_zeros);
                        let frac_digits = subsecond / divisor;
                        out.push_char(culture.decimal_sep)?;
                        out.push_str(&format!(
                            "{:0width$}",
                            frac_digits,
                            width = eff_zeros as usize
                        ))?;
                        out.push_repeated('0', zeros.saturating_sub(9))?;
                        idx += 1 + zeros;
                        continue;
                    }
                }
                out.push_char('.')?;
            }
            SsfToken::Year(raw) => {
                if raw.len() <= 2 {
                    out.push_str(&format!("{:02}", year.rem_euclid(100)))?;
                } else {
                    out.push_str(&format!("{:04}", year))?;
                }
            }
            SsfToken::MonthResolved(n) => match *n {
                1 => out.push_str(&month.to_string())?,
                2 => out.push_str(&format!("{:02}", month))?,
                3 => {
                    let names = if is_zh { &MONTH_ABBR_ZH } else { &MONTH_ABBR_EN };
                    if let Some(name) = names.get(month.saturating_sub(1) as usize) {
                        out.push_str(name)?;
                    }
                }
                5 if !is_zh => {
                    let initial = MONTH_FULL_EN
                        .get(month.saturating_sub(1) as usize)
                        .and_then(|name| name.chars().next());
                    if let Some(initial) = initial {
                        out.push_char(initial)?;
                    }
                }
                _ => {
                    let names = if is_zh { &MONTH_FULL_ZH } else { &MONTH_FULL_EN };
                    if let Some(name) = names.get(month.saturating_sub(1) as usize) {
                        out.push_str(name)?;
                    }
                }
            },
            SsfToken::MinuteResolved(n) => {
                if *n == 1 {
                    out.push_str(&minute.to_string())?;
                } else {
                    out.push_str(&format!("{:02}", minute))?;
                }
            }
            SsfToken::Day(raw) => match raw.len() {
                1 => out.push_str(&day.to_string())?,
                2 => out.push_str(&format!("{:02}", day))?,
                3 => out.push_str(if is_zh {
                    WEEKDAY_ABBR_ZH[weekday_sun0]
                } else {
                    WEEKDAY_ABBR_EN[weekday_sun0]
                })?,
                _ => out.push_str(if is_zh {
                    WEEKDAY_FULL_ZH[weekday_sun0]
                } else {
                    WEEKDAY_FULL_EN[weekday_sun0]
                })?,
            },
            SsfToken::CjkWeekday(raw) => {
                if raw.len() <= 3 {
                    out.push_str(if is_zh {
                        WEEKDAY_ABBR_ZH[weekday_sun0]
                    } else {
                        WEEKDAY_ABBR_EN[weekday_sun0]
                    })?;
                } else {
                    out.push_str(if is_zh {
                        WEEKDAY_FULL_ZH[weekday_sun0]
                    } else {
                        WEEKDAY_FULL_EN[weekday_sun0]
                    })?;
                }
            }
            SsfToken::Hour(raw) => {
                let h = if has_ampm {
                    match hour24 % 12 {
                        0 => 12,
                        rem => rem,
                    }
                } else {
                    hour24
                };
                if raw.len() == 1 {
                    out.push_str(&h.to_string())?;
                } else {
                    out.push_str(&format!("{:02}", h))?;
                }
            }
            SsfToken::Second(raw) => {
                if raw.len() == 1 {
                    out.push_str(&second.to_string())?;
                } else {
                    out.push_str(&format!("{:02}", second))?;
                }
            }
            SsfToken::ElapsedHours(n) => {
                if *n > max_chars {
                    return None;
                }
                let eh = elapsed_seconds / 3600;
                out.push_str(&format!("{:0width$}", eh, width = *n))?;
            }
            SsfToken::ElapsedMinutes(n) => {
                if *n > max_chars {
                    return None;
                }
                let em = elapsed_seconds / 60;
                out.push_str(&format!("{:0width$}", em, width = *n))?;
            }
            SsfToken::ElapsedSeconds(n) => {
                if *n > max_chars {
                    return None;
                }
                out.push_str(&format!("{:0width$}", elapsed_seconds, width = *n))?;
            }
            SsfToken::AmPm { upper, short, .. } => {
                let is_pm = hour24 >= 12;
                let label = if is_zh {
                    if is_pm { "下午" } else { "上午" }
                } else {
                    // `am/pm` shows in capitals too; only `a/p` keeps its case.
                    match (*upper, *short, is_pm) {
                        (_, false, false) => "AM",
                        (_, false, true) => "PM",
                        (true, true, false) => "A",
                        (true, true, true) => "P",
                        (false, true, false) => "a",
                        (false, true, true) => "p",
                    }
                };
                out.push_str(label)?;
            }
            SsfToken::Placeholder(c) => out.push_char(*c)?,
            _ => {}
        }
        idx += 1;
    }
    Some(out.into_string())
}
