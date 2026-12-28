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
use crate::math::{excel_float_eq, round_15_significant};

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
    match (num_fmt_id, locale) {
        (14, LocaleId::ZhCn) => Some("yyyy/m/d"),
        (22, LocaleId::ZhCn) => Some("yyyy/m/d h:mm"),
        (14, LocaleId::EnUs) => Some("m/d/yyyy"),
        (22, LocaleId::EnUs) => Some("m/d/yyyy h:mm"),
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
    match try_format_excel_value_inner(val, num_fmt_code, culture, date1904, MAX_SSF_OUTPUT_CHARS) {
        Ok(ft) => ft,
        Err(color_argb) => FormattedText::with_color("#VALUE!".to_string(), color_argb),
    }
}

/// Maximum number of Unicode scalar characters produced by SSF formatting (Excel's 32,767 cell limit).
pub const MAX_SSF_OUTPUT_CHARS: usize = 32_767;

/// Formats a numeric value through an Excel SSF format string, returning `None` if the formatted
/// output would exceed `max_chars` Unicode characters (preventing unbounded format-string amplification).
pub fn try_format_excel_value(
    val: f64,
    num_fmt_code: &str,
    culture: &NumberCulture,
    date1904: bool,
    max_chars: usize,
) -> Option<FormattedText> {
    try_format_excel_value_inner(val, num_fmt_code, culture, date1904, max_chars).ok()
}

fn try_format_excel_value_inner(
    val: f64,
    num_fmt_code: &str,
    culture: &NumberCulture,
    date1904: bool,
    max_chars: usize,
) -> Result<FormattedText, Option<u32>> {
    if !val.is_finite() {
        let s = if val.is_nan() { "#NUM!" } else { "#DIV/0!" };
        return if s.len() > max_chars {
            Err(None)
        } else {
            Ok(FormattedText::plain(s))
        };
    }

    let trimmed = num_fmt_code.trim();
    if trimmed.is_empty() || trimmed.eq_ignore_ascii_case("General") || trimmed == "@" {
        let s = format_general(val, culture);
        return if s.chars().count() > max_chars {
            Err(None)
        } else {
            Ok(FormattedText::plain(s))
        };
    }

    let sections = split_sections(num_fmt_code);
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
            Err(parsed.color_argb)
        } else {
            Ok(FormattedText::with_color(s, parsed.color_argb))
        };
    }

    if section_is_datetime(&parsed.tokens) {
        // Excel 1900 displays `########` for negative serial dates; Excel 1904 formats
        // the magnitude as a positive 1904 date/time with a leading minus when the section
        // does not already format negative values explicitly.
        if clean_val < 0.0 {
            if !date1904 {
                let s = "########".to_string();
                return if s.len() > max_chars {
                    Err(parsed.color_argb)
                } else {
                    Ok(FormattedText::with_color(s, parsed.color_argb))
                };
            }
            let text = try_format_datetime_tokens(
                &parsed.tokens,
                -clean_val,
                culture,
                parsed.locale,
                true,
                max_chars,
            )
            .ok_or(parsed.color_argb)?;
            if text == "########" {
                return Ok(FormattedText::with_color(text, parsed.color_argb));
            }
            let signed = if auto_minus {
                if text.chars().count().saturating_add(1) > max_chars {
                    return Err(parsed.color_argb);
                }
                format!("-{text}")
            } else {
                text
            };
            return Ok(FormattedText::with_color(signed, parsed.color_argb));
        }
        let text = try_format_datetime_tokens(
            &parsed.tokens,
            clean_val,
            culture,
            parsed.locale,
            date1904,
            max_chars,
        )
        .ok_or(parsed.color_argb)?;
        return Ok(FormattedText::with_color(text, parsed.color_argb));
    }

    if section_is_text_only(&parsed.tokens) {
        let raw_text = format_general(clean_val, culture);
        let text = try_render_text_tokens(&parsed.tokens, &raw_text, max_chars)
            .ok_or(parsed.color_argb)?;
        return Ok(FormattedText::with_color(text, parsed.color_argb));
    }

    let text = try_format_numeric_tokens(
        &parsed.tokens,
        target_val,
        auto_minus && clean_val < 0.0,
        culture,
        max_chars,
    )
    .ok_or(parsed.color_argb)?;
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
    } else if sections.len() == 1 {
        let parsed = parse_section_tokens(sections[0]);
        if parsed.tokens.iter().any(|t| matches!(t, SsfToken::At)) {
            let rendered = try_render_text_tokens(&parsed.tokens, text, max_chars)?;
            return Some(FormattedText::with_color(rendered, parsed.color_argb));
        }
        None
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

/// Formats a number according to Excel's `General` rules with `culture.decimal_sep`.
pub fn format_general(val: f64, culture: &NumberCulture) -> String {
    if !val.is_finite() {
        return if val.is_nan() {
            "#NUM!".to_string()
        } else {
            "#DIV/0!".to_string()
        };
    }
    let clean = round_15_significant(val);
    if clean == 0.0 {
        return "0".to_string();
    }
    let abs = clean.abs();
    let mut s = if abs >= 1e11 || abs < 1e-4 {
        format_scientific_fixed(clean, 2, culture)
    } else {
        clean.to_string()
    };
    if !(abs >= 1e11 || abs < 1e-4) && culture.decimal_sep != '.' {
        if let Some(dot) = s.find('.') {
            let mut buf = [0u8; 4];
            s.replace_range(dot..dot + 1, culture.decimal_sep.encode_utf8(&mut buf));
        }
    }
    s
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
enum SsfToken {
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

    if section_is_datetime(&tokens) {
        resolve_month_vs_minute(&mut tokens);
    } else {
        demote_datetime_tokens_to_literals(&mut tokens);
    }

    ParsedSection {
        color_argb,
        locale,
        tokens,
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

fn section_is_datetime(tokens: &[SsfToken]) -> bool {
    let has_dt = tokens.iter().any(|t| {
        matches!(
            t,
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
    });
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
/// preceding date/time unit is `h` / `[h]` OR the immediately following date/time unit is `s` / `[s]`;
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
        let prev_is_hour = tokens[..idx]
            .iter()
            .rev()
            .find_map(|t| match t {
                SsfToken::Hour(_) | SsfToken::ElapsedHours(_) => Some(true),
                SsfToken::Year(_)
                | SsfToken::Day(_)
                | SsfToken::Second(_)
                | SsfToken::ElapsedMinutes(_)
                | SsfToken::ElapsedSeconds(_)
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

        tokens[idx] = if prev_is_hour || next_is_second {
            SsfToken::MinuteResolved(n)
        } else {
            SsfToken::MonthResolved(n)
        };
    }
}

fn is_general_tokens(tokens: &[SsfToken]) -> bool {
    tokens.len() == 1 && matches!(tokens[0], SsfToken::General)
}

fn section_is_text_only(tokens: &[SsfToken]) -> bool {
    let has_at = tokens.iter().any(|t| matches!(t, SsfToken::At));
    let has_num = tokens
        .iter()
        .any(|t| matches!(t, SsfToken::Placeholder(_) | SsfToken::General));
    has_at && !has_num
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

struct BoundedOut {
    buf: String,
    chars: usize,
    max_chars: usize,
}

impl BoundedOut {
    fn with_capacity(cap: usize, max_chars: usize) -> Self {
        Self {
            buf: String::with_capacity(cap.min(max_chars).min(4096)),
            chars: 0,
            max_chars,
        }
    }

    #[inline]
    fn push_char(&mut self, ch: char) -> Option<()> {
        if self.chars >= self.max_chars {
            return None;
        }
        self.buf.push(ch);
        self.chars += 1;
        Some(())
    }

    #[inline]
    fn push_str(&mut self, s: &str) -> Option<()> {
        let add = s.chars().count();
        if self.chars.saturating_add(add) > self.max_chars {
            return None;
        }
        self.buf.push_str(s);
        self.chars += add;
        Some(())
    }

    fn push_repeated(&mut self, ch: char, count: usize) -> Option<()> {
        if self.chars.saturating_add(count) > self.max_chars {
            return None;
        }
        for _ in 0..count {
            self.buf.push(ch);
        }
        self.chars += count;
        Some(())
    }

    fn push_non_numeric_tokens(&mut self, slice: &[SsfToken]) -> Option<()> {
        for tok in slice {
            match tok {
                SsfToken::Literal(s) | SsfToken::QuotedLiteral(s) => self.push_str(s)?,
                SsfToken::Slash => self.push_char('/')?,
                SsfToken::Percent => self.push_char('%')?,
                _ => {}
            }
        }
        Some(())
    }

    fn into_string(self) -> String {
        self.buf
    }
}

fn try_format_datetime_tokens(
    tokens: &[SsfToken],
    serial: f64,
    culture: &NumberCulture,
    section_locale: Option<LocaleId>,
    date1904: bool,
    max_chars: usize,
) -> Option<String> {
    let is_zh = matches!(section_locale.unwrap_or(culture.locale), LocaleId::ZhCn);
    if !serial.is_finite() || serial < 0.0 || serial >= max_serial_exclusive(date1904) {
        return (8 <= max_chars).then(|| "########".to_string());
    }

    // Round total seconds at `10^(-prec)` BEFORE splitting day/hour/minute/second/subsecond
    // so `1.6s` on `hh:mm:ss.000` formats as `00:00:01,600` (not `00:00:02,600`) and
    // `59.9996s` rolls cleanly into `00:01:00,000`.
    let prec = max_subsecond_zeros(tokens).min(9) as u32;
    let scale = 10_i128.pow(prec);
    let ticks_per_day = 86_400_i128 * scale;

    let mut day_serial = serial.floor() as i64;
    let frac = serial - (day_serial as f64);
    let mut day_ticks = (frac * (ticks_per_day as f64)).round() as i128;
    if day_ticks >= ticks_per_day {
        day_serial += 1;
        day_ticks -= ticks_per_day;
    }

    let Some((year, month, day, weekday_sun0)) =
        serial_day_to_ymd_and_weekday(day_serial, date1904)
    else {
        return (8 <= max_chars).then(|| "########".to_string());
    };

    let total_secs_in_day = (day_ticks / scale) as u32;
    let subsec_scaled = (day_ticks % scale) as u64;
    let hour24 = total_secs_in_day / 3600;
    let minute = (total_secs_in_day % 3600) / 60;
    let second = total_secs_in_day % 60;

    let has_ampm = tokens.iter().any(|t| matches!(t, SsfToken::AmPm { .. }));
    let total_elapsed_ticks = (day_serial as i128) * ticks_per_day + day_ticks;
    let total_secs_elapsed = (total_elapsed_ticks / scale) as i64;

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
                        let divisor = 10u64.pow(prec - eff_zeros);
                        let frac_digits = subsec_scaled / divisor;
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
                let eh = total_secs_elapsed / 3600;
                out.push_str(&format!("{:0width$}", eh, width = *n))?;
            }
            SsfToken::ElapsedMinutes(n) => {
                if *n > max_chars {
                    return None;
                }
                let em = total_secs_elapsed / 60;
                out.push_str(&format!("{:0width$}", em, width = *n))?;
            }
            SsfToken::ElapsedSeconds(n) => {
                if *n > max_chars {
                    return None;
                }
                out.push_str(&format!("{:0width$}", total_secs_elapsed, width = *n))?;
            }
            SsfToken::AmPm { upper, short, .. } => {
                let is_pm = hour24 >= 12;
                let label = if is_zh {
                    if is_pm { "下午" } else { "上午" }
                } else {
                    match (*upper, *short, is_pm) {
                        (true, false, false) => "AM",
                        (true, false, true) => "PM",
                        (false, false, false) => "am",
                        (false, false, true) => "pm",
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

fn format_scientific_fixed(val: f64, frac_digits: usize, culture: &NumberCulture) -> String {
    let raw = format!("{:.*E}", frac_digits, val);
    let Some((mantissa, exp_str)) = raw.split_once('E') else {
        return raw;
    };
    let exp_num: i32 = exp_str.parse().unwrap_or(0);
    let mut out = mantissa.to_string();
    if culture.decimal_sep != '.' {
        if let Some(dot) = out.find('.') {
            let mut buf = [0u8; 4];
            out.replace_range(dot..dot + 1, culture.decimal_sep.encode_utf8(&mut buf));
        }
    }
    out.push('E');
    if exp_num >= 0 {
        out.push('+');
    } else {
        out.push('-');
    }
    out.push_str(&format!("{:02}", exp_num.unsigned_abs()));
    out
}

fn try_format_numeric_tokens(
    tokens: &[SsfToken],
    magnitude: f64,
    prepend_minus: bool,
    culture: &NumberCulture,
    max_chars: usize,
) -> Option<String> {
    // Check scientific / engineering exponent token (`0.00E+00`, `##0.0E+0`).
    if let Some(exp_pos) = tokens
        .iter()
        .position(|t| matches!(t, SsfToken::Exponent { .. }))
    {
        return try_format_scientific_section(
            tokens,
            exp_pos,
            magnitude,
            prepend_minus,
            culture,
            max_chars,
        );
    }

    // Check fraction format (`# ?/?`, `# ??/??`, `?/?`, `# ?/8`).
    if let Some(frac_res) =
        try_format_fraction_section(tokens, magnitude, prepend_minus, culture, max_chars)
    {
        return frac_res;
    }

    let percent_count = tokens
        .iter()
        .filter(|t| matches!(t, SsfToken::Percent))
        .count();
    let mut scaled = magnitude;
    for _ in 0..percent_count {
        scaled = round_15_significant(scaled * 100.0);
    }

    let dec_pos = tokens
        .iter()
        .position(|t| matches!(t, SsfToken::DecimalPoint));
    let int_tokens = match dec_pos {
        Some(dp) => &tokens[..dp],
        None => tokens,
    };
    let frac_tokens = match dec_pos {
        Some(dp) => &tokens[dp + 1..],
        None => &[],
    };

    // Collect integer placeholder positions, grouping commas (between placeholders), and trailing scaling commas.
    let mut int_placeholders: Vec<char> = Vec::new();
    let mut int_ph_indices: Vec<usize> = Vec::new();
    let mut use_thousands = false;
    let mut trailing_scale_commas = 0usize;
    let mut seen_placeholder = false;

    for (idx, tok) in int_tokens.iter().enumerate() {
        match *tok {
            SsfToken::Placeholder(ch) => {
                seen_placeholder = true;
                int_placeholders.push(ch);
                int_ph_indices.push(idx);
            }
            SsfToken::Comma if seen_placeholder => {
                let has_later_placeholder = int_tokens[idx + 1..]
                    .iter()
                    .any(|t| matches!(t, SsfToken::Placeholder(_)));
                if has_later_placeholder {
                    use_thousands = true;
                } else {
                    trailing_scale_commas += 1;
                }
            }
            _ => {}
        }
    }

    // If decimal point exists, trailing scaling commas can also sit right after the last fractional placeholder.
    let mut frac_placeholders: Vec<char> = Vec::new();
    let mut frac_ph_indices: Vec<usize> = Vec::new();
    if dec_pos.is_some() {
        let mut seen_frac_ph = false;
        for (idx, tok) in frac_tokens.iter().enumerate() {
            match *tok {
                SsfToken::Placeholder(ch) => {
                    seen_frac_ph = true;
                    frac_placeholders.push(ch);
                    frac_ph_indices.push(idx);
                }
                SsfToken::Comma if seen_frac_ph => {
                    let has_later_ph = frac_tokens[idx + 1..]
                        .iter()
                        .any(|t| matches!(t, SsfToken::Placeholder(_)));
                    if !has_later_ph {
                        trailing_scale_commas += 1;
                    }
                }
                _ => {}
            }
        }
    }

    for _ in 0..trailing_scale_commas {
        scaled /= 1000.0;
    }
    scaled = round_15_significant(scaled);

    let max_frac = frac_placeholders.len();
    if max_frac > max_chars || int_placeholders.len() > max_chars {
        return None;
    }
    let (int_digits_raw, frac_digits_raw) = round_to_decimal_strings(scaled, max_frac);

    // Determine fractional placeholder outputs ('0' keeps trailing zero, '#' drops, '?' spaces).
    let frac_bytes = frac_digits_raw.as_bytes();
    let mut last_keep = 0usize;
    for (i, &ph) in frac_placeholders.iter().enumerate() {
        let d = frac_bytes.get(i).copied().unwrap_or(b'0');
        if ph == '0' || ph == '?' || d != b'0' {
            last_keep = i + 1;
        }
    }
    let mut frac_slot_chars: Vec<char> = Vec::with_capacity(last_keep);
    for (i, &ph) in frac_placeholders.iter().take(last_keep).enumerate() {
        let d = frac_bytes.get(i).copied().unwrap_or(b'0');
        if d == b'0' && ph == '?' {
            let has_later_nonzero = frac_bytes
                .get(i + 1..last_keep)
                .is_some_and(|rest| rest.iter().any(|&b| b != b'0'));
            if has_later_nonzero {
                frac_slot_chars.push('0');
            } else {
                frac_slot_chars.push(' ');
            }
        } else {
            frac_slot_chars.push(d as char);
        }
    }

    // Format integer digits against `int_placeholders`, preserving any infix literals between placeholders.
    let raw_int_stripped = int_digits_raw.trim_start_matches('0');
    let raw_chars: Vec<char> = raw_int_stripped.chars().collect();
    let ph_count = int_placeholders.len();
    let total_slots = ph_count.max(raw_chars.len());
    let extra_digits = total_slots.saturating_sub(ph_count);

    let mut int_slot_chars: Vec<Option<char>> = Vec::with_capacity(total_slots);
    for slot in 0..total_slots {
        let offset_from_right = total_slots - 1 - slot;
        let digit_opt = if offset_from_right < raw_chars.len() {
            Some(raw_chars[raw_chars.len() - 1 - offset_from_right])
        } else {
            None
        };
        let ph = if slot < extra_digits {
            '0'
        } else {
            int_placeholders[slot - extra_digits]
        };
        let rendered = match (digit_opt, ph) {
            (Some(d), _) => Some(d),
            (None, '0') => Some('0'),
            (None, '?') => Some(' '),
            (None, _) => None,
        };
        int_slot_chars.push(rendered);
    }

    let total_int_digits = int_slot_chars
        .iter()
        .filter(|c| c.is_some_and(|ch| ch.is_ascii_digit()))
        .count();
    let group_sep_count = if use_thousands && total_int_digits > 3 {
        (total_int_digits - 1) / 3
    } else {
        0
    };
    if total_int_digits.saturating_add(group_sep_count) > max_chars {
        return None;
    }
    let has_any_digit =
        total_int_digits > 0 || frac_slot_chars.iter().any(|c| c.is_ascii_digit());

    if int_ph_indices.is_empty() && frac_ph_indices.is_empty() && dec_pos.is_none() {
        let mut out = BoundedOut::with_capacity(16, max_chars);
        if prepend_minus && has_any_digit {
            out.push_char('-')?;
        }
        out.push_non_numeric_tokens(tokens)?;
        return Some(out.into_string());
    }

    let mut out = BoundedOut::with_capacity(total_slots + last_keep + 16, max_chars);
    if prepend_minus && has_any_digit {
        out.push_char('-')?;
    }

    let mut seen_int_digits = 0usize;
    let push_int_slot = |out: &mut BoundedOut, opt_ch: Option<char>, seen: &mut usize| -> Option<()> {
        if let Some(ch) = opt_ch {
            out.push_char(ch)?;
            if ch.is_ascii_digit() {
                *seen += 1;
                let remaining = total_int_digits - *seen;
                if use_thousands && remaining > 0 && remaining % 3 == 0 {
                    out.push_char(culture.group_sep)?;
                }
            }
        }
        Some(())
    };

    if !int_ph_indices.is_empty() {
        out.push_non_numeric_tokens(&int_tokens[..int_ph_indices[0]])?;
        for &opt_ch in int_slot_chars.iter().take(extra_digits) {
            push_int_slot(&mut out, opt_ch, &mut seen_int_digits)?;
        }
        for k in 0..ph_count {
            push_int_slot(&mut out, int_slot_chars[extra_digits + k], &mut seen_int_digits)?;
            if k + 1 < ph_count {
                out.push_non_numeric_tokens(
                    &int_tokens[int_ph_indices[k] + 1..int_ph_indices[k + 1]],
                )?;
            }
        }
        if dec_pos.is_some() {
            out.push_non_numeric_tokens(&int_tokens[int_ph_indices[ph_count - 1] + 1..])?;
        }
    } else {
        // Formats starting directly with `.00` (no integer placeholders before decimal point).
        out.push_non_numeric_tokens(int_tokens)?;
        for &opt_ch in &int_slot_chars {
            push_int_slot(&mut out, opt_ch, &mut seen_int_digits)?;
        }
    }

    if dec_pos.is_some() {
        if !frac_slot_chars.is_empty() {
            out.push_char(culture.decimal_sep)?;
            if !frac_ph_indices.is_empty() {
                out.push_non_numeric_tokens(&frac_tokens[..frac_ph_indices[0]])?;
                for (j, &fch) in frac_slot_chars.iter().enumerate() {
                    out.push_char(fch)?;
                    if j + 1 < frac_slot_chars.len() {
                        out.push_non_numeric_tokens(
                            &frac_tokens[frac_ph_indices[j] + 1..frac_ph_indices[j + 1]],
                        )?;
                    }
                }
            }
        }
        let suffix_start = frac_ph_indices.last().map_or(0, |&idx| idx + 1);
        out.push_non_numeric_tokens(&frac_tokens[suffix_start..])?;
    } else if let Some(&last_int_idx) = int_ph_indices.last() {
        out.push_non_numeric_tokens(&int_tokens[last_int_idx + 1..])?;
    }

    Some(out.into_string())
}

#[derive(Clone, Copy)]
enum FractionDenSpec {
    Variable { max_den: u64 },
    Fixed(u64),
}

fn best_rational_approx(x: f64, max_den: u64) -> (u64, u64) {
    if x <= 0.0 || max_den <= 1 {
        return (x.round() as u64, 1);
    }
    let mut p_prev: u64 = 0;
    let mut q_prev: u64 = 1;
    let mut p_curr: u64 = 1;
    let mut q_curr: u64 = 0;
    let mut rem = x;

    for _ in 0..64 {
        let a_f = rem.floor();
        if a_f > (u64::MAX / 2) as f64 {
            break;
        }
        let a = a_f as u64;
        if let Some(max_a) = max_den.saturating_sub(q_prev).checked_div(q_curr) {
            if a > max_a {
                if max_a > 0 {
                    let p_semi = p_prev.saturating_add(max_a.saturating_mul(p_curr));
                    let q_semi = q_prev + max_a * q_curr;
                    let err_curr = (x - (p_curr as f64) / (q_curr as f64)).abs();
                    let err_semi = (x - (p_semi as f64) / (q_semi as f64)).abs();
                    if err_semi < err_curr {
                        return (p_semi, q_semi);
                    }
                }
                break;
            }
        }
        let Some(next_p) = a.checked_mul(p_curr).and_then(|v| v.checked_add(p_prev)) else {
            break;
        };
        let Some(next_q) = a.checked_mul(q_curr).and_then(|v| v.checked_add(q_prev)) else {
            break;
        };
        if next_q > max_den {
            break;
        }
        p_prev = p_curr;
        q_prev = q_curr;
        p_curr = next_p;
        q_curr = next_q;

        let diff = rem - a_f;
        if diff <= 1e-12 {
            break;
        }
        rem = 1.0 / diff;
    }

    if q_curr == 0 {
        (x.round() as u64, 1)
    } else {
        (p_curr, q_curr)
    }
}

fn try_format_fraction_section(
    tokens: &[SsfToken],
    magnitude: f64,
    prepend_minus: bool,
    culture: &NumberCulture,
    max_chars: usize,
) -> Option<Option<String>> {
    if tokens
        .iter()
        .any(|t| matches!(t, SsfToken::DecimalPoint | SsfToken::Percent | SsfToken::Exponent { .. }))
    {
        return None;
    }

    // Must contain exactly ONE unquoted, unescaped `SsfToken::Slash`.
    let mut slash_idx: Option<usize> = None;
    for (idx, tok) in tokens.iter().enumerate() {
        if matches!(tok, SsfToken::Slash) {
            if slash_idx.is_some() {
                return None;
            }
            slash_idx = Some(idx);
        }
    }
    let slash_idx = slash_idx?;

    // Optional unquoted spaces immediately to the left of `SsfToken::Slash`.
    let (before_slash, num_end) = if slash_idx > 0 {
        if let SsfToken::Literal(ref s) = tokens[slash_idx - 1] {
            if s.chars().all(|c| c == ' ') {
                (s.as_str(), slash_idx - 1)
            } else {
                return None;
            }
        } else {
            ("", slash_idx)
        }
    } else {
        return None;
    };

    // Numerator placeholders sit immediately to the left of `before_slash`.
    if num_end == 0 || !matches!(tokens[num_end - 1], SsfToken::Placeholder(_)) {
        return None;
    }
    let mut num_start = num_end - 1;
    while num_start > 0 && matches!(tokens[num_start - 1], SsfToken::Placeholder(_)) {
        num_start -= 1;
    }

    // Parse denominator specification right after `SsfToken::Slash`.
    let mut den_cursor = slash_idx + 1;
    if den_cursor >= tokens.len() {
        return None;
    }

    let mut leading_after_spaces: &str = "";
    let mut first_lit_rest: Option<&str> = None;
    if let SsfToken::Literal(ref s) = tokens[den_cursor] {
        let trimmed = s.trim_start_matches(' ');
        leading_after_spaces = &s[..s.len() - trimmed.len()];
        if trimmed.is_empty() {
            den_cursor += 1;
            if den_cursor >= tokens.len() {
                return None;
            }
        } else {
            first_lit_rest = Some(trimmed);
        }
    }

    let (den_spec, suffix_tokens, trailing_lit_suffix) = if first_lit_rest.is_none()
        && matches!(tokens[den_cursor], SsfToken::Placeholder(_))
    {
        let mut den_end = den_cursor;
        while den_end < tokens.len() && matches!(tokens[den_end], SsfToken::Placeholder(_)) {
            den_end += 1;
        }
        if tokens[den_end..]
            .iter()
            .any(|t| matches!(t, SsfToken::Placeholder(_)))
        {
            return None;
        }
        let den_digits = (den_end - den_cursor).min(9) as u32;
        let max_den = 10u64.pow(den_digits).saturating_sub(1).max(1);
        (
            FractionDenSpec::Variable { max_den },
            &tokens[den_end..],
            "",
        )
    } else {
        // Fixed denominator from unquoted digit literals + `Placeholder('0')` (e.g. `/8`, `/16`, `/100`).
        // `QuotedLiteral` tokens (from `"..."` or `\x`) are never merged into the denominator.
        let first_chunk = first_lit_rest?;
        let digit_prefix_len = first_chunk
            .bytes()
            .take_while(|b| b.is_ascii_digit())
            .count();
        if digit_prefix_len == 0 {
            return None;
        }
        let mut num_str = first_chunk[..digit_prefix_len].to_string();
        let mut trailing_lit = &first_chunk[digit_prefix_len..];
        let mut tok_cursor = den_cursor + 1;
        if trailing_lit.is_empty() {
            while tok_cursor < tokens.len() {
                match &tokens[tok_cursor] {
                    SsfToken::Placeholder('0') => {
                        num_str.push('0');
                        tok_cursor += 1;
                    }
                    SsfToken::Literal(s) => {
                        let d_len = s.bytes().take_while(|b| b.is_ascii_digit()).count();
                        if d_len == 0 {
                            break;
                        }
                        num_str.push_str(&s[..d_len]);
                        tok_cursor += 1;
                        if d_len < s.len() {
                            trailing_lit = &s[d_len..];
                            break;
                        }
                    }
                    _ => break,
                }
            }
        }
        if tokens[tok_cursor..]
            .iter()
            .any(|t| matches!(t, SsfToken::Placeholder(_)))
        {
            return None;
        }
        let fixed_den: u64 = num_str.parse().ok()?;
        if fixed_den < 2 {
            return None;
        }
        (
            FractionDenSpec::Fixed(fixed_den),
            &tokens[tok_cursor..],
            trailing_lit,
        )
    };

    // Check optional integer part before `num_start` (`# ?/?`, `0 ?/?`).
    let first_int_ph = tokens[..num_start]
        .iter()
        .position(|t| matches!(t, SsfToken::Placeholder(_)));
    let last_int_ph = tokens[..num_start]
        .iter()
        .rposition(|t| matches!(t, SsfToken::Placeholder(_)));

    let clean = round_15_significant(magnitude.abs());

    // Any finite IEEE 754 `f64 >= 2^53` is an exact integer (`rem == 0`), avoiding `u64` cast saturation on `1e20+`.
    if clean >= ((1u64 << 53) as f64) {
        let (int_digits_raw, _) = round_to_decimal_strings(clean, 0);
        let whole_chars: Vec<char> = int_digits_raw.chars().collect();
        if let (Some(i_first), Some(i_last)) = (first_int_ph, last_int_ph) {
            let prefix_tokens = &tokens[..i_first];
            let int_slice = &tokens[i_first..=i_last];
            let use_thousands = int_slice.iter().any(|t| matches!(t, SsfToken::Comma));
            let whole_formatted = if use_thousands {
                insert_group_separators(&whole_chars, culture.group_sep)
            } else {
                int_digits_raw
            };
            let mut out = BoundedOut::with_capacity(32, max_chars);
            if prepend_minus && out.push_char('-').is_none() {
                return Some(None);
            }
            if out.push_non_numeric_tokens(prefix_tokens).is_none()
                || out.push_str(&whole_formatted).is_none()
                || out.push_str(trailing_lit_suffix).is_none()
                || out.push_non_numeric_tokens(suffix_tokens).is_none()
            {
                return Some(None);
            }
            return Some(Some(out.into_string()));
        } else {
            let prefix_tokens = &tokens[..num_start];
            let mut out = BoundedOut::with_capacity(32, max_chars);
            if prepend_minus && out.push_char('-').is_none() {
                return Some(None);
            }
            if out.push_non_numeric_tokens(prefix_tokens).is_none()
                || out.push_str(&int_digits_raw).is_none()
                || out.push_str(before_slash).is_none()
                || out.push_char('/').is_none()
                || out.push_str(leading_after_spaces).is_none()
                || out.push_char('1').is_none()
                || out.push_str(trailing_lit_suffix).is_none()
                || out.push_non_numeric_tokens(suffix_tokens).is_none()
            {
                return Some(None);
            }
            return Some(Some(out.into_string()));
        }
    }

    if let (Some(i_first), Some(i_last)) = (first_int_ph, last_int_ph) {
        // Mixed fraction (`W N/D`).
        let prefix_tokens = &tokens[..i_first];
        let int_slice = &tokens[i_first..=i_last];
        let mid_sep_tokens = &tokens[i_last + 1..num_start];
        let use_thousands = int_slice.iter().any(|t| matches!(t, SsfToken::Comma));
        let int_requires_zero = int_slice
            .iter()
            .any(|t| matches!(t, SsfToken::Placeholder('0')));

        let mut whole = clean.floor() as u64;
        let rem = (clean - (whole as f64)).max(0.0);
        let (mut num, den) = match den_spec {
            FractionDenSpec::Variable { max_den } => best_rational_approx(rem, max_den),
            FractionDenSpec::Fixed(d) => ((rem * (d as f64)).round() as u64, d),
        };
        if num >= den {
            whole = whole.saturating_add(num / den);
            num %= den;
        }

        let is_nonzero_rendered = whole > 0 || num > 0;
        let mut out = BoundedOut::with_capacity(32, max_chars);
        if prepend_minus && is_nonzero_rendered && out.push_char('-').is_none() {
            return Some(None);
        }
        if out.push_non_numeric_tokens(prefix_tokens).is_none() {
            return Some(None);
        }

        let whole_chars: Vec<char> = whole.to_string().chars().collect();
        let whole_formatted = if use_thousands {
            insert_group_separators(&whole_chars, culture.group_sep)
        } else {
            whole_chars.into_iter().collect()
        };

        let ok = if num == 0 {
            out.push_str(&whole_formatted).is_some()
        } else if whole > 0 || int_requires_zero {
            out.push_str(&whole_formatted).is_some()
                && out.push_non_numeric_tokens(mid_sep_tokens).is_some()
                && out.push_str(&num.to_string()).is_some()
                && out.push_str(before_slash).is_some()
                && out.push_char('/').is_some()
                && out.push_str(leading_after_spaces).is_some()
                && out.push_str(&den.to_string()).is_some()
        } else {
            out.push_str(&num.to_string()).is_some()
                && out.push_str(before_slash).is_some()
                && out.push_char('/').is_some()
                && out.push_str(leading_after_spaces).is_some()
                && out.push_str(&den.to_string()).is_some()
        };
        if !ok
            || out.push_str(trailing_lit_suffix).is_none()
            || out.push_non_numeric_tokens(suffix_tokens).is_none()
        {
            return Some(None);
        }
        Some(Some(out.into_string()))
    } else {
        // Improper fraction (`N/D`).
        let prefix_tokens = &tokens[..num_start];
        let (num, den) = match den_spec {
            FractionDenSpec::Variable { max_den } => {
                let whole = clean.floor() as u64;
                let rem = (clean - (whole as f64)).max(0.0);
                let (mut r_num, mut d) = best_rational_approx(rem, max_den);
                if r_num >= d {
                    r_num = d;
                }
                let total_num = if r_num == d {
                    d = 1;
                    whole.saturating_add(1)
                } else {
                    whole.saturating_mul(d).saturating_add(r_num)
                };
                (total_num, d)
            }
            FractionDenSpec::Fixed(d) => ((clean * (d as f64)).round() as u64, d),
        };

        let mut out = BoundedOut::with_capacity(32, max_chars);
        if prepend_minus && num > 0 && out.push_char('-').is_none() {
            return Some(None);
        }
        if out.push_non_numeric_tokens(prefix_tokens).is_none()
            || out.push_str(&num.to_string()).is_none()
            || out.push_str(before_slash).is_none()
            || out.push_char('/').is_none()
            || out.push_str(leading_after_spaces).is_none()
            || out.push_str(&den.to_string()).is_none()
            || out.push_str(trailing_lit_suffix).is_none()
            || out.push_non_numeric_tokens(suffix_tokens).is_none()
        {
            return Some(None);
        }
        Some(Some(out.into_string()))
    }
}

fn try_format_scientific_section(
    tokens: &[SsfToken],
    exp_pos: usize,
    magnitude: f64,
    prepend_minus: bool,
    culture: &NumberCulture,
    max_chars: usize,
) -> Option<String> {
    let SsfToken::Exponent { upper, always_sign } = tokens[exp_pos] else {
        return None;
    };
    let before = &tokens[..exp_pos];
    let after = &tokens[exp_pos + 1..];

    let dec_pos = before
        .iter()
        .position(|t| matches!(t, SsfToken::DecimalPoint));
    let int_before = match dec_pos {
        Some(dp) => &before[..dp],
        None => before,
    };
    let frac_before = match dec_pos {
        Some(dp) => &before[dp + 1..],
        None => &[],
    };

    let int_placeholders: Vec<char> = int_before
        .iter()
        .filter_map(|t| match *t {
            SsfToken::Placeholder(ch) => Some(ch),
            _ => None,
        })
        .collect();
    let frac_placeholders: Vec<char> = frac_before
        .iter()
        .filter_map(|t| match *t {
            SsfToken::Placeholder(ch) => Some(ch),
            _ => None,
        })
        .collect();

    let exp_step = int_placeholders.len().max(1) as i32;
    let frac_count = frac_placeholders.len();
    let exp_width = after
        .iter()
        .filter(|t| matches!(t, SsfToken::Placeholder('0')))
        .count()
        .max(1);
    if int_placeholders.len() > max_chars || frac_count > max_chars || exp_width > max_chars {
        return None;
    }

    let clean = round_15_significant(magnitude.abs());

    let (int_digits_str, frac_digits_str, display_exp) = if clean == 0.0 {
        ("0".to_string(), "0".repeat(frac_count), 0i32)
    } else {
        let sci = format!("{:.14e}", clean);
        let (mant_str, exp_str) = sci.split_once('e').unwrap_or(("0", "0"));
        let mut base_exp10: i32 = exp_str.parse().unwrap_or(0);
        let mut sig: Vec<u8> = mant_str
            .bytes()
            .filter(|b| b.is_ascii_digit())
            .map(|b| b - b'0')
            .collect();
        if sig.is_empty() {
            sig.push(0);
        }

        let mut disp_exp = base_exp10.div_euclid(exp_step) * exp_step;
        let mut int_len = (base_exp10 - disp_exp + 1) as usize;
        let keep_sig = int_len + frac_count;

        if keep_sig < sig.len() {
            let round_up = sig[keep_sig] >= 5;
            sig.truncate(keep_sig);
            if round_up {
                let mut carry = 1u8;
                for d in sig.iter_mut().rev() {
                    let sum = *d + carry;
                    if sum >= 10 {
                        *d = sum - 10;
                        carry = 1;
                    } else {
                        *d = sum;
                        carry = 0;
                        break;
                    }
                }
                if carry > 0 {
                    sig.insert(0, 1);
                    base_exp10 += 1;
                    disp_exp = base_exp10.div_euclid(exp_step) * exp_step;
                    int_len = (base_exp10 - disp_exp + 1) as usize;
                    sig.truncate(int_len + frac_count);
                }
            }
        }

        let mut i_str = String::with_capacity(int_len);
        for pos in 0..int_len {
            let d = sig.get(pos).copied().unwrap_or(0);
            i_str.push((b'0' + d) as char);
        }
        let mut f_str = String::with_capacity(frac_count);
        for f_idx in 0..frac_count {
            let d = sig.get(int_len + f_idx).copied().unwrap_or(0);
            f_str.push((b'0' + d) as char);
        }
        (i_str, f_str, disp_exp)
    };

    // Format mantissa integer against `int_placeholders` (e.g. `##0` -> `"12"`, `000` -> `"012"`).
    let raw_int_stripped = int_digits_str.trim_start_matches('0');
    let raw_chars: Vec<char> = raw_int_stripped.chars().collect();
    let ph_len = int_placeholders.len();
    let total_slots = ph_len.max(raw_chars.len());
    let extra = total_slots.saturating_sub(ph_len);
    let mut rendered_int = String::with_capacity(total_slots.max(1));
    for slot in 0..total_slots {
        let off = total_slots - 1 - slot;
        let d_opt = if off < raw_chars.len() {
            Some(raw_chars[raw_chars.len() - 1 - off])
        } else {
            None
        };
        let ph = if slot < extra {
            '0'
        } else {
            int_placeholders[slot - extra]
        };
        match (d_opt, ph) {
            (Some(d), _) => rendered_int.push(d),
            (None, '0') => rendered_int.push('0'),
            (None, '?') => rendered_int.push(' '),
            (None, _) => {}
        }
    }
    if rendered_int.is_empty() && frac_count == 0 {
        rendered_int.push('0');
    }

    // Format mantissa fraction against `frac_placeholders`.
    let frac_bytes = frac_digits_str.as_bytes();
    let mut last_keep = 0usize;
    for (i, &ph) in frac_placeholders.iter().enumerate() {
        let d = frac_bytes.get(i).copied().unwrap_or(b'0');
        if ph == '0' || ph == '?' || d != b'0' {
            last_keep = i + 1;
        }
    }
    let mut rendered_frac = String::with_capacity(last_keep);
    for (i, &ph) in frac_placeholders.iter().take(last_keep).enumerate() {
        let d = frac_bytes.get(i).copied().unwrap_or(b'0');
        if d == b'0' && ph == '?' {
            let has_later_nonzero = frac_bytes
                .get(i + 1..last_keep)
                .is_some_and(|rest| rest.iter().any(|&b| b != b'0'));
            rendered_frac.push(if has_later_nonzero { '0' } else { ' ' });
        } else {
            rendered_frac.push(d as char);
        }
    }

    let first_ph_before = int_before
        .iter()
        .position(|t| matches!(t, SsfToken::Placeholder(_)));
    let prefix_before = match first_ph_before {
        Some(idx) => &int_before[..idx],
        None => int_before,
    };

    let mut out = BoundedOut::with_capacity(32, max_chars);
    if prepend_minus && clean != 0.0 {
        out.push_char('-')?;
    }
    out.push_non_numeric_tokens(prefix_before)?;
    out.push_str(&rendered_int)?;
    if dec_pos.is_some() && !rendered_frac.is_empty() {
        out.push_char(culture.decimal_sep)?;
        out.push_str(&rendered_frac)?;
    }
    out.push_char(if upper { 'E' } else { 'e' })?;
    if display_exp < 0 {
        out.push_char('-')?;
    } else if always_sign {
        out.push_char('+')?;
    }
    out.push_str(&format!(
        "{:0width$}",
        display_exp.unsigned_abs(),
        width = exp_width
    ))?;
    out.push_non_numeric_tokens(after)?;
    Some(out.into_string())
}

fn insert_group_separators(chars: &[char], group_sep: char) -> String {
    let digit_count = chars.iter().filter(|c| c.is_ascii_digit()).count();
    let mut out = String::with_capacity(chars.len() + chars.len() / 3);
    let mut seen_digits = 0usize;
    for &ch in chars {
        out.push(ch);
        if ch.is_ascii_digit() {
            seen_digits += 1;
            let remaining = digit_count - seen_digits;
            if remaining > 0 && remaining % 3 == 0 {
                out.push(group_sep);
            }
        }
    }
    out
}

/// Rounds non-negative `val` to `frac_places` decimal digits using Excel's **15-significant-digit
/// base-10 round-half-away-from-zero** (`1.005` -> `"1.01"`, `2.345` -> `"2.35"`, `1e20` -> exact zeros
/// without IEEE 754 binary noise above `2^53`).
fn round_to_decimal_strings(val: f64, frac_places: usize) -> (String, String) {
    let clean = round_15_significant(val.abs());
    if clean == 0.0 {
        return ("0".to_string(), "0".repeat(frac_places));
    }

    // Extract exact 15 decimal significant digits + base-10 exponent via Ryū (`"{:.14e}"`).
    let sci = format!("{:.14e}", clean);
    let Some((mant_str, exp_str)) = sci.split_once('e') else {
        return ("0".to_string(), "0".repeat(frac_places));
    };
    let Ok(mut exp10) = exp_str.parse::<i32>() else {
        return ("0".to_string(), "0".repeat(frac_places));
    };

    let mut sig = Vec::with_capacity(16);
    for b in mant_str.bytes() {
        if b.is_ascii_digit() {
            sig.push(b - b'0');
        }
    }
    if sig.is_empty() {
        return ("0".to_string(), "0".repeat(frac_places));
    }

    // Number of significant digits at or left of `10^(-frac_places)`.
    let keep_sig = exp10.saturating_add(1).saturating_add(frac_places as i32);

    if keep_sig < 0 {
        return ("0".to_string(), "0".repeat(frac_places));
    }
    if keep_sig == 0 {
        if sig[0] >= 5 {
            // Rounds up to `1 * 10^(-frac_places)` (e.g. `0.005` at 2 places -> `0.01`).
            if frac_places == 0 {
                return ("1".to_string(), String::new());
            }
            let mut frac = "0".repeat(frac_places - 1);
            frac.push('1');
            return ("0".to_string(), frac);
        } else {
            return ("0".to_string(), "0".repeat(frac_places));
        }
    }

    let keep_usize = keep_sig as usize;
    if keep_usize < sig.len() {
        let round_up = sig[keep_usize] >= 5;
        sig.truncate(keep_usize);
        if round_up {
            let mut carry = 1u8;
            for d in sig.iter_mut().rev() {
                let sum = *d + carry;
                if sum >= 10 {
                    *d = sum - 10;
                    carry = 1;
                } else {
                    *d = sum;
                    carry = 0;
                    break;
                }
            }
            if carry > 0 {
                sig.insert(0, 1);
                exp10 += 1;
            }
        }
    }

    let int_str = if exp10 < 0 {
        "0".to_string()
    } else {
        let int_len = (exp10 as usize) + 1;
        let mut s = String::with_capacity(int_len);
        for pos in 0..int_len {
            let digit = sig.get(pos).copied().unwrap_or(0);
            s.push((b'0' + digit) as char);
        }
        s
    };

    let mut frac_str = String::with_capacity(frac_places);
    for f_idx in 0..frac_places {
        let sig_pos = exp10 + 1 + (f_idx as i32);
        let digit = if sig_pos < 0 {
            0
        } else {
            sig.get(sig_pos as usize).copied().unwrap_or(0)
        };
        frac_str.push((b'0' + digit) as char);
    }

    (int_str, frac_str)
}
