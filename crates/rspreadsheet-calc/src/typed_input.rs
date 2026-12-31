//! Classification of the text a user types into a cell, shared by the native and WASM engines.

use rspreadsheet_locale::{
    NumberCulture, has_significant_leading_zero, parse_date_input, parse_seconds, round_15_significant,
    try_read_strict,
};
use rspreadsheet_model::{CellError, CellStyle};

use crate::typed_format::typed_date_format;

/// Number format that typed input brings with it (`5%`, `25/12/2026`): built-in id and custom code.
pub type AutoFormat = (u16, Option<&'static str>);

/// Meaning of one typed cell entry.
#[derive(Clone, Debug)]
pub enum ClassifiedCellInput {
    Empty,
    Formula(String),
    Number {
        value: f64,
        auto_format: Option<AutoFormat>,
    },
    Bool(bool),
    Error(CellError),
    Text {
        text: String,
        force_text_format: bool,
    },
}

/// `true` when a typed number holds more digits than an `f64` keeps, so it must stay text.
#[inline]
pub fn exceeds_15_significant_digits(s: &str) -> bool {
    let trimmed = s.trim();
    let bytes = trimmed.as_bytes();
    let unsigned = match bytes.first() {
        Some(b'+' | b'-') => &bytes[1..],
        _ => bytes,
    };
    if unsigned.iter().any(|&c| matches!(c, b'e' | b'E')) {
        return false;
    }
    let mut seen_nonzero = false;
    let mut sig_digits = 0usize;
    for &b in unsigned {
        if b.is_ascii_digit() {
            if b != b'0' {
                seen_nonzero = true;
            }
            if seen_nonzero {
                sig_digits += 1;
                if sig_digits > 15 {
                    return true;
                }
            }
        }
    }
    false
}

/// Parses a typed number or percentage with the separators of `culture`.
pub fn try_parse_culture_number(
    input: &str,
    culture: &NumberCulture,
) -> Option<(f64, Option<AutoFormat>)> {
    let trimmed = input.trim();
    if trimmed.is_empty() || trimmed.starts_with('=') || has_significant_leading_zero(trimmed) {
        return None;
    }
    let is_percent = trimmed.len() > 1 && trimmed.ends_with('%');
    let core = if is_percent {
        trimmed[..trimmed.len() - 1].trim_end()
    } else {
        trimmed
    };
    if core.is_empty()
        || has_significant_leading_zero(core)
        || exceeds_15_significant_digits(core)
    {
        return None;
    }

    let raw_val = if culture.decimal_sep == ',' {
        try_read_strict(core, ',', '.').or_else(|| try_read_strict(core, '.', ','))?
    } else {
        try_read_strict(core, '.', ',')?
    };

    let value = if is_percent {
        round_15_significant(raw_val / 100.0)
    } else {
        round_15_significant(raw_val)
    };

    let auto_format = if is_percent {
        let has_decimal = core.contains(culture.decimal_sep) || core.contains('.');
        Some((if has_decimal { 10 } else { 9 }, None))
    } else {
        None
    };

    Some((value, auto_format))
}

/// Parses a typed date: day first (`25/12/2026`) in Vietnamese, month first in English, ISO in both.
pub fn try_parse_date(
    input: &str,
    culture: &NumberCulture,
    date1904: bool,
) -> Option<(f64, Option<AutoFormat>)> {
    let day_first = culture.decimal_sep == ',';
    let mut parts = input.splitn(3, '/');
    let serial = match (day_first, parts.next(), parts.next(), parts.next()) {
        (false, Some(month), Some(day), Some(rest)) if month.len() <= 2 => {
            parse_date_input(&format!("{day}/{month}/{rest}"), date1904)?
        }
        _ => parse_date_input(input, date1904)?,
    };
    if serial < 0.0 {
        return None;
    }
    let format = typed_date_format(culture, serial.fract() != 0.0);
    Some((serial, Some(format)))
}

/// Parses a typed time-of-day (`09:30`, `17:45:30`, `8:30 AM`, `2:15:00 PM`) into an Excel
/// fractional day serial in `[0.0, 1.0)` plus its matching built-in Excel time number format.
pub fn try_parse_time(input: &str) -> Option<(f64, Option<AutoFormat>)> {
    let trimmed = input.trim();
    if !trimmed.contains(':')
        || trimmed.contains('/')
        || trimmed.contains('-')
        || !trimmed.as_bytes().first().is_some_and(u8::is_ascii_digit)
    {
        return None;
    }

    let bytes = trimmed.as_bytes();
    let (core, am_pm) = if bytes.len() >= 2 {
        let tail = &bytes[bytes.len() - 2..];
        if tail.eq_ignore_ascii_case(b"AM") {
            (trimmed[..bytes.len() - 2].trim_end(), Some(false))
        } else if tail.eq_ignore_ascii_case(b"PM") {
            (trimmed[..bytes.len() - 2].trim_end(), Some(true))
        } else {
            (trimmed, None)
        }
    } else {
        (trimmed, None)
    };

    let mut parts = core.split(':');
    let h_str = parts.next()?;
    let m_str = parts.next()?;
    let s_opt = parts.next();
    if parts.next().is_some() {
        return None;
    }

    // Require 2-digit minutes on bare `H:MM` so ratios like `16:9` or `4:3` stay plain text.
    let valid_m_len = if am_pm.is_none() && s_opt.is_none() {
        m_str.len() == 2
    } else {
        (1..=2).contains(&m_str.len())
    };
    if h_str.is_empty()
        || h_str.len() > 2
        || !valid_m_len
        || !h_str.bytes().all(|b| b.is_ascii_digit())
        || !m_str.bytes().all(|b| b.is_ascii_digit())
    {
        return None;
    }

    let h_raw: u32 = h_str.parse().ok()?;
    let minute: u32 = m_str.parse().ok()?;
    if minute >= 60 {
        return None;
    }

    let hour = match am_pm {
        Some(is_pm) => {
            if !(1..=12).contains(&h_raw) {
                return None;
            }
            match (h_raw, is_pm) {
                (12, false) => 0,
                (12, true) => 12,
                (h, true) => h + 12,
                (h, false) => h,
            }
        }
        None => {
            if h_raw >= 24 {
                return None;
            }
            h_raw
        }
    };

    let has_seconds = s_opt.is_some();
    let seconds_f64 = s_opt.map_or(Some(0.0), parse_seconds)?;

    let raw = (f64::from(hour) * 3600.0 + f64::from(minute) * 60.0 + seconds_f64) / 86_400.0;
    let rounded = round_15_significant(raw);
    let serial = if !rounded.is_finite() || rounded < 0.0 {
        return None;
    } else if rounded >= 1.0 {
        // Keep sub-midnight fractional seconds strictly inside `[0.0, 1.0)` even if 15-digit
        // rounding would otherwise reach `1.0` (which `date_edit_text` would format as 01/01/1900).
        0.999_999_999_999_999
    } else {
        rounded
    };
    let fmt_id = match (am_pm.is_some(), has_seconds) {
        (true, false) => 18,  // h:mm AM/PM
        (true, true) => 19,   // h:mm:ss AM/PM
        (false, false) => 20, // h:mm
        (false, true) => 21,  // h:mm:ss
    };
    Some((serial, Some((fmt_id, None))))
}

/// `true` when the cell carries the Text number format (`@`).
pub fn is_explicit_text_style(style: &CellStyle) -> bool {
    style.num_fmt_id == 49
        || style
            .num_fmt_code
            .as_deref()
            .is_some_and(|code| code.trim() == "@")
}

/// Classifies what a user typed into a cell. `allow_invalid_formula_as_text` keeps a lone `=` as text.
pub fn classify_user_input(
    input: &str,
    culture: &NumberCulture,
    date1904: bool,
    cell_is_text_formatted: bool,
    allow_invalid_formula_as_text: bool,
) -> ClassifiedCellInput {
    if input.is_empty() {
        return ClassifiedCellInput::Empty;
    }

    // Leading apostrophe forces literal text (`'0518431563`, `'=SUM(A1)`).
    if let Some(literal) = input.strip_prefix('\'') {
        return ClassifiedCellInput::Text {
            text: literal.to_string(),
            force_text_format: true,
        };
    }

    if input.starts_with('=') {
        if allow_invalid_formula_as_text && input.trim() == "=" {
            return ClassifiedCellInput::Text {
                text: input.to_string(),
                force_text_format: false,
            };
        }
        return ClassifiedCellInput::Formula(input.to_string());
    }

    if cell_is_text_formatted || has_significant_leading_zero(input) {
        return ClassifiedCellInput::Text {
            text: input.to_string(),
            force_text_format: false,
        };
    }

    let trimmed = input.trim();
    if trimmed.eq_ignore_ascii_case("TRUE") {
        return ClassifiedCellInput::Bool(true);
    }
    if trimmed.eq_ignore_ascii_case("FALSE") {
        return ClassifiedCellInput::Bool(false);
    }
    if trimmed.starts_with('#') {
        if let Some(err) = CellError::parse(trimmed) {
            return ClassifiedCellInput::Error(err);
        }
    }

    if let Some((value, auto_format)) = try_parse_culture_number(input, culture)
        .or_else(|| try_parse_date(trimmed, culture, date1904))
        .or_else(|| try_parse_time(trimmed))
    {
        return ClassifiedCellInput::Number { value, auto_format };
    }

    ClassifiedCellInput::Text {
        text: input.to_string(),
        force_text_format: false,
    }
}
