//! Locale-aware user cell input classification matching RSpreadsheet's Web/WASM engine.

use rspreadsheet_locale::{
    NumberCulture, parse_date_input, round_15_significant, try_read_strict,
};
use rspreadsheet_model::{CellError, CellStyle};

pub(crate) type AutoFormat = (u16, Option<&'static str>);

#[derive(Clone, Debug)]
pub(crate) enum ClassifiedInput {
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

#[inline]
fn has_significant_leading_zero(s: &str) -> bool {
    let trimmed = s.trim();
    let bytes = trimmed.as_bytes();
    let digits = match bytes.first() {
        Some(b'+' | b'-') => &bytes[1..],
        _ => bytes,
    };
    digits.len() >= 2 && digits[0] == b'0' && digits.iter().all(u8::is_ascii_digit)
}

#[inline]
fn exceeds_15_significant_digits(s: &str) -> bool {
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

fn try_parse_culture_number(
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

fn try_parse_date(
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
    let format = match (day_first, serial.fract() != 0.0) {
        (true, false) => (14, None),
        (true, true) => (164, Some("dd/mm/yyyy hh:mm")),
        (false, false) => (164, Some("mm/dd/yyyy")),
        (false, true) => (164, Some("mm/dd/yyyy hh:mm")),
    };
    Some((serial, Some(format)))
}

fn try_parse_time(input: &str) -> Option<(f64, Option<AutoFormat>)> {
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
    let seconds_f64 = match s_opt {
        None => 0.0,
        Some(sec_part) => {
            if sec_part.is_empty() {
                return None;
            }
            let (whole_s, frac_s) = match sec_part.split_once('.') {
                Some((w, f)) => {
                    if w.is_empty()
                        || w.len() > 2
                        || f.is_empty()
                        || !w.bytes().all(|b| b.is_ascii_digit())
                        || !f.bytes().all(|b| b.is_ascii_digit())
                    {
                        return None;
                    }
                    (w, Some(f))
                }
                None => {
                    if sec_part.len() > 2 || !sec_part.bytes().all(|b| b.is_ascii_digit()) {
                        return None;
                    }
                    (sec_part, None)
                }
            };
            let sec_int: u32 = whole_s.parse().ok()?;
            if sec_int >= 60 {
                return None;
            }
            let frac = match frac_s {
                None => 0.0,
                Some(f) => format!("0.{f}").parse::<f64>().ok()?,
            };
            f64::from(sec_int) + frac
        }
    };

    let raw = (f64::from(hour) * 3600.0 + f64::from(minute) * 60.0 + seconds_f64) / 86_400.0;
    let rounded = round_15_significant(raw);
    let serial = if !rounded.is_finite() || rounded < 0.0 {
        return None;
    } else if rounded >= 1.0 {
        0.999_999_999_999_999
    } else {
        rounded
    };
    let fmt_id = match (am_pm.is_some(), has_seconds) {
        (true, false) => 18,
        (true, true) => 19,
        (false, false) => 20,
        (false, true) => 21,
    };
    Some((serial, Some((fmt_id, None))))
}

#[inline]
pub(crate) fn is_explicit_text_style(style: &CellStyle) -> bool {
    style.num_fmt_id == 49
        || style
            .num_fmt_code
            .as_deref()
            .is_some_and(|code| code.trim() == "@")
}

pub(crate) fn classify_user_input(
    input: &str,
    culture: &NumberCulture,
    date1904: bool,
    cell_is_text_formatted: bool,
) -> ClassifiedInput {
    if input.is_empty() {
        return ClassifiedInput::Empty;
    }

    if let Some(literal) = input.strip_prefix('\'') {
        return ClassifiedInput::Text {
            text: literal.to_string(),
            force_text_format: true,
        };
    }

    if input.starts_with('=') {
        return ClassifiedInput::Formula(input.to_string());
    }

    if cell_is_text_formatted || has_significant_leading_zero(input) {
        return ClassifiedInput::Text {
            text: input.to_string(),
            force_text_format: false,
        };
    }

    let trimmed = input.trim();
    if trimmed.eq_ignore_ascii_case("TRUE") {
        return ClassifiedInput::Bool(true);
    }
    if trimmed.eq_ignore_ascii_case("FALSE") {
        return ClassifiedInput::Bool(false);
    }
    if trimmed.starts_with('#') {
        if let Some(err) = CellError::parse(trimmed) {
            return ClassifiedInput::Error(err);
        }
    }

    if let Some((value, auto_format)) = try_parse_culture_number(input, culture)
        .or_else(|| try_parse_date(trimmed, culture, date1904))
        .or_else(|| try_parse_time(trimmed))
    {
        return ClassifiedInput::Number { value, auto_format };
    }

    ClassifiedInput::Text {
        text: input.to_string(),
        force_text_format: false,
    }
}
