//! Reading a number that is written as text, as `VALUE` does.

use crate::culture::{LocaleId, NumberCulture};
use crate::math::round_15_significant;

fn is_currency_symbol(ch: char) -> bool {
    matches!(ch, '$' | '€' | '£' | '¥' | '₫')
}

/// Digits, with groups of three when `group_sep` occurs, an optional fraction and exponent.
fn parse_unsigned(text: &str, decimal_sep: char, group_sep: char) -> Option<f64> {
    let (mantissa, exponent) = match text.find(['e', 'E']) {
        Some(at) => (&text[..at], Some(&text[at + 1..])),
        None => (text, None),
    };
    let (int, frac) = match mantissa.split_once(decimal_sep) {
        Some((int, frac)) => (int, frac),
        None => (mantissa, ""),
    };
    let all_digits = |s: &str| s.bytes().all(|b| b.is_ascii_digit());
    if (int.is_empty() && frac.is_empty()) || !all_digits(frac) {
        return None;
    }
    let mut plain = String::with_capacity(text.len() + 1);
    for (i, group) in int.split(group_sep).enumerate() {
        let grouped = i > 0 || int.contains(group_sep);
        let len_ok = !grouped || group.len() == 3 || (i == 0 && (1..=3).contains(&group.len()));
        if !len_ok || !all_digits(group) {
            return None;
        }
        plain.push_str(group);
    }
    if !frac.is_empty() {
        plain.push('.');
        plain.push_str(frac);
    }
    if let Some(exponent) = exponent {
        let digits = exponent.strip_prefix(['+', '-']).unwrap_or(exponent);
        if digits.is_empty() || !all_digits(digits) {
            return None;
        }
        plain.push('e');
        plain.push_str(exponent);
    }
    plain.parse::<f64>().ok().filter(|v| v.is_finite())
}

/// `"1 1/2"`: a whole number, a space and a fraction. A fraction alone (`"1/2"`) is a date.
fn parse_mixed_fraction(text: &str) -> Option<f64> {
    let (whole, fraction) = text.split_once(' ')?;
    let (numerator, denominator) = fraction.trim_start().split_once('/')?;
    let part = |s: &str| {
        let plain = !s.is_empty() && s.len() <= 5 && s.bytes().all(|b| b.is_ascii_digit());
        plain.then(|| s.parse::<f64>().ok()).flatten()
    };
    let (numerator, denominator) = (part(numerator)?, part(denominator)?);
    (denominator != 0.0).then_some(part(whole)? + numerator / denominator)
}

fn strip_sign(text: &str) -> (Option<bool>, &str) {
    if let Some(rest) = text.strip_prefix('-') {
        (Some(true), rest.trim_start())
    } else if let Some(rest) = text.strip_prefix('+') {
        (Some(false), rest.trim_start())
    } else {
        (None, text)
    }
}

fn parse_signed(text: &str, decimal_sep: char, group_sep: char) -> Option<f64> {
    let mut s = text.trim();
    let in_parentheses = s.strip_prefix('(').and_then(|t| t.strip_suffix(')'));
    if let Some(inner) = in_parentheses {
        s = inner.trim();
    }
    let (mut sign, mut s) = strip_sign(s);
    if let (None, Some(rest)) = (sign, s.strip_suffix('-')) {
        (sign, s) = (Some(true), rest.trim_end());
    }
    let mut inner_sign = None;
    if let Some(rest) = s.strip_prefix(is_currency_symbol) {
        (inner_sign, s) = strip_sign(rest.trim_start());
    } else if let Some(rest) = s.strip_suffix(is_currency_symbol) {
        s = rest.trim_end();
    }
    if (sign.is_some() && inner_sign.is_some())
        || (in_parentheses.is_some() && (sign.is_some() || inner_sign.is_some()))
    {
        return None;
    }
    let value = parse_unsigned(s, decimal_sep, group_sep).or_else(|| parse_mixed_fraction(s))?;
    let negative = in_parentheses.is_some() || sign.or(inner_sign) == Some(true);
    Some(if negative && value != 0.0 { -value } else { value })
}

/// Reads a number written with the separators of `culture`, with an optional sign or parentheses,
/// currency symbol and percent sign: `"1,234.5"`, `"($1,000)"`, `"25%"`, `"1e3"` for `en-US`,
/// `"1.234,5"` for `vi-VN`. Dates and times are not numbers here.
///
/// Under `vi-VN` a text that is no number with a decimal comma may still use a decimal point
/// (`"3.14"`, but `"1.234"` is 1234), as in [`NumberCulture::try_parse_number`].
pub fn parse_number_text(text: &str, culture: &NumberCulture) -> Option<f64> {
    let trimmed = text.trim();
    let (core, percent) = match trimmed.strip_suffix('%') {
        Some(rest) => (rest.trim_end(), true),
        None => (trimmed, false),
    };
    let mut value = parse_signed(core, culture.decimal_sep, culture.group_sep);
    if value.is_none() && culture.locale == LocaleId::ViVn {
        value = parse_signed(core, culture.group_sep, culture.decimal_sep);
    }
    let value = value?;
    Some(if percent { round_15_significant(value / 100.0) } else { value })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_numbers_with_the_separators_of_the_culture() {
        let us = |t: &str| parse_number_text(t, &NumberCulture::EN_US);
        assert_eq!(us("1,234.5"), Some(1234.5));
        assert_eq!(us(" 12 "), Some(12.0));
        assert_eq!(us("12,34"), None);
        assert_eq!(us("1,2345"), None);
        assert_eq!(us("1.234,5"), None);
        assert_eq!(us("($1,000)"), Some(-1000.0));
        assert_eq!(us("-$5"), Some(-5.0));
        assert_eq!(us("$-5"), Some(-5.0));
        assert_eq!(us("(-5)"), None);
        assert_eq!(us("5-"), Some(-5.0));
        assert_eq!(us("$5 -"), Some(-5.0));
        assert_eq!(us("-5-"), None);
        assert_eq!(us("1 1/2"), Some(1.5));
        assert_eq!(us("-0 1/4"), Some(-0.25));
        assert_eq!(us("1/2"), None);
        assert_eq!(us("1 1/0"), None);
        assert_eq!(us("12€"), Some(12.0));
        assert_eq!(us("25 %"), Some(0.25));
        assert_eq!(us("1e-5"), Some(1e-5));
        assert_eq!(us(".5"), Some(0.5));
        assert_eq!(us("5."), Some(5.0));
        for bad in ["", "%", ".", "inf", "nan", "1e", "1e400", "--1", "0x10", "1 000"] {
            assert_eq!(us(bad), None, "{bad:?}");
        }

        let vi = |t: &str| parse_number_text(t, &NumberCulture::VI_VN_PINNED);
        assert_eq!(vi("1.234,5"), Some(1234.5));
        assert_eq!(vi("1.234"), Some(1234.0));
        assert_eq!(vi("1,5"), Some(1.5));
        assert_eq!(vi("3.15"), Some(3.15));
        assert_eq!(vi("1,234.5"), Some(1234.5));
        assert_eq!(vi("1.500 ₫"), Some(1500.0));
        assert_eq!(vi("12,5%"), Some(0.125));
    }
}
