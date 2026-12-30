//! Rendering of the numeric sections of an SSF format: decimals, scientific notation and fractions.
//!
//! The rules follow what Microsoft Excel's `TEXT` returned for the formats in Apache POI's
//! `NumberFormatTests.xlsx`, `NumberFormatApproxTests.xlsx` and `54686_fraction_formats.xls`.

use crate::culture::NumberCulture;
use crate::math::round_15_significant;
use crate::ssf::{BoundedOut, SsfToken};

/// Splits non-negative `val` into 15-significant-digit base-10 digits (no trailing-zero trimming)
/// and the power of ten of the first digit. `None` for zero.
fn significant_digits(val: f64) -> Option<(Vec<u8>, i32)> {
    let clean = round_15_significant(val.abs());
    if clean == 0.0 || !clean.is_finite() {
        return None;
    }
    let sci = format!("{clean:.14e}");
    let (mantissa, exp) = sci.split_once('e')?;
    let digits: Vec<u8> = mantissa.bytes().filter(u8::is_ascii_digit).collect();
    Some((digits, exp.parse().ok()?))
}

/// Rounds ASCII `digits` half up to the first `keep` ones. `true` when the carry added a digit,
/// so the power of ten of the first digit grows by one.
fn round_digits(digits: &mut Vec<u8>, keep: usize) -> bool {
    if keep >= digits.len() {
        return false;
    }
    let round_up = digits[keep] >= b'5';
    digits.truncate(keep);
    if !round_up {
        return false;
    }
    for d in digits.iter_mut().rev() {
        if *d == b'9' {
            *d = b'0';
        } else {
            *d += 1;
            return false;
        }
    }
    digits.insert(0, b'1');
    true
}

/// Rounds non-negative `val` to `frac_places` decimals using Excel's **15-significant-digit
/// base-10 round-half-away-from-zero** (`1.005` -> `"1.01"`, `2.345` -> `"2.35"`, `1e20` -> exact
/// zeros without IEEE 754 binary noise above `2^53`).
pub(crate) fn round_to_decimal_strings(val: f64, frac_places: usize) -> (String, String) {
    let zero = || ("0".to_string(), "0".repeat(frac_places));
    let Some((mut digits, mut exp10)) = significant_digits(val) else {
        return zero();
    };
    // Number of significant digits at or left of `10^(-frac_places)`.
    let places = i32::try_from(frac_places).unwrap_or(i32::MAX);
    let keep = exp10.saturating_add(1).saturating_add(places);
    let Ok(keep) = usize::try_from(keep) else {
        return zero();
    };
    if round_digits(&mut digits, keep) {
        exp10 += 1;
    }
    if digits.is_empty() {
        return zero();
    }
    let digit_at = |pos: i32| -> char {
        usize::try_from(pos)
            .ok()
            .and_then(|p| digits.get(p))
            .map_or('0', |&d| char::from(d))
    };
    let int: String = if exp10 < 0 {
        "0".to_string()
    } else {
        (0..=exp10).map(digit_at).collect()
    };
    let frac: String = (1..=places).map(|i| digit_at(exp10.saturating_add(i))).collect();
    (int, frac)
}

/// `d.ddE+XX` with at most `frac_digits` decimals and no trailing zeros.
fn trimmed_scientific(val: f64, frac_digits: usize, decimal_sep: char) -> String {
    let Some((mut digits, mut exp10)) = significant_digits(val) else {
        return "0".to_string();
    };
    if round_digits(&mut digits, frac_digits + 1) {
        exp10 += 1;
    }
    while digits.len() > 1 && digits.last() == Some(&b'0') {
        digits.pop();
    }
    let mut out = String::with_capacity(24);
    if val < 0.0 {
        out.push('-');
    }
    for (i, &d) in digits.iter().enumerate() {
        if i == 1 {
            out.push(decimal_sep);
        }
        out.push(char::from(d));
    }
    out.push('E');
    out.push(if exp10 < 0 { '-' } else { '+' });
    out.push_str(&format!("{:02}", exp10.unsigned_abs()));
    out
}

fn trimmed_fixed(val: f64, frac_places: usize, decimal_sep: char) -> String {
    let (int, frac) = round_to_decimal_strings(val, frac_places);
    let frac = frac.trim_end_matches('0');
    let mut out = String::with_capacity(int.len() + frac.len() + 2);
    if val < 0.0 {
        out.push('-');
    }
    out.push_str(&int);
    if !frac.is_empty() {
        out.push(decimal_sep);
        out.push_str(frac);
    }
    out
}

/// Characters, without the sign, that Excel's `General` format gives a number.
const GENERAL_WIDTH: usize = 11;

/// Formats a number as Excel's `General` cell format shows it in a wide column: 11 characters
/// besides the sign, in scientific notation when it is too large or small for that.
pub(crate) fn general_display(val: f64, decimal_sep: char) -> String {
    let Some((digits, exp10)) = significant_digits(val) else {
        return "0".to_string();
    };
    let significant = digits.iter().rposition(|&d| d != b'0').map_or(1, |p| p + 1) as i32;
    let decimals_needed = (significant - 1 - exp10).max(0);
    let fits = match exp10 {
        0..=10 => true,
        -4..=-1 => true,
        // Below 0.0001 Excel does not round digits away to stay in decimal notation.
        -9..=-5 => decimals_needed <= 9,
        _ => false,
    };
    if fits {
        let decimals = (9 - exp10.max(0)).max(0) as usize;
        let text = trimmed_fixed(val, decimals, decimal_sep);
        if text.trim_start_matches('-').chars().count() <= GENERAL_WIDTH {
            return text;
        }
    }
    // `1.23457E+11`, and one digit less for every extra digit in the exponent.
    let exp_len = if exp10.abs() >= 100 { 5 } else { 4 };
    trimmed_scientific(val, GENERAL_WIDTH - 2 - exp_len, decimal_sep)
}

/// Longest decimal notation, without the sign, that Excel uses when it converts a number to text.
const MAX_PLAIN_TEXT_LEN: i32 = 20;

/// Converts a number to text as `&`, `CONCAT` and the text functions do: all 15 significant
/// digits, in scientific notation when decimal notation takes more than 20 characters.
pub(crate) fn number_as_text(val: f64, decimal_sep: char) -> String {
    let Some((digits, exp10)) = significant_digits(val) else {
        return "0".to_string();
    };
    let significant = digits.iter().rposition(|&d| d != b'0').map_or(1, |p| p + 1) as i32;
    let plain_len = if exp10 < 0 { 1 - exp10 + significant } else { exp10 + 1 };
    if plain_len > MAX_PLAIN_TEXT_LEN {
        trimmed_scientific(val, 14, decimal_sep)
    } else {
        trimmed_fixed(val, (significant - 1 - exp10).max(0) as usize, decimal_sep)
    }
}

fn is_placeholder(tok: &SsfToken) -> bool {
    matches!(tok, SsfToken::Placeholder(_))
}

fn placeholder_count(tokens: &[SsfToken]) -> usize {
    tokens.iter().filter(|t| is_placeholder(t)).count()
}

fn has_placeholder(tokens: &[SsfToken], wanted: char) -> bool {
    tokens.iter().any(|t| matches!(t, SsfToken::Placeholder(ch) if *ch == wanted))
}

/// `true` when a comma stands between two placeholders of `tokens`.
fn groups_thousands(tokens: &[SsfToken]) -> bool {
    let (Some(first), Some(last)) = (
        tokens.iter().position(is_placeholder),
        tokens.iter().rposition(is_placeholder),
    ) else {
        return false;
    };
    tokens[first..=last].iter().any(|t| matches!(t, SsfToken::Comma))
}

fn trailing_comma_count(tokens: &[SsfToken]) -> usize {
    match tokens.iter().rposition(is_placeholder) {
        Some(last) => tokens[last..].iter().filter(|t| matches!(t, SsfToken::Comma)).count(),
        None => 0,
    }
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum MissingDigit {
    /// `0` shows a zero, `?` a space and `#` nothing.
    ByPlaceholder,
    /// Every placeholder shows a zero: the mantissa of zero in scientific notation.
    Zero,
}

/// Writes `digits` (no leading zeros) right-aligned into the placeholders of `tokens`, together with
/// the literals around them. Digits that find no placeholder go before the first one.
fn push_integer(
    out: &mut BoundedOut,
    tokens: &[SsfToken],
    digits: &str,
    group_sep: Option<char>,
    comma: char,
    missing: MissingDigit,
) -> Option<()> {
    let digits = digits.as_bytes();
    let slots = placeholder_count(tokens);
    let total = slots.max(digits.len());
    let mut slot = 0usize;
    let mut push_slot = |out: &mut BoundedOut, ph: char| -> Option<()> {
        let from_right = total - 1 - slot;
        slot += 1;
        let shown = if from_right < digits.len() {
            char::from(digits[digits.len() - 1 - from_right])
        } else {
            match ph {
                '0' => '0',
                _ if missing == MissingDigit::Zero => '0',
                '?' => ' ',
                _ => return Some(()),
            }
        };
        out.push_char(shown)?;
        if let Some(sep) = group_sep {
            if from_right > 0 && from_right % 3 == 0 {
                out.push_char(if shown == ' ' { ' ' } else { sep })?;
            }
        }
        Some(())
    };

    let mut seen_placeholder = false;
    for tok in tokens {
        match tok {
            SsfToken::Placeholder(ph) => {
                if !seen_placeholder {
                    seen_placeholder = true;
                    for _ in slots..total {
                        push_slot(out, '0')?;
                    }
                }
                push_slot(out, *ph)?;
            }
            SsfToken::Comma if !seen_placeholder => out.push_char(comma)?,
            other => out.push_literal_token(other)?,
        }
    }
    if !seen_placeholder {
        for &d in digits {
            out.push_char(char::from(d))?;
        }
    }
    Some(())
}

/// Writes the decimals `digits` (one per placeholder) and the literals around them.
fn push_fraction_digits(out: &mut BoundedOut, tokens: &[SsfToken], digits: &str) -> Option<()> {
    let digits = digits.as_bytes();
    let significant = digits.iter().rposition(|&d| d != b'0').map_or(0, |p| p + 1);
    let fixed = tokens
        .iter()
        .filter_map(|t| match t {
            SsfToken::Placeholder(ch) => Some(*ch),
            _ => None,
        })
        .enumerate()
        .filter(|&(_, ch)| ch != '#')
        .last()
        .map_or(0, |(i, _)| i + 1);
    let keep = significant.max(fixed);
    let mut index = 0usize;
    for tok in tokens {
        if let SsfToken::Placeholder(ph) = tok {
            if index < keep {
                let digit = digits.get(index).map_or('0', |&d| char::from(d));
                out.push_char(if index >= significant && *ph == '?' { ' ' } else { digit })?;
            }
            index += 1;
        } else {
            out.push_literal_token(tok)?;
        }
    }
    Some(())
}

fn strip_leading_zeros(digits: &str) -> &str {
    digits.trim_start_matches('0')
}

fn has_nonzero_digit(digits: &str) -> bool {
    digits.bytes().any(|b| b != b'0')
}

/// Splits `tokens` at the first decimal point: `(integer tokens, decimal tokens)`.
fn split_at_decimal_point(tokens: &[SsfToken]) -> (&[SsfToken], Option<&[SsfToken]>) {
    match tokens.iter().position(|t| matches!(t, SsfToken::DecimalPoint)) {
        Some(dp) => (&tokens[..dp], Some(&tokens[dp + 1..])),
        None => (tokens, None),
    }
}

pub(crate) fn try_format_numeric_tokens(
    tokens: &[SsfToken],
    magnitude: f64,
    prepend_minus: bool,
    culture: &NumberCulture,
    max_chars: usize,
) -> Option<String> {
    if let Some(exp_pos) = tokens
        .iter()
        .position(|t| matches!(t, SsfToken::Exponent { .. }))
    {
        return format_scientific(tokens, exp_pos, magnitude, prepend_minus, culture, max_chars);
    }
    if let Some(parts) = FractionParts::parse(tokens) {
        return format_fraction(&parts, magnitude, prepend_minus, culture, max_chars);
    }

    let (int_tokens, frac_tokens) = split_at_decimal_point(tokens);
    let mut scaled = magnitude;
    for _ in tokens.iter().filter(|t| matches!(t, SsfToken::Percent)) {
        scaled = round_15_significant(scaled * 100.0);
    }
    let scale_commas =
        trailing_comma_count(int_tokens) + frac_tokens.map_or(0, trailing_comma_count);
    for _ in 0..scale_commas {
        scaled /= 1000.0;
    }

    let decimals = frac_tokens.map_or(0, placeholder_count);
    if decimals > max_chars {
        return None;
    }
    let (int_digits, frac_digits) = round_to_decimal_strings(scaled, decimals);
    let has_slots = tokens.iter().any(is_placeholder);

    let mut out = BoundedOut::with_capacity(int_digits.len() + tokens.len() + 16, max_chars);
    // Excel drops the sign of a number that rounds to zero.
    if prepend_minus && (has_nonzero_digit(&int_digits) || has_nonzero_digit(&frac_digits)) {
        out.push_char('-')?;
    }
    push_integer(
        &mut out,
        int_tokens,
        if has_slots { strip_leading_zeros(&int_digits) } else { "" },
        groups_thousands(int_tokens).then_some(culture.group_sep),
        culture.group_sep,
        MissingDigit::ByPlaceholder,
    )?;
    if let Some(frac_tokens) = frac_tokens {
        out.push_char(culture.decimal_sep)?;
        push_fraction_digits(&mut out, frac_tokens, &frac_digits)?;
    }
    Some(out.into_string())
}

fn format_scientific(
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
    let (int_tokens, frac_tokens) = split_at_decimal_point(&tokens[..exp_pos]);
    let exp_tokens = &tokens[exp_pos + 1..];
    let int_slots = placeholder_count(int_tokens);
    let decimals = frac_tokens.map_or(0, placeholder_count);
    if int_slots > max_chars || decimals > max_chars {
        return None;
    }

    // The exponent is a multiple of the number of integer placeholders (`##0.0E+0` -> powers of 1000).
    let step = i32::try_from(int_slots.max(1)).ok()?;
    let (int_digits, frac_digits, exponent) = match significant_digits(magnitude) {
        None => (String::new(), "0".repeat(decimals), 0),
        Some((mut digits, mut exp10)) => {
            let mut exponent = exp10.div_euclid(step) * step;
            let kept = (exp10 - exponent + 1) as usize + decimals;
            if round_digits(&mut digits, kept) {
                exp10 += 1;
                exponent = exp10.div_euclid(step) * step;
            }
            let int_len = (exp10 - exponent + 1) as usize;
            digits.resize(int_len + decimals, b'0');
            let text: String = digits.iter().map(|&d| char::from(d)).collect();
            (text[..int_len].to_string(), text[int_len..].to_string(), exponent)
        }
    };
    let is_zero = int_digits.is_empty();

    let mut out = BoundedOut::with_capacity(32, max_chars);
    if prepend_minus && !is_zero {
        out.push_char('-')?;
    }
    push_integer(
        &mut out,
        int_tokens,
        &int_digits,
        groups_thousands(int_tokens).then_some(culture.group_sep),
        culture.group_sep,
        if is_zero { MissingDigit::Zero } else { MissingDigit::ByPlaceholder },
    )?;
    if let Some(frac_tokens) = frac_tokens {
        out.push_char(culture.decimal_sep)?;
        push_fraction_digits(&mut out, frac_tokens, &frac_digits)?;
    }
    out.push_char(if upper { 'E' } else { 'e' })?;
    let first_slot = exp_tokens.iter().position(is_placeholder).unwrap_or(0);
    for tok in &exp_tokens[..first_slot] {
        out.push_literal_token(tok)?;
    }
    if exponent < 0 {
        out.push_char('-')?;
    } else if always_sign {
        out.push_char('+')?;
    }
    push_integer(
        &mut out,
        &exp_tokens[first_slot..],
        &exponent.unsigned_abs().to_string(),
        None,
        culture.group_sep,
        MissingDigit::ByPlaceholder,
    )?;
    Some(out.into_string())
}

enum Denominator<'a> {
    /// `?`, `#` or `0` placeholders: the best denominator with that many digits.
    Variable(&'a [SsfToken]),
    /// Written out in the format (`# ??/16`), followed by the rest of its literal token.
    Fixed { value: u64, text: String, rest: &'a str },
}

/// The pieces of `<prefix><int><sep><num><before>/<after><den><suffix>`.
struct FractionParts<'a> {
    prefix: &'a [SsfToken],
    /// Empty for an improper fraction (`?/?`).
    int: &'a [SsfToken],
    sep: &'a [SsfToken],
    num: &'a [SsfToken],
    before_slash: &'a [SsfToken],
    after_slash: &'a [SsfToken],
    /// Literal characters between the slash and a written-out denominator.
    after_slash_text: &'a str,
    den: Denominator<'a>,
    suffix: &'a [SsfToken],
}

impl<'a> FractionParts<'a> {
    /// `None` when the section is not a fraction format.
    fn parse(tokens: &'a [SsfToken]) -> Option<Self> {
        if tokens
            .iter()
            .any(|t| matches!(t, SsfToken::DecimalPoint | SsfToken::Percent))
        {
            return None;
        }
        let slash = tokens.iter().position(|t| matches!(t, SsfToken::Slash))?;
        let (left, right) = (&tokens[..slash], &tokens[slash + 1..]);
        if right.iter().any(|t| matches!(t, SsfToken::Slash)) {
            return None;
        }

        let num_end = left.iter().rposition(is_placeholder)? + 1;
        let num_start = left[..num_end]
            .iter()
            .rposition(|t| !is_placeholder(t))
            .map_or(0, |p| p + 1);
        let before_num = &left[..num_start];
        let (prefix, int, sep) = match (
            before_num.iter().position(is_placeholder),
            before_num.iter().rposition(is_placeholder),
        ) {
            (Some(first), Some(last)) => (
                &before_num[..first],
                &before_num[first..=last],
                &before_num[last + 1..],
            ),
            _ => (before_num, &before_num[..0], &before_num[..0]),
        };

        let literals = right
            .iter()
            .take_while(|t| match t {
                SsfToken::QuotedLiteral(_) => true,
                SsfToken::Literal(s) => !s.bytes().any(|b| b.is_ascii_digit()),
                _ => false,
            })
            .count();
        let after_slash = &right[..literals];
        let den_tokens = &right[literals..];
        let (den, after_slash_text, suffix) = match den_tokens.first()? {
            SsfToken::Placeholder(_) => {
                let len = den_tokens.iter().take_while(|t| is_placeholder(t)).count();
                (Denominator::Variable(&den_tokens[..len]), "", &den_tokens[len..])
            }
            SsfToken::Literal(first) => {
                let digits_at = first.bytes().position(|b| b.is_ascii_digit())?;
                let (lead, rest) = first.split_at(digits_at);
                if lead.chars().any(char::is_alphabetic) {
                    return None;
                }
                let (value, text, rest, used) = fixed_denominator(den_tokens, rest)?;
                (Denominator::Fixed { value, text, rest }, lead, &den_tokens[used..])
            }
            _ => return None,
        };
        if suffix.iter().any(is_placeholder) {
            return None;
        }
        Some(Self {
            prefix,
            int,
            sep,
            num: &left[num_start..num_end],
            before_slash: &left[num_end..],
            after_slash,
            after_slash_text,
            den,
            suffix,
        })
    }

    fn uses_spaces(&self) -> bool {
        has_placeholder(self.int, '?') || has_placeholder(self.num, '?')
    }

    fn push_tail(&self, out: &mut BoundedOut) -> Option<()> {
        if let Denominator::Fixed { rest, .. } = self.den {
            out.push_str(rest)?;
        }
        out.push_literal_tokens(self.suffix)
    }

    fn push_num_and_den(&self, out: &mut BoundedOut, num: u64, den: u64, comma: char) -> Option<()> {
        let missing = MissingDigit::ByPlaceholder;
        push_integer(out, self.num, &num.to_string(), None, comma, missing)?;
        out.push_literal_tokens(self.before_slash)?;
        out.push_char('/')?;
        out.push_literal_tokens(self.after_slash)?;
        out.push_str(self.after_slash_text)?;
        match &self.den {
            Denominator::Fixed { text, .. } => out.push_str(text),
            Denominator::Variable(slots) => {
                let digits = den.to_string();
                let blanks = slots.len().saturating_sub(digits.len());
                if has_placeholder(slots, '0') {
                    out.push_repeated('0', blanks)?;
                    out.push_str(&digits)
                } else {
                    // A denominator is left-aligned, unlike the numerator.
                    out.push_str(&digits)?;
                    let padded = slots[..blanks]
                        .iter()
                        .filter(|t| matches!(t, SsfToken::Placeholder('?')))
                        .count();
                    out.push_repeated(' ', padded)
                }
            }
        }
    }

    /// Characters from the end of the integer part to the end of the denominator.
    fn fraction_width(&self) -> usize {
        let den = match &self.den {
            Denominator::Fixed { text, .. } => text.len(),
            Denominator::Variable(slots) => slots.len(),
        };
        literal_width(self.sep)
            + self.num.len()
            + literal_width(self.before_slash)
            + 1
            + literal_width(self.after_slash)
            + self.after_slash_text.chars().count()
            + den
    }
}

fn literal_width(tokens: &[SsfToken]) -> usize {
    tokens
        .iter()
        .map(|t| match t {
            SsfToken::Literal(s) | SsfToken::QuotedLiteral(s) => s.chars().count(),
            _ => 0,
        })
        .sum()
}

/// Reads the denominator that starts with `first` (the digits of `tokens[0]`) and may go on in the
/// next tokens, because `0` is a placeholder token: `(value, digits, rest of the token, tokens used)`.
fn fixed_denominator<'a>(
    tokens: &'a [SsfToken],
    first: &'a str,
) -> Option<(u64, String, &'a str, usize)> {
    let digit_len = |s: &str| s.bytes().take_while(u8::is_ascii_digit).count();
    let (digits, mut rest) = first.split_at(digit_len(first));
    let mut text = digits.to_string();
    let mut used = 1usize;
    while rest.is_empty() {
        match tokens.get(used) {
            Some(SsfToken::Placeholder('0')) => text.push('0'),
            Some(SsfToken::Literal(s)) if digit_len(s) > 0 => {
                let (more, after) = s.split_at(digit_len(s));
                text.push_str(more);
                rest = after;
            }
            _ => break,
        }
        used += 1;
    }
    let value: u64 = text.parse().ok()?;
    (value > 0).then_some((value, text, rest, used))
}

/// The last continued-fraction convergent `num/den` of `0 <= x < 1` with `den <= max_den`. A closer
/// fraction may exist (`2/9` for 0.2338 where this gives `1/4`), but this is the one Excel shows.
fn last_convergent(x: f64, max_den: u64) -> (u64, u64) {
    let (mut p_prev, mut q_prev) = (0u64, 1u64);
    let (mut p, mut q) = (1u64, 0u64);
    let mut rest = x;
    for _ in 0..64 {
        let whole = rest.floor();
        if whole > max_den as f64 {
            break;
        }
        let a = whole as u64;
        let next_q = a.saturating_mul(q).saturating_add(q_prev);
        if next_q > max_den {
            break;
        }
        let next_p = a.saturating_mul(p).saturating_add(p_prev);
        (p_prev, q_prev) = (p, q);
        (p, q) = (next_p, next_q);
        if ((p as f64) / (q as f64) - x).abs() < 1e-12 || rest - whole < 1e-10 {
            break;
        }
        rest = 1.0 / (rest - whole);
    }
    (p, q)
}

fn format_fraction(
    parts: &FractionParts<'_>,
    magnitude: f64,
    prepend_minus: bool,
    culture: &NumberCulture,
    max_chars: usize,
) -> Option<String> {
    let clean = round_15_significant(magnitude.abs());
    let approximate = |x: f64| -> (u64, u64) {
        match &parts.den {
            Denominator::Fixed { value, .. } => ((x * (*value as f64)).round() as u64, *value),
            Denominator::Variable(slots) => {
                let digits = slots.len().min(9) as u32;
                last_convergent(x, 10u64.pow(digits) - 1)
            }
        }
    };
    // Every `f64` from 2^53 up is an integer.
    let is_huge = clean >= (1u64 << 53) as f64;
    let floor = if is_huge { 0.0 } else { clean.floor() };
    let (mut num, den) = if is_huge { (0, 1) } else { approximate(clean - floor) };
    let mut whole = floor as u64;
    if num >= den {
        whole += num / den;
        num %= den;
    }
    let whole_digits = if is_huge {
        round_to_decimal_strings(clean, 0).0
    } else {
        whole.to_string()
    };
    let comma = culture.group_sep;

    let mut out = BoundedOut::with_capacity(32, max_chars);
    // Unlike a decimal format, a fraction keeps the sign of a number that rounds to zero.
    if prepend_minus {
        out.push_char('-')?;
    }
    out.push_literal_tokens(parts.prefix)?;

    if parts.int.is_empty() {
        let den = if num == 0 && matches!(parts.den, Denominator::Variable(_)) { 1 } else { den };
        if is_huge {
            out.push_str(&whole_digits)?;
            out.push_literal_tokens(parts.before_slash)?;
            out.push_char('/')?;
            out.push_literal_tokens(parts.after_slash)?;
            out.push_char('1')?;
        } else {
            parts.push_num_and_den(&mut out, whole.saturating_mul(den).saturating_add(num), den, comma)?;
        }
        parts.push_tail(&mut out)?;
        return Some(out.into_string());
    }

    let group_sep = groups_thousands(parts.int).then_some(culture.group_sep);
    let missing = MissingDigit::ByPlaceholder;
    if num == 0 && !has_placeholder(parts.num, '0') {
        // A whole number: the fraction leaves blank space of its width when it has a `?`.
        push_integer(&mut out, parts.int, &whole_digits, group_sep, comma, missing)?;
        let blank = parts.uses_spaces()
            || matches!(&parts.den, Denominator::Variable(slots) if has_placeholder(slots, '?'));
        if blank {
            out.push_repeated(' ', parts.fraction_width())?;
        }
    } else {
        let hides_int = whole_digits == "0"
            && !has_placeholder(parts.int, '0')
            && !(clean == 0.0 && has_placeholder(parts.int, '?'));
        if hides_int {
            push_integer(&mut out, parts.int, "", None, comma, missing)?;
            if parts.uses_spaces() {
                out.push_repeated(' ', literal_width(parts.sep))?;
            }
        } else {
            push_integer(&mut out, parts.int, &whole_digits, group_sep, comma, missing)?;
            out.push_literal_tokens(parts.sep)?;
        }
        let den = if num == 0 && matches!(parts.den, Denominator::Variable(_)) { 1 } else { den };
        parts.push_num_and_den(&mut out, num, den, comma)?;
    }
    parts.push_tail(&mut out)?;
    Some(out.into_string())
}
