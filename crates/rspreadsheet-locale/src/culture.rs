//! Locale-pinned number parsing and formatting inspired by ReoGrid's `NumberCulture` architecture.
//!
//! Numbers typed and shown in cells use `vi-VN` on every machine (decimal comma `,`, dot thousands `.`),
//! falling back to dot-decimal (`.`, `,`) only when the string cannot be read as a valid `vi-VN` number.

use crate::math::round_15_significant;

/// Target cell data format category for [`NumberCulture::normalize_input`], mirroring
/// ReoGrid's `CellDataFormatFlag`.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug, Default)]
pub enum CellFormatKind {
    #[default]
    General,
    Number,
    Percent,
    Currency,
    Text,
    DateTime,
}

/// Locale separators governing number display, formula argument separators, and pinned `vi-VN` input parsing.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct NumberCulture {
    /// Decimal separator (`','` for `vi-VN`, `'.'` for `en-US`).
    pub decimal_sep: char,
    /// Thousands group separator (`'.'` for `vi-VN`, `','` for `en-US`).
    pub group_sep: char,
    /// Formula argument separator (`';'` for `vi-VN` display, `','` for `en-US` and OpenXML storage).
    pub list_sep: char,
}

impl Default for NumberCulture {
    fn default() -> Self {
        Self::VI_VN_PINNED
    }
}

impl NumberCulture {
    /// Pinned `vi-VN` culture (`decimal_sep: ','`, `group_sep: '.'`, `list_sep: ';'`).
    pub const VI_VN_PINNED: Self = Self {
        decimal_sep: ',',
        group_sep: '.',
        list_sep: ';',
    };

    /// Standard `en-US` / invariant OpenXML culture (`decimal_sep: '.'`, `group_sep: ','`, `list_sep: ','`).
    pub const EN_US: Self = Self {
        decimal_sep: '.',
        group_sep: ',',
        list_sep: ',',
    };

    /// Strict bare-number parser matching `NumberCulture.TryParseInput` in `NumberCulture.cs`
    /// (does NOT strip trailing `'%'`; tries `vi-VN` `(dec=',', grp='.')` first, then `(dec='.', grp=',')`).
    ///
    /// Examples:
    /// - `"1234,5"` -> `Some(1234.5)`
    /// - `"1.234,5"` -> `Some(1234.5)`
    /// - `"1.234"` -> `Some(1234.0)` (`vi-VN` thousands group of 3 digits!)
    /// - `"1,234"` -> `Some(1.234)` (`vi-VN` decimal comma!)
    /// - `"1234.5"`, `"3.14"`, `"0.123"`, `"1,234.5"` -> fallback dot-decimal (`1234.5`, `3.14`, `0.123`, `1234.5`)
    pub fn try_parse_number(text: &str) -> Option<f64> {
        let s = text.trim();
        if s.is_empty() {
            return None;
        }
        try_read_strict(s, ',', '.').or_else(|| try_read_strict(s, '.', ','))
    }

    /// Parses user-typed cell text using pinned `vi-VN` priority, supporting optional trailing `'%'`.
    ///
    /// - Ignores empty strings and formula inputs starting with `'='`.
    /// - When a trailing `'%'` is present (e.g. `"12,5%"`), returns `(0.125, true)` with the value
    ///   already divided by `100.0` (rounded to 15 significant digits) ready for `CellValue::Number`,
    ///   plus `is_percent = true` so callers can auto-assign a percentage display format on General cells.
    pub fn try_parse_pinned_input(text: &str) -> Option<(f64, bool)> {
        if text.is_empty() || text.starts_with('=') || text.trim_start().starts_with('=') {
            return None;
        }
        let (core, is_percent) = try_split_percent(text)?;
        let raw = Self::try_parse_number(core)?;
        let value = if is_percent {
            round_15_significant(raw / 100.0)
        } else {
            raw
        };
        Some((value, is_percent))
    }

    /// Detects when typed text is a valid number whose pinned `vi-VN` reading differs from the
    /// host machine's convention (`(machine_dec, machine_grp)`), matching `NumberCulture.TryGetMachineConflict`.
    ///
    /// For example, `"1,000"` on an `en-US` machine (`machine_dec = '.'`, `machine_grp = ','`)
    /// returns `Some((1.0, 1000.0))` (`pinned = 1.0`, `machine = 1000.0`).
    pub fn detect_machine_conflict(
        text: &str,
        machine_dec: char,
        machine_grp: char,
    ) -> Option<(f64, f64)> {
        if text.is_empty()
            || text.starts_with('=')
            || text.trim_start().starts_with('=')
            || machine_dec == machine_grp
        {
            return None;
        }
        let (core, _) = try_split_percent(text)?;
        let pinned = Self::try_parse_number(core)?;
        let machine = try_read_strict(core, machine_dec, machine_grp)?;
        if machine != pinned {
            Some((pinned, machine))
        } else {
            None
        }
    }

    /// Formats a number into the pinned `vi-VN` edit string opened in the cell editor
    /// (`NumberCulture.EditText`): decimal comma `','`, no grouping dots, 15-digit clean representation
    /// so committing without edits reads back the exact same `f64`.
    pub fn format_edit_text(value: f64) -> String {
        if !value.is_finite() {
            return value.to_string();
        }
        let clean = round_15_significant(value);
        if clean == 0.0 {
            return "0".to_string();
        }
        let mut s = format_invariant_plain_or_exp(clean);
        if let Some(dot_idx) = s.find('.') {
            // Safe UTF-8 replacement: '.' and ',' are both single-byte ASCII? Wait: ',' is 1 byte ASCII (0x2C)!
            s.replace_range(dot_idx..dot_idx + 1, ",");
        }
        s
    }

    /// Converts pinned `vi-VN` formatted number text (`shown`) to the host machine's separators
    /// (`(machine_dec, machine_grp)`) for clipboard interoperability with external apps such as Excel,
    /// matching `NumberCulture.ToMachineText`.
    pub fn to_machine_clipboard_text(
        shown: &str,
        machine_dec: char,
        machine_grp: char,
    ) -> String {
        if shown.is_empty()
            || (machine_dec == ',' && machine_grp == '.')
            || machine_dec == machine_grp
        {
            return shown.to_string();
        }
        let mut out = String::with_capacity(shown.len());
        for ch in shown.chars() {
            if ch == ',' {
                out.push(machine_dec);
            } else if ch == '.' {
                out.push(machine_grp);
            } else {
                out.push(ch);
            }
        }
        out
    }

    /// Port of `NumberCulture.CopyText`: converts `selected` editor text to machine separators
    /// ONLY if `selected` is actually a valid `vi-VN` number (with optional `%`); leaves arbitrary prose untouched.
    pub fn copy_text(selected: &str, machine_dec: char, machine_grp: char) -> String {
        let Some((core, _)) = try_split_percent(selected) else {
            return selected.to_string();
        };
        if try_read_strict(core, ',', '.').is_none() {
            return selected.to_string();
        }
        Self::to_machine_clipboard_text(selected, machine_dec, machine_grp)
    }

    /// Port of `NumberCulture.NormalizeInput`: rewrites typed text into the machine's number form
    /// when `try_parse_number` reads it differently from the machine culture:
    /// - Formulas starting with `'='` are returned verbatim.
    /// - `Text` and `DateTime` cells keep `text` verbatim (preserving leading zeros like `"0518431563"`).
    /// - Trailing `'%'` is rewritten only for `General` and `Percent` cells.
    pub fn normalize_input(
        text: &str,
        cell_format: CellFormatKind,
        machine_dec: char,
        machine_grp: char,
    ) -> String {
        if text.is_empty() || text.starts_with('=') {
            return text.to_string();
        }
        if matches!(cell_format, CellFormatKind::Text | CellFormatKind::DateTime) {
            return text.to_string();
        }
        let Some((core, percent)) = try_split_percent(text) else {
            return text.to_string();
        };
        if percent
            && !matches!(
                cell_format,
                CellFormatKind::General | CellFormatKind::Percent
            )
        {
            return text.to_string();
        }
        let Some(value) = Self::try_parse_number(core) else {
            return text.to_string();
        };

        // If the machine culture already reads `core` as the exact same number, keep `text` as typed.
        if machine_dec != machine_grp {
            if let Some(old) = try_read_machine_lenient(core, machine_dec, machine_grp) {
                if old == value {
                    return text.to_string();
                }
            }
        }

        let mut rewritten = format_invariant_plain_or_exp(value);
        if machine_dec != '.' {
            if let Some(dot_idx) = rewritten.find('.') {
                let mut dec_buf = [0u8; 4];
                let dec_str = machine_dec.encode_utf8(&mut dec_buf);
                rewritten.replace_range(dot_idx..dot_idx + 1, dec_str);
            }
        }

        if !is_plain_number_text(&rewritten, machine_dec) {
            return text.to_string();
        }
        if machine_dec != machine_grp {
            let Some(back) = try_read_machine_lenient(&rewritten, machine_dec, machine_grp) else {
                return text.to_string();
            };
            if back != value {
                return text.to_string();
            }
        }

        if percent {
            rewritten.push('%');
        }
        rewritten
    }
}

fn format_invariant_plain_or_exp(value: f64) -> String {
    if value == 0.0 {
        return "0".to_string();
    }
    let abs = value.abs();
    // Use uppercase 'E' scientific notation for extreme magnitudes so `IsPlainNumberText`
    // (which allows digits, decimal sep, '-', '+', 'E') accepts it identically to C# `"R"`.
    if !(1e-15..1e16).contains(&abs) {
        let raw = format!("{:E}", value);
        return raw;
    }
    value.to_string()
}

fn try_split_percent(text: &str) -> Option<(&str, bool)> {
    let trimmed = text.trim();
    let percent = trimmed.len() > 1 && trimmed.ends_with('%');
    let core = if percent {
        trimmed[..trimmed.len() - 1].trim_end()
    } else {
        trimmed
    };
    if core.is_empty() {
        None
    } else {
        Some((core, percent))
    }
}

fn is_plain_number_text(s: &str, dec: char) -> bool {
    for ch in s.chars() {
        if ch == dec {
            continue;
        }
        if !ch.is_ascii_digit() && ch != '-' && ch != '+' && ch != 'E' {
            return false;
        }
    }
    true
}

/// Strict number reader ported 1-to-1 from `NumberCulture.TryReadStrict`:
/// - Optional leading `'-'` or `'+'`.
/// - Optional exponent `'e'`/`'E'` followed by optional sign and `>= 1` ASCII digits.
/// - At most one `dec` separator.
/// - If `grp` appears in the integer part:
///   - First group has `1..=3` ASCII digits and **does NOT start with `'0'`**.
///   - Every subsequent group has **exact length `3`** of ASCII digits.
/// - Cannot have both empty integer and empty fractional parts.
pub fn try_read_strict(s: &str, dec: char, grp: char) -> Option<f64> {
    if s.is_empty() || dec == grp {
        return None;
    }
    let bytes = s.as_bytes();
    let (negative, start) = match bytes[0] {
        b'-' => (true, 1usize),
        b'+' => (false, 1usize),
        _ => (false, 0usize),
    };
    if start >= s.len() {
        return None;
    }

    let rest = &s[start..];
    let (mantissa, exponent) = match rest.find(['e', 'E']) {
        Some(e_rel) => {
            let exp = &rest[e_rel + 1..];
            if !is_exponent(exp) {
                return None;
            }
            (&rest[..e_rel], Some(exp))
        }
        None => (rest, None),
    };

    let invariant_mantissa = try_read_mantissa(mantissa, dec, grp)?;

    let mut canonical =
        String::with_capacity(invariant_mantissa.len() + exponent.map_or(0, |e| e.len() + 1) + 1);
    if negative {
        canonical.push('-');
    }
    canonical.push_str(&invariant_mantissa);
    if let Some(exp) = exponent {
        canonical.push('E');
        canonical.push_str(exp);
    }

    let val = canonical.parse::<f64>().ok()?;
    if !val.is_finite() {
        return None;
    }
    Some(if val == 0.0 { 0.0 } else { val })
}

/// Simulates `double.TryParse(core, NumberStyles.Float | NumberStyles.AllowThousands, machine)` for `normalize_input`.
fn try_read_machine_lenient(s: &str, machine_dec: char, machine_grp: char) -> Option<f64> {
    try_read_strict(s.trim(), machine_dec, machine_grp)
}

fn is_exponent(exponent: &str) -> bool {
    if exponent.is_empty() {
        return false;
    }
    let digits = match exponent.as_bytes()[0] {
        b'+' | b'-' => &exponent[1..],
        _ => exponent,
    };
    !digits.is_empty() && all_ascii_digits(digits)
}

fn try_read_mantissa(m: &str, dec: char, grp: char) -> Option<String> {
    if m.is_empty() {
        return None;
    }
    let (whole_raw, frac) = match m.find(dec) {
        Some(d_pos) => {
            let after = &m[d_pos + dec.len_utf8()..];
            if after.contains(dec) {
                return None;
            }
            (&m[..d_pos], after)
        }
        None => (m, ""),
    };

    if !all_ascii_digits(frac) {
        return None;
    }

    let whole_clean = if whole_raw.contains(grp) {
        let mut out = String::with_capacity(whole_raw.len());
        let mut iter = whole_raw.split(grp);
        let first = iter.next()?;
        if first.is_empty()
            || first.len() > 3
            || first.as_bytes()[0] == b'0'
            || !all_ascii_digits(first)
        {
            return None;
        }
        out.push_str(first);
        let mut saw_second = false;
        for group in iter {
            saw_second = true;
            if group.len() != 3 || !all_ascii_digits(group) {
                return None;
            }
            out.push_str(group);
        }
        if !saw_second {
            return None;
        }
        out
    } else {
        if !all_ascii_digits(whole_raw) {
            return None;
        }
        whole_raw.to_string()
    };

    if whole_clean.is_empty() && frac.is_empty() {
        return None;
    }

    let mut invariant = String::with_capacity(whole_clean.len().max(1) + frac.len() + 1);
    if whole_clean.is_empty() {
        invariant.push('0');
    } else {
        invariant.push_str(&whole_clean);
    }
    if !frac.is_empty() {
        invariant.push('.');
        invariant.push_str(frac);
    }
    Some(invariant)
}

#[inline]
fn all_ascii_digits(s: &str) -> bool {
    s.bytes().all(|b| b.is_ascii_digit())
}
