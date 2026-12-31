//! Excel 1900 (with Lotus 1-2-3 fake leap day `1900-02-29 == 60`) and 1904 serial date systems,
//! plus date/time input parsing (`dd/mm/yyyy` and ISO `yyyy-mm-dd`).

use crate::culture::LocaleId;

const SECONDS_PER_DAY: f64 = 86_400.0;
const SECONDS_PER_DAY_I64: i64 = 86_400;
/// Proleptic Gregorian days between `1899-12-30` and `1970-01-01`.
const EXCEL_1900_UNIX_EPOCH_OFFSET: i64 = 25_569;
/// Proleptic Gregorian days between `1904-01-01` and `1970-01-01` (`25_569 - 1_462`).
const EXCEL_1904_UNIX_EPOCH_OFFSET: i64 = 24_107;
/// Maximum Excel serial day (`9999-12-31`: `2,958,465` in 1900 mode, `2,957,003` in 1904 mode).
const MAX_SERIAL_1900: i64 = 2_958_465;
const MAX_SERIAL_1904: i64 = 2_957_003;

/// True proleptic Gregorian leap year test (`1900` is NOT a real Gregorian leap year).
#[inline]
pub const fn is_gregorian_leap_year(year: i32) -> bool {
    (year % 4 == 0 && year % 100 != 0) || (year % 400 == 0)
}

/// Number of days in `(year, month)` according to the proleptic Gregorian calendar.
#[inline]
pub const fn gregorian_days_in_month(year: i32, month: u32) -> Option<u32> {
    match month {
        1 | 3 | 5 | 7 | 8 | 10 | 12 => Some(31),
        4 | 6 | 9 | 11 => Some(30),
        2 => Some(if is_gregorian_leap_year(year) { 29 } else { 28 }),
        _ => None,
    }
}

/// Howard Hinnant's `days_from_civil`: proleptic Gregorian days relative to `1970-01-01` (`0`).
#[inline]
const fn days_from_civil(year: i32, month: u32, day: u32) -> i64 {
    let y = year as i64 - if month <= 2 { 1 } else { 0 };
    let era = if y >= 0 { y } else { y - 399 } / 400;
    let yoe = (y - era * 400) as u64;
    let m = month as u64;
    let doy = (153 * (if m > 2 { m - 3 } else { m + 9 }) + 2) / 5 + day as u64 - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe as i64 - 719_468
}

/// Howard Hinnant's `civil_from_days`: converts days since `1970-01-01` back to `(year, month, day)`.
#[inline]
const fn civil_from_days(days_since_unix: i64) -> (i32, u32, u32) {
    let z = days_since_unix + 719_468;
    let era = if z >= 0 { z } else { z - 146_096 } / 146_097;
    let doe = (z - era * 146_097) as u64;
    let yoe = (doe - doe / 1460 + doe / 36524 - doe / 146_096) / 365;
    let y = yoe as i64 + era * 400;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = doy - (153 * mp + 2) / 5 + 1;
    let m = if mp < 10 { mp + 3 } else { mp - 9 };
    let year = y + if m <= 2 { 1 } else { 0 };
    (year as i32, m as u32, d as u32)
}

/// Converts `(year, month, day)` to an Excel serial date number.
///
/// - In the **1900 date system** (`date1904 == false`):
///   - `1900-01-01` -> `1.0`
///   - `1900-02-28` -> `59.0`
///   - `1900-02-29` -> `60.0` (Lotus 1-2-3 fake leap day compatibility!)
///   - `1900-03-01` -> `61.0`
///   - Valid range: `1900-01-01 ..= 9999-12-31`.
/// - In the **1904 date system** (`date1904 == true`):
///   - `1904-01-01` -> `0.0`
///   - `1904-01-02` -> `1.0`
///   - Valid range: `1904-01-01 ..= 9999-12-31`.
pub fn ymd_to_serial(year: i32, month: u32, day: u32, date1904: bool) -> Option<f64> {
    if !(1..=12).contains(&month) || day == 0 {
        return None;
    }

    if !date1904 {
        if !(1900..=9999).contains(&year) {
            return None;
        }
        if year == 1900 && month == 2 && day == 29 {
            return Some(60.0);
        }
        let max_day = gregorian_days_in_month(year, month)?;
        if day > max_day {
            return None;
        }
        let pg_serial = days_from_civil(year, month, day) + EXCEL_1900_UNIX_EPOCH_OFFSET;
        let serial = if pg_serial <= 60 {
            pg_serial - 1
        } else {
            pg_serial
        };
        Some(serial as f64)
    } else {
        if !(1904..=9999).contains(&year) {
            return None;
        }
        let max_day = gregorian_days_in_month(year, month)?;
        if day > max_day {
            return None;
        }
        let serial = days_from_civil(year, month, day) + EXCEL_1904_UNIX_EPOCH_OFFSET;
        if serial < 0 {
            None
        } else {
            Some(serial as f64)
        }
    }
}

/// Converts `(year, month, day, hour, minute, second)` into a fractional Excel serial timestamp.
pub fn ymdhms_to_serial(
    year: i32,
    month: u32,
    day: u32,
    hour: u32,
    minute: u32,
    second: u32,
    date1904: bool,
) -> Option<f64> {
    if hour >= 24 || minute >= 60 || second >= 60 {
        return None;
    }
    let day_serial = ymd_to_serial(year, month, day, date1904)?;
    let frac = (hour * 3600 + minute * 60 + second) as f64 / SECONDS_PER_DAY;
    Some(day_serial + frac)
}

#[inline]
pub(crate) const fn max_serial_exclusive(date1904: bool) -> f64 {
    if date1904 {
        (MAX_SERIAL_1904 + 1) as f64
    } else {
        (MAX_SERIAL_1900 + 1) as f64
    }
}

/// Converts an integer Excel serial day (`0..=max_day`) into `(year, month, day, weekday_sun0)`
/// where `weekday_sun0` is `0` for Sunday through `6` for Saturday (preserving Excel's 1900
/// Lotus 1-2-3 weekday mapping for serials `0..=60` and standard Gregorian mapping for 1904 mode).
pub(crate) fn serial_day_to_ymd_and_weekday(
    day_serial: i64,
    date1904: bool,
) -> Option<(i32, u32, u32, usize)> {
    if day_serial < 0 {
        return None;
    }
    let max_day = if date1904 {
        MAX_SERIAL_1904
    } else {
        MAX_SERIAL_1900
    };
    if day_serial > max_day {
        return None;
    }

    let (year, month, day) = if !date1904 {
        if day_serial == 0 {
            (1900, 1, 0)
        } else if day_serial < 60 {
            civil_from_days((day_serial + 1) - EXCEL_1900_UNIX_EPOCH_OFFSET)
        } else if day_serial == 60 {
            (1900, 2, 29)
        } else {
            civil_from_days(day_serial - EXCEL_1900_UNIX_EPOCH_OFFSET)
        }
    } else {
        civil_from_days(day_serial - EXCEL_1904_UNIX_EPOCH_OFFSET)
    };

    let weekday_sun0 = if !date1904 {
        (day_serial - 1).rem_euclid(7) as usize
    } else {
        (day_serial + 5).rem_euclid(7) as usize
    };

    Some((year, month, day, weekday_sun0))
}

/// Converts an Excel serial timestamp back into `(year, month, day, hour, minute, second)`.
///
/// - Handles fractional time rollover cleanly (`23:59:59.9` rounding to `86,400s` increments the day
///   and emits `00:00:00`, never `24:00:00`).
/// - Preserves Excel's `serial == 0` in 1900 mode as `(1900, 1, 0, hh, mm, ss)` so pure time values
///   (`0.5` = `12:00:00`) format and extract `HOUR`/`MINUTE`/`SECOND` identically to Excel.
/// - Preserves `serial == 60` in 1900 mode as `(1900, 2, 29, hh, mm, ss)`.
pub fn serial_to_ymdhms(serial: f64, date1904: bool) -> Option<(i32, u32, u32, u32, u32, u32)> {
    if !serial.is_finite() || serial < 0.0 || serial >= max_serial_exclusive(date1904) {
        return None;
    }

    let mut day_serial = serial.floor() as i64;
    let frac = serial - (day_serial as f64);
    let mut total_secs = (frac * SECONDS_PER_DAY).round() as i64;
    if total_secs >= SECONDS_PER_DAY_I64 {
        day_serial += 1;
        total_secs -= SECONDS_PER_DAY_I64;
    }

    let (year, month, day, _) = serial_day_to_ymd_and_weekday(day_serial, date1904)?;
    let hour = (total_secs / 3600) as u32;
    let minute = ((total_secs % 3600) / 60) as u32;
    let second = (total_secs % 60) as u32;

    Some((year, month, day, hour, minute, second))
}

fn parse_time_part(s: &str) -> Option<f64> {
    let mut parts = s.split(':');
    let h_str = parts.next()?;
    let m_str = parts.next()?;
    let s_opt = parts.next();
    if parts.next().is_some() {
        return None;
    }
    if h_str.is_empty()
        || h_str.len() > 2
        || m_str.is_empty()
        || m_str.len() > 2
        || !h_str.bytes().all(|b| b.is_ascii_digit())
        || !m_str.bytes().all(|b| b.is_ascii_digit())
    {
        return None;
    }
    let hour: u32 = h_str.parse().ok()?;
    let minute: u32 = m_str.parse().ok()?;
    if hour >= 24 || minute >= 60 {
        return None;
    }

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
            match frac_s {
                None => sec_int as f64,
                Some(_) => sec_part.parse::<f64>().ok()?,
            }
        }
    };

    Some(((hour * 3600 + minute * 60) as f64 + seconds_f64) / SECONDS_PER_DAY)
}

/// Parses a user-entered date (with optional `HH:MM` or `HH:MM:SS` time) into an Excel serial number.
///
/// Supported formats (pinned independent of OS locale to prevent parsing ambiguity):
/// 1. Vietnamese `dd/mm/yyyy` (also `d/m/yyyy`, e.g. `"25/12/2026"`, `"5/3/2026"`, `"29/02/1900"`, `"25/12/2026 14:30:00"`).
/// 2. ISO-8601 `yyyy-mm-dd` (and `yyyy/mm/dd`, e.g. `"2026-12-25"`, `"2026-12-25T08:15:30"`, `"1900-02-29"`).
/// 3. Chinese `yyyy年m月d日` (e.g. `"2026年12月25日"`, `"2026年5月3日 14:30:00"`).
pub fn parse_date_input(text: &str, date1904: bool) -> Option<f64> {
    let trimmed = text.trim();
    if trimmed.is_empty() || trimmed.starts_with('=') {
        return None;
    }

    // Split optional time separated by ASCII space or ISO 'T' / 't'.
    let (date_str, time_str_opt) = if let Some((d, t)) = trimmed.split_once(' ') {
        let t = t.trim();
        if t.is_empty() {
            return None;
        }
        (d, Some(t))
    } else if let Some(pos) = trimmed.find(['T', 't']) {
        let d = &trimmed[..pos];
        let t = &trimmed[pos + 1..];
        if d.is_empty() || t.is_empty() {
            return None;
        }
        (d, Some(t))
    } else {
        (trimmed, None)
    };

    let time_frac = match time_str_opt {
        Some(ts) => parse_time_part(ts)?,
        None => 0.0,
    };

    let (year, month, day) = if date_str.contains('年') {
        let (p0, after_y) = date_str.split_once('年')?;
        let (p1, after_m) = after_y.split_once('月')?;
        let p2 = after_m.strip_suffix('日').unwrap_or(after_m);
        if p0.len() == 4
            && (1..=2).contains(&p1.len())
            && (1..=2).contains(&p2.len())
            && p0.bytes().all(|b| b.is_ascii_digit())
            && p1.bytes().all(|b| b.is_ascii_digit())
            && p2.bytes().all(|b| b.is_ascii_digit())
        {
            (p0.parse().ok()?, p1.parse().ok()?, p2.parse().ok()?)
        } else {
            return None;
        }
    } else if date_str.contains('/') {
        let mut parts = date_str.split('/');
        let p0 = parts.next()?;
        let p1 = parts.next()?;
        let p2 = parts.next()?;
        if parts.next().is_some()
            || !p0.bytes().all(|b| b.is_ascii_digit())
            || !p1.bytes().all(|b| b.is_ascii_digit())
            || !p2.bytes().all(|b| b.is_ascii_digit())
        {
            return None;
        }
        if p0.len() == 4 && (1..=2).contains(&p1.len()) && (1..=2).contains(&p2.len()) {
            // ISO-ordered `yyyy/mm/dd`
            (p0.parse().ok()?, p1.parse().ok()?, p2.parse().ok()?)
        } else if (1..=2).contains(&p0.len()) && (1..=2).contains(&p1.len()) && p2.len() == 4 {
            // Vietnamese `dd/mm/yyyy`
            let d: u32 = p0.parse().ok()?;
            let m: u32 = p1.parse().ok()?;
            let y: i32 = p2.parse().ok()?;
            (y, m, d)
        } else {
            return None;
        }
    } else if date_str.contains('-') {
        let mut parts = date_str.split('-');
        let p0 = parts.next()?;
        let p1 = parts.next()?;
        let p2 = parts.next()?;
        if parts.next().is_some()
            || !p0.bytes().all(|b| b.is_ascii_digit())
            || !p1.bytes().all(|b| b.is_ascii_digit())
            || !p2.bytes().all(|b| b.is_ascii_digit())
        {
            return None;
        }
        if p0.len() == 4 && (1..=2).contains(&p1.len()) && (1..=2).contains(&p2.len()) {
            // ISO `yyyy-mm-dd`
            (p0.parse().ok()?, p1.parse().ok()?, p2.parse().ok()?)
        } else {
            return None;
        }
    } else {
        return None;
    };

    let day_serial = ymd_to_serial(year, month, day, date1904)?;
    Some(day_serial + time_frac)
}

/// Parses a time as Excel reads it from formula text: `h:mm`, `h:mm:ss`, `h:mm:ss.0`, each with an
/// optional `AM`/`PM`, or an hour with `AM`/`PM` alone (`"4 pm"`). Spaces around `:` are allowed.
///
/// The result is a fraction of a day and reaches `1.0` or more for `"24:00"` and `"25:30"`.
pub fn parse_time_text(text: &str) -> Option<f64> {
    let trimmed = text.trim();
    let (core, is_pm) = match trimmed.len().checked_sub(2).and_then(|cut| {
        let (core, suffix) = (trimmed.get(..cut)?, trimmed.get(cut..)?);
        if suffix.eq_ignore_ascii_case("am") {
            Some((core, false))
        } else if suffix.eq_ignore_ascii_case("pm") {
            Some((core, true))
        } else {
            None
        }
    }) {
        Some((core, pm)) => (core.trim_end(), Some(pm)),
        None => (trimmed, None),
    };

    let mut parts = core.split(':').map(str::trim);
    let whole = |part: &str| -> Option<f64> {
        if part.is_empty() || part.len() > 4 || !part.bytes().all(|b| b.is_ascii_digit()) {
            return None;
        }
        part.parse().ok()
    };
    let mut hours = whole(parts.next()?)?;
    let minutes = match parts.next() {
        Some(part) => whole(part)?,
        None if is_pm.is_some() => 0.0,
        None => return None,
    };
    let seconds = match parts.next() {
        Some(part) => {
            let (int, frac) = part.split_once('.').unwrap_or((part, "0"));
            if frac.is_empty() || !frac.bytes().all(|b| b.is_ascii_digit()) {
                return None;
            }
            whole(int)?;
            part.parse::<f64>().ok()?
        }
        None => 0.0,
    };
    if parts.next().is_some() {
        return None;
    }
    if let Some(pm) = is_pm {
        if hours > 12.0 {
            return None;
        }
        hours = hours % 12.0 + if pm { 12.0 } else { 0.0 };
    }
    Some((hours * 3600.0 + minutes * 60.0 + seconds) / SECONDS_PER_DAY)
}

/// One run of digits or a month name inside a written date.
#[derive(Clone, Copy)]
enum DatePart {
    Number { value: u32, digits: usize },
    Month(u32),
}

impl DatePart {
    fn day_or_month(self) -> Option<u32> {
        match self {
            Self::Number { value, digits } if digits <= 2 => Some(value),
            Self::Number { .. } => None,
            Self::Month(month) => Some(month),
        }
    }

    /// Two-digit years `00..=29` belong to the 2000s and `30..=99` to the 1900s, as in Excel.
    fn year(self) -> Option<i32> {
        match self {
            Self::Number { value, digits: 4 } => Some(value as i32),
            Self::Number { value, digits } if digits <= 2 => {
                Some(value as i32 + if value < 30 { 2000 } else { 1900 })
            }
            _ => None,
        }
    }

    fn is_four_digit_year(self) -> bool {
        matches!(self, Self::Number { digits: 4, .. })
    }
}

fn month_from_name(name: &str) -> Option<u32> {
    const MONTHS: [&str; 12] = [
        "january",
        "february",
        "march",
        "april",
        "may",
        "june",
        "july",
        "august",
        "september",
        "october",
        "november",
        "december",
    ];
    if name.eq_ignore_ascii_case("sept") {
        return Some(9);
    }
    let index = MONTHS.iter().position(|full| {
        full.eq_ignore_ascii_case(name)
            || (name.len() == 3 && full[..3].eq_ignore_ascii_case(name))
    })?;
    Some(index as u32 + 1)
}

/// Splits `"25/12/2026"`, `"22-May-2011"` or `"Jan 5, 2026"` into two or three parts plus the
/// separator in front of the second and third one (`' '` when only spaces or nothing stand there).
fn split_date_parts(text: &str) -> Option<([DatePart; 3], [u8; 2], usize)> {
    let bytes = text.as_bytes();
    let mut parts = [DatePart::Month(0); 3];
    let mut separators = [b' '; 2];
    let mut count = 0usize;
    let mut i = 0usize;
    while i < bytes.len() {
        let start = i;
        let part = if bytes[i].is_ascii_digit() {
            while i < bytes.len() && bytes[i].is_ascii_digit() {
                i += 1;
            }
            if i - start > 4 {
                return None;
            }
            DatePart::Number {
                value: text.get(start..i)?.parse().ok()?,
                digits: i - start,
            }
        } else if bytes[i].is_ascii_alphabetic() {
            while i < bytes.len() && bytes[i].is_ascii_alphabetic() {
                i += 1;
            }
            DatePart::Month(month_from_name(text.get(start..i)?)?)
        } else {
            return None;
        };
        *parts.get_mut(count)? = part;
        count += 1;

        let mut separator = b' ';
        while i < bytes.len() && !bytes[i].is_ascii_alphanumeric() {
            match bytes[i] {
                b' ' => {}
                b @ (b'/' | b'-' | b',') if separator == b' ' => separator = b,
                _ => return None,
            }
            i += 1;
        }
        if i < bytes.len() {
            *separators.get_mut(count - 1)? = separator;
        } else if separator != b' ' {
            return None;
        }
    }
    (count >= 2).then_some((parts, separators, count))
}

fn parse_calendar_date(
    text: &str,
    locale: LocaleId,
    date1904: bool,
    current_year: Option<i32>,
) -> Option<f64> {
    let (parts, separators, count) = split_date_parts(text)?;
    let numeric = matches!(separators, [b'/', _] | [b'-', _])
        && (count == 2 || separators[0] == separators[1]);
    let [a, b, c] = parts;
    let (year, month, day) = match (a, b, c, count) {
        (DatePart::Number { .. }, DatePart::Number { .. }, DatePart::Number { .. }, 3) => {
            if !numeric {
                return None;
            }
            let year_first = a.is_four_digit_year()
                || (locale.is_ymd_date() && !c.is_four_digit_year());
            if year_first {
                (a.year()?, b, c)
            } else if locale.is_dmy_date() {
                (c.year()?, b, a)
            } else {
                (c.year()?, a, b)
            }
        }
        (DatePart::Number { .. }, DatePart::Month(_), DatePart::Number { .. }, 3) => {
            if a.is_four_digit_year() {
                if separators == *b"  " {
                    return None;
                }
                (a.year()?, b, c)
            } else {
                (c.year()?, b, a)
            }
        }
        (DatePart::Month(_), DatePart::Number { .. }, DatePart::Number { .. }, 3) => {
            // `"June 22 2000"` is no date to Excel: the day needs its comma.
            if separators[1] == b' ' {
                return None;
            }
            (c.year()?, a, b)
        }
        (DatePart::Month(_), DatePart::Month(_), _, 2) => return None,
        (_, _, _, 2) => {
            let first = DatePart::Number {
                value: 1,
                digits: 1,
            };
            let named = !matches!((a, b), (DatePart::Number { .. }, DatePart::Number { .. }));
            if !named && (!numeric || current_year.is_none()) {
                return None;
            }
            let day_first =
                matches!(b, DatePart::Month(_)) || (!named && locale.is_dmy_date());
            if a.is_four_digit_year() {
                (a.year()?, b, first)
            } else if b.is_four_digit_year() {
                (b.year()?, a, first)
            } else if day_first {
                (current_year?, b, a)
            } else {
                (current_year?, a, b)
            }
        }
        _ => return None,
    };
    ymd_to_serial(year, month.day_or_month()?, day.day_or_month()?, date1904)
}

/// Parses a date, optionally followed by a time, the way Excel reads text in a formula.
///
/// The order of an all-number date follows `locale`: `dd/mm/yyyy` for `vi-VN`, `mm/dd/yyyy` for
/// `en-US`, year first for `zh-CN`; a four-digit year in front always means year, month, day.
/// English month names are read in every locale. Text without a year (`"5-Jul"`) takes
/// `current_year`, and is not a date when that is `None`.
pub fn parse_date_text(
    text: &str,
    locale: LocaleId,
    date1904: bool,
    current_year: Option<i32>,
) -> Option<f64> {
    let trimmed = text.trim();
    let bytes = trimmed.as_bytes();
    // Most text that reaches this point is no date at all, so turn it away before any real work.
    if !bytes.first()?.is_ascii_alphanumeric() || !bytes.iter().any(u8::is_ascii_digit) {
        return None;
    }
    if !trimmed.is_ascii() {
        return parse_date_input(trimmed, date1904);
    }
    if let Some(serial) = parse_calendar_date(trimmed, locale, date1904, current_year) {
        return Some(serial);
    }
    for (i, &byte) in bytes.iter().enumerate() {
        let iso_mark = matches!(byte, b'T' | b't')
            && i > 0
            && bytes[i - 1].is_ascii_digit()
            && bytes.get(i + 1).is_some_and(u8::is_ascii_digit);
        if byte != b' ' && !iso_mark {
            continue;
        }
        if let Some(time) = parse_time_text(&trimmed[i + 1..]) {
            let date = trimmed[..i].trim_end();
            return parse_calendar_date(date, locale, date1904, current_year).map(|d| d + time);
        }
    }
    None
}
