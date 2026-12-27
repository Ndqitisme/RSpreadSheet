//! Excel 1900 (with Lotus 1-2-3 fake leap day `1900-02-29 == 60`) and 1904 serial date systems,
//! plus date/time input parsing (`dd/mm/yyyy` and ISO `yyyy-mm-dd`).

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
