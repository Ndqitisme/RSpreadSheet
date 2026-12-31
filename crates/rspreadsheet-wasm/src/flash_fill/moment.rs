//! Dates and times moved to another moment: the start of the quarter of an hour, the end of the
//! month, thirty days later.
//!
//! As with rounded numbers in FlashFill++ (POPL 2023), the moments written in the examples say
//! which steps are worth trying.

use rspreadsheet_model::CompactSort;

use super::value::{date_at, days_in_month, time_at, tokens, Date, Rounding, Token};

const DAY: i64 = 24 * 60;
/// Minutes of the steps that people round times to.
const STEPS: [(u16, u32); 13] = [
    (60, 0),
    (30, 0),
    (15, 1),
    (10, 2),
    (120, 2),
    (20, 3),
    (5, 3),
    (180, 4),
    (240, 4),
    (360, 4),
    (480, 4),
    (720, 4),
    (12, 6),
];

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Anchor {
    Same,
    MonthStart,
    MonthEnd,
    /// Monday.
    WeekStart,
    /// Sunday.
    WeekEnd,
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct Shift {
    /// Minutes of the step that a time is rounded to, where the steps start, and which way.
    pub(super) step: Option<(u16, u16, Rounding)>,
    pub(super) anchor: Anchor,
    pub(super) months: i16,
    /// Added at the end.
    pub(super) minutes: i32,
    /// How unusual the shift is; a program pays it once, not for every part of the date.
    pub(super) cost: u8,
}

const NONE: Shift = Shift {
    step: None,
    anchor: Anchor::Same,
    months: 0,
    minutes: 0,
    cost: 0,
};

/// Days since 1970-01-01, by the usual shift of the year to March.
fn day_number(y: u32, m: u32, d: u32) -> i64 {
    let (y, m, d) = (i64::from(y) - i64::from(m <= 2), i64::from(m), i64::from(d));
    let era = y.div_euclid(400);
    let year = y.rem_euclid(400);
    let day = (153 * ((m + 9) % 12) + 2) / 5 + d - 1;
    era * 146_097 + year * 365 + year / 4 - year / 100 + day - 719_468
}

fn date_of(days: i64) -> Option<(u32, u32, u32)> {
    let z = days + 719_468;
    let era = z.div_euclid(146_097);
    let doe = z.rem_euclid(146_097);
    let yoe = (doe - doe / 1_460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let m = (mp + 2) % 12 + 1;
    let y = yoe + era * 400 + i64::from(m <= 2);
    let d = doy - (153 * mp + 2) / 5 + 1;
    let y = u32::try_from(y).ok().filter(|y| (1..=9999).contains(y))?;
    Some((y, m as u32, d as u32))
}

fn days_of(date: &Date) -> Option<i64> {
    Some(day_number(date.year?, date.month?, date.day?))
}

/// The start of the step that `seconds` is rounded to, in minutes.
fn round(seconds: i64, (step, phase, rounding): (u16, u16, Rounding)) -> i64 {
    let (step, phase) = (i64::from(step) * 60, i64::from(phase) * 60);
    let half = match rounding {
        Rounding::Down => 0,
        Rounding::Nearest => step / 2,
        Rounding::Up => step - 1,
    };
    ((seconds - phase + half).div_euclid(step) * step + phase) / 60
}

fn seconds((h, m, s): (u32, u32, u32)) -> i64 {
    i64::from(h * 3600 + m * 60 + s)
}

fn add_months((y, m, d): (u32, u32, u32), months: i16) -> Option<(u32, u32, u32)> {
    let at = i64::from(y) * 12 + i64::from(m) - 1 + i64::from(months);
    let (y, m) = (
        u32::try_from(at.div_euclid(12)).ok()?,
        at.rem_euclid(12) as u32 + 1,
    );
    Some((y, m, d.min(days_in_month(y, m))))
}

impl Shift {
    fn is_same(&self, other: &Self) -> bool {
        let Self { cost, .. } = *self;
        Self { cost, ..*other } == *self
    }

    pub(super) fn apply(&self, date: &Date) -> Option<Date> {
        let mut out = *date;
        let mut minutes = i64::from(self.minutes);
        if let Some(step) = self.step {
            minutes += round(seconds(date.time?), step);
            out.time = Some((0, 0, 0));
        }
        if date.year.is_none() {
            // A time alone goes round the clock.
            let time = seconds(out.time?) + minutes * 60;
            out.time = Some(clock(time.rem_euclid(DAY * 60)));
            return Some(out);
        }
        let (y, m, d) = add_months((date.year?, date.month?, date.day?), self.months)?;
        let days = day_number(y, m, d);
        // 1970-01-01 was a Thursday.
        let weekday = (days + 3).rem_euclid(7);
        let mut days = match self.anchor {
            Anchor::Same => days,
            Anchor::MonthStart => day_number(y, m, 1),
            Anchor::MonthEnd => day_number(y, m, days_in_month(y, m)),
            Anchor::WeekStart => days - weekday,
            Anchor::WeekEnd => days - weekday + 6,
        };
        match out.time {
            Some(time) => {
                let time = seconds(time) + minutes * 60;
                days += time.div_euclid(DAY * 60);
                out.time = Some(clock(time.rem_euclid(DAY * 60)));
            }
            None if minutes % DAY == 0 => days += minutes / DAY,
            None => return None,
        }
        let (y, m, d) = date_of(days)?;
        (out.year, out.month, out.day) = (Some(y), Some(m), Some(d));
        Some(out)
    }
}

fn clock(seconds: i64) -> (u32, u32, u32) {
    let s = seconds as u32;
    (s / 3600, s / 60 % 60, s % 60)
}

/// Every time written in `text`; failing that, its whole numbers read as hours.
fn times_in(text: &str) -> Vec<(u32, u32, u32)> {
    let toks = tokens(text);
    let inside = |i: usize| {
        i >= 2 && matches!(toks[i - 1], Token::Gap(":")) && matches!(toks[i - 2], Token::Digits(..))
    };
    let times: Vec<_> = (0..toks.len())
        .filter(|&i| !inside(i))
        .filter_map(|i| time_at(&toks, i))
        .collect();
    if !times.is_empty() {
        return times;
    }
    let hour = |t: &Token<'_>| match t {
        Token::Digits(d, _) if d.len() <= 2 => d.parse().ok().filter(|h| *h <= 24),
        _ => None,
    };
    toks.iter()
        .filter_map(hour)
        .map(|h: u32| (h % 24, 0, 0))
        .collect()
}

/// The one value that `of` gives for every pair, when it is the same.
fn agreed<T: PartialEq>(mut values: impl Iterator<Item = Option<T>>) -> Option<T> {
    let first = values.next()??;
    values.all(|v| v.as_ref() == Some(&first)).then_some(first)
}

/// Shifts that take the dates of the sources to moments written in the examples, with their cost.
/// They need two examples: any two moments are some shift apart.
pub(super) fn shifts_between(sources: &[&Date], outs: &[&str], month_first: bool) -> Vec<Shift> {
    let mut found: Vec<Shift> = Vec::new();
    if sources.len() < 2 || sources.iter().all(|d| **d == *sources[0]) {
        return found;
    }
    let mut add = |shift: Shift, cost: u32| {
        if shift != NONE && found.iter().all(|seen| !seen.is_same(&shift)) {
            found.push(Shift {
                cost: cost as u8,
                ..shift
            });
        }
    };
    let dates: Option<Vec<Date>> = outs
        .iter()
        .map(|out| {
            let toks = tokens(out);
            (0..toks.len()).find_map(|i| date_at(&toks, i, month_first))
        })
        .collect();
    let times: Vec<Vec<(u32, u32, u32)>> = outs.iter().map(|out| times_in(out)).collect();
    let wrap = |minutes: i64| (minutes + DAY / 2).rem_euclid(DAY) - DAY / 2;

    if let Some(dates) = &dates {
        let pairs = || sources.iter().zip(dates);
        let days = agreed(pairs().map(|(s, d)| Some(days_of(d)? - days_of(s)?)));
        // The whole moment moves, as between time zones.
        let minutes = agreed(pairs().zip(&times).map(|((s, d), t)| {
            let time = seconds(*t.first()?) - seconds(s.time?);
            (time % 60 == 0).then_some((days_of(d)? - days_of(s)?) * DAY + time / 60)
        }));
        if let Some(minutes) = minutes.or(days.map(|d| d * DAY)) {
            if let Ok(minutes) = i32::try_from(minutes) {
                add(Shift { minutes, ..NONE }, 14);
            }
        }
        let months = agreed(pairs().map(|(s, d)| {
            let at = |d: &Date| Some(i64::from(d.year? * 12 + d.month?));
            i16::try_from(at(d)? - at(s)?).ok()
        }));
        if let Some(months) = months {
            let moved = |anchor| Shift {
                anchor,
                months,
                ..NONE
            };
            for (anchor, cost) in [
                (Anchor::Same, 13),
                (Anchor::MonthEnd, 14),
                (Anchor::MonthStart, 14),
            ] {
                if pairs().all(|(s, d)| moved(anchor).apply(s).is_some_and(|m| same_day(&m, d))) {
                    add(moved(anchor), cost);
                }
            }
        }
        for anchor in [Anchor::WeekStart, Anchor::WeekEnd] {
            let moved = Shift { anchor, ..NONE };
            if pairs().all(|(s, d)| moved.apply(s).is_some_and(|m| same_day(&m, d))) {
                add(moved, 18);
            }
        }
    }

    let count = times.iter().map(Vec::len).min().unwrap_or(0).min(3);
    if sources.iter().any(|d| d.time.is_none()) {
        return found;
    }
    for at in 0..count {
        let whole = agreed(sources.iter().zip(&times).map(|(s, t)| {
            let time = seconds(t[at]) - seconds(s.time?);
            (time % 60 == 0).then(|| wrap(time / 60))
        }));
        if let Some(minutes) = whole.filter(|m| *m != 0) {
            // With a date beside it, the time cannot tell which day it moves to.
            if dates.is_some() && sources[0].year.is_some() {
                continue;
            }
            add(
                Shift {
                    minutes: minutes as i32,
                    ..NONE
                },
                14,
            );
            continue;
        }
        for (step, unusual) in STEPS {
            for rounding in [Rounding::Down, Rounding::Nearest, Rounding::Up] {
                for phase in [0, step / 2] {
                    let grid = (step, phase, rounding);
                    let moved = agreed(sources.iter().zip(&times).map(|(s, t)| {
                        let base = round(seconds(s.time?), grid);
                        Some(wrap(seconds(t[at]) / 60 - base))
                    }));
                    let Some(minutes) = moved else {
                        continue;
                    };
                    // `8:00-8:30`, `8:00-8:29`: the end of the step.
                    let width = i64::from(step);
                    let offset = match minutes {
                        0 => 0,
                        m if at > 0 && (m == width || m == width - 1) => 1,
                        m if at > 0 && m > 0 && m < width => 4,
                        m if m % 60 == 0 && step == 60 => 6,
                        _ => continue,
                    };
                    // The end of a range is counted from where the range starts.
                    if at > 0 && minutes != 0 && rounding != Rounding::Down {
                        continue;
                    }
                    let shift = Shift {
                        step: Some(grid),
                        minutes: minutes as i32,
                        ..NONE
                    };
                    let cost =
                        14 + unusual + offset + rounding as u32 + if phase > 0 { 3 } else { 0 };
                    add(shift, cost);
                }
            }
        }
    }
    found.compact_sort_by_key(|shift| shift.cost);
    found.truncate(60);
    found
}

fn same_day(a: &Date, b: &Date) -> bool {
    (a.year, a.month, a.day) == (b.year, b.month, b.day)
}

#[cfg(test)]
mod tests {
    use super::super::value::{find_date, DatePart};
    use super::*;

    #[test]
    fn days_and_dates_agree() {
        assert_eq!(day_number(1970, 1, 1), 0);
        assert_eq!(day_number(2000, 3, 1), 11_017);
        for days in (-800_000..2_900_000).step_by(977) {
            let (y, m, d) = date_of(days).unwrap_or((1, 1, 1));
            if (y, m, d) != (1, 1, 1) {
                assert_eq!(day_number(y, m, d), days);
            }
        }
    }

    #[test]
    fn moments_move() {
        let iso = |text: &str, shift: Shift| {
            let d = shift.apply(&find_date(text, false).unwrap()).unwrap();
            [DatePart::Year, DatePart::Month, DatePart::Day]
                .map(|p| d.part(p).unwrap())
                .join("-")
        };
        let end = Shift {
            anchor: Anchor::MonthEnd,
            ..NONE
        };
        assert_eq!(iso("05/02/2028", end), "2028-02-29");
        let next = Shift { months: 1, ..NONE };
        assert_eq!(iso("31/01/2026", next), "2026-02-28");
        let month = Shift {
            minutes: 30 * 24 * 60,
            ..NONE
        };
        assert_eq!(iso("05/12/2026", month), "2027-01-04");
        let monday = Shift {
            anchor: Anchor::WeekStart,
            ..NONE
        };
        assert_eq!(iso("03/01/2027", monday), "2026-12-28");
        let quarter = Shift {
            step: Some((15, 0, Rounding::Nearest)),
            ..NONE
        };
        let late = quarter.apply(&find_date("23:55", false).unwrap()).unwrap();
        assert_eq!(late.part(DatePart::Hour).unwrap(), "00");
    }
}
