//! Dates, times and numbers read from text, and the ways Flash Fill writes them.

use super::text::Span;

/* ---------------------------------------------------------------- Dates --- */

#[derive(Clone, Copy, PartialEq, Eq, Debug, Default)]
pub(super) struct Date {
    pub(super) year: Option<u32>,
    pub(super) month: Option<u32>,
    pub(super) day: Option<u32>,
    pub(super) time: Option<(u32, u32, u32)>,
    /// Where the date itself, without the time, is written.
    pub(super) span: Span,
}

/// One part of a written date. Numeric parts are produced with two digits.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum DatePart {
    Day,
    Month,
    Year,
    ShortYear,
    Hour,
    Hour12,
    Minute,
    Second,
    AmPm,
    Quarter,
    MonthShort,
    MonthLong,
    WeekdayShort,
    WeekdayLong,
    WeekdayVi,
    WeekdayViNumber,
    WeekdayViShort,
    /// `3` for the third Monday of the month.
    WeekOfMonth,
    DayOfYear,
    /// Week of the year by ISO 8601.
    Week,
}

impl DatePart {
    pub(super) const ALL: [Self; 20] = [
        Self::Day,
        Self::Month,
        Self::Year,
        Self::ShortYear,
        Self::Hour,
        Self::Hour12,
        Self::Minute,
        Self::Second,
        Self::AmPm,
        Self::Quarter,
        Self::MonthShort,
        Self::MonthLong,
        Self::WeekdayShort,
        Self::WeekdayLong,
        Self::WeekdayVi,
        Self::WeekdayViNumber,
        Self::WeekdayViShort,
        Self::WeekOfMonth,
        Self::DayOfYear,
        Self::Week,
    ];

    /// Parts that can be written with or without a leading zero.
    pub(super) const fn has_zero(self) -> bool {
        matches!(
            self,
            Self::Day | Self::Month | Self::Hour | Self::Hour12 | Self::Minute | Self::Second
        )
    }
}

const MONTHS: [&str; 12] = [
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
const WEEKDAYS: [&str; 7] = [
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
];
const WEEKDAYS_VI: [&str; 7] = [
    "Chủ Nhật",
    "Thứ Hai",
    "Thứ Ba",
    "Thứ Tư",
    "Thứ Năm",
    "Thứ Sáu",
    "Thứ Bảy",
];

impl Date {
    fn weekday(&self) -> Option<usize> {
        let (mut y, m, d) = (self.year?, self.month?, self.day?);
        const SHIFT: [u32; 12] = [0, 3, 2, 5, 0, 3, 5, 1, 4, 6, 2, 4];
        if m < 3 {
            y = y.checked_sub(1)?;
        }
        Some(((y + y / 4 - y / 100 + y / 400 + SHIFT[m as usize - 1] + d) % 7) as usize)
    }

    pub(super) fn part(&self, part: DatePart) -> Option<String> {
        let two = |n: u32| format!("{n:02}");
        let month_name = |m: u32| MONTHS[m as usize - 1];
        Some(match part {
            DatePart::Day => two(self.day?),
            DatePart::Month => two(self.month?),
            DatePart::Year => format!("{:04}", self.year?),
            DatePart::ShortYear => two(self.year? % 100),
            DatePart::Hour => two(self.time?.0),
            DatePart::Hour12 => two((self.time?.0 + 11) % 12 + 1),
            DatePart::Minute => two(self.time?.1),
            DatePart::Second => two(self.time?.2),
            DatePart::AmPm => String::from(if self.time?.0 < 12 { "AM" } else { "PM" }),
            DatePart::Quarter => self.month?.div_ceil(3).to_string(),
            DatePart::MonthShort => month_name(self.month?)[..3].to_string(),
            DatePart::MonthLong => month_name(self.month?).to_string(),
            DatePart::WeekdayShort => WEEKDAYS[self.weekday()?][..3].to_string(),
            DatePart::WeekdayLong => WEEKDAYS[self.weekday()?].to_string(),
            DatePart::WeekdayVi => WEEKDAYS_VI[self.weekday()?].to_string(),
            DatePart::WeekdayViNumber => match self.weekday()? {
                0 => WEEKDAYS_VI[0].to_string(),
                n => format!("Thứ {}", n + 1),
            },
            DatePart::WeekdayViShort => match self.weekday()? {
                0 => String::from("CN"),
                n => format!("T{}", n + 1),
            },
            DatePart::WeekOfMonth => self.day?.div_ceil(7).to_string(),
            DatePart::DayOfYear => self.day_of_year()?.to_string(),
            DatePart::Week => self.week()?.to_string(),
        })
    }

    fn day_of_year(&self) -> Option<u32> {
        let (y, m) = (self.year?, self.month?);
        Some((1..m).map(|m| days_in_month(y, m)).sum::<u32>() + self.day?)
    }

    fn week(&self) -> Option<u32> {
        // The week belongs to the year of its Thursday.
        let monday_first = (self.weekday()? as u32 + 6) % 7;
        let at = self.day_of_year()? + 3;
        let length = |y: u32| 337 + days_in_month(y, 2);
        let year = self.year?;
        Some(if at < monday_first + 1 {
            (at + length(year.checked_sub(1)?) - monday_first).div_ceil(7)
        } else if at - monday_first > length(year) {
            1
        } else {
            (at - monday_first).div_ceil(7)
        })
    }

    /// Whether the text writes a day or a month as a single digit (`5/1/2026`).
    pub(super) fn is_written_without_zeros(&self, text: &str) -> bool {
        text.get(self.span.0..self.span.1).is_some_and(|date| {
            date.split(|c: char| !c.is_ascii_digit())
                .any(|n| n.len() == 1)
        })
    }
}

pub(super) fn days_in_month(y: u32, m: u32) -> u32 {
    match m {
        4 | 6 | 9 | 11 => 30,
        2 if y.is_multiple_of(4) && (!y.is_multiple_of(100) || y.is_multiple_of(400)) => 29,
        2 => 28,
        _ => 31,
    }
}

#[derive(Clone, Copy)]
pub(super) enum Token<'a> {
    Digits(&'a str, Span),
    Word(&'a str, Span),
    Gap(&'a str),
}

pub(super) fn tokens(text: &str) -> Vec<Token<'_>> {
    let kind = |c: char| {
        if c.is_ascii_digit() {
            0u8
        } else if c.is_alphabetic() {
            1
        } else {
            2
        }
    };
    let mut out = Vec::new();
    let mut start = 0;
    let mut current = None;
    for (at, k) in text
        .char_indices()
        .map(|(at, c)| (at, Some(kind(c))))
        .chain(std::iter::once((text.len(), None)))
    {
        if k == current {
            continue;
        }
        let piece = &text[start..at];
        match current {
            Some(0) => out.push(Token::Digits(piece, (start, at))),
            Some(1) => out.push(Token::Word(piece, (start, at))),
            Some(_) => out.push(Token::Gap(piece)),
            None => {}
        }
        start = at;
        current = k;
    }
    out
}

/// Whether a word is the name of a month or a day of the week.
pub(super) fn is_date_name(word: &str) -> bool {
    let is_weekday =
        |name: &&str| word.eq_ignore_ascii_case(name) || word.eq_ignore_ascii_case(&name[..3]);
    month_by_name(word).is_some() || WEEKDAYS.iter().any(is_weekday)
}

fn month_by_name(word: &str) -> Option<u32> {
    if word.len() < 3 || !word.is_ascii() {
        return None;
    }
    MONTHS
        .iter()
        .position(|name| {
            word.eq_ignore_ascii_case(name)
                || word.eq_ignore_ascii_case(&name[..3])
                || word.eq_ignore_ascii_case("sept") && *name == "September"
        })
        .map(|at| at as u32 + 1)
}

fn full_year(digits: &str) -> Option<u32> {
    let n: u32 = digits.parse().ok()?;
    match digits.len() {
        4 => (1000..=2999).contains(&n).then_some(n),
        2 => Some(if n < 50 { 2000 + n } else { 1900 + n }),
        _ => None,
    }
}

fn ymd(year: &str, month: u32, day: &str, span: Span) -> Option<Date> {
    let (y, d) = (full_year(year)?, day.parse::<u32>().ok()?);
    if day.len() > 2 || !(1..=12).contains(&month) || !(1..=days_in_month(y, month)).contains(&d) {
        return None;
    }
    Some(Date {
        year: Some(y),
        month: Some(month),
        day: Some(d),
        time: None,
        span,
    })
}

fn two_digit_number(s: &str) -> Option<u32> {
    (s.len() <= 2).then(|| s.parse().ok()).flatten()
}

/// Finds the first date in `text`, and the time beside it. `month_first` reads `03/05/2026` as
/// March 5; otherwise it is 3 May.
pub(super) fn find_date(text: &str, month_first: bool) -> Option<Date> {
    if text.len() > 512 || !text.bytes().any(|b| b.is_ascii_digit()) {
        return None;
    }
    let toks = tokens(text);
    let mut date = (0..toks.len()).find_map(|i| date_at(&toks, i, month_first));
    if date.is_none() {
        date = lone_month_and_year(&toks);
    }
    let time = (0..toks.len()).find_map(|i| time_at(&toks, i));
    match (date, time) {
        (Some(mut d), t) => {
            d.time = t;
            Some(d)
        }
        (None, Some(_)) => Some(Date {
            time,
            ..Date::default()
        }),
        (None, None) => None,
    }
}

pub(super) fn date_at(toks: &[Token<'_>], i: usize, month_first: bool) -> Option<Date> {
    use Token::{Digits, Gap, Word};
    let ordinal = |w: &str| matches!(w, "st" | "nd" | "rd" | "th");
    let year_month_day = |a: &str, b: &str, c: &str, span: Span| {
        if a.len() == 4 {
            ymd(a, two_digit_number(b)?, c, span)
        } else if month_first {
            ymd(c, two_digit_number(a)?, b, span)
        } else {
            ymd(c, two_digit_number(b)?, a, span)
        }
    };
    match toks[i..] {
        // 30/11/2026, 2026-11-30, 30.11.26
        [Digits(a, from), Gap(g1), Digits(b, _), Gap(g2), Digits(c, to), ref rest @ ..]
            if g1.trim() == g2.trim() && matches!(g1.trim(), "/" | "-" | "." | "--") =>
        {
            let longer = |t: Option<&Token<'_>>| matches!(t, Some(Gap(g)) if *g == g1);
            let continues = longer(rest.first()) && matches!(rest.get(1), Some(Digits(..)));
            let continued = i >= 2 && longer(toks.get(i - 1)) && matches!(toks[i - 2], Digits(..));
            if continues || continued {
                return None;
            }
            year_month_day(a, b, c, (from.0, to.1))
        }
        // 2026年11月30日
        [Digits(y, from), Word("年", _), Digits(m, _), Word("月", _), Digits(d, to), ref rest @ ..] =>
        {
            let end = match rest.first() {
                Some(Word("日" | "号", s)) => s.1,
                _ => to.1,
            };
            ymd(y, two_digit_number(m)?, d, (from.0, end))
        }
        // 30 tháng 11 năm 2026
        [Digits(d, from), Gap(_), Word(t, _), Gap(_), Digits(m, _), Gap(_), Word(n, _), Gap(_), Digits(y, to), ..]
            if t.eq_ignore_ascii_case("tháng") && n.eq_ignore_ascii_case("năm") =>
        {
            ymd(y, two_digit_number(m)?, d, (from.0, to.1))
        }
        // 30th of November 2026, 30-Nov-26
        [Digits(d, from), Word(o, _), Gap(_), Word(m, _), Gap(_), Digits(y, to), ..]
            if ordinal(o) =>
        {
            ymd(y, month_by_name(m)?, d, (from.0, to.1))
        }
        [Digits(d, from), Gap(_), Word(m, _), Gap(_), Digits(y, to), ..] => {
            ymd(y, month_by_name(m)?, d, (from.0, to.1))
        }
        [Digits(d, from), Word(m, _), Digits(y, to), ..] => {
            ymd(y, month_by_name(m)?, d, (from.0, to.1))
        }
        // November 30, 2026
        [Word(m, from), Gap(_), Digits(d, _), Word(o, _), Gap(_), Digits(y, to), ..]
            if ordinal(o) =>
        {
            ymd(y, month_by_name(m)?, d, (from.0, to.1))
        }
        [Word(m, from), Gap(_), Digits(d, _), Gap(_), Digits(y, to), ..] => {
            ymd(y, month_by_name(m)?, d, (from.0, to.1))
        }
        // 20261130, 30112026
        [Digits(n, span), ..] if n.len() == 8 => {
            let plausible = |year: &str| year.starts_with("19") || year.starts_with("20");
            if plausible(&n[..4]) {
                if let Some(date) = ymd(&n[..4], two_digit_number(&n[4..6])?, &n[6..], span) {
                    return Some(date);
                }
            }
            year_month_day(&n[..2], &n[2..4], &n[4..], span)
        }
        _ => None,
    }
}

/// `11/2026`, `2026-11` or `Nov 2026`, when nothing else is written in the cell.
fn lone_month_and_year(toks: &[Token<'_>]) -> Option<Date> {
    use Token::{Digits, Gap, Word};
    let (year, month, span) = match *toks {
        [Digits(a, from), Gap("/" | "-" | "."), Digits(b, to)] => {
            let (y, m) = if a.len() == 4 { (a, b) } else { (b, a) };
            (y, two_digit_number(m)?, (from.0, to.1))
        }
        [Word(m, from), Gap(_), Digits(y, to)] => (y, month_by_name(m)?, (from.0, to.1)),
        _ => return None,
    };
    if year.len() != 4 || !(1..=12).contains(&month) {
        return None;
    }
    Some(Date {
        year: Some(full_year(year)?),
        month: Some(month),
        span,
        ..Date::default()
    })
}

pub(super) fn time_at(toks: &[Token<'_>], i: usize) -> Option<(u32, u32, u32)> {
    use Token::{Digits, Gap, Word};
    let half = |t: Option<&Token<'_>>, u: Option<&Token<'_>>| -> Option<bool> {
        let word = match (t, u) {
            (Some(Word(w, _)), _) => w,
            (Some(Gap(g)), Some(Word(w, _))) if g.trim().is_empty() => w,
            _ => return None,
        };
        if word.eq_ignore_ascii_case("am") {
            Some(false)
        } else if word.eq_ignore_ascii_case("pm") {
            Some(true)
        } else {
            None
        }
    };
    let clock = |h: &str, m: &str, s: &str, pm: Option<bool>| {
        let (h, m, s) = (
            two_digit_number(h)?,
            two_digit_number(m)?,
            two_digit_number(s)?,
        );
        let h = match pm {
            Some(_) if !(1..=12).contains(&h) => return None,
            Some(true) => h % 12 + 12,
            Some(false) => h % 12,
            None => h,
        };
        (h < 24 && m < 60 && s < 60).then_some((h, m, s))
    };
    match toks[i..] {
        [Digits(h, _), Gap(":"), Digits(m, _), Gap(":"), Digits(s, _), ref rest @ ..] => {
            clock(h, m, s, half(rest.first(), rest.get(1)))
        }
        [Digits(h, _), Gap(":"), Digits(m, _), ref rest @ ..] => {
            clock(h, m, "0", half(rest.first(), rest.get(1)))
        }
        [Digits(h, _), ref rest @ ..] => {
            let pm = half(rest.first(), rest.get(1))?;
            clock(h, "0", "0", Some(pm))
        }
        _ => None,
    }
}

/* -------------------------------------------------------------- Numbers --- */

#[derive(Clone, PartialEq, Eq, Debug)]
pub(super) struct Number {
    pub(super) negative: bool,
    /// Every digit without the decimal mark.
    pub(super) digits: i128,
    pub(super) decimals: u8,
    pub(super) int_len: u8,
    pub(super) grouped: bool,
    pub(super) leading_zero: bool,
    pub(super) span: Span,
}

/// How a rounded value is chosen when the example is a multiple of a step (5, 10, 0.5...).
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Rounding {
    Down,
    Nearest,
    Up,
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct NumberFormat {
    pub(super) comma_decimal: bool,
    pub(super) group: Option<char>,
    /// `None` keeps the decimals of the source.
    pub(super) decimals: Option<u8>,
    /// Drops zeros at the end of the decimals, as in `#.##`.
    pub(super) trim_zeros: bool,
    /// Leading zeros up to this many whole digits.
    pub(super) min_int: u8,
    /// Multiple to round to: `mantissa * 10^exponent`.
    pub(super) step: Option<(u8, i8, Rounding)>,
    /// Added after rounding, in units of the last decimal: the `9` of `160-169`.
    pub(super) offset: i64,
}

impl NumberFormat {
    /// Width of the step in units of the last decimal.
    pub(super) fn width(&self) -> Option<i64> {
        let (mantissa, exponent, _) = self.step?;
        let places = i32::from(exponent) + i32::from(self.decimals?);
        let unit = pow10(u32::try_from(places).ok()?)?;
        i64::try_from(unit * i128::from(mantissa)).ok()
    }
}

pub(super) fn pow10(n: u32) -> Option<i128> {
    (n <= 36).then(|| 10i128.pow(n))
}

/// Every number in `text`, reading `.` and `,` by the given convention. A separator counts as a
/// thousands mark only before exactly three digits.
pub(super) fn find_numbers(text: &str, comma_decimal: bool) -> Vec<Number> {
    let bytes = text.as_bytes();
    let (point, group) = if comma_decimal {
        (b',', b'.')
    } else {
        (b'.', b',')
    };
    let digits_from = |mut at: usize| {
        let from = at;
        while bytes.get(at).is_some_and(u8::is_ascii_digit) {
            at += 1;
        }
        at - from
    };
    let mut out = Vec::new();
    let mut at = 0;
    while at < bytes.len() && out.len() < 32 {
        let lead = digits_from(at);
        if lead == 0 {
            at += 1;
            continue;
        }
        let start = at;
        let mut digits = String::from(&text[at..at + lead]);
        at += lead;
        let mut grouped = false;
        while lead <= 3 && bytes.get(at) == Some(&group) && digits_from(at + 1) == 3 {
            digits.push_str(&text[at + 1..at + 4]);
            at += 4;
            grouped = true;
        }
        let int_len = digits.len();
        let mut decimals = 0;
        if bytes.get(at) == Some(&point) {
            decimals = digits_from(at + 1);
            if decimals > 0 {
                digits.push_str(&text[at + 1..at + 1 + decimals]);
                at += 1 + decimals;
            }
        }
        // `192.168.1.25` and `01.02.2026` are not numbers.
        if bytes.get(at) == Some(&b'.') && digits_from(at + 1) > 0 {
            while bytes.get(at) == Some(&b'.') && digits_from(at + 1) > 0 {
                at += 1 + digits_from(at + 1);
            }
            continue;
        }
        let negative = start > 0
            && bytes[start - 1] == b'-'
            && (start == 1 || !text[..start - 1].ends_with(char::is_alphanumeric));
        if digits.len() > 30 {
            continue;
        }
        if let Ok(value) = digits.parse() {
            out.push(Number {
                negative,
                digits: value,
                decimals: decimals as u8,
                int_len: int_len as u8,
                grouped,
                leading_zero: int_len > 1 && digits.starts_with('0'),
                span: (start - usize::from(negative), at),
            });
        }
    }
    out
}

fn divide(value: i128, by: i128, rounding: Rounding) -> i128 {
    let rest = value % by;
    let up = match rounding {
        Rounding::Nearest => rest >= by - rest,
        Rounding::Down => false,
        Rounding::Up => rest > 0,
    };
    value / by + i128::from(up)
}

impl Number {
    /// The value with `places` decimals, rounded half away from zero.
    fn scaled(&self, places: u8) -> Option<i128> {
        if places >= self.decimals {
            self.digits
                .checked_mul(pow10(u32::from(places - self.decimals))?)
        } else {
            let by = pow10(u32::from(self.decimals - places))?;
            Some(divide(self.digits, by, Rounding::Nearest))
        }
    }

    pub(super) fn write(&self, format: &NumberFormat) -> Option<String> {
        let places = format.decimals.unwrap_or(self.decimals);
        let value = match format.step {
            None => self.scaled(places)?,
            Some((mantissa, exponent, rounding)) => {
                // Work with enough decimals for the source, the step and the result.
                let fine = places
                    .max(self.decimals)
                    .max(u8::try_from(-exponent.min(0)).ok()?);
                let step = pow10(u32::try_from(i32::from(fine) + i32::from(exponent)).ok()?)?
                    .checked_mul(i128::from(mantissa))?;
                let whole = divide(self.scaled(fine)?, step, rounding).checked_mul(step)?;
                let cut = pow10(u32::from(fine - places))?;
                if whole % cut != 0 {
                    return None;
                }
                (whole / cut).checked_add(i128::from(format.offset))?
            }
        };
        let width = usize::from(places) + usize::from(format.min_int.max(1));
        let digits = format!("{value:0width$}");
        let (int, frac) = digits.split_at(digits.len() - usize::from(places));
        let mut out = String::with_capacity(digits.len() + 8);
        if self.negative && value != 0 {
            out.push('-');
        }
        for (i, c) in int.chars().enumerate() {
            if let Some(mark) = format.group {
                if i > 0 && (int.len() - i) % 3 == 0 {
                    out.push(mark);
                }
            }
            out.push(c);
        }
        let frac = if format.trim_zeros {
            frac.trim_end_matches('0')
        } else {
            frac
        };
        if !frac.is_empty() {
            out.push(if format.comma_decimal { ',' } else { '.' });
            out.push_str(frac);
        }
        Some(out)
    }

    /// Formats that could have written `self`, the number seen in an example, from `source`.
    /// With `steps`, multiples and ranges as well.
    pub(super) fn formats_from(
        &self,
        source: &Number,
        comma_decimal: bool,
        steps: bool,
    ) -> Vec<NumberFormat> {
        let mut out = Vec::new();
        if self.negative != source.negative && self.digits != 0 {
            return out;
        }
        let mut format = NumberFormat {
            comma_decimal,
            group: self
                .grouped
                .then_some(if comma_decimal { '.' } else { ',' }),
            decimals: None,
            trim_zeros: false,
            min_int: if self.leading_zero { self.int_len } else { 0 },
            step: None,
            offset: 0,
        };
        let same = |f: &NumberFormat| {
            source.scaled(f.decimals.unwrap_or(source.decimals)) == Some(self.digits)
        };
        if self.decimals == source.decimals && same(&format) {
            out.push(format);
        }
        for places in self.decimals..=4 {
            let short = places - self.decimals;
            let shown = pow10(u32::from(short)).and_then(|by| self.digits.checked_mul(by));
            // `3.4` beside `12.35`: at most two decimals, and no zeros after them.
            if self.digits % 10 != 0 && source.scaled(places) == shown {
                out.push(NumberFormat {
                    decimals: Some(places),
                    trim_zeros: true,
                    ..format
                });
            }
        }
        format.decimals = Some(self.decimals);
        if same(&format) {
            out.push(format);
            return out;
        }
        if !steps {
            return out;
        }
        // Hundredths to millions, in steps of 1, 5, 2 and 25.
        for exponent in -2..=6i8 {
            for mantissa in [1u8, 5, 2, 25] {
                for rounding in [Rounding::Nearest, Rounding::Down, Rounding::Up] {
                    let stepped = NumberFormat {
                        step: Some((mantissa, exponent, rounding)),
                        ..format
                    };
                    let plain = NumberFormat {
                        group: None,
                        min_int: 0,
                        ..stepped
                    };
                    let hit = source
                        .write(&plain)
                        .and_then(|s| s.replace(['.', ',', '-'], "").parse::<i128>().ok());
                    let Some(hit) = hit else {
                        continue;
                    };
                    let Some(offset) = self.digits.checked_sub(hit) else {
                        continue;
                    };
                    if offset == 0 {
                        out.push(stepped);
                        // `13.4` beside `17.65`: steps of 0.05 without zeros at the end.
                        let places = exponent.unsigned_abs();
                        if exponent < 0 && self.decimals <= places && self.digits % 10 != 0 {
                            out.push(NumberFormat {
                                decimals: Some(places),
                                trim_zeros: true,
                                ..stepped
                            });
                        }
                        continue;
                    }
                    // The other end of a range: `160-169` or `160-170`.
                    let width = stepped.width().map(i128::from);
                    let is_end = width.is_some_and(|w| w > 1 && (offset == w || offset == w - 1));
                    if is_end && rounding == Rounding::Down && !source.negative {
                        out.push(NumberFormat {
                            offset: offset as i64,
                            ..stepped
                        });
                    }
                }
            }
        }
        out
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn iso(text: &str, month_first: bool) -> Option<String> {
        let d = find_date(text, month_first)?;
        Some(format!(
            "{}-{}-{}",
            d.part(DatePart::Year)?,
            d.part(DatePart::Month)?,
            d.part(DatePart::Day)?
        ))
    }

    #[test]
    fn dates_are_found_in_many_forms() {
        for text in [
            "2026-11-30",
            "30/11/2026",
            "30.11.26",
            "20261130",
            "30112026",
            "30 Nov 2026",
            "30-Nov-26",
            "November 30, 2026",
            "Nov 30th, 2026",
            "ngày 30 tháng 11 năm 2026",
            "2026年11月30日",
            "Giao ngày 30/11/2026 tại kho",
            "2026-11-30T14:30:00",
        ] {
            assert_eq!(iso(text, false).as_deref(), Some("2026-11-30"), "{text}");
        }
        assert_eq!(iso("03/05/2026", true).as_deref(), Some("2026-03-05"));
        assert_eq!(iso("03/05/2026", false).as_deref(), Some("2026-05-03"));
        for text in ["31/02/2026", "13/13/2026", "1.2.3.4", "30/11", "SP001", ""] {
            assert_eq!(iso(text, false), None, "{text}");
        }
        for (text, week) in [
            ("30/11/2026", "49"),
            ("01/01/2027", "53"),
            ("31/12/2024", "1"),
            ("04/01/2027", "1"),
            ("03/01/2016", "53"),
        ] {
            let d = find_date(text, false).unwrap();
            assert_eq!(d.part(DatePart::Week).unwrap(), week, "{text}");
        }
        let d = find_date("30/11/2026 02:05 pm", false).unwrap();
        assert_eq!(d.part(DatePart::WeekdayLong).unwrap(), "Monday");
        assert_eq!(d.part(DatePart::WeekdayVi).unwrap(), "Thứ Hai");
        assert_eq!(d.part(DatePart::Hour).unwrap(), "14");
        assert_eq!(d.part(DatePart::Hour12).unwrap(), "02");
    }

    #[test]
    fn numbers_are_read_and_written() {
        let n = &find_numbers("tổng 1.234,56 đ", true)[0];
        let format = NumberFormat {
            comma_decimal: false,
            group: Some(','),
            decimals: Some(1),
            trim_zeros: false,
            min_int: 0,
            step: None,
            offset: 0,
        };
        assert_eq!(n.write(&format).unwrap(), "1,234.6");
        let half = NumberFormat {
            group: None,
            decimals: Some(2),
            step: Some((5, -2, Rounding::Nearest)),
            ..format
        };
        assert_eq!(
            find_numbers("19.57", false)[0].write(&half).unwrap(),
            "19.55"
        );
        assert_eq!(
            find_numbers("-0.4", false)[0]
                .write(&NumberFormat {
                    decimals: Some(0),
                    ..format
                })
                .unwrap(),
            "0"
        );
        for text in ["no digits", "192.168.1.25", "0901.234.567"] {
            assert!(
                find_numbers(text, false).is_empty() && find_numbers(text, true).is_empty(),
                "{text}"
            );
        }
        assert!(find_numbers(&"9".repeat(60), false).is_empty());
    }
}
