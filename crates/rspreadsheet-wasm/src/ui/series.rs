//! What the fill handle writes after a run of cells: numbers and dates keep their step, text ending
//! in a number counts on, weekday and month names follow each other.

use rspreadsheet_locale::{round_15_significant, serial_to_ymdhms, ymd_to_serial};

/// One source cell of a fill.
#[derive(Clone, Debug, PartialEq)]
pub(super) enum Seed {
    Number(f64),
    Date(f64),
    Text(String),
    /// Blank cells, formulas, logical values and errors are only ever copied.
    Other,
}

/// Names that follow each other and start over, as people write them.
const LISTS: &[&[&str]] = &[
    &[
        "Thứ Hai",
        "Thứ Ba",
        "Thứ Tư",
        "Thứ Năm",
        "Thứ Sáu",
        "Thứ Bảy",
        "Chủ Nhật",
    ],
    &[
        "Thứ 2",
        "Thứ 3",
        "Thứ 4",
        "Thứ 5",
        "Thứ 6",
        "Thứ 7",
        "Chủ Nhật",
    ],
    &["T2", "T3", "T4", "T5", "T6", "T7", "CN"],
    &[
        "Monday",
        "Tuesday",
        "Wednesday",
        "Thursday",
        "Friday",
        "Saturday",
        "Sunday",
    ],
    &["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"],
    &[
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
    ],
    &[
        "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
    ],
    &[
        "Tháng Một",
        "Tháng Hai",
        "Tháng Ba",
        "Tháng Tư",
        "Tháng Năm",
        "Tháng Sáu",
        "Tháng Bảy",
        "Tháng Tám",
        "Tháng Chín",
        "Tháng Mười",
        "Tháng Mười Một",
        "Tháng Mười Hai",
    ],
    &["Quý I", "Quý II", "Quý III", "Quý IV"],
];

/// Words before a number that starts over after the last month or quarter.
const CYCLES: &[(&str, i64)] = &[
    ("tháng", 12),
    ("quý", 4),
    ("q", 4),
    ("qtr", 4),
    ("quarter", 4),
];

#[derive(Clone, Copy, Debug, PartialEq)]
enum Case {
    AsListed,
    Upper,
    Lower,
    /// Only the first letter is a capital: "Thứ hai".
    Sentence,
}

impl Case {
    fn apply(self, name: &str) -> String {
        match self {
            Self::AsListed => name.to_string(),
            Self::Upper => name.to_uppercase(),
            Self::Lower => name.to_lowercase(),
            Self::Sentence => {
                let mut chars = name.chars();
                chars.next().map_or_else(String::new, |c| {
                    c.to_string() + &chars.as_str().to_lowercase()
                })
            }
        }
    }

    fn of(text: &str, name: &str) -> Self {
        [Self::AsListed, Self::Upper, Self::Lower, Self::Sentence]
            .into_iter()
            .find(|case| case.apply(name) == text)
            .unwrap_or(Self::AsListed)
    }
}

/// How the value at any index before, inside or after a run of cells is worked out.
#[derive(Clone, Debug, PartialEq)]
enum Rule {
    Copy,
    Linear {
        first: f64,
        step: f64,
        date: bool,
    },
    /// Same day of every `step`-th month.
    Months {
        first: (i32, u32, u32),
        time: f64,
        step: i64,
        at_month_end: bool,
    },
    Counter {
        prefix: String,
        first: i64,
        step: i64,
        digits: usize,
        cycle: Option<i64>,
    },
    Names {
        list: &'static [&'static str],
        first: i64,
        step: i64,
        case: Case,
    },
}

/// Neighbouring source cells that continue together.
struct Run {
    start: usize,
    len: usize,
    rule: Rule,
}

/// Continues a line of source cells in both directions.
pub(super) struct Series {
    seeds: Vec<Seed>,
    runs: Vec<Run>,
    date1904: bool,
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum FillMode {
    Copy,
    /// What Excel does on a plain drag: everything continues, except that one number is repeated.
    Auto,
    /// The opposite of `Auto`, used while Ctrl is held.
    Inverted,
    Series,
}

impl Series {
    pub(super) fn new(seeds: Vec<Seed>, mode: FillMode, date1904: bool) -> Self {
        let mut runs = Vec::new();
        let mut start = 0;
        while start < seeds.len() {
            let len = run_length(&seeds[start..]);
            let cells = &seeds[start..start + len];
            let repeats_when_dragged = matches!(cells, [Seed::Number(_)]);
            let continues = match mode {
                FillMode::Copy => false,
                FillMode::Series => true,
                FillMode::Auto => !repeats_when_dragged,
                FillMode::Inverted => repeats_when_dragged,
            };
            let rule = if continues {
                rule_for(cells, date1904)
            } else {
                Rule::Copy
            };
            runs.push(Run { start, len, rule });
            start += len;
        }
        Self {
            seeds,
            runs,
            date1904,
        }
    }

    /// Index of the source cell standing for position `at`, counted from the first source cell.
    pub(super) fn source_index(&self, at: i64) -> usize {
        at.rem_euclid(self.seeds.len() as i64) as usize
    }

    /// Value at position `at`; `None` when the source cell is to be copied.
    pub(super) fn value_at(&self, at: i64) -> Option<Seed> {
        let index = self.source_index(at);
        let run = self
            .runs
            .iter()
            .find(|r| (r.start..r.start + r.len).contains(&index))?;
        let tile = at.div_euclid(self.seeds.len() as i64);
        let n = tile * run.len as i64 + (index - run.start) as i64;
        Some(match &run.rule {
            Rule::Copy => return None,
            Rule::Linear { first, step, date } => {
                let value = round_15_significant(first + step * n as f64);
                if *date {
                    Seed::Date(value)
                } else {
                    Seed::Number(value)
                }
            }
            Rule::Months {
                first: (year, month, day),
                time,
                step,
                at_month_end,
            } => {
                let delta = step.checked_mul(n)?;
                let months = (i64::from(*year) * 12 + i64::from(*month) - 1).checked_add(delta)?;
                let y = i32::try_from(months.div_euclid(12)).ok()?;
                let m = months.rem_euclid(12) as u32 + 1;
                let last = days_in_month(y, m);
                let d = if *at_month_end {
                    last
                } else {
                    (*day).min(last)
                };
                Seed::Date(ymd_to_serial(y, m, d, self.date1904)? + time)
            }
            Rule::Counter {
                prefix,
                first,
                step,
                digits,
                cycle,
            } => {
                let delta = step.checked_mul(n)?;
                let number = first.checked_add(delta)?;
                let number = match cycle {
                    Some(c) => number.checked_sub(1)?.rem_euclid(*c) + 1,
                    None => number.checked_abs()?,
                };
                Seed::Text(format!("{prefix}{number:0digits$}"))
            }
            Rule::Names {
                list,
                first,
                step,
                case,
            } => {
                let len = list.len() as i64;
                let offset = (step.rem_euclid(len) * n.rem_euclid(len)).rem_euclid(len);
                let i = (first.rem_euclid(len) + offset).rem_euclid(len) as usize;
                Seed::Text(case.apply(list[i]))
            }
        })
    }
}

/// How many leading cells continue together: numbers with numbers, dates with dates, names of one
/// list, texts that differ only in their last number.
fn run_length(seeds: &[Seed]) -> usize {
    let same_run = |a: &Seed, b: &Seed| match (a, b) {
        (Seed::Number(_), Seed::Number(_)) | (Seed::Date(_), Seed::Date(_)) => true,
        (Seed::Text(a), Seed::Text(b)) => match (split_number(a), split_number(b)) {
            _ if LISTS
                .iter()
                .any(|l| position(l, a).is_some() && position(l, b).is_some()) =>
            {
                true
            }
            (Some((x, ..)), Some((y, ..))) => x == y,
            _ => false,
        },
        _ => false,
    };
    1 + seeds
        .windows(2)
        .take_while(|pair| same_run(&pair[0], &pair[1]))
        .count()
}

fn rule_for(cells: &[Seed], date1904: bool) -> Rule {
    match &cells[0] {
        Seed::Other => Rule::Copy,
        Seed::Number(_) => {
            let values: Vec<f64> = cells
                .iter()
                .map(|s| if let Seed::Number(n) = s { *n } else { 0.0 })
                .collect();
            linear(&values, 1.0, false)
        }
        Seed::Date(first) => {
            let values: Vec<f64> = cells
                .iter()
                .map(|s| if let Seed::Date(n) = s { *n } else { 0.0 })
                .collect();
            // A time of day without a date advances by the hour.
            let single_step = if *first < 1.0 { 1.0 / 24.0 } else { 1.0 };
            months(&values, date1904).unwrap_or_else(|| linear(&values, single_step, true))
        }
        Seed::Text(_) => {
            let texts: Vec<&str> = cells
                .iter()
                .map(|s| {
                    if let Seed::Text(t) = s {
                        t.as_str()
                    } else {
                        ""
                    }
                })
                .collect();
            names(&texts)
                .or_else(|| counter(&texts))
                .unwrap_or(Rule::Copy)
        }
    }
}

/// Step shared by all neighbours, `single` when there is only one value.
fn even_step(values: &[i64], single: i64) -> Option<i64> {
    let Some(step) = values.windows(2).map(|w| w[1] - w[0]).next() else {
        return Some(single);
    };
    values
        .windows(2)
        .all(|w| w[1] - w[0] == step)
        .then_some(step)
}

/// Straight line through the values; the least squares one when their steps differ.
fn linear(values: &[f64], single_step: f64, date: bool) -> Rule {
    let count = values.len() as f64;
    let first = values[0];
    if values.len() == 1 {
        return Rule::Linear {
            first,
            step: single_step,
            date,
        };
    }
    let step = (values[values.len() - 1] - first) / (count - 1.0);
    let scale = values.iter().fold(0.0_f64, |m, v| m.max(v.abs()));
    let even = values
        .iter()
        .enumerate()
        .all(|(i, v)| (first + step * i as f64 - v).abs() <= scale * 1e-12);
    if even {
        let step = round_15_significant(step);
        return Rule::Linear { first, step, date };
    }
    let mean_x = (count - 1.0) / 2.0;
    let mean_y = values.iter().sum::<f64>() / count;
    let (mut xy, mut xx) = (0.0, 0.0);
    for (i, v) in values.iter().enumerate() {
        let dx = i as f64 - mean_x;
        xy += dx * (v - mean_y);
        xx += dx * dx;
    }
    let step = xy / xx;
    Rule::Linear {
        first: mean_y - step * mean_x,
        step,
        date,
    }
}

pub(super) fn days_in_month(year: i32, month: u32) -> u32 {
    match month {
        4 | 6 | 9 | 11 => 30,
        2 if year % 4 == 0 && (year % 100 != 0 || year % 400 == 0) => 29,
        2 => 28,
        _ => 31,
    }
}

/// Dates on the same day of evenly spaced months, or all on the last day of theirs.
fn months(serials: &[f64], date1904: bool) -> Option<Rule> {
    if serials.len() < 2 {
        return None;
    }
    let dates: Vec<(i32, u32, u32)> = serials
        .iter()
        .map(|&s| serial_to_ymdhms(s.floor(), date1904).map(|(y, m, d, ..)| (y, m, d)))
        .collect::<Option<_>>()?;
    let time = serials[0].fract();
    if serials.iter().any(|s| s.fract() != time) {
        return None;
    }
    let numbers: Vec<i64> = dates
        .iter()
        .map(|&(y, m, _)| i64::from(y) * 12 + i64::from(m))
        .collect();
    let step = even_step(&numbers, 0).filter(|&s| s != 0)?;
    let at_month_end = dates.iter().all(|&(y, m, d)| d == days_in_month(y, m));
    (at_month_end || dates.iter().all(|d| d.2 == dates[0].2)).then_some(Rule::Months {
        first: dates[0],
        time,
        step,
        at_month_end,
    })
}

fn position(list: &[&str], text: &str) -> Option<i64> {
    let lower = text.to_lowercase();
    list.iter()
        .position(|name| name.to_lowercase() == lower)
        .map(|i| i as i64)
}

fn names(texts: &[&str]) -> Option<Rule> {
    LISTS.iter().find_map(|&list| {
        let at: Vec<i64> = texts
            .iter()
            .map(|t| position(list, t))
            .collect::<Option<_>>()?;
        let count = list.len() as i64;
        let step = match at[..] {
            [_] => 1,
            _ => {
                let step = (at[1] - at[0]).rem_euclid(count);
                let even = at
                    .windows(2)
                    .all(|w| (w[1] - w[0]).rem_euclid(count) == step);
                if !even {
                    return None;
                }
                // Read "Sunday, Saturday" backwards rather than six days ahead.
                if step > count / 2 { step - count } else { step }
            }
        };
        Some(Rule::Names {
            list,
            first: at[0],
            step,
            case: Case::of(texts[0], list[at[0] as usize]),
        })
    })
}

/// Splits "Mã 001" into its text, its number and how many digits its leading zeros ask for.
fn split_number(text: &str) -> Option<(&str, i64, usize)> {
    let digits = text.bytes().rev().take_while(u8::is_ascii_digit).count();
    if digits == 0 || digits > 15 {
        return None;
    }
    let (prefix, number) = text.split_at(text.len() - digits);
    let padded = if number.starts_with('0') { digits } else { 1 };
    Some((prefix, number.parse().ok()?, padded))
}

fn counter(texts: &[&str]) -> Option<Rule> {
    let parts: Vec<_> = texts
        .iter()
        .map(|t| split_number(t))
        .collect::<Option<_>>()?;
    let (prefix, first, digits) = parts[0];
    let numbers: Vec<i64> = parts.iter().map(|p| p.1).collect();
    let word = prefix.trim().to_lowercase();
    let cycle = CYCLES
        .iter()
        .find(|(name, last)| *name == word && numbers.iter().all(|n| (1..=*last).contains(n)))
        .map(|c| c.1);
    Some(Rule::Counter {
        prefix: prefix.to_string(),
        first,
        step: even_step(&numbers, 1)?,
        digits,
        cycle,
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn texts(list: &[&str]) -> Vec<Seed> {
        list.iter().map(|t| Seed::Text((*t).to_string())).collect()
    }

    fn date(y: i32, m: u32, d: u32) -> f64 {
        ymd_to_serial(y, m, d, false).unwrap()
    }

    /// The `count` values after the seeds, or before them (nearest first) when negative.
    fn run(seeds: &[Seed], mode: FillMode, count: i64) -> Vec<Seed> {
        let series = Series::new(seeds.to_vec(), mode, false);
        let len = seeds.len() as i64;
        let positions: Vec<i64> = if count < 0 {
            (count..0).rev().collect()
        } else {
            (len..len + count).collect()
        };
        positions
            .into_iter()
            .map(|at| {
                series
                    .value_at(at)
                    .unwrap_or_else(|| seeds[series.source_index(at)].clone())
            })
            .collect()
    }

    fn numbers(seeds: &[f64], mode: FillMode, count: i64) -> Vec<f64> {
        let seeds: Vec<Seed> = seeds.iter().map(|&n| Seed::Number(n)).collect();
        run(&seeds, mode, count)
            .into_iter()
            .map(|s| if let Seed::Number(n) = s { n } else { f64::NAN })
            .collect()
    }

    #[test]
    fn numbers_keep_their_step_and_one_number_repeats_until_asked() {
        use FillMode::*;
        assert_eq!(numbers(&[1.0, 2.0], Auto, 3), [3.0, 4.0, 5.0]);
        assert_eq!(numbers(&[1.0, 2.0], Auto, -2), [0.0, -1.0]);
        assert_eq!(numbers(&[0.1, 0.2], Auto, 2), [0.3, 0.4]);
        assert_eq!(numbers(&[10.0, 7.5], Auto, 2), [5.0, 2.5]);
        assert_eq!(numbers(&[5.0], Auto, 2), [5.0, 5.0]);
        assert_eq!(numbers(&[5.0], Inverted, 2), [6.0, 7.0]);
        assert_eq!(numbers(&[5.0], Series, -2), [4.0, 3.0]);
        assert_eq!(numbers(&[1.0, 2.0], Inverted, 3), [1.0, 2.0, 1.0]);
        assert_eq!(numbers(&[1.0, 2.0], Copy, 2), [1.0, 2.0]);
        // Excel: 1, 2, 4 -> 5.33, 6.83
        let trend = numbers(&[1.0, 2.0, 4.0], Auto, 2);
        assert!((trend[0] - 16.0 / 3.0).abs() < 1e-9, "{trend:?}");
        assert!((trend[1] - 41.0 / 6.0).abs() < 1e-9, "{trend:?}");
    }

    #[test]
    fn dates_go_by_day_or_by_month() {
        let go = |seeds: &[f64], count| {
            let seeds: Vec<Seed> = seeds.iter().map(|&n| Seed::Date(n)).collect();
            run(&seeds, FillMode::Auto, count)
        };
        assert_eq!(go(&[date(2024, 2, 28)], 1), [Seed::Date(date(2024, 2, 29))]);
        assert_eq!(
            go(&[date(2024, 1, 1), date(2024, 1, 8)], 1),
            [Seed::Date(date(2024, 1, 15))]
        );
        assert_eq!(
            go(&[date(2024, 11, 15), date(2024, 12, 15)], 2),
            [Seed::Date(date(2025, 1, 15)), Seed::Date(date(2025, 2, 15))]
        );
        assert_eq!(
            go(&[date(2024, 1, 31), date(2024, 2, 29)], 2),
            [Seed::Date(date(2024, 3, 31)), Seed::Date(date(2024, 4, 30))]
        );
        assert_eq!(
            go(&[date(2024, 1, 30), date(2024, 3, 30)], 6)[5],
            Seed::Date(date(2025, 3, 30))
        );
        assert_eq!(
            go(&[date(2023, 5, 2), date(2024, 5, 2)], 1),
            [Seed::Date(date(2025, 5, 2))]
        );
        assert_eq!(
            go(&[0.25], 1),
            [Seed::Date(round_15_significant(0.25 + 1.0 / 24.0))]
        );
    }

    #[test]
    fn text_with_a_number_counts_on_and_keeps_zeros() {
        let go = |list: &[&str], count| run(&texts(list), FillMode::Auto, count);
        assert_eq!(go(&["Mã 001"], 2), texts(&["Mã 002", "Mã 003"]));
        assert_eq!(go(&["Mã 099"], 2), texts(&["Mã 100", "Mã 101"]));
        assert_eq!(go(&["A-8"], 3), texts(&["A-9", "A-10", "A-11"]));
        assert_eq!(go(&["A10", "A11"], -1), texts(&["A9"]));
        assert_eq!(go(&["B2", "B4"], 2), texts(&["B6", "B8"]));
        assert_eq!(go(&["Lô 1"], -3), texts(&["Lô 0", "Lô 1", "Lô 2"]));
        assert_eq!(go(&["A1", "C1"], 4), texts(&["A2", "C2", "A3", "C3"]));
        assert_eq!(go(&["Kho"], 1), texts(&["Kho"]));
        assert_eq!(
            run(&texts(&["Mã 001"]), FillMode::Inverted, 1),
            texts(&["Mã 001"])
        );
        // Longer than a number can hold exactly: an identifier, not a counter.
        assert_eq!(go(&["1234567890123456"], 1), texts(&["1234567890123456"]));
    }

    #[test]
    fn names_of_days_months_and_quarters_start_over() {
        let go = |list: &[&str], count| run(&texts(list), FillMode::Auto, count);
        assert_eq!(go(&["Thứ Bảy"], 2), texts(&["Chủ Nhật", "Thứ Hai"]));
        assert_eq!(go(&["Thứ hai"], 1), texts(&["Thứ ba"]));
        assert_eq!(go(&["Thứ 7"], 2), texts(&["Chủ Nhật", "Thứ 2"]));
        assert_eq!(go(&["T7", "CN"], 1), texts(&["T2"]));
        assert_eq!(go(&["MON", "WED"], 2), texts(&["FRI", "SUN"]));
        assert_eq!(go(&["Sunday", "Saturday"], 1), texts(&["Friday"]));
        assert_eq!(
            go(&["Tháng 11"], 3),
            texts(&["Tháng 12", "Tháng 1", "Tháng 2"])
        );
        assert_eq!(go(&["Tháng Mười"], 1), texts(&["Tháng Mười Một"]));
        assert_eq!(go(&["dec"], 1), texts(&["jan"]));
        assert_eq!(go(&["Q3"], 2), texts(&["Q4", "Q1"]));
        assert_eq!(go(&["Quý 1"], -1), texts(&["Quý 4"]));
        assert_eq!(go(&["Quý IV"], 1), texts(&["Quý I"]));
        assert_eq!(go(&["T12"], 1), texts(&["T13"]));
    }

    #[test]
    fn mixed_cells_continue_each_on_their_own() {
        let mut seeds = texts(&["Mã 01"]);
        seeds.push(Seed::Number(5.0));
        seeds.push(Seed::Other);
        assert_eq!(
            run(&seeds, FillMode::Auto, 4),
            [
                Seed::Text("Mã 02".into()),
                Seed::Number(5.0),
                Seed::Other,
                Seed::Text("Mã 03".into())
            ]
        );
    }
}
