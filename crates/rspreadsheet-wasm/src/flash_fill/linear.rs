//! Numbers multiplied and added to: kilometres to miles, dong to millions, prices with tax.
//!
//! Every example bounds the factor, because what it shows is rounded. The simplest number inside
//! all the bounds is the factor that people mean; the ends of the bounds are kept as rivals, so
//! that rows for which the examples are not precise enough are reported.

use super::text::Cell;
use super::value::{pow10, Number};

/// Decimals written at most.
const MAX_PLACES: u8 = 10;
/// Digits of the factors looked at.
const MAX_DIGITS: usize = 9;

/// Factors of units, taken over a simpler number when they fit as well.
const UNITS: [(i128, u32); 10] = [
    (3_048, 4),
    (254, 2),
    (254, 1),
    (45_359_237, 8),
    (1_609_344, 6),
    (28_349_523_125, 9),
    (3_785_411_784, 9),
    (9_144, 4),
    (9_290_304, 8),
    (40_468_564_224, 7),
];

/// `num / den`.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct Ratio {
    num: i128,
    den: i128,
}

/// How many decimals the result is written with.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) enum Places {
    Fixed(u8),
    /// At most this many, without zeros at the end.
    UpTo(u8),
    /// This many digits that count, without zeros at the end: `9.32057`, `155.964`.
    Digits(u8),
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub(super) struct Linear {
    factor: Ratio,
    add: Ratio,
    places: Places,
    comma_decimal: bool,
    group: Option<char>,
}

const ZERO: Ratio = Ratio { num: 0, den: 1 };
const ONE: Ratio = Ratio { num: 1, den: 1 };

fn gcd(mut a: i128, mut b: i128) -> i128 {
    while b != 0 {
        (a, b) = (b, a % b);
    }
    a.abs().max(1)
}

impl Ratio {
    fn new(num: i128, den: i128) -> Option<Self> {
        if den == 0 {
            return None;
        }
        let by = gcd(num, den) * den.signum();
        Some(Self {
            num: num / by,
            den: den / by,
        })
    }

    fn of(n: &Number) -> Option<Self> {
        let sign = if n.negative { -1 } else { 1 };
        Self::new(sign * n.digits, pow10(u32::from(n.decimals))?)
    }

    fn plus(self, other: Self) -> Option<Self> {
        let num = self
            .num
            .checked_mul(other.den)?
            .checked_add(other.num.checked_mul(self.den)?)?;
        Self::new(num, self.den.checked_mul(other.den)?)
    }

    fn minus(self, other: Self) -> Option<Self> {
        self.plus(Self {
            num: -other.num,
            ..other
        })
    }

    fn times(self, other: Self) -> Option<Self> {
        Self::new(
            self.num.checked_mul(other.num)?,
            self.den.checked_mul(other.den)?,
        )
    }

    fn over(self, other: Self) -> Option<Self> {
        self.times(Self::new(other.den, other.num)?)
    }

    fn below(self, other: Self) -> Option<bool> {
        Some(self.num.checked_mul(other.den)? < other.num.checked_mul(self.den)?)
    }

    /// Digits that it takes to write the number: 1 for `1000`, 3 for `1.08`, 2 for `1/12`.
    fn size(self) -> u32 {
        let digits = |n: i128| {
            let mut n = n.abs();
            while n > 0 && n % 10 == 0 {
                n /= 10;
            }
            n.checked_ilog10().map_or(0, |d| d + 1)
        };
        let mut den = self.den;
        while den % 2 == 0 {
            den /= 2;
        }
        while den % 5 == 0 {
            den /= 5;
        }
        if den > 1 {
            return digits(self.num) + digits(self.den);
        }
        // Written as a decimal number.
        let mut num = self.num;
        let mut rest = self.den;
        while rest > 1 {
            let by = gcd(rest, 10);
            let Some(scaled) = num.checked_mul(10 / by) else {
                return 99;
            };
            num = scaled;
            rest /= by;
        }
        digits(num)
    }
}

/// The bounds between which a number lies, both included.
#[derive(Clone, Copy)]
struct Bounds(Ratio, Ratio);

impl Bounds {
    fn within(self, other: Self) -> Option<Self> {
        let low = if self.0.below(other.0)? {
            other.0
        } else {
            self.0
        };
        let high = if other.1.below(self.1)? {
            other.1
        } else {
            self.1
        };
        (!high.below(low)?).then_some(Self(low, high))
    }

    fn holds(self, n: Ratio) -> bool {
        n.below(self.0) == Some(false) && self.1.below(n) == Some(false)
    }

    fn over(self, by: Ratio) -> Option<Self> {
        let (a, b) = (self.0.over(by)?, self.1.over(by)?);
        Some(if by.num < 0 { Self(b, a) } else { Self(a, b) })
    }

    /// The decimal number or small fraction inside that is the quickest to write.
    fn simplest(self) -> Option<Ratio> {
        if self.0 == self.1 {
            return Some(self.0);
        }
        for (digits, places) in UNITS {
            let unit = Ratio::new(digits, pow10(places)?)?;
            let inverse = Ratio::new(unit.den, unit.num)?;
            for n in [unit, inverse] {
                if self.holds(n) {
                    return Some(n);
                }
            }
        }
        let mut best: Option<Ratio> = None;
        // From the coarsest grid of decimals to the finest; the first that has a point inside.
        let largest = self.1.num.abs().max(self.0.num.abs()) / self.1.den.min(self.0.den);
        let coarse = largest.max(1).ilog10() as i32;
        for places in -coarse..=12 {
            let unit = if places < 0 {
                Ratio::new(pow10(places.unsigned_abs())?, 1)?
            } else {
                Ratio::new(1, pow10(places as u32)?)?
            };
            let steps = self.0.over(unit)?;
            let up = Ratio::new(-(-steps.num).div_euclid(steps.den), 1)?.times(unit)?;
            if up.num != 0 && !self.1.below(up)? {
                best = Some(up);
                break;
            }
        }
        for den in [3, 6, 7, 9, 12, 24, 30, 60, 365] {
            let low = self.0.times(Ratio::new(den, 1)?)?;
            let up = Ratio::new(-(-low.num).div_euclid(low.den), den)?;
            if up.num != 0 && !self.1.below(up)? && best.is_none_or(|b| up.size() < b.size()) {
                best = Some(up);
            }
        }
        best
    }
}

/// `size` of the unit in the last place that `n` is written with, for each way of rounding.
fn unit_of(n: &Number, places: Places) -> Option<Ratio> {
    let places = match places {
        Places::Fixed(p) | Places::UpTo(p) => u32::from(p),
        Places::Digits(count) => {
            let value = n.digits.checked_ilog10().map_or(0, |d| d + 1) as i32;
            // Digits before the point; negative for `0.00310686`.
            let whole = value - i32::from(n.decimals);
            u32::try_from(i32::from(count) - whole).ok()?
        }
    };
    Ratio::new(1, pow10(places)?)
}

fn counted_digits(n: &Number) -> u32 {
    let mut digits = n.digits;
    if n.decimals == 0 {
        while digits > 0 && digits % 10 == 0 {
            digits /= 10;
        }
    }
    digits.checked_ilog10().map_or(0, |d| d + 1)
}

impl Linear {
    pub(super) fn write(&self, n: &Number) -> Option<String> {
        let value = Ratio::of(n)?.times(self.factor)?.plus(self.add)?;
        let (places, trim) = match self.places {
            Places::Fixed(p) => (p, false),
            Places::UpTo(p) => (p, true),
            Places::Digits(count) => {
                let whole = value.num.abs() / value.den;
                let before = match whole.checked_ilog10() {
                    Some(d) => d as i32 + 1,
                    // Zeros right after the point.
                    None => {
                        let mut zeros = 0;
                        let mut num = value.num.abs();
                        while num > 0 && num.checked_mul(10)? < value.den && zeros < 9 {
                            num *= 10;
                            zeros += 1;
                        }
                        -zeros
                    }
                };
                let places = (i32::from(count) - before).max(0);
                (u8::try_from(places).ok()?.min(MAX_PLACES + 5), true)
            }
        };
        let scaled = value.num.abs().checked_mul(pow10(u32::from(places))?)?;
        let digits = scaled.checked_mul(2)?.checked_add(value.den)? / value.den.checked_mul(2)?;
        let number = Number {
            negative: value.num < 0,
            digits,
            decimals: places,
            ..n.clone()
        };
        number.write(&super::value::NumberFormat {
            comma_decimal: self.comma_decimal,
            group: self.group,
            decimals: None,
            trim_zeros: trim,
            min_int: 0,
            step: None,
            offset: 0,
        })
    }

    /// Whether the result for `n` is shown without rounding.
    pub(super) fn is_exact(&self, n: &Number) -> bool {
        let value = Ratio::of(n)
            .and_then(|x| x.times(self.factor))
            .and_then(|y| y.plus(self.add));
        let places = match self.places {
            Places::Fixed(p) | Places::UpTo(p) => p,
            Places::Digits(_) => return false,
        };
        value
            .zip(pow10(u32::from(places)))
            .is_some_and(|(value, unit)| unit % value.den == 0)
    }

    /// Numbers that the examples had to settle: a factor, and something added to it.
    pub(super) fn unknowns(&self) -> usize {
        1 + usize::from(self.factor != ONE && self.add != ZERO)
    }

    /// Whether the number only moves its decimal mark.
    pub(super) fn is_scale(&self) -> bool {
        let Ratio { num, den } = self.factor;
        let n = num.max(den);
        self.add == ZERO && num.min(den) == 1 && n.checked_ilog10().and_then(pow10) == Some(n)
    }
}

/// The number that is calculated with: the first one of the cell, unless it goes on as `1.2E-3`.
pub(super) fn operand(cell: &Cell, comma_decimal: bool) -> Option<&Number> {
    let number = cell.numbers(comma_decimal).first()?;
    let after = &cell.text.as_bytes()[number.span.1..];
    let has_exponent = matches!(after, [b'E' | b'e', b'+' | b'-' | b'0'..=b'9', ..]);
    (!has_exponent).then_some(number)
}

/// The calculations that turn each source number into the one beside it, with their cost.
pub(super) fn between(pairs: &[(&Number, &Number)], comma_decimal: bool) -> Vec<(Linear, u32)> {
    let mut out: Vec<(Linear, u32)> = Vec::new();
    let Some(&(first, shown)) = pairs.first() else {
        return out;
    };
    let too_long = |n: &Number| n.digits > 1_000_000_000_000 || n.decimals > MAX_PLACES;
    if pairs
        .iter()
        .any(|(x, y)| too_long(x) || too_long(y) || x.digits == 0)
    {
        return out;
    }
    let grouped = pairs.iter().any(|(_, y)| y.grouped);
    let group = grouped.then_some(if comma_decimal { '.' } else { ',' });
    let most = pairs.iter().map(|(_, y)| y.decimals).max().unwrap_or(0);
    let same = pairs.iter().all(|(_, y)| y.decimals == most);
    let mut add = |factor: Ratio, plus: Ratio, places: Places, cost: u32| {
        let linear = Linear {
            factor,
            add: plus,
            places,
            comma_decimal,
            group,
        };
        if factor != ONE || plus != ZERO {
            if let Some((_, known)) = out.iter_mut().find(|(seen, _)| *seen == linear) {
                *known = cost.min(*known);
                return;
            }
            let fits = pairs.iter().all(|(x, y)| {
                linear.write(x).is_some_and(|text| {
                    super::value::find_numbers(&text, comma_decimal)
                        .first()
                        .is_some_and(|w| Ratio::of(w) == Ratio::of(y))
                })
            });
            if fits {
                out.push((linear, cost));
            }
        }
    };

    if pairs.len() < 2 {
        // One example shows a power of ten: `1500000` and `1,5`.
        let zeros = |n: &Number| {
            let mut digits = n.digits;
            while digits > 0 && digits % 10 == 0 {
                digits /= 10;
            }
            digits
        };
        if zeros(first) == zeros(shown) && counted_digits(first) >= 1 {
            if let Some(factor) = Ratio::of(shown)
                .zip(Ratio::of(first))
                .and_then(|(y, x)| y.over(x))
            {
                if [1_000, 1_000_000, 1_000_000_000].contains(&factor.den) && factor.num == 1 {
                    add(factor, ZERO, Places::UpTo(9), 24);
                }
            }
        }
        return out;
    }
    if pairs.iter().all(|(x, _)| Ratio::of(x) == Ratio::of(first)) {
        return out;
    }

    // y = x + b, which leaves nothing to round.
    let difference = |(x, y): &(&Number, &Number)| Ratio::of(y)?.minus(Ratio::of(x)?);
    if let Some(b) = difference(&pairs[0]) {
        if pairs.iter().all(|pair| difference(pair) == Some(b)) {
            let places = if same {
                Places::Fixed(most)
            } else {
                Places::UpTo(MAX_PLACES)
            };
            add(ONE, b, places, 26 + b.size());
        }
    }

    let mut ways = Vec::new();
    if same {
        ways.push((Places::Fixed(most), 0));
        if most > 0 && pairs.iter().all(|(_, y)| y.digits % 10 != 0) {
            ways.push((Places::UpTo(most), 2));
        }
    } else {
        // `9.32057` and `155.964` have the same number of digits, not of decimals.
        let counts = || pairs.iter().map(|(_, y)| counted_digits(y));
        let counted = counts().max().unwrap_or(0);
        let full = pairs.iter().filter(|(_, y)| counted_digits(y) == counted);
        let places: Vec<u8> = full.map(|(_, y)| y.decimals).collect();
        let by_digits = places.iter().any(|p| *p != places[0]);
        ways.push((Places::UpTo(most), 4 * u32::from(by_digits)));
        if (3..=9).contains(&counted) {
            ways.push((Places::Digits(counted as u8), 1));
        }
    }
    let shown = |places: Places| -> Option<Vec<(Ratio, Bounds)>> {
        pairs
            .iter()
            .map(|(x, y)| {
                let value = Ratio::of(y)?;
                let half = unit_of(y, places)?.times(Ratio { num: 1, den: 2 })?;
                Some((Ratio::of(x)?, Bounds(value.minus(half)?, value.plus(half)?)))
            })
            .collect()
    };
    for (places, unusual) in ways {
        let Some(points) = shown(places) else {
            continue;
        };
        let meet = |mut all: Box<dyn Iterator<Item = Option<Bounds>> + '_>| -> Option<Bounds> {
            let first = all.next()??;
            all.try_fold(first, |bounds, next| bounds.within(next?))
        };
        // y = a x
        if let Some(bounds) = meet(Box::new(points.iter().map(|(x, y)| y.over(*x)))) {
            add_all(&mut add, bounds, places, unusual, |a| Some((a, ZERO)));
            // The exact quotient, when the results are not rounded.
            let exact = Ratio::of(pairs[0].1)
                .zip(Ratio::of(first))
                .and_then(|(y, x)| y.over(x));
            if let Some(a) = exact.filter(|a| a.size() <= MAX_DIGITS as u32) {
                let any = Places::UpTo(MAX_PLACES);
                let cost = 24 + a.size() + unusual;
                let is_scale = a.num.min(a.den) == 1 && a.size() == 1;
                // `1500` has no decimals to show, and `0.089` shows how many there are.
                let fixed = same && (most > 0 || !is_scale);
                add(a, ZERO, if fixed { places } else { any }, cost);
                add(a, ZERO, any, cost + 1);
            }
        }
        // y = a x + b, from the two examples that are the furthest apart.
        if points.len() < 3 {
            continue;
        }
        let by_x = |a: &&(Ratio, Bounds), b: &&(Ratio, Bounds)| {
            if a.0.below(b.0) == Some(true) {
                std::cmp::Ordering::Less
            } else {
                std::cmp::Ordering::Greater
            }
        };
        let ends = points.iter().min_by(by_x).zip(points.iter().max_by(by_x));
        let slope = ends.and_then(|(low, high)| {
            let run = high.0.minus(low.0)?;
            Bounds(high.1 .0.minus(low.1 .1)?, high.1 .1.minus(low.1 .0)?).over(run)
        });
        if let Some(a) = slope.and_then(Bounds::simplest).filter(|a| *a != ONE) {
            let rest = points.iter().map(|(x, y)| {
                let ax = a.times(*x)?;
                Some(Bounds(y.0.minus(ax)?, y.1.minus(ax)?))
            });
            if let Some(b) = meet(Box::new(rest)).and_then(Bounds::simplest) {
                add(a, b, places, 34 + a.size() + b.size() + unusual);
            }
        }
    }
    out
}

/// The simplest number inside the bounds, and one near each end as its rivals.
fn add_all(
    add: &mut impl FnMut(Ratio, Ratio, Places, u32),
    bounds: Bounds,
    places: Places,
    unusual: u32,
    of: impl Fn(Ratio) -> Option<(Ratio, Ratio)>,
) {
    let Some(best) = bounds.simplest() else {
        return;
    };
    if of(best) == Some((ONE, ZERO)) {
        // Rounding alone.
        return;
    }
    let cost = 28 + best.size() + unusual;
    let inner = |far: Ratio, near: Ratio| {
        // One tenth of the way in.
        let nine = far.times(Ratio { num: 9, den: 10 })?;
        nine.plus(near.times(Ratio { num: 1, den: 10 })?)
    };
    for (n, cost) in [
        (Some(best), cost),
        (inner(bounds.0, bounds.1), cost + 1),
        (inner(bounds.1, bounds.0), cost + 1),
    ] {
        if let Some((factor, plus)) = n.and_then(&of) {
            add(factor, plus, places, cost);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::super::value::find_numbers;
    use super::*;

    fn learned(examples: &[(&str, &str)], source: &str) -> Option<String> {
        let numbers: Vec<(Number, Number)> = examples
            .iter()
            .map(|(x, y)| {
                let read = |s: &str| find_numbers(s, false)[0].clone();
                (read(x), read(y))
            })
            .collect();
        let pairs: Vec<(&Number, &Number)> = numbers.iter().map(|(x, y)| (x, y)).collect();
        let (best, _) = between(&pairs, false).into_iter().min_by_key(|(_, c)| *c)?;
        best.write(&find_numbers(source, false)[0])
    }

    #[test]
    fn factors_are_found() {
        for (examples, source, result) in [
            (
                &[("15", "9.32057"), ("251", "155.964"), ("321", "199.46")][..],
                "44",
                "27.3403",
            ),
            (&[("3", "0.25"), ("12", "1")], "30", "2.5"),
            (
                &[("1", "33.8"), ("7", "44.6"), ("18", "64.4")],
                "51",
                "123.8",
            ),
            (
                &[("243", "0.2"), ("2345.23", "2.3"), ("1202.3", "1.2")],
                "1892.3",
                "1.9",
            ),
            (
                &[("100000", "108000"), ("250000", "270000")],
                "50000",
                "54000",
            ),
            (&[("1500000", "1.5")], "750000", "0.75"),
            (&[("2021", "2022"), ("1999", "2000")], "2009", "2010"),
        ] {
            assert_eq!(
                learned(examples, source).as_deref(),
                Some(result),
                "{examples:?}"
            );
        }
        assert_eq!(learned(&[("17", "5")], "3"), None);
    }
}
