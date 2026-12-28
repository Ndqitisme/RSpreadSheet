//! Bond, coupon-schedule, Treasury-bill & depreciation financial functions (30 functions):
//! `ACCRINT`, `ACCRINTM`, `AMORDEGRC`, `AMORLINC`, `COUPDAYBS`, `COUPDAYS`, `COUPDAYSNC`,
//! `COUPNCD`, `COUPNUM`, `COUPPCD`, `DISC`, `DURATION`, `INTRATE`, `ISPMT`, `MDURATION`,
//! `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `PRICE`, `PRICEDISC`, `PRICEMAT`,
//! `RECEIVED`, `TBILLEQ`, `TBILLPRICE`, `TBILLYIELD`, `VDB`, `YIELD`, `YIELDDISC`, `YIELDMAT`.

use std::cmp::Ordering;

use rspreadsheet_locale::{gregorian_days_in_month, is_gregorian_leap_year};
use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::functions::date_fin::yearfrac_fraction;
use crate::value::{EvalScalar, EvalValue};

/// Proleptic Gregorian days between `1899-12-30` and `1970-01-01`.
const EXCEL_1900_UNIX_OFFSET: i64 = 25_569;
/// Proleptic Gregorian days between `1904-01-01` and `1970-01-01`.
const EXCEL_1904_UNIX_OFFSET: i64 = 24_107;
const MAX_SERIAL_1900: i64 = 2_958_465;
const MAX_SERIAL_1904: i64 = 2_957_003;

#[inline(never)]
pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        // Coupon Schedule (6)
        "COUPDAYBS" => Some(fn_coupdaybs(session, args)),
        "COUPDAYS" => Some(fn_coupdays(session, args)),
        "COUPDAYSNC" => Some(fn_coupdaysnc(session, args)),
        "COUPNCD" => Some(fn_coupncd(session, args)),
        "COUPNUM" => Some(fn_coupnum(session, args)),
        "COUPPCD" => Some(fn_couppcd(session, args)),

        // Coupon Bonds & Accrued Interest (10)
        "ACCRINT" => Some(fn_accrint(session, args)),
        "ACCRINTM" => Some(fn_accrintm(session, args)),
        "PRICE" => Some(fn_price(session, args)),
        "YIELD" => Some(fn_yield(session, args)),
        "DURATION" => Some(fn_duration(session, args)),
        "MDURATION" => Some(fn_mduration(session, args)),
        "ODDFPRICE" => Some(fn_oddfprice(session, args)),
        "ODDFYIELD" => Some(fn_oddfyield(session, args)),
        "ODDLPRICE" => Some(fn_oddlprice(session, args)),
        "ODDLYIELD" => Some(fn_oddlyield(session, args)),

        // Discount / Maturity Securities & Treasury Bills (10)
        "DISC" => Some(fn_disc(session, args)),
        "INTRATE" => Some(fn_intrate(session, args)),
        "PRICEDISC" => Some(fn_pricedisc(session, args)),
        "PRICEMAT" => Some(fn_pricemat(session, args)),
        "RECEIVED" => Some(fn_received(session, args)),
        "YIELDDISC" => Some(fn_yielddisc(session, args)),
        "YIELDMAT" => Some(fn_yieldmat(session, args)),
        "TBILLEQ" => Some(fn_tbilleq(session, args)),
        "TBILLPRICE" => Some(fn_tbillprice(session, args)),
        "TBILLYIELD" => Some(fn_tbillyield(session, args)),

        // Depreciation & Straight-Principal Interest (4)
        "AMORDEGRC" => Some(fn_amordegrc(session, args)),
        "AMORLINC" => Some(fn_amorlinc(session, args)),
        "ISPMT" => Some(fn_ispmt(session, args)),
        "VDB" => Some(fn_vdb(session, args)),

        _ => None,
    }
}

// ============================================================================
// Pure-Rust Financial Calendar Arithmetic (1900 & 1904 Date Systems)
// ============================================================================

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
struct FinDay {
    serial: i64,
    year: i32,
    month: u32,
    day: u32,
}

impl PartialOrd for FinDay {
    fn partial_cmp(&self, other: &Self) -> Option<Ordering> {
        Some(self.cmp(other))
    }
}

impl Ord for FinDay {
    fn cmp(&self, other: &Self) -> Ordering {
        self.serial.cmp(&other.serial)
    }
}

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

#[inline]
const fn max_serial(date1904: bool) -> i64 {
    if date1904 {
        MAX_SERIAL_1904
    } else {
        MAX_SERIAL_1900
    }
}

/// Converts a calendar serial (allowing negative pre-epoch continuation for backwards coupon steps)
/// into a [`FinDay`].
fn unchecked_day_of(serial: i64, date1904: bool) -> Result<FinDay, CellError> {
    if serial > max_serial(date1904) || serial < -1_000_000 {
        return Err(CellError::Num);
    }
    let (year, month, day) = if !date1904 {
        if serial == 0 {
            (1899, 12, 31)
        } else if serial == 60 {
            (1900, 2, 29)
        } else if serial < 60 {
            civil_from_days((serial + 1) - EXCEL_1900_UNIX_OFFSET)
        } else {
            civil_from_days(serial - EXCEL_1900_UNIX_OFFSET)
        }
    } else {
        civil_from_days(serial - EXCEL_1904_UNIX_OFFSET)
    };
    Ok(FinDay {
        serial,
        year,
        month,
        day,
    })
}

fn day_of(serial: i64, date1904: bool) -> Result<FinDay, CellError> {
    if serial < 0 || serial > max_serial(date1904) {
        return Err(CellError::Num);
    }
    unchecked_day_of(serial, date1904)
}

fn unchecked_day_from_ymd(
    year: i32,
    month: u32,
    day: u32,
    date1904: bool,
) -> Result<FinDay, CellError> {
    if !(1..=12).contains(&month) || !(1..=9999).contains(&year) {
        return Err(CellError::Num);
    }
    if !date1904 && year == 1900 && month == 2 && day == 29 {
        return Ok(FinDay {
            serial: 60,
            year: 1900,
            month: 2,
            day: 29,
        });
    }
    let unix_days = days_from_civil(year, month, 1) + (day as i64) - 1;
    let serial = if !date1904 {
        let pg = unix_days + EXCEL_1900_UNIX_OFFSET;
        if pg >= 61 { pg } else { pg - 1 }
    } else {
        unix_days + EXCEL_1904_UNIX_OFFSET
    };
    unchecked_day_of(serial, date1904)
}

fn day_from_ymd(year: i32, month: u32, day: u32, date1904: bool) -> Result<FinDay, CellError> {
    let d = unchecked_day_from_ymd(year, month, day, date1904)?;
    if d.serial < 0 {
        return Err(CellError::Num);
    }
    Ok(d)
}

#[inline]
fn last_day_of_month(year: i32, month: u32) -> u32 {
    gregorian_days_in_month(year, month).unwrap_or(28)
}

/// Whether `d` is the last day of its month in the active Excel calendar system
/// (in 1900 mode, serial 60 `1900-02-29` is month-end while serial 59 `1900-02-28` is not).
fn is_last_day_of_month(d: FinDay, date1904: bool) -> bool {
    if !date1904 && d.year == 1900 && d.month == 2 {
        return d.day == 29;
    }
    d.day == last_day_of_month(d.year, d.month)
}

fn unchecked_add_months(
    d: FinDay,
    months: i32,
    return_last: bool,
    date1904: bool,
) -> Result<FinDay, CellError> {
    let total = (d.year as i64) * 12 + ((d.month as i64) - 1) + (months as i64);
    let year = i32::try_from(total.div_euclid(12)).map_err(|_| CellError::Num)?;
    let month = (total.rem_euclid(12) + 1) as u32;
    let last = last_day_of_month(year, month);
    let day = if return_last { last } else { d.day.min(last) };
    unchecked_day_from_ymd(year, month, day, date1904)
}

fn add_months(
    d: FinDay,
    months: i32,
    return_last: bool,
    date1904: bool,
) -> Result<FinDay, CellError> {
    let moved = unchecked_add_months(d, months, return_last, date1904)?;
    if moved.serial < 0 {
        return Err(CellError::Num);
    }
    Ok(moved)
}

#[inline]
fn actual_days(d1: FinDay, d2: FinDay) -> f64 {
    (d2.serial - d1.serial) as f64
}

#[inline]
fn is_last_feb(d: FinDay) -> bool {
    d.month == 2 && d.day == last_day_of_month(d.year, 2)
}

fn days_30_360_us(d1: FinDay, d2: FinDay, modify_both: bool) -> f64 {
    let mut sd = d1.day as i32;
    let sm = d1.month as i32;
    let sy = d1.year;
    let mut ed = d2.day as i32;
    let em = d2.month as i32;
    let ey = d2.year;

    if is_last_feb(d2) && (is_last_feb(d1) || modify_both) {
        ed = 30;
    }
    if ed == 31 && (sd >= 30 || modify_both) {
        ed = 30;
    }
    if sd == 31 || is_last_feb(d1) {
        sd = 30;
    }
    ((ey - sy) * 360 + (em - sm) * 30 + (ed - sd)) as f64
}

fn days_30_360_eu(d1: FinDay, d2: FinDay) -> f64 {
    let sd = (d1.day as i32).min(30);
    let ed = (d2.day as i32).min(30);
    ((d2.year - d1.year) * 360 + ((d2.month as i32) - (d1.month as i32)) * 30 + (ed - sd)) as f64
}

fn basis_days(d1: FinDay, d2: FinDay, basis: u32) -> f64 {
    match basis {
        0 => days_30_360_us(d1, d2, false),
        1..=3 => actual_days(d1, d2),
        4 => days_30_360_eu(d1, d2),
        _ => 0.0,
    }
}

fn days_between_acc(
    start: FinDay,
    end: FinDay,
    numerator: bool,
    basis: u32,
    date1904: bool,
) -> Result<f64, CellError> {
    match basis {
        0 => Ok(days_30_360_us(start, end, false)),
        4 => Ok(days_30_360_eu(start, end)),
        2 => {
            if numerator {
                Ok(actual_days(start, end))
            } else {
                Ok(days_30_360_us(start, end, false))
            }
        }
        3 => {
            if numerator {
                Ok(actual_days(start, end))
            } else {
                let sd = if start.month == 2 && start.day > 28 {
                    28
                } else {
                    start.day
                };
                let ed = if end.month == 2 && end.day > 28 {
                    28
                } else {
                    end.day
                };
                let s_day = day_from_ymd(start.year, start.month, sd, date1904)?;
                let e_day = day_from_ymd(end.year, end.month, ed, date1904)?;
                Ok(((end.year - start.year) * 365) as f64 + actual_days(s_day, e_day))
            }
        }
        _ => Ok(actual_days(start, end)),
    }
}

// ============================================================================
// Argument Coercion & Validation Helpers
// ============================================================================

#[inline]
fn arg_num(session: &mut EvalSession<'_>, arg: &EvalValue) -> Result<f64, CellError> {
    session.to_scalar(arg).to_number(session.date1904())
}

#[inline]
fn arg_num_no_bool(session: &mut EvalSession<'_>, arg: &EvalValue) -> Result<f64, CellError> {
    let sc = session.to_scalar(arg);
    if matches!(sc, EvalScalar::Bool(_)) {
        return Err(CellError::Value);
    }
    sc.to_number(session.date1904())
}

#[inline]
fn arg_date_no_bool(session: &mut EvalSession<'_>, arg: &EvalValue) -> Result<i64, CellError> {
    let v = arg_num_no_bool(session, arg)?;
    if v < 0.0 || v > (max_serial(session.date1904()) as f64) {
        return Err(CellError::Num);
    }
    Ok(v.floor() as i64)
}

#[inline]
fn arg_date_allow_bool(session: &mut EvalSession<'_>, arg: &EvalValue) -> Result<i64, CellError> {
    let v = arg_num(session, arg)?;
    if v < 0.0 || v > (max_serial(session.date1904()) as f64) {
        return Err(CellError::Num);
    }
    Ok(v.floor() as i64)
}

fn parse_freq(session: &mut EvalSession<'_>, arg: &EvalValue) -> Result<u32, CellError> {
    let v = arg_num_no_bool(session, arg)?.floor() as i64;
    match v {
        1 | 2 | 4 => Ok(v as u32),
        _ => Err(CellError::Num),
    }
}

fn parse_basis_opt(
    session: &mut EvalSession<'_>,
    arg: Option<&EvalValue>,
) -> Result<u32, CellError> {
    match arg {
        None | Some(EvalValue::Omitted) => Ok(0),
        Some(v) => {
            let b = arg_num_no_bool(session, v)?.floor() as i64;
            if (0..=4).contains(&b) {
                Ok(b as u32)
            } else {
                Err(CellError::Num)
            }
        }
    }
}

#[inline]
fn finite_or_num(val: f64) -> EvalValue {
    if val.is_finite() {
        EvalValue::Scalar(EvalScalar::from_f64(val))
    } else {
        EvalValue::error(CellError::Num)
    }
}

// ============================================================================
// Coupon Schedule Engine (`COUP*`)
// ============================================================================

fn find_pcd_ncd(
    settlement: i64,
    maturity: i64,
    frequency: u32,
    date1904: bool,
) -> Result<(i64, i64), CellError> {
    let months_per = (12 / frequency) as i32;
    let mat = day_of(maturity, date1904)?;
    let return_last = is_last_day_of_month(mat, date1904);

    let mut periods = 0i32;
    let mut front = mat;
    let mut trailing = mat;
    while front.serial > settlement {
        trailing = front;
        periods = periods.checked_add(1).ok_or(CellError::Num)?;
        let delta = months_per.checked_mul(periods).ok_or(CellError::Num)?;
        front = unchecked_add_months(mat, -delta, return_last, date1904)?;
    }
    Ok((front.serial, trailing.serial))
}

#[inline]
fn checked_pcd(pcd: i64) -> Result<i64, CellError> {
    if pcd < 0 {
        Err(CellError::Num)
    } else {
        Ok(pcd)
    }
}

fn coupon_count(
    settlement: i64,
    maturity: i64,
    frequency: u32,
    date1904: bool,
) -> Result<u32, CellError> {
    let months_per = (12 / frequency) as i32;
    let (pcd, ncd) = find_pcd_ncd(settlement, maturity, frequency, date1904)?;
    checked_pcd(pcd)?;
    let next = day_of(ncd, date1904)?;
    let mat = day_of(maturity, date1904)?;
    let diff = (mat.year * 12 + mat.month as i32) - (next.year * 12 + next.month as i32);
    if diff < 0 {
        return Err(CellError::Num);
    }
    Ok((diff / months_per) as u32 + 1)
}

fn coupon_days_e(
    settlement: i64,
    maturity: i64,
    frequency: u32,
    basis: u32,
    date1904: bool,
) -> Result<f64, CellError> {
    match basis {
        0 | 2 | 4 => Ok(360.0 / (frequency as f64)),
        1 => {
            let (pcd, ncd) = find_pcd_ncd(settlement, maturity, frequency, date1904)?;
            let prev = day_of(checked_pcd(pcd)?, date1904)?;
            let next = day_of(ncd, date1904)?;
            Ok(actual_days(prev, next))
        }
        3 => Ok(365.0 / (frequency as f64)),
        _ => Err(CellError::Num),
    }
}

fn coupdays_actual(
    settlement: i64,
    maturity: i64,
    frequency: u32,
    date1904: bool,
) -> Result<f64, CellError> {
    let months_per = (12 / frequency) as i32;
    let mut date = day_of(maturity, date1904)?;
    loop {
        let earlier = unchecked_add_months(date, -months_per, false, date1904)?;
        if earlier.serial <= settlement {
            break;
        }
        date = earlier;
    }
    let (prev, next) = find_pcd_ncd(settlement, date.serial, frequency, date1904)?;
    Ok((next - prev) as f64)
}

fn coupon_days_a(
    settlement: i64,
    maturity: i64,
    frequency: u32,
    basis: u32,
    date1904: bool,
) -> Result<f64, CellError> {
    let (pcd, _) = find_pcd_ncd(settlement, maturity, frequency, date1904)?;
    let prev = day_of(pcd.max(0), date1904)?;
    let set = day_of(settlement, date1904)?;
    Ok(basis_days(prev, set, basis))
}

fn parse_coupon_args(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<(i64, i64, u32, u32), CellError> {
    if !(3..=4).contains(&args.len()) {
        return Err(CellError::Value);
    }
    let settlement = arg_date_no_bool(session, &args[0])?;
    let maturity = arg_date_no_bool(session, &args[1])?;
    let frequency = parse_freq(session, &args[2])?;
    let basis = parse_basis_opt(session, args.get(3))?;
    if settlement >= maturity {
        return Err(CellError::Num);
    }
    Ok((settlement, maturity, frequency, basis))
}

fn fn_coupdaybs(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (set, mat, freq, basis) = match parse_coupon_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    match coupon_days_a(set, mat, freq, basis, session.date1904()) {
        Ok(v) => finite_or_num(v),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_coupdays(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (set, mat, freq, basis) = match parse_coupon_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let d1904 = session.date1904();
    let res = if basis == 1 {
        coupdays_actual(set, mat, freq, d1904)
    } else {
        coupon_days_e(set, mat, freq, basis, d1904)
    };
    match res {
        Ok(v) => finite_or_num(v),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_coupdaysnc(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (set, mat, freq, basis) = match parse_coupon_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let d1904 = session.date1904();
    let (pcd, ncd) = match find_pcd_ncd(set, mat, freq, d1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let set_d = match day_of(set, d1904) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    let next_d = match day_of(ncd, d1904) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    if basis == 0 {
        let prev_d = match day_of(pcd.max(0), d1904) {
            Ok(d) => d,
            Err(e) => return EvalValue::error(e),
        };
        let total = days_30_360_us(prev_d, next_d, true);
        let to_set = days_30_360_us(prev_d, set_d, false);
        return finite_or_num(total - to_set);
    }
    finite_or_num(basis_days(set_d, next_d, basis))
}

fn fn_coupncd(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (set, mat, freq, _) = match parse_coupon_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    match find_pcd_ncd(set, mat, freq, session.date1904()) {
        Ok((_, ncd)) => EvalValue::number(ncd as f64),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_coupnum(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (set, mat, freq, _) = match parse_coupon_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    match coupon_count(set, mat, freq, session.date1904()) {
        Ok(n) => EvalValue::number(n as f64),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_couppcd(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (set, mat, freq, _) = match parse_coupon_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    match find_pcd_ncd(set, mat, freq, session.date1904()) {
        Ok((pcd, _)) => EvalValue::number(pcd.max(0) as f64),
        Err(e) => EvalValue::error(e),
    }
}

// ============================================================================
// Standard Bond Pricing, Yield, Duration & Accrued Interest
// ============================================================================

struct BondTerms {
    settlement: i64,
    maturity: i64,
    rate: f64,
    redemption: f64,
    frequency: u32,
    basis: u32,
    date1904: bool,
}

fn compute_bond_price(terms: &BondTerms, yld: f64) -> Result<f64, CellError> {
    let n = coupon_count(terms.settlement, terms.maturity, terms.frequency, terms.date1904)? as f64;
    let e = coupon_days_e(
        terms.settlement,
        terms.maturity,
        terms.frequency,
        terms.basis,
        terms.date1904,
    )?;
    let a = coupon_days_a(
        terms.settlement,
        terms.maturity,
        terms.frequency,
        terms.basis,
        terms.date1904,
    )?;
    let dsc_over_e = (e - a) / e;
    let freq = terms.frequency as f64;
    let coupon = 100.0 * terms.rate / freq;
    let accrued = coupon * (a / e);

    if n == 1.0 {
        let denom = 1.0 + dsc_over_e * yld / freq;
        if denom == 0.0 {
            return Err(CellError::Div0);
        }
        return Ok((terms.redemption + coupon) / denom - accrued);
    }

    let v = 1.0 + yld / freq;
    if v <= 0.0 {
        return Err(CellError::Num);
    }
    let first_term = terms.redemption / v.powf(dsc_over_e + n - 1.0);
    let mut second_term = 0.0;
    for k in 1..=(n as u32) {
        let t = dsc_over_e + (k as f64) - 1.0;
        second_term += coupon / v.powf(t);
    }
    Ok(first_term + second_term - accrued)
}

fn solve_yield<F>(target_price: f64, initial_rate: f64, price_fn: F) -> Result<f64, CellError>
where
    F: Fn(f64) -> Option<f64>,
{
    let obj = |y: f64| price_fn(y).map(|p| p - target_price);
    let h = 1e-6;
    let tol = 1e-10;

    let mut y = initial_rate.max(0.0);
    for _ in 0..100 {
        let fv = match obj(y) {
            Some(v) if v.is_finite() => v,
            _ => break,
        };
        if fv.abs() < 1e-12 {
            return Ok(y);
        }
        let fp = match (obj(y + h), obj(y - h)) {
            (Some(a), Some(b)) => (a - b) / (2.0 * h),
            _ => break,
        };
        if !fp.is_finite() || fp.abs() < 1e-15 {
            break;
        }
        let yn = y - fv / fp;
        if yn <= -1.0 || !yn.is_finite() {
            break;
        }
        if (yn - y).abs() < tol {
            return Ok(yn);
        }
        y = yn;
    }

    let (x1, x2) = (-0.9999_f64, 100.0_f64);
    let f1 = obj(x1).ok_or(CellError::Num)?;
    let f2 = obj(x2).ok_or(CellError::Num)?;
    if f1 * f2 > 0.0 {
        return Err(CellError::Num);
    }
    let (mut lo, mut hi) = if f1 < 0.0 { (x1, x2) } else { (x2, x1) };
    for _ in 0..200 {
        let mid = 0.5 * (lo + hi);
        let fm = obj(mid).ok_or(CellError::Num)?;
        if fm.abs() < 1e-11 || (hi - lo).abs() < 1e-13 {
            return Ok(mid);
        }
        let f_lo = obj(lo).ok_or(CellError::Num)?;
        if f_lo * fm < 0.0 {
            hi = mid;
        } else {
            lo = mid;
        }
    }
    Err(CellError::Num)
}

fn fn_price(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(6..=7).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let settlement = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let maturity = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let rate = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let yld = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let redemption = match arg_num_no_bool(session, &args[4]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let frequency = match parse_freq(session, &args[5]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let basis = match parse_basis_opt(session, args.get(6)) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if rate < 0.0 || yld < 0.0 || redemption <= 0.0 || settlement >= maturity {
        return EvalValue::error(CellError::Num);
    }
    let terms = BondTerms {
        settlement,
        maturity,
        rate,
        redemption,
        frequency,
        basis,
        date1904: session.date1904(),
    };
    match compute_bond_price(&terms, yld) {
        Ok(p) => finite_or_num(p),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_yield(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(6..=7).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let settlement = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let maturity = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let rate = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let pr = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let redemption = match arg_num_no_bool(session, &args[4]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let frequency = match parse_freq(session, &args[5]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let basis = match parse_basis_opt(session, args.get(6)) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if rate < 0.0 || pr <= 0.0 || redemption <= 0.0 || settlement >= maturity {
        return EvalValue::error(CellError::Num);
    }
    let terms = BondTerms {
        settlement,
        maturity,
        rate,
        redemption,
        frequency,
        basis,
        date1904: session.date1904(),
    };
    match solve_yield(pr, rate, |y| compute_bond_price(&terms, y).ok()) {
        Ok(y) => finite_or_num(y),
        Err(e) => EvalValue::error(e),
    }
}

fn compute_macaulay_duration(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<(f64, f64, u32), CellError> {
    if !(5..=6).contains(&args.len()) {
        return Err(CellError::Value);
    }
    let settlement = arg_date_no_bool(session, &args[0])?;
    let maturity = arg_date_no_bool(session, &args[1])?;
    let rate = arg_num_no_bool(session, &args[2])?;
    let yld = arg_num_no_bool(session, &args[3])?;
    let frequency = parse_freq(session, &args[4])?;
    let basis = parse_basis_opt(session, args.get(5))?;
    if rate < 0.0 || yld < 0.0 || settlement >= maturity {
        return Err(CellError::Num);
    }
    let d1904 = session.date1904();
    let n = coupon_count(settlement, maturity, frequency, d1904)? as f64;
    let e = coupon_days_e(settlement, maturity, frequency, basis, d1904)?;
    let a = coupon_days_a(settlement, maturity, frequency, basis, d1904)?;
    let dsc_over_e = (e - a) / e;

    let freq = frequency as f64;
    let redemption = 100.0;
    let coupon = redemption * rate / freq;
    let v = 1.0 + yld / freq;

    let mut num = 0.0;
    let mut den = 0.0;
    for k in 1..=(n as u32) {
        let t = dsc_over_e + (k as f64) - 1.0;
        let pv = coupon / v.powf(t);
        num += t * pv;
        den += pv;
    }
    let t_final = dsc_over_e + n - 1.0;
    let pv_red = redemption / v.powf(t_final);
    num += t_final * pv_red;
    den += pv_red;
    if den == 0.0 {
        return Err(CellError::Div0);
    }
    Ok((num / den / freq, yld, frequency))
}

fn fn_duration(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    match compute_macaulay_duration(session, args) {
        Ok((dur, _, _)) => finite_or_num(dur),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_mduration(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    match compute_macaulay_duration(session, args) {
        Ok((dur, yld, freq)) => finite_or_num(dur / (1.0 + yld / (freq as f64))),
        Err(e) => EvalValue::error(e),
    }
}

// ============================================================================
// Odd-First & Odd-Last Coupon Bonds (`ODDF*`, `ODDL*`)
// ============================================================================

struct OddFirstTerms {
    settlement: i64,
    maturity: i64,
    issue: i64,
    first_coupon: i64,
    rate: f64,
    redemption: f64,
    frequency: u32,
    basis: u32,
    date1904: bool,
}

struct OddLastTerms {
    settlement: i64,
    maturity: i64,
    last_interest: i64,
    rate: f64,
    redemption: f64,
    frequency: u32,
    basis: u32,
    date1904: bool,
}

fn coup_number_odd(
    mat: i64,
    settl: i64,
    num_months: i32,
    is_whole_number: bool,
    date1904: bool,
) -> Result<f64, CellError> {
    let mat_d = day_of(mat, date1904)?;
    let settl_d = day_of(settl, date1904)?;

    let coupons_temp = if is_whole_number { 0.0 } else { 1.0 };
    let eom_mat = is_last_day_of_month(mat_d, date1904);
    let eom = if !eom_mat
        && mat_d.month != 2
        && mat_d.day > 28
        && mat_d.day < last_day_of_month(mat_d.year, mat_d.month)
    {
        is_last_day_of_month(settl_d, date1904)
    } else {
        eom_mat
    };

    let start_date = add_months(settl_d, 0, eom, date1904)?;
    let mut coupons = if settl_d < start_date {
        coupons_temp + 1.0
    } else {
        coupons_temp
    };
    let mut front = add_months(start_date, num_months, eom, date1904)?;
    while front < mat_d {
        coupons += 1.0;
        front = add_months(front, num_months, eom, date1904)?;
    }
    Ok(coupons)
}

fn compute_oddfprice(t: &OddFirstTerms, yld: f64) -> Result<f64, CellError> {
    let m = t.frequency as f64;
    let num_months = (12 / t.frequency) as i32;
    let d1904 = t.date1904;

    let settl_d = day_of(t.settlement, d1904)?;
    let issue_d = day_of(t.issue, d1904)?;
    let first_d = day_of(t.first_coupon, d1904)?;

    let e = coupon_days_e(t.settlement, t.first_coupon, t.frequency, t.basis, d1904)?;
    let dfc = basis_days(issue_d, first_d, t.basis).max(0.0);
    let x = yld / m + 1.0;
    if x <= 0.0 {
        return Err(CellError::Num);
    }

    if dfc < e {
        let n = coupon_count(t.settlement, t.maturity, t.frequency, d1904)? as f64;
        let dsc = basis_days(settl_d, first_d, t.basis).max(0.0);
        let a = basis_days(issue_d, settl_d, t.basis).max(0.0);
        let y = dsc / e;

        let term1 = t.redemption / x.powf(n - 1.0 + y);
        let term2 = 100.0 * t.rate / m * dfc / e / x.powf(y);
        let mut term3 = 0.0;
        for idx in 2..=(n as i64) {
            term3 += 100.0 * t.rate / m / x.powf((idx as f64) - 1.0 + y);
        }
        let term4 = (a / e) * (t.rate / m) * 100.0;
        Ok(term1 + term2 + term3 - term4)
    } else {
        let nc = coupon_count(t.issue, t.first_coupon, t.frequency, d1904)? as i64;
        let mut late_c = first_d;
        let mut dcnl = 0.0f64;
        let mut anl = 0.0f64;
        for idx in (1..=nc).rev() {
            let early_c = add_months(late_c, -num_months, false, d1904)?;
            let nl = if t.basis == 1 {
                basis_days(early_c, late_c, t.basis).max(0.0)
            } else {
                e
            };
            let dci = if idx > 1 {
                nl
            } else {
                basis_days(issue_d, late_c, t.basis).max(0.0)
            };
            let start_d = issue_d.max(early_c);
            let end_d = settl_d.min(late_c);
            let a = basis_days(start_d, end_d, t.basis).max(0.0);
            late_c = early_c;
            dcnl += dci / nl;
            anl += a / nl;
        }

        let dsc = if t.basis == 2 || t.basis == 3 {
            let (_, ncd) = find_pcd_ncd(t.settlement, t.first_coupon, t.frequency, d1904)?;
            let ncd_d = day_of(ncd, d1904)?;
            basis_days(settl_d, ncd_d, t.basis).max(0.0)
        } else {
            let (pcd, _) = find_pcd_ncd(t.settlement, t.first_coupon, t.frequency, d1904)?;
            let pcd_d = day_of(checked_pcd(pcd)?, d1904)?;
            e - basis_days(pcd_d, settl_d, t.basis)
        };

        let nq = coup_number_odd(t.first_coupon, t.settlement, num_months, true, d1904)?;
        let n = coupon_count(t.first_coupon, t.maturity, t.frequency, d1904)? as f64;
        let y = dsc / e;

        let term1 = t.redemption / x.powf(y + nq + n);
        let term2 = 100.0 * t.rate / m * dcnl / x.powf(nq + y);
        let mut term3 = 0.0;
        for idx in 1..=(n as i64) {
            term3 += 100.0 * t.rate / m / x.powf((idx as f64) + nq + y);
        }
        let term4 = 100.0 * t.rate / m * anl;
        Ok(term1 + term2 + term3 - term4)
    }
}

fn validate_first_coupon(
    first_coupon: i64,
    maturity: i64,
    frequency: u32,
    date1904: bool,
) -> Result<(), CellError> {
    let (pcd, _) = find_pcd_ncd(first_coupon, maturity, frequency, date1904)?;
    if pcd == first_coupon {
        Ok(())
    } else {
        Err(CellError::Num)
    }
}

fn parse_oddf_terms(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<(OddFirstTerms, f64), CellError> {
    if !(8..=9).contains(&args.len()) {
        return Err(CellError::Value);
    }
    let settlement = arg_date_no_bool(session, &args[0])?;
    let maturity = arg_date_no_bool(session, &args[1])?;
    let issue = arg_date_no_bool(session, &args[2])?;
    let first_coupon = arg_date_no_bool(session, &args[3])?;
    let rate = arg_num_no_bool(session, &args[4])?;
    let yld_or_pr = arg_num_no_bool(session, &args[5])?;
    let redemption = arg_num_no_bool(session, &args[6])?;
    let frequency = parse_freq(session, &args[7])?;
    let basis = parse_basis_opt(session, args.get(8))?;
    let date1904 = session.date1904();

    if issue >= first_coupon || first_coupon > maturity || settlement >= maturity {
        return Err(CellError::Num);
    }
    validate_first_coupon(first_coupon, maturity, frequency, date1904)?;
    if rate < 0.0 || redemption <= 0.0 {
        return Err(CellError::Num);
    }
    Ok((
        OddFirstTerms {
            settlement,
            maturity,
            issue,
            first_coupon,
            rate,
            redemption,
            frequency,
            basis,
            date1904,
        },
        yld_or_pr,
    ))
}

fn fn_oddfprice(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (terms, yld) = match parse_oddf_terms(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if yld < 0.0 {
        return EvalValue::error(CellError::Num);
    }
    match compute_oddfprice(&terms, yld) {
        Ok(p) => finite_or_num(p),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_oddfyield(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (terms, pr) = match parse_oddf_terms(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if pr <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    match solve_yield(pr, terms.rate, |y| compute_oddfprice(&terms, y).ok()) {
        Ok(y) => finite_or_num(y),
        Err(e) => EvalValue::error(e),
    }
}

fn odd_last_eval(t: &OddLastTerms, pr_or_yld: f64, is_price: bool) -> Result<f64, CellError> {
    let m = t.frequency as f64;
    let num_months = (12 / t.frequency) as i32;
    let d1904 = t.date1904;

    let settl_d = day_of(t.settlement, d1904)?;
    let mat_d = day_of(t.maturity, d1904)?;
    let last_d = day_of(t.last_interest, d1904)?;
    let nc = coupon_count(t.last_interest, t.maturity, t.frequency, d1904)? as i64;

    let days_with_hack = |a: FinDay, b: FinDay| -> f64 {
        if t.basis == 0 {
            days_30_360_us(a, b, true).max(0.0)
        } else {
            basis_days(a, b, t.basis).max(0.0)
        }
    };

    let mut early_c = last_d;
    let mut dcnl = 0.0f64;
    let mut anl = 0.0f64;
    let mut dscnl = 0.0f64;
    for idx in 1..=nc {
        let late_c = add_months(early_c, num_months, false, d1904)?;
        let nl = days_with_hack(early_c, late_c);
        let dci = if idx < nc {
            nl
        } else {
            days_with_hack(early_c, mat_d)
        };
        let a = if late_c < settl_d {
            dci
        } else if early_c < settl_d {
            basis_days(early_c, settl_d, t.basis).max(0.0)
        } else {
            0.0
        };
        let start_d = settl_d.max(early_c);
        let end_d = mat_d.min(late_c);
        let dsc = basis_days(start_d, end_d, t.basis).max(0.0);
        early_c = late_c;
        dcnl += dci / nl;
        anl += a / nl;
        dscnl += dsc / nl;
    }

    let x = 100.0 * t.rate / m;
    let term1 = dcnl * x + t.redemption;
    if is_price {
        let term2 = dscnl * pr_or_yld / m + 1.0;
        let term3 = anl * x;
        Ok(term1 / term2 - term3)
    } else {
        let term2 = anl * x + pr_or_yld;
        if term2 == 0.0 || dscnl == 0.0 {
            return Err(CellError::Div0);
        }
        Ok((term1 - term2) / term2 * (m / dscnl))
    }
}

fn parse_oddl_terms(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<(OddLastTerms, f64), CellError> {
    if !(7..=8).contains(&args.len()) {
        return Err(CellError::Value);
    }
    let settlement = arg_date_no_bool(session, &args[0])?;
    let maturity = arg_date_no_bool(session, &args[1])?;
    let last_interest = arg_date_no_bool(session, &args[2])?;
    let rate = arg_num_no_bool(session, &args[3])?;
    let yld_or_pr = arg_num_no_bool(session, &args[4])?;
    let redemption = arg_num_no_bool(session, &args[5])?;
    let frequency = parse_freq(session, &args[6])?;
    let basis = parse_basis_opt(session, args.get(7))?;

    if last_interest >= maturity || settlement >= maturity || rate < 0.0 || redemption <= 0.0 {
        return Err(CellError::Num);
    }
    Ok((
        OddLastTerms {
            settlement,
            maturity,
            last_interest,
            rate,
            redemption,
            frequency,
            basis,
            date1904: session.date1904(),
        },
        yld_or_pr,
    ))
}

fn fn_oddlprice(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (terms, yld) = match parse_oddl_terms(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if yld < 0.0 {
        return EvalValue::error(CellError::Num);
    }
    match odd_last_eval(&terms, yld, true) {
        Ok(p) => finite_or_num(p),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_oddlyield(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (terms, pr) = match parse_oddl_terms(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if pr <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    match odd_last_eval(&terms, pr, false) {
        Ok(y) => finite_or_num(y),
        Err(e) => EvalValue::error(e),
    }
}

// ============================================================================
// Accrued Interest (`ACCRINT`, `ACCRINTM`)
// ============================================================================

fn acc_find_pcd_ncd(
    start: FinDay,
    end: FinDay,
    num_months: i32,
    return_last: bool,
    date1904: bool,
) -> Result<(FinDay, FinDay), CellError> {
    let mut front = start;
    let mut trailing = end;
    loop {
        let stop = if num_months > 0 {
            front >= end
        } else {
            front <= end
        };
        if stop {
            return Ok((front, trailing));
        }
        trailing = front;
        front = add_months(front, num_months, return_last, date1904)?;
    }
}

fn acc_coup_days(
    settl: FinDay,
    mat: FinDay,
    freq: u32,
    basis: u32,
    date1904: bool,
) -> Result<f64, CellError> {
    match basis {
        0 | 2 | 4 => Ok(360.0 / (freq as f64)),
        3 => Ok(365.0 / (freq as f64)),
        _ => {
            let num_months = -((12 / freq) as i32);
            let (pcd, ncd) = acc_find_pcd_ncd(
                mat,
                settl,
                num_months,
                is_last_day_of_month(mat, date1904),
                date1904,
            )?;
            Ok(actual_days(pcd, ncd))
        }
    }
}

fn fn_accrint(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(6..=8).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let d1904 = session.date1904();
    let issue_s = match arg_date_allow_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let first_s = match arg_date_allow_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let settl_s = match arg_date_allow_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let rate = match arg_num(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let par = match arg_num(session, &args[4]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let freq_i = match arg_num(session, &args[5]) {
        Ok(v) => v.floor() as i64,
        Err(e) => return EvalValue::error(e),
    };
    let freq = match freq_i {
        1 | 2 | 4 => freq_i as u32,
        _ => return EvalValue::error(CellError::Num),
    };
    let basis = match args.get(6) {
        None | Some(EvalValue::Omitted) => 0u32,
        Some(v) => match arg_num(session, v) {
            Ok(f) if (0..=4).contains(&(f.floor() as i64)) => f.floor() as u32,
            Ok(_) => return EvalValue::error(CellError::Num),
            Err(e) => return EvalValue::error(e),
        },
    };
    let calc_method = match args.get(7) {
        None | Some(EvalValue::Omitted) => true,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };

    if rate <= 0.0 || par <= 0.0 || issue_s >= settl_s {
        return EvalValue::error(CellError::Num);
    }
    let (issue, first_int, settlement) = match (
        day_of(issue_s, d1904),
        day_of(first_s, d1904),
        day_of(settl_s, d1904),
    ) {
        (Ok(i), Ok(f), Ok(s)) => (i, f, s),
        _ => return EvalValue::error(CellError::Num),
    };

    let num_months = (12 / freq) as i32;
    let freq_f = freq as f64;
    let eom = is_last_day_of_month(first_int, d1904);
    let calc = if calc_method { 1.0 } else { 0.0 };

    let reg_pcd = match add_months(first_int, -num_months, eom, d1904) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    let pcd = if settlement > first_int && calc_method {
        match acc_find_pcd_ncd(first_int, settlement, num_months, eom, d1904) {
            Ok((_, trailing)) => trailing,
            Err(e) => return EvalValue::error(e),
        }
    } else {
        reg_pcd
    };

    let first_date = if issue > pcd { issue } else { pcd };
    let days0 = match days_between_acc(first_date, settlement, true, basis, d1904) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    let coup_days0 = match acc_coup_days(reg_pcd, first_int, freq, basis, d1904) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    let mut acc = days0 / coup_days0;

    let mut front = pcd;
    while front > issue {
        let period_end = front;
        front = match add_months(front, -num_months, eom, d1904) {
            Ok(d) => d,
            Err(e) => return EvalValue::error(e),
        };
        let period_start = front;
        if issue <= period_start {
            acc += calc;
        } else {
            let num = if basis == 0 {
                days_30_360_us(issue, period_end, false)
            } else {
                match days_between_acc(issue, period_end, true, basis, d1904) {
                    Ok(d) => d,
                    Err(e) => return EvalValue::error(e),
                }
            };
            let den = if basis == 0 {
                days_30_360_us(period_start, period_end, true)
            } else if basis == 2 {
                360.0 / freq_f
            } else if basis == 3 {
                365.0 / freq_f
            } else {
                match days_between_acc(period_start, period_end, false, basis, d1904) {
                    Ok(d) => d,
                    Err(e) => return EvalValue::error(e),
                }
            };
            acc += num / den;
        }
    }
    finite_or_num(par * rate / freq_f * acc)
}

fn fn_accrintm(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(3..=5).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let issue = match arg_date_allow_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let settlement = match arg_date_allow_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let rate = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let par = match args.get(3) {
        None | Some(EvalValue::Omitted) => 1000.0,
        Some(v) => match arg_num(session, v) {
            Ok(p) => p,
            Err(e) => return EvalValue::error(e),
        },
    };
    let basis = match args.get(4) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match arg_num(session, v) {
            Ok(b) => b.trunc() as i64,
            Err(e) => return EvalValue::error(e),
        },
    };
    if rate <= 0.0 || par <= 0.0 || issue >= settlement {
        return EvalValue::error(CellError::Num);
    }
    match yearfrac_fraction(issue as f64, settlement as f64, basis, session.date1904()) {
        Ok(yf) => finite_or_num(par * rate * yf),
        Err(e) => EvalValue::error(e),
    }
}

// ============================================================================
// Discount / Maturity Securities & Treasury Bills (10 functions)
// ============================================================================

fn mat_factors(
    issue: i64,
    settlement: i64,
    maturity: i64,
    basis: u32,
    date1904: bool,
) -> Result<(f64, f64, f64), CellError> {
    let a = yearfrac_fraction(issue as f64, settlement as f64, basis as i64, date1904)?;
    let dim = if basis == 1 {
        let a_days = (settlement - issue) as f64;
        if a_days == 0.0 {
            return Err(CellError::Div0);
        }
        ((maturity - issue) as f64) * a / a_days
    } else {
        yearfrac_fraction(issue as f64, maturity as f64, basis as i64, date1904)?
    };
    Ok((a, dim, dim - a))
}

fn fn_disc(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(4..=5).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let pr = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let red = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let basis = match parse_basis_opt(session, args.get(4)) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if pr <= 0.0 || red <= 0.0 || set >= mat {
        return EvalValue::error(CellError::Num);
    }
    let yf = match yearfrac_fraction(set as f64, mat as f64, basis as i64, session.date1904()) {
        Ok(f) if f != 0.0 => f,
        Ok(_) => return EvalValue::error(CellError::Div0),
        Err(e) => return EvalValue::error(e),
    };
    finite_or_num((1.0 - pr / red) / yf)
}

fn fn_intrate(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(4..=5).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let inv = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let red = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let basis = match parse_basis_opt(session, args.get(4)) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if inv <= 0.0 || red <= 0.0 || set >= mat {
        return EvalValue::error(CellError::Num);
    }
    let yf = match yearfrac_fraction(set as f64, mat as f64, basis as i64, session.date1904()) {
        Ok(f) if f != 0.0 => f,
        Ok(_) => return EvalValue::error(CellError::Div0),
        Err(e) => return EvalValue::error(e),
    };
    finite_or_num((red / inv - 1.0) / yf)
}

fn fn_pricedisc(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(4..=5).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let disc = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let red = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let basis = match parse_basis_opt(session, args.get(4)) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if disc <= 0.0 || red <= 0.0 || set >= mat {
        return EvalValue::error(CellError::Num);
    }
    let yf = match yearfrac_fraction(set as f64, mat as f64, basis as i64, session.date1904()) {
        Ok(f) => f,
        Err(e) => return EvalValue::error(e),
    };
    finite_or_num(red * (1.0 - disc * yf))
}

fn fn_pricemat(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(5..=6).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let issue = match arg_date_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let rate = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let yld = match arg_num_no_bool(session, &args[4]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let basis = match parse_basis_opt(session, args.get(5)) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if rate < 0.0 || yld < 0.0 || set >= mat || issue >= set {
        return EvalValue::error(CellError::Num);
    }
    let (a, dim, dsm) = match mat_factors(issue, set, mat, basis, session.date1904()) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let denom = 1.0 + yld * dsm;
    if denom == 0.0 {
        return EvalValue::error(CellError::Div0);
    }
    finite_or_num(100.0 * ((1.0 + rate * dim) / denom - rate * a))
}

fn fn_received(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(4..=5).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let inv = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let disc = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let basis = match parse_basis_opt(session, args.get(4)) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if inv <= 0.0 || disc <= 0.0 || set >= mat {
        return EvalValue::error(CellError::Num);
    }
    let yf = match yearfrac_fraction(set as f64, mat as f64, basis as i64, session.date1904()) {
        Ok(f) => f,
        Err(e) => return EvalValue::error(e),
    };
    let denom = 1.0 - disc * yf;
    if denom <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(inv / denom)
}

fn fn_yielddisc(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(4..=5).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let pr = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let red = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let basis = match parse_basis_opt(session, args.get(4)) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if pr <= 0.0 || red <= 0.0 || set >= mat {
        return EvalValue::error(CellError::Num);
    }
    let yf = match yearfrac_fraction(set as f64, mat as f64, basis as i64, session.date1904()) {
        Ok(f) if f != 0.0 => f,
        Ok(_) => return EvalValue::error(CellError::Div0),
        Err(e) => return EvalValue::error(e),
    };
    finite_or_num((red / pr - 1.0) / yf)
}

fn fn_yieldmat(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(5..=6).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let issue = match arg_date_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let rate = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let pr = match arg_num_no_bool(session, &args[4]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let basis = match parse_basis_opt(session, args.get(5)) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if pr <= 0.0 || rate < 0.0 || set >= mat || issue >= set {
        return EvalValue::error(CellError::Num);
    }
    let (a, dim, dsm) = match mat_factors(issue, set, mat, basis, session.date1904()) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let denom = pr / 100.0 + rate * a;
    if denom == 0.0 || dsm == 0.0 {
        return EvalValue::error(CellError::Div0);
    }
    finite_or_num(((1.0 + rate * dim) / denom - 1.0) / dsm)
}

fn is_within_one_year(start: i64, end: i64, date1904: bool) -> Result<bool, CellError> {
    let s = day_of(start, date1904)?;
    let e = day_of(end, date1904)?;
    if end - start < 365 {
        return Ok(true);
    }
    if e.year == s.year {
        return Ok(true);
    }
    if e.year != s.year + 1 {
        return Ok(false);
    }
    Ok((e.month, e.day) <= (s.month, s.day))
}

fn fn_tbilleq(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let disc = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if set >= mat || disc <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    match is_within_one_year(set, mat, session.date1904()) {
        Ok(true) => {}
        _ => return EvalValue::error(CellError::Num),
    }
    let dm = (mat - set) as f64;
    let res = if dm < 183.0 {
        let den = 360.0 - disc * dm;
        if den == 0.0 {
            return EvalValue::error(CellError::Div0);
        }
        365.0 * disc / den
    } else {
        let year = if dm == 366.0 { 366.0 } else { 365.0 };
        let d_extra = dm - 0.5 * year;
        let alpha = 1.0 - dm * disc / 360.0;
        let beta = 0.5 + d_extra / year;
        let a = d_extra * alpha / (2.0 * year);
        let b = alpha * beta;
        let c = alpha - 1.0;
        let discr = b * b - 4.0 * a * c;
        if discr < 0.0 || a == 0.0 {
            return EvalValue::error(CellError::Num);
        }
        (-b + discr.sqrt()) / (2.0 * a)
    };
    finite_or_num(res)
}

fn fn_tbillprice(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let disc = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if set >= mat || disc <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    match is_within_one_year(set, mat, session.date1904()) {
        Ok(true) => {}
        _ => return EvalValue::error(CellError::Num),
    }
    let price = 100.0 * (1.0 - disc * ((mat - set) as f64) / 360.0);
    if price < 0.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(price)
}

fn fn_tbillyield(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let set = match arg_date_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mat = match arg_date_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let pr = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if set >= mat || pr <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    match is_within_one_year(set, mat, session.date1904()) {
        Ok(true) => {}
        _ => return EvalValue::error(CellError::Num),
    }
    finite_or_num((100.0 - pr) * 360.0 / (pr * ((mat - set) as f64)))
}

// ============================================================================
// Depreciation & Interest (`ISPMT`, `VDB`, `AMORLINC`, `AMORDEGRC`)
// ============================================================================

fn fn_ispmt(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let rate = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let per = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let nper = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let pv = match arg_num(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if nper == 0.0 {
        return EvalValue::error(CellError::Div0);
    }
    finite_or_num(pv * rate * (per / nper - 1.0))
}

fn vdb_total_depr(
    cost: f64,
    salvage: f64,
    life: f64,
    period: f64,
    factor: f64,
    straight_line: bool,
) -> f64 {
    let frac = period - period.trunc();
    let int_period = period.trunc() as i64;
    let int_life = life.trunc() as i64;

    let ddb_f = |tot: f64| ((cost - tot) * (factor / life)).min(cost - salvage - tot);
    let sln_f = |tot: f64, p: f64| (cost - tot - salvage) / (life - p);

    let mut tot = 0.0f64;
    let mut per = 0.0f64;
    let max_steps = int_period.max(0).saturating_add(2);
    for _ in 0..max_steps {
        let ddb = ddb_f(tot);
        let sln = sln_f(tot, per);
        let depr = if straight_line && ddb < sln { sln } else { ddb };
        let new_tot = tot + depr;
        if int_period == 0 {
            return new_tot * frac;
        }
        if (per.trunc() as i64) == int_period - 1 {
            let ddb_next = ddb_f(new_tot);
            let sln_next = sln_f(new_tot, per + 1.0);
            let depr_next = if straight_line && ddb_next < sln_next {
                if int_period == int_life {
                    0.0
                } else {
                    sln_next
                }
            } else {
                ddb_next
            };
            return new_tot + depr_next * frac;
        }
        tot = new_tot;
        per += 1.0;
    }
    tot
}

fn fn_vdb(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(5..=7).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let cost = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let salvage = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let life = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let start_p = match arg_num(session, &args[3]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let end_p = match arg_num(session, &args[4]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let factor = match args.get(5) {
        None | Some(EvalValue::Omitted) => 2.0,
        Some(v) => match arg_num(session, v) {
            Ok(f) => f,
            Err(e) => return EvalValue::error(e),
        },
    };
    let no_switch = match args.get(6) {
        None | Some(EvalValue::Omitted) => false,
        Some(v) => match session.to_scalar(v).to_bool() {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };
    if cost < 0.0
        || salvage < 0.0
        || life <= 0.0
        || life > 100_000.0
        || factor <= 0.0
        || start_p < 0.0
        || start_p > life
        || end_p > life
        || start_p > end_p
        || end_p <= 0.0
    {
        return EvalValue::error(CellError::Num);
    }
    if !no_switch && life == start_p && start_p == end_p {
        return EvalValue::error(CellError::Num);
    }
    let sl = !no_switch;
    let res = vdb_total_depr(cost, salvage, life, end_p, factor, sl)
        - vdb_total_depr(cost, salvage, life, start_p, factor, sl);
    finite_or_num(res)
}

struct AmorTerms {
    cost: f64,
    purchased: FinDay,
    first_period: FinDay,
    salvage: f64,
    period: f64,
    rate: f64,
    basis: u32,
    date1904: bool,
}

fn parse_amor_terms(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<AmorTerms, CellError> {
    if !(6..=7).contains(&args.len()) {
        return Err(CellError::Value);
    }
    let d1904 = session.date1904();
    let cost = arg_num(session, &args[0])?;
    let purch_s = arg_date_allow_bool(session, &args[1])?;
    let first_s = arg_date_allow_bool(session, &args[2])?;
    let salvage = arg_num(session, &args[3])?;
    let period = arg_num(session, &args[4])?;
    let rate = arg_num(session, &args[5])?;
    let basis = parse_basis_opt(session, args.get(6))?;

    if cost < 0.0
        || salvage < 0.0
        || salvage > cost
        || period < 0.0
        || rate <= 0.0
        || purch_s >= first_s
        || basis == 2
    {
        return Err(CellError::Num);
    }
    Ok(AmorTerms {
        cost,
        purchased: day_of(purch_s, d1904)?,
        first_period: day_of(first_s, d1904)?,
        salvage,
        period,
        rate,
        basis,
        date1904: d1904,
    })
}

fn amor_days_in_year(d: FinDay, basis: u32) -> f64 {
    match basis {
        1 => {
            if is_gregorian_leap_year(d.year) {
                366.0
            } else {
                365.0
            }
        }
        3 => 365.0,
        _ => 360.0,
    }
}

fn amor_fix_feb29(d: FinDay, basis: u32, date1904: bool) -> Result<FinDay, CellError> {
    if (basis == 1 || basis == 3)
        && is_gregorian_leap_year(d.year)
        && d.month == 2
        && d.day >= 28
    {
        day_from_ymd(d.year, 2, 28, date1904)
    } else {
        Ok(d)
    }
}

fn amor_first_depr(t: &AmorTerms, eff_rate: f64, ass_life: f64) -> Result<(f64, f64), CellError> {
    let diy = amor_days_in_year(t.purchased, t.basis);
    let dp = amor_fix_feb29(t.purchased, t.basis, t.date1904)?;
    let fp = amor_fix_feb29(t.first_period, t.basis, t.date1904)?;
    let len = days_between_acc(dp, fp, true, t.basis, t.date1904)?;
    let tmp = (len / diy) * eff_rate * t.cost;
    let first = if tmp == 0.0 { t.cost * eff_rate } else { tmp };
    let life = if tmp == 0.0 { ass_life } else { ass_life + 1.0 };
    let avail = t.cost - t.salvage;
    Ok((first.min(avail), life))
}

fn fn_amorlinc(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let t = match parse_amor_terms(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let ass_life = (1.0 / t.rate).ceil();
    let period_int = t.period.floor();
    if t.cost == t.salvage || period_int > ass_life {
        return EvalValue::number(0.0);
    }
    let (first_depr, _) = match amor_first_depr(&t, t.rate, ass_life) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if period_int == 0.0 {
        return finite_or_num(first_depr);
    }
    // Closed-form O(1) linear depreciation after period 0 (truncates fractional period like Excel).
    let step = t.rate * t.cost;
    let avail = (t.cost - t.salvage - first_depr).max(0.0);
    let prior_used = (period_int - 1.0).max(0.0) * step;
    let remaining = (avail - prior_used).max(0.0);
    finite_or_num(step.min(remaining))
}

fn amor_round(x: f64) -> f64 {
    ((x * 1e13).round() / 1e13).round()
}

fn fn_amordegrc(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    const MAX_AMORDEGRC_STEPS: u64 = 100_000;
    let t = match parse_amor_terms(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let exact_life = 1.0 / t.rate;
    if (0.0..=3.0).contains(&exact_life) || (4.0..5.0).contains(&exact_life) {
        return EvalValue::error(CellError::Num);
    }
    let ass_life = exact_life.ceil();
    let period_int = t.period.floor();
    if t.cost == t.salvage || period_int > ass_life {
        return EvalValue::number(0.0);
    }
    let coeff = if (3.0..=4.0).contains(&ass_life) {
        1.5
    } else if (5.0..=6.0).contains(&ass_life) {
        2.0
    } else if ass_life > 6.0 {
        2.5
    } else {
        1.0
    };
    let depr_r = t.rate * coeff;
    let (first_raw, asset_life) = match amor_first_depr(&t, depr_r, ass_life) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let first_depr = amor_round(first_raw);
    if period_int == 0.0 {
        return finite_or_num(first_depr);
    }

    // For extreme period counts (e.g. period > 100_000), jump directly past the strictly regular
    // geometric-decay iterations (`asset_life - 4`) so the penultimate (`calc_t == 2`) switch to
    // `cur_rate = 1.0` and final periods are executed identically to the step-by-step loop.
    if period_int > (MAX_AMORDEGRC_STEPS as f64) {
        let mut remain = t.cost - first_depr;
        let regular_limit = (asset_life - 4.0).max(0.0);
        let fast_steps = (period_int - 1.0).min(regular_limit);
        let decay = 1.0 - depr_r;
        if decay <= 0.0 {
            return EvalValue::number(0.0);
        }
        remain *= decay.powf(fast_steps);
        let mut counted = fast_steps + 1.0;
        let mut depr = 0.0;
        let mut cur_rate = depr_r;
        let rem_iters = (period_int - fast_steps).clamp(0.0, 16.0) as u32;
        for _ in 0..rem_iters {
            counted += 1.0;
            let calc_t = asset_life - counted;
            let is_penultimate = (calc_t - 2.0).abs() < 0.0001;
            let tmp = if is_penultimate {
                cur_rate = 1.0;
                remain * 0.5
            } else {
                cur_rate * remain
            };
            depr = if remain < t.salvage {
                (remain - t.salvage).max(0.0)
            } else {
                tmp
            };
            remain -= depr;
        }
        return finite_or_num(amor_round(depr));
    }

    let steps = period_int as u64;
    let mut counted = 1.0;
    let mut depr = 0.0;
    let mut cur_rate = depr_r;
    let mut remain = t.cost - first_depr;
    for _ in 0..steps {
        counted += 1.0;
        let calc_t = asset_life - counted;
        let is_penultimate = (calc_t - 2.0).abs() < 0.0001;
        let tmp = if is_penultimate {
            cur_rate = 1.0;
            remain * 0.5
        } else {
            cur_rate * remain
        };
        depr = if remain < t.salvage {
            (remain - t.salvage).max(0.0)
        } else {
            tmp
        };
        remain -= depr;
    }
    finite_or_num(amor_round(depr))
}
