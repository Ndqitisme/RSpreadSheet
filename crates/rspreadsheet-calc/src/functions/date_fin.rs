//! Module 7: Date/Time (1900 with Lotus 1-2-3 `1900-02-29 == 60`, and 1904) & Financial Functions
//! (`DATE`, `TIME`, `DATEVALUE`, `TIMEVALUE`, `YEAR`, `MONTH`, `DAY`, `HOUR`, `MINUTE`, `SECOND`,
//! `TODAY`, `NOW`, `DAYS`, `DAYS360`, `DATEDIF`, `EDATE`, `EOMONTH`, `WORKDAY`, `WORKDAY.INTL`,
//! `NETWORKDAYS`, `NETWORKDAYS.INTL`, `WEEKDAY`, `WEEKNUM`, `ISOWEEKNUM`, `YEARFRAC`, `PMT`, `IPMT`,
//! `PPMT`, `PV`, `FV`, `NPV`, `XNPV`, `IRR`, `XIRR`, `MIRR`, `RATE`, `NPER`, `SLN`, `SYD`, `DB`,
//! `DDB`, `EFFECT`, `NOMINAL`, `PDURATION`, `RRI`, `CUMIPMT`, `CUMPRINC`, `FVSCHEDULE`, `DOLLARDE`, `DOLLARFR`).

use std::collections::HashSet;

use rspreadsheet_locale::{
    excel_float_eq, gregorian_days_in_month, is_gregorian_leap_year, parse_date_input,
    serial_to_ymdhms, ymd_to_serial,
};
use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::value::{EvalScalar, EvalValue};

pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        "DATE" => Some(fn_date(session, args)),
        "TIME" => Some(fn_time(session, args)),
        "DATEVALUE" => Some(fn_datevalue(session, args)),
        "TIMEVALUE" => Some(fn_timevalue(session, args)),
        "YEAR" => Some(fn_dt_part(session, args, DtPart::Year)),
        "MONTH" => Some(fn_dt_part(session, args, DtPart::Month)),
        "DAY" => Some(fn_dt_part(session, args, DtPart::Day)),
        "HOUR" => Some(fn_dt_part(session, args, DtPart::Hour)),
        "MINUTE" => Some(fn_dt_part(session, args, DtPart::Minute)),
        "SECOND" => Some(fn_dt_part(session, args, DtPart::Second)),
        "TODAY" => Some(if args.is_empty() {
            EvalValue::number(session.current_now_serial().floor())
        } else {
            EvalValue::error(CellError::Value)
        }),
        "NOW" => Some(if args.is_empty() {
            EvalValue::number(session.current_now_serial())
        } else {
            EvalValue::error(CellError::Value)
        }),
        "DAYS" => Some(fn_days(session, args)),
        "DAYS360" => Some(fn_days360(session, args)),
        "DATEDIF" => Some(fn_datedif(session, args)),
        "EDATE" => Some(fn_edate_or_eomonth(session, args, false)),
        "EOMONTH" => Some(fn_edate_or_eomonth(session, args, true)),
        "WORKDAY" => Some(fn_workday(session, args, false)),
        "WORKDAY.INTL" => Some(fn_workday(session, args, true)),
        "NETWORKDAYS" => Some(fn_networkdays(session, args, false)),
        "NETWORKDAYS.INTL" => Some(fn_networkdays(session, args, true)),
        "WEEKDAY" => Some(fn_weekday(session, args)),
        "WEEKNUM" => Some(fn_weeknum(session, args)),
        "ISOWEEKNUM" => Some(fn_isoweeknum(session, args)),
        "YEARFRAC" => Some(fn_yearfrac(session, args)),
        "PMT" => Some(fn_pmt(session, args)),
        "IPMT" => Some(fn_ipmt_or_ppmt(session, args, true)),
        "PPMT" => Some(fn_ipmt_or_ppmt(session, args, false)),
        "PV" => Some(fn_pv(session, args)),
        "FV" => Some(fn_fv(session, args)),
        "NPV" => Some(fn_npv(session, args)),
        "XNPV" => Some(fn_xnpv(session, args)),
        "IRR" => Some(fn_irr(session, args)),
        "XIRR" => Some(fn_xirr(session, args)),
        "MIRR" => Some(fn_mirr(session, args)),
        "RATE" => Some(fn_rate(session, args)),
        "NPER" => Some(fn_nper(session, args)),
        "SLN" => Some(fn_sln(session, args)),
        "SYD" => Some(fn_syd(session, args)),
        "DB" => Some(fn_db(session, args)),
        "DDB" => Some(fn_ddb(session, args)),
        "EFFECT" => Some(fn_effect_or_nominal(session, args, true)),
        "NOMINAL" => Some(fn_effect_or_nominal(session, args, false)),
        "PDURATION" => Some(fn_pduration(session, args)),
        "RRI" => Some(fn_rri(session, args)),
        "CUMIPMT" => Some(fn_cum_ipmt_or_princ(session, args, true)),
        "CUMPRINC" => Some(fn_cum_ipmt_or_princ(session, args, false)),
        "FVSCHEDULE" => Some(fn_fvschedule(session, args)),
        "DOLLARDE" => Some(fn_dollarde_or_fr(session, args, true)),
        "DOLLARFR" => Some(fn_dollarde_or_fr(session, args, false)),
        _ => None,
    }
}

fn coerce_date_serial(sc: &EvalScalar, date1904: bool) -> Result<f64, CellError> {
    match sc {
        EvalScalar::Error(e) => Err(*e),
        EvalScalar::Text(s) => parse_date_input(s, date1904)
            .or_else(|| s.trim().parse::<f64>().ok())
            .filter(|v| v.is_finite() && *v >= 0.0)
            .ok_or(CellError::Value),
        other => {
            let n = other.to_number(date1904)?;
            if n < 0.0 {
                Err(CellError::Num)
            } else {
                Ok(n)
            }
        }
    }
}

fn lift_ternary_date<F>(
    session: &mut EvalSession<'_>,
    a: &EvalValue,
    b: &EvalValue,
    c: &EvalValue,
    mut f: F,
) -> EvalValue
where
    F: FnMut(&EvalScalar, &EvalScalar, &EvalScalar) -> EvalScalar,
{
    if let (Some(sa), Some(sb), Some(sc)) = (
        session.try_as_fast_scalar(a),
        session.try_as_fast_scalar(b),
        session.try_as_fast_scalar(c),
    ) {
        return EvalValue::Scalar(f(&sa, &sb, &sc));
    }
    let arr_a = match session.to_array(a) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let arr_b = match session.to_array(b) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let arr_c = match session.to_array(c) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let rows = arr_a.rows.max(arr_b.rows).max(arr_c.rows);
    let cols = arr_a.cols.max(arr_b.cols).max(arr_c.cols);
    let Some(total) = rows
        .checked_mul(cols)
        .filter(|&t| t <= crate::MAX_ARRAY_CELLS)
    else {
        return EvalValue::error(CellError::Num);
    };
    let mut values = Vec::with_capacity(total);
    for r in 0..rows {
        for col in 0..cols {
            values.push(f(
                &arr_a.get_broadcast(r, col),
                &arr_b.get_broadcast(r, col),
                &arr_c.get_broadcast(r, col),
            ));
        }
    }
    if rows == 1 && cols == 1 {
        EvalValue::Scalar(values.pop().unwrap())
    } else {
        EvalValue::Array(crate::value::Array2D::new(rows, cols, values))
    }
}

fn eval_date_scalar(
    sc_y: &EvalScalar,
    sc_m: &EvalScalar,
    sc_d: &EvalScalar,
    date1904: bool,
) -> EvalScalar {
    let mut y = match sc_y.to_i64_trunc(date1904) {
        Ok(v) => v,
        Err(e) => return EvalScalar::Error(e),
    };
    let m = match sc_m.to_i64_trunc(date1904) {
        Ok(v) => v,
        Err(e) => return EvalScalar::Error(e),
    };
    let d = match sc_d.to_i64_trunc(date1904) {
        Ok(v) => v,
        Err(e) => return EvalScalar::Error(e),
    };
    if (0..=1899).contains(&y) {
        y += 1900;
    }
    if !(1900..=9999).contains(&y) {
        return EvalScalar::Error(CellError::Num);
    }
    let Some(total_months) = m
        .checked_sub(1)
        .and_then(|m0| y.checked_mul(12).and_then(|ym| ym.checked_add(m0)))
    else {
        return EvalScalar::Error(CellError::Num);
    };
    let Ok(adj_y) = i32::try_from(total_months.div_euclid(12)) else {
        return EvalScalar::Error(CellError::Num);
    };
    let adj_m = (total_months.rem_euclid(12) + 1) as u32;
    if !(1900..=9999).contains(&adj_y) {
        return EvalScalar::Error(CellError::Num);
    }
    if !date1904 && adj_y == 1900 && adj_m == 2 && d == 29 {
        return EvalScalar::Number(60.0);
    }
    let Some(first_of_month_serial) = ymd_to_serial(adj_y, adj_m, 1, date1904) else {
        return EvalScalar::Error(CellError::Num);
    };
    let Some(day_offset) = d.checked_sub(1) else {
        return EvalScalar::Error(CellError::Num);
    };
    let target_serial = first_of_month_serial + (day_offset as f64);
    if !target_serial.is_finite()
        || target_serial < (if date1904 { 0.0 } else { 1.0 })
        || target_serial > 2_958_465.0
    {
        return EvalScalar::Error(CellError::Num);
    }
    EvalScalar::Number(target_serial)
}

fn fn_date(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    lift_ternary_date(session, &args[0], &args[1], &args[2], |sy, sm, sd| {
        eval_date_scalar(sy, sm, sd, date1904)
    })
}

fn eval_time_scalar(
    sc_h: &EvalScalar,
    sc_m: &EvalScalar,
    sc_s: &EvalScalar,
    date1904: bool,
) -> EvalScalar {
    let h = match sc_h.to_i64_trunc(date1904) {
        Ok(v) => v,
        Err(e) => return EvalScalar::Error(e),
    };
    let m = match sc_m.to_i64_trunc(date1904) {
        Ok(v) => v,
        Err(e) => return EvalScalar::Error(e),
    };
    let s = match sc_s.to_i64_trunc(date1904) {
        Ok(v) => v,
        Err(e) => return EvalScalar::Error(e),
    };
    if h > 32767 || m > 32767 || s > 32767 {
        return EvalScalar::Error(CellError::Num);
    }
    let Some(total_secs) = h
        .checked_mul(3600)
        .and_then(|hs| m.checked_mul(60).and_then(|ms| hs.checked_add(ms)))
        .and_then(|hms| hms.checked_add(s))
    else {
        return EvalScalar::Error(CellError::Num);
    };
    if total_secs < 0 {
        return EvalScalar::Error(CellError::Num);
    }
    let sec_in_day = total_secs % 86_400;
    EvalScalar::Number((sec_in_day as f64) / 86_400.0)
}

fn fn_time(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    lift_ternary_date(session, &args[0], &args[1], &args[2], |sh, sm, ss| {
        eval_time_scalar(sh, sm, ss, date1904)
    })
}

fn fn_datevalue(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc {
        EvalScalar::Error(e) => EvalScalar::Error(*e),
        EvalScalar::Text(s) => match parse_date_input(s, date1904) {
            Some(ser) => EvalScalar::Number(ser.floor()),
            None => EvalScalar::Error(CellError::Value),
        },
        _ => EvalScalar::Error(CellError::Value),
    })
}

fn fn_timevalue(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc {
        EvalScalar::Error(e) => EvalScalar::Error(*e),
        EvalScalar::Text(s) => {
            if let Some(t) = crate::value::parse_standalone_time_serial(s) {
                return EvalScalar::from_f64(t.rem_euclid(1.0));
            }
            if let Some(ser) = parse_date_input(s, date1904) {
                return EvalScalar::from_f64(ser - ser.floor());
            }
            let probe = format!("2026-01-01 {}", s.trim());
            match parse_date_input(&probe, date1904) {
                Some(ser) => EvalScalar::from_f64(ser - ser.floor()),
                None => EvalScalar::Error(CellError::Value),
            }
        }
        _ => EvalScalar::Error(CellError::Value),
    })
}

#[derive(Clone, Copy)]
enum DtPart {
    Year,
    Month,
    Day,
    Hour,
    Minute,
    Second,
}

fn fn_dt_part(session: &mut EvalSession<'_>, args: &[EvalValue], part: DtPart) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| {
        let ser = match coerce_date_serial(sc, date1904) {
            Ok(v) => v,
            Err(e) => return EvalScalar::Error(e),
        };
        let Some((y, m, d, hh, mm, ss)) = serial_to_ymdhms(ser, date1904) else {
            return EvalScalar::Error(CellError::Num);
        };
        let val = match part {
            DtPart::Year => y as f64,
            DtPart::Month => m as f64,
            DtPart::Day => d as f64,
            DtPart::Hour => hh as f64,
            DtPart::Minute => mm as f64,
            DtPart::Second => ss as f64,
        };
        EvalScalar::Number(val)
    })
}

fn fn_days(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_binary(&args[0], &args[1], |sc_end, sc_start| {
        let end_d = match coerce_date_serial(sc_end, date1904) {
            Ok(v) => v.floor(),
            Err(e) => return EvalScalar::Error(e),
        };
        let start_d = match coerce_date_serial(sc_start, date1904) {
            Ok(v) => v.floor(),
            Err(e) => return EvalScalar::Error(e),
        };
        EvalScalar::Number(end_d - start_d)
    })
}

fn eval_days360_scalar(
    sc1: &EvalScalar,
    sc2: &EvalScalar,
    sc_euro: &EvalScalar,
    date1904: bool,
) -> EvalScalar {
    let s1 = match coerce_date_serial(sc1, date1904) {
        Ok(v) => ((v * 86_400.0).round() / 86_400.0).floor(),
        Err(e) => return EvalScalar::Error(e),
    };
    let s2 = match coerce_date_serial(sc2, date1904) {
        Ok(v) => ((v * 86_400.0).round() / 86_400.0).floor(),
        Err(e) => return EvalScalar::Error(e),
    };
    let euro = match sc_euro.to_bool() {
        Ok(b) => b,
        Err(e) => return EvalScalar::Error(e),
    };
    let (Some((y1, m1, mut d1, _, _, _)), Some((y2, m2, mut d2, _, _, _))) = (
        serial_to_ymdhms(s1, date1904),
        serial_to_ymdhms(s2, date1904),
    ) else {
        return EvalScalar::Error(CellError::Num);
    };

    if euro {
        if d1 == 31 {
            d1 = 30;
        }
        if d2 == 31 {
            d2 = 30;
        }
    } else {
        let last_feb1 = if !date1904 && y1 == 1900 {
            29
        } else {
            gregorian_days_in_month(y1, 2).unwrap_or(28)
        };
        if d1 == 31 || (m1 == 2 && d1 == last_feb1) {
            d1 = 30;
        }
        if d2 == 31 && d1 == 30 {
            d2 = 30;
        }
    }

    let days = (y2 - y1) * 360 + ((m2 as i32) - (m1 as i32)) * 30 + ((d2 as i32) - (d1 as i32));
    EvalScalar::Number(days as f64)
}

fn fn_days360(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let method_arg = match args.get(2) {
        None | Some(EvalValue::Omitted) => EvalValue::boolean(false),
        Some(v) => v.clone(),
    };
    lift_ternary_date(session, &args[0], &args[1], &method_arg, |s1, s2, m| {
        eval_days360_scalar(s1, s2, m, date1904)
    })
}

fn eval_datedif_scalar(
    sc1: &EvalScalar,
    sc2: &EvalScalar,
    sc_unit: &EvalScalar,
    date1904: bool,
    culture: &rspreadsheet_locale::NumberCulture,
) -> EvalScalar {
    let s1 = match coerce_date_serial(sc1, date1904) {
        Ok(v) => v.floor(),
        Err(e) => return EvalScalar::Error(e),
    };
    let s2 = match coerce_date_serial(sc2, date1904) {
        Ok(v) => v.floor(),
        Err(e) => return EvalScalar::Error(e),
    };
    if s1 > s2 {
        return EvalScalar::Error(CellError::Num);
    }
    let unit = match sc_unit.to_text(culture) {
        Ok(u) => u.trim().to_ascii_uppercase(),
        Err(e) => return EvalScalar::Error(e),
    };

    let (Some((y1, m1, d1, _, _, _)), Some((y2, m2, d2, _, _, _))) = (
        serial_to_ymdhms(s1, date1904),
        serial_to_ymdhms(s2, date1904),
    ) else {
        return EvalScalar::Error(CellError::Num);
    };

    let total_months = (y2 - y1) * 12 + (m2 as i32 - m1 as i32) - if d2 < d1 { 1 } else { 0 };
    match unit.as_str() {
        "D" => EvalScalar::Number(s2 - s1),
        "M" => EvalScalar::Number(total_months.max(0) as f64),
        "Y" => EvalScalar::Number((total_months.max(0) / 12) as f64),
        "YM" => EvalScalar::Number((total_months.max(0) % 12) as f64),
        "MD" => {
            if d2 >= d1 {
                EvalScalar::Number((d2 - d1) as f64)
            } else {
                let prev_m = if m2 == 1 { 12 } else { m2 - 1 };
                let prev_y = if m2 == 1 { y2 - 1 } else { y2 };
                let dim = gregorian_days_in_month(prev_y, prev_m).unwrap_or(30);
                EvalScalar::Number(((dim + d2).saturating_sub(d1)) as f64)
            }
        }
        "YD" => {
            let cand_year = if (m2, d2) >= (m1, d1) { y2 } else { y2 - 1 };
            let clamped_d1 = d1.min(gregorian_days_in_month(cand_year, m1).unwrap_or(28));
            if let Some(anniv) = ymd_to_serial(cand_year, m1, clamped_d1, date1904) {
                EvalScalar::Number((s2 - anniv).max(0.0))
            } else {
                EvalScalar::Error(CellError::Num)
            }
        }
        _ => EvalScalar::Error(CellError::Num),
    }
}

fn fn_datedif(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let culture = *session.culture;
    lift_ternary_date(session, &args[0], &args[1], &args[2], |s1, s2, su| {
        eval_datedif_scalar(s1, s2, su, date1904, &culture)
    })
}

fn fn_edate_or_eomonth(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    end_of_month: bool,
) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_binary(&args[0], &args[1], |sc_start, sc_months| {
        let start_s = match coerce_date_serial(sc_start, date1904) {
            Ok(v) => v.floor(),
            Err(e) => return EvalScalar::Error(e),
        };
        let delta_m = match sc_months.to_i64_trunc(date1904) {
            Ok(m) => m,
            Err(e) => return EvalScalar::Error(e),
        };
        let Some((y, m, d, _, _, _)) = serial_to_ymdhms(start_s, date1904) else {
            return EvalScalar::Error(CellError::Num);
        };
        let Some(tot_m) = (y as i64)
            .checked_mul(12)
            .and_then(|ym| ym.checked_add((m as i64) - 1))
            .and_then(|ym| ym.checked_add(delta_m))
        else {
            return EvalScalar::Error(CellError::Num);
        };
        let Ok(ny) = i32::try_from(tot_m.div_euclid(12)) else {
            return EvalScalar::Error(CellError::Num);
        };
        let nm = (tot_m.rem_euclid(12) + 1) as u32;
        if !(1900..=9999).contains(&ny) {
            return EvalScalar::Error(CellError::Num);
        }
        let Some(max_d) = gregorian_days_in_month(ny, nm) else {
            return EvalScalar::Error(CellError::Num);
        };
        let nd = if end_of_month { max_d } else { d.min(max_d) };
        match ymd_to_serial(ny, nm, nd, date1904) {
            Some(ser) => EvalScalar::Number(ser),
            None => EvalScalar::Error(CellError::Num),
        }
    })
}

/// Parses `WORKDAY.INTL` / `NETWORKDAYS.INTL` weekend argument into `[bool; 7]` indexed by Monday=0..Sunday=6.
fn parse_weekend_mask(
    session: &mut EvalSession<'_>,
    arg: Option<&EvalValue>,
) -> Result<[bool; 7], CellError> {
    let Some(v) = arg else {
        return Ok([false, false, false, false, false, true, true]); // Sat & Sun
    };
    if v.is_omitted() {
        return Ok([false, false, false, false, false, true, true]);
    }
    let sc = session.to_scalar(v);
    if let EvalScalar::Text(s) = &sc {
        if s.len() == 7 && s.bytes().all(|b| b == b'0' || b == b'1') {
            let mut mask = [false; 7];
            for (i, b) in s.bytes().enumerate() {
                mask[i] = b == b'1';
            }
            if mask.iter().all(|&w| w) {
                return Err(CellError::Value);
            }
            return Ok(mask);
        }
        return Err(CellError::Value);
    }

    let code = sc.to_i64_trunc(session.date1904())?;
    let mut mask = [false; 7];
    match code {
        1 => {
            mask[5] = true;
            mask[6] = true;
        }
        2 => {
            mask[6] = true;
            mask[0] = true;
        }
        3 => {
            mask[0] = true;
            mask[1] = true;
        }
        4 => {
            mask[1] = true;
            mask[2] = true;
        }
        5 => {
            mask[2] = true;
            mask[3] = true;
        }
        6 => {
            mask[3] = true;
            mask[4] = true;
        }
        7 => {
            mask[4] = true;
            mask[5] = true;
        }
        11..=17 => {
            mask[(code - 11) as usize] = true;
        }
        _ => return Err(CellError::Num),
    }
    Ok(mask)
}

fn collect_holiday_set(
    session: &mut EvalSession<'_>,
    arg: Option<&EvalValue>,
) -> Result<HashSet<i64>, CellError> {
    let mut set = HashSet::new();
    let Some(v) = arg else {
        return Ok(set);
    };
    if v.is_omitted() {
        return Ok(set);
    }
    let date1904 = session.date1904();
    let arr = session.to_array(v)?;
    for sc in &arr.values {
        if sc.is_empty() {
            continue;
        }
        let d = coerce_date_serial(sc, date1904)?.floor() as i64;
        set.insert(d);
    }
    Ok(set)
}

/// Monday=0 .. Sunday=6 for an integer Excel serial day.
#[inline]
fn weekday_mon0(day_serial: i64, date1904: bool) -> usize {
    // Compare with `rspreadsheet_locale/src/date.rs` where `weekday_sun0`:
    // 1900 mode: `(day_serial - 1).rem_euclid(7)` (Sun=0..Sat=6) -> Mon=0..Sun=6 is `(sun0 + 6) % 7`
    let sun0 = if !date1904 {
        (day_serial - 1).rem_euclid(7) as usize
    } else {
        (day_serial + 5).rem_euclid(7) as usize
    };
    (sun0 + 6) % 7
}

fn is_workday(
    day_serial: i64,
    date1904: bool,
    weekend_mon0: &[bool; 7],
    holidays: &HashSet<i64>,
) -> bool {
    !weekend_mon0[weekday_mon0(day_serial, date1904)] && !holidays.contains(&day_serial)
}

fn fn_workday(session: &mut EvalSession<'_>, args: &[EvalValue], intl: bool) -> EvalValue {
    let max_args = if intl { 4 } else { 3 };
    if args.len() < 2 || args.len() > max_args {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let mut cur = match coerce_date_serial(&session.to_scalar(&args[0]), date1904) {
        Ok(v) => v.floor() as i64,
        Err(e) => return EvalValue::error(e),
    };
    let rem_days = match session.to_scalar(&args[1]).to_i64_trunc(date1904) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };

    let weekend = if intl {
        match parse_weekend_mask(session, args.get(2)) {
            Ok(m) => m,
            Err(e) => return EvalValue::error(e),
        }
    } else {
        [false, false, false, false, false, true, true]
    };
    let holidays = match collect_holiday_set(session, args.get(if intl { 3 } else { 2 })) {
        Ok(h) => h,
        Err(e) => return EvalValue::error(e),
    };

    let step = if rem_days >= 0 { 1i64 } else { -1i64 };
    let mut rem_abs = rem_days.unsigned_abs();
    if rem_abs > 4_000_000 {
        return EvalValue::error(CellError::Num);
    }
    while rem_abs > 0 {
        cur += step;
        if !(0..=2_958_465).contains(&cur) {
            return EvalValue::error(CellError::Num);
        }
        if is_workday(cur, date1904, &weekend, &holidays) {
            rem_abs -= 1;
        }
    }
    EvalValue::number(cur as f64)
}

fn fn_networkdays(session: &mut EvalSession<'_>, args: &[EvalValue], intl: bool) -> EvalValue {
    let max_args = if intl { 4 } else { 3 };
    if args.len() < 2 || args.len() > max_args {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let d1 = match coerce_date_serial(&session.to_scalar(&args[0]), date1904) {
        Ok(v) => v.floor() as i64,
        Err(e) => return EvalValue::error(e),
    };
    let d2 = match coerce_date_serial(&session.to_scalar(&args[1]), date1904) {
        Ok(v) => v.floor() as i64,
        Err(e) => return EvalValue::error(e),
    };
    let weekend = if intl {
        match parse_weekend_mask(session, args.get(2)) {
            Ok(m) => m,
            Err(e) => return EvalValue::error(e),
        }
    } else {
        [false, false, false, false, false, true, true]
    };
    let holidays = match collect_holiday_set(session, args.get(if intl { 3 } else { 2 })) {
        Ok(h) => h,
        Err(e) => return EvalValue::error(e),
    };

    let (lo, hi, sign) = if d1 <= d2 {
        (d1, d2, 1i64)
    } else {
        (d2, d1, -1i64)
    };

    // Fast `O(1)` full-week calculation + remainder days + O(|holidays|) adjustment!
    let span = hi - lo + 1;
    let full_weeks = span / 7;
    let workdays_per_week = weekend.iter().filter(|&&w| !w).count() as i64;
    let mut count = full_weeks * workdays_per_week;
    for d in (lo + full_weeks * 7)..=hi {
        if !weekend[weekday_mon0(d, date1904)] {
            count += 1;
        }
    }
    for &h in &holidays {
        if h >= lo && h <= hi && !weekend[weekday_mon0(h, date1904)] {
            count -= 1;
        }
    }
    EvalValue::number((count * sign) as f64)
}

fn fn_weekday(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let ret_arg = match args.get(1) {
        None | Some(EvalValue::Omitted) => EvalValue::number(1.0),
        Some(v) => v.clone(),
    };
    session.lift_binary(&args[0], &ret_arg, |sc_date, sc_ret| {
        let ser = match coerce_date_serial(sc_date, date1904) {
            Ok(v) => v.floor() as i64,
            Err(e) => return EvalScalar::Error(e),
        };
        let ret_type = match sc_ret.to_i64_trunc(date1904) {
            Ok(t) => t,
            Err(e) => return EvalScalar::Error(e),
        };
        let mon0 = weekday_mon0(ser, date1904) as i64; // Mon=0 .. Sun=6
        let res = match ret_type {
            1 | 17 => ((mon0 + 1) % 7) + 1, // Sun=1 .. Sat=7
            2 | 11 => mon0 + 1,             // Mon=1 .. Sun=7
            3 => mon0,                      // Mon=0 .. Sun=6
            12 => ((mon0 + 6) % 7) + 1,     // Tue=1 .. Mon=7
            13 => ((mon0 + 5) % 7) + 1,     // Wed=1 .. Tue=7
            14 => ((mon0 + 4) % 7) + 1,     // Thu=1 .. Wed=7
            15 => ((mon0 + 3) % 7) + 1,     // Fri=1 .. Thu=7
            16 => ((mon0 + 2) % 7) + 1,     // Sat=1 .. Fri=7
            _ => return EvalScalar::Error(CellError::Num),
        };
        EvalScalar::Number(res as f64)
    })
}

fn fn_weeknum(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let ser = match coerce_date_serial(&session.to_scalar(&args[0]), date1904) {
        Ok(v) => v.floor() as i64,
        Err(e) => return EvalValue::error(e),
    };
    let ret_type = match args.get(1) {
        None | Some(EvalValue::Omitted) => 1i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(t) => t,
            Err(e) => return EvalValue::error(e),
        },
    };
    if ret_type == 21 {
        return fn_isoweeknum(session, &args[0..1]);
    }
    let week_start_mon0 = match ret_type {
        1 | 17 => 6i64, // Sunday
        2 | 11 => 0,    // Monday
        12 => 1,        // Tuesday
        13 => 2,        // Wednesday
        14 => 3,        // Thursday
        15 => 4,        // Friday
        16 => 5,        // Saturday
        _ => return EvalValue::error(CellError::Num),
    };
    let Some((y, _, _, _, _, _)) = serial_to_ymdhms(ser as f64, date1904) else {
        return EvalValue::error(CellError::Num);
    };
    let Some(jan1) = ymd_to_serial(y, 1, 1, date1904) else {
        return EvalValue::error(CellError::Num);
    };
    let jan1_i = jan1 as i64;
    let jan1_offset = (weekday_mon0(jan1_i, date1904) as i64 - week_start_mon0).rem_euclid(7);
    let week = ((ser - jan1_i) + jan1_offset) / 7 + 1;
    EvalValue::number(week as f64)
}

fn fn_isoweeknum(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let ser = match coerce_date_serial(&session.to_scalar(&args[0]), date1904) {
        Ok(v) => v.floor() as i64,
        Err(e) => return EvalValue::error(e),
    };
    // ISO 8601 week: week containing the Thursday of this Monday..Sunday week!
    let mon0 = weekday_mon0(ser, date1904) as i64;
    let thu_serial = ser + (3 - mon0);
    let Some((iso_year, _, _, _, _, _)) = serial_to_ymdhms(thu_serial as f64, date1904) else {
        return EvalValue::error(CellError::Num);
    };
    let Some(jan1_iso) = ymd_to_serial(iso_year, 1, 1, date1904) else {
        return EvalValue::error(CellError::Num);
    };
    let days_since_jan1 = thu_serial - (jan1_iso as i64);
    EvalValue::number((days_since_jan1 / 7 + 1) as f64)
}

/// Computes the year fraction between two floored serial dates under Excel day-count basis `0..=4`.
///
/// Basis `0` implements the financial US (NASD) 30/360 convention (`ModifyStartDate`), which
/// differs from `DAYS360(..., FALSE)` at February month-ends: an end date on the last day of
/// February collapses to 30 only when the start date is also a February month-end, and the
/// `end == 31` collapse tests the original un-adjusted start day (`>= 30`).
pub(crate) fn yearfrac_fraction(
    mut s1: f64,
    mut s2: f64,
    basis: i64,
    date1904: bool,
) -> Result<f64, CellError> {
    if !(0..=4).contains(&basis) {
        return Err(CellError::Num);
    }
    if s1 > s2 {
        std::mem::swap(&mut s1, &mut s2);
    }
    if excel_float_eq(s1, s2) {
        return Ok(0.0);
    }
    match basis {
        0 => {
            let (Some((y1, m1, d1, _, _, _)), Some((y2, m2, d2, _, _, _))) = (
                serial_to_ymdhms(s1, date1904),
                serial_to_ymdhms(s2, date1904),
            ) else {
                return Err(CellError::Num);
            };
            let last_feb1 = gregorian_days_in_month(y1, 2).unwrap_or(28);
            let last_feb2 = gregorian_days_in_month(y2, 2).unwrap_or(28);
            let sd_is_feb_last = m1 == 2 && d1 == last_feb1;
            let ed_is_feb_last = m2 == 2 && d2 == last_feb2;
            let mut sd = d1 as i32;
            let mut ed = d2 as i32;
            if ed_is_feb_last && sd_is_feb_last {
                ed = 30;
            }
            if ed == 31 && sd >= 30 {
                ed = 30;
            }
            if sd == 31 || sd_is_feb_last {
                sd = 30;
            }
            let d360 = (y2 - y1) * 360 + ((m2 as i32) - (m1 as i32)) * 30 + (ed - sd);
            Ok((d360 as f64) / 360.0)
        }
        4 => {
            let (Some((y1, m1, d1, _, _, _)), Some((y2, m2, d2, _, _, _))) = (
                serial_to_ymdhms(s1, date1904),
                serial_to_ymdhms(s2, date1904),
            ) else {
                return Err(CellError::Num);
            };
            let sd = if d1 == 31 { 30 } else { d1 as i32 };
            let ed = if d2 == 31 { 30 } else { d2 as i32 };
            let d360 = (y2 - y1) * 360 + ((m2 as i32) - (m1 as i32)) * 30 + (ed - sd);
            Ok((d360 as f64) / 360.0)
        }
        2 => Ok((s2 - s1) / 360.0),
        3 => Ok((s2 - s1) / 365.0),
        1 => {
            let (Some((y1, m1, d1, _, _, _)), Some((y2, m2, d2, _, _, _))) = (
                serial_to_ymdhms(s1, date1904),
                serial_to_ymdhms(s2, date1904),
            ) else {
                return Err(CellError::Num);
            };
            let denom = if y1 == y2 {
                if is_gregorian_leap_year(y1) {
                    366.0
                } else {
                    365.0
                }
            } else if y2 == y1 + 1 && (m2 < m1 || (m2 == m1 && d2 <= d1)) {
                let has_feb29 = (is_gregorian_leap_year(y1)
                    && (m1 < 2 || (m1 == 2 && d1 <= 29)))
                    || (is_gregorian_leap_year(y2) && (m2 > 2 || (m2 == 2 && d2 == 29)));
                if has_feb29 {
                    366.0
                } else {
                    365.0
                }
            } else {
                let mut sum_days = 0.0;
                for y in y1..=y2 {
                    sum_days += if is_gregorian_leap_year(y) {
                        366.0
                    } else {
                        365.0
                    };
                }
                sum_days / ((y2 - y1 + 1) as f64)
            };
            Ok((s2 - s1) / denom)
        }
        _ => Err(CellError::Num),
    }
}

fn fn_yearfrac(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let s1 = match coerce_date_serial(&session.to_scalar(&args[0]), date1904) {
        Ok(v) => v.floor(),
        Err(e) => return EvalValue::error(e),
    };
    let s2 = match coerce_date_serial(&session.to_scalar(&args[1]), date1904) {
        Ok(v) => v.floor(),
        Err(e) => return EvalValue::error(e),
    };
    let basis = match args.get(2) {
        None | Some(EvalValue::Omitted) => 0i64,
        Some(v) => match session.to_scalar(v).to_i64_trunc(date1904) {
            Ok(b) if (0..=4).contains(&b) => b,
            Ok(_) => return EvalValue::error(CellError::Num),
            Err(e) => return EvalValue::error(e),
        },
    };
    match yearfrac_fraction(s1, s2, basis, date1904) {
        Ok(frac) => EvalValue::number(frac),
        Err(e) => EvalValue::error(e),
    }
}

// Financial TVM & Cash-Flow Functions

fn parse_opt_num(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    idx: usize,
    default: f64,
) -> Result<f64, CellError> {
    match args.get(idx) {
        None | Some(EvalValue::Omitted) => Ok(default),
        Some(v) => session.to_scalar(v).to_number(session.date1904()),
    }
}

/// Computes `r - ln(1 + r)` for `r > 0` without catastrophic cancellation for small `r`.
#[inline]
fn r_minus_ln1p(r: f64) -> f64 {
    if r < 0.25 {
        // Alternating Taylor series: r^2/2 - r^3/3 + r^4/4 - ...
        let mut sum = 0.0;
        let mut term = r * r;
        for k in 2..=32u32 {
            let add = term / f64::from(k);
            if k % 2 == 0 {
                sum += add;
            } else {
                sum -= add;
            }
            if add <= sum * 1e-17 {
                break;
            }
            term *= r;
        }
        sum
    } else {
        r - r.ln_1p()
    }
}

/// Computes `u + expm1(-u)` for `u > 0` without catastrophic cancellation for small `u`.
#[inline]
fn u_plus_expm1_neg(u: f64) -> f64 {
    if u < 0.25 {
        // Alternating Taylor series: u^2/2! - u^3/3! + u^4/4! - ...
        let mut sum = 0.0;
        let mut term = u * u * 0.5;
        for k in 2..=24u32 {
            if k % 2 == 0 {
                sum += term;
            } else {
                sum -= term;
            }
            if term <= sum * 1e-17 {
                break;
            }
            term *= u / f64::from(k + 1);
        }
        sum
    } else {
        u + (-u).exp_m1()
    }
}

fn calc_pmt_raw(rate: f64, nper: f64, pv: f64, fv: f64, pay_type: f64) -> Option<f64> {
    if excel_float_eq(nper, 0.0) {
        return None;
    }
    let t = if excel_float_eq(pay_type, 0.0) {
        0.0
    } else {
        1.0
    };
    if excel_float_eq(rate, 0.0) {
        return Some(-(pv + fv) / nper);
    }
    if 1.0 + rate > 0.0 {
        let x = nper * rate.ln_1p();
        if x >= 0.0 {
            // Divide numerator and denominator by `(1 + rate)^nper`:
            // - Avoids `+Inf` overflow for large `nper * ln(1 + rate)` (smoothly hits perpetuity limit).
            // - Preserves full 53-bit precision via `expm1` for tiny `rate`.
            let inv_q_n = (-x).exp();
            let one_minus_inv = -(-x).exp_m1();
            let denom = (1.0 + rate * t) * one_minus_inv;
            if !denom.is_finite() || denom == 0.0 {
                return None;
            }
            let out = -rate * (pv + fv * inv_q_n) / denom;
            return out.is_finite().then_some(out);
        } else {
            let q_n = x.exp();
            let q_n_m1 = x.exp_m1();
            let denom = (1.0 + rate * t) * q_n_m1;
            if !denom.is_finite() || denom == 0.0 {
                return None;
            }
            let out = -rate * (pv * q_n + fv) / denom;
            return out.is_finite().then_some(out);
        }
    }
    let factor = (1.0 + rate).powf(nper);
    if !factor.is_finite() {
        return None;
    }
    let denom = (1.0 + rate * t) * (factor - 1.0);
    if excel_float_eq(denom, 0.0) {
        return None;
    }
    Some(-rate * (pv * factor + fv) / denom)
}

fn calc_fv_raw(rate: f64, nper: f64, pmt: f64, pv: f64, pay_type: f64) -> Option<f64> {
    let t = if excel_float_eq(pay_type, 0.0) {
        0.0
    } else {
        1.0
    };
    if excel_float_eq(rate, 0.0) {
        return Some(-(pv + pmt * nper));
    }
    if 1.0 + rate > 0.0 {
        let x = nper * rate.ln_1p();
        let factor = x.exp();
        let factor_m1 = x.exp_m1();
        if !factor.is_finite() || !factor_m1.is_finite() {
            return None;
        }
        return Some(-(pv * factor + pmt * (1.0 + rate * t) * factor_m1 / rate));
    }
    let factor = (1.0 + rate).powf(nper);
    if !factor.is_finite() {
        return None;
    }
    Some(-(pv * factor + pmt * (1.0 + rate * t) * (factor - 1.0) / rate))
}

fn calc_ipmt_raw(rate: f64, per: f64, nper: f64, pv: f64, fv: f64, pay_type: f64) -> Option<f64> {
    if per < 1.0 || per > nper {
        return None;
    }
    let t = if excel_float_eq(pay_type, 0.0) {
        0.0
    } else {
        1.0
    };
    if t == 1.0 && excel_float_eq(per, 1.0) {
        return Some(0.0);
    }
    let pmt = calc_pmt_raw(rate, nper, pv, fv, t)?;
    let bal = calc_fv_raw(rate, per - 1.0, pmt, pv, t)?;
    let ipmt = bal * rate;
    Some(if t == 1.0 { ipmt / (1.0 + rate) } else { ipmt })
}

fn fn_pmt(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let rate = parse_opt_num(session, args, 0, 0.0)?;
        let nper = parse_opt_num(session, args, 1, 0.0)?;
        let pv = parse_opt_num(session, args, 2, 0.0)?;
        let fv = parse_opt_num(session, args, 3, 0.0)?;
        let pay_type = parse_opt_num(session, args, 4, 0.0)?;
        calc_pmt_raw(rate, nper, pv, fv, pay_type).ok_or(CellError::Num)
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_ipmt_or_ppmt(session: &mut EvalSession<'_>, args: &[EvalValue], is_ipmt: bool) -> EvalValue {
    if args.len() < 4 || args.len() > 6 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let rate = parse_opt_num(session, args, 0, 0.0)?;
        let per = parse_opt_num(session, args, 1, 0.0)?;
        let nper = parse_opt_num(session, args, 2, 0.0)?;
        let pv = parse_opt_num(session, args, 3, 0.0)?;
        let fv = parse_opt_num(session, args, 4, 0.0)?;
        let pay_type = parse_opt_num(session, args, 5, 0.0)?;
        let ipmt = calc_ipmt_raw(rate, per, nper, pv, fv, pay_type).ok_or(CellError::Num)?;
        if is_ipmt {
            Ok(ipmt)
        } else {
            let pmt = calc_pmt_raw(rate, nper, pv, fv, pay_type).ok_or(CellError::Num)?;
            Ok(pmt - ipmt)
        }
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_pv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let rate = parse_opt_num(session, args, 0, 0.0)?;
        let nper = parse_opt_num(session, args, 1, 0.0)?;
        let pmt = parse_opt_num(session, args, 2, 0.0)?;
        let fv = parse_opt_num(session, args, 3, 0.0)?;
        let pay_type = parse_opt_num(session, args, 4, 0.0)?;
        let t = if excel_float_eq(pay_type, 0.0) {
            0.0
        } else {
            1.0
        };
        if excel_float_eq(rate, 0.0) {
            return Ok(-(fv + pmt * nper));
        }
        let factor = (1.0 + rate).powf(nper);
        if !factor.is_finite() || excel_float_eq(factor, 0.0) {
            return Err(CellError::Num);
        }
        Ok(-(fv + pmt * (1.0 + rate * t) * (factor - 1.0) / rate) / factor)
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_fv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let rate = parse_opt_num(session, args, 0, 0.0)?;
        let nper = parse_opt_num(session, args, 1, 0.0)?;
        let pmt = parse_opt_num(session, args, 2, 0.0)?;
        let pv = parse_opt_num(session, args, 3, 0.0)?;
        let pay_type = parse_opt_num(session, args, 4, 0.0)?;
        calc_fv_raw(rate, nper, pmt, pv, pay_type).ok_or(CellError::Num)
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_nper(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let rate = parse_opt_num(session, args, 0, 0.0)?;
        let pmt = parse_opt_num(session, args, 1, 0.0)?;
        let pv = parse_opt_num(session, args, 2, 0.0)?;
        let fv = parse_opt_num(session, args, 3, 0.0)?;
        let pay_type = parse_opt_num(session, args, 4, 0.0)?;
        let t = if excel_float_eq(pay_type, 0.0) {
            0.0
        } else {
            1.0
        };
        if excel_float_eq(rate, 0.0) {
            if excel_float_eq(pmt, 0.0) {
                return Err(CellError::Num);
            }
            return Ok(-(pv + fv) / pmt);
        }
        let z = pmt * (1.0 + rate * t) / rate;
        let ratio = (z - fv) / (pv + z);
        if ratio <= 0.0 || 1.0 + rate <= 0.0 {
            return Err(CellError::Num);
        }
        Ok(ratio.ln() / (1.0 + rate).ln())
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_rate(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || args.len() > 6 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let nper = parse_opt_num(session, args, 0, 0.0)?;
        let pmt = parse_opt_num(session, args, 1, 0.0)?;
        let pv = parse_opt_num(session, args, 2, 0.0)?;
        let fv = parse_opt_num(session, args, 3, 0.0)?;
        let pay_type = parse_opt_num(session, args, 4, 0.0)?;
        let guess = parse_opt_num(session, args, 5, 0.10)?;
        if nper <= 0.0 {
            return Err(CellError::Num);
        }
        if guess <= -1.0 {
            return Err(CellError::Value);
        }
        let t = if excel_float_eq(pay_type, 0.0) {
            0.0
        } else {
            1.0
        };

        let eval_f = |r: f64| -> f64 {
            if r <= -1.0 {
                return f64::NAN;
            }
            if r.abs() < 1e-10 {
                pv + pmt * nper + fv
            } else {
                let y = (1.0 + r).powf(nper);
                pv * y + pmt * (1.0 + r * t) * (y - 1.0) / r + fv
            }
        };

        // Analytic derivative f'(r) with exact r -> 0 limit:
        // d/dr [pv*(1+r)^n + pmt*(1+r*t)*((1+r)^n - 1)/r + fv]
        let eval_df = |r: f64| -> f64 {
            if r <= -1.0 {
                return f64::NAN;
            }
            if r.abs() < 1e-10 {
                pv * nper + pmt * nper * ((nper - 1.0) * 0.5 + t)
            } else {
                let base = 1.0 + r;
                let y = base.powf(nper);
                let dy = nper * base.powf(nper - 1.0);
                let g = (y - 1.0) / r;
                let dg = (dy * r - (y - 1.0)) / (r * r);
                pv * dy + pmt * (t * g + (1.0 + r * t) * dg)
            }
        };

        solve_root_analytic_newton_with_bisection(eval_f, eval_df, guess).ok_or(CellError::Num)
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn collect_cashflows(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<Vec<f64>, CellError> {
    let date1904 = session.date1904();
    let mut cfs = Vec::new();
    for arg in args {
        match arg {
            EvalValue::Omitted => {}
            EvalValue::Scalar(sc) => {
                if !sc.is_empty() {
                    cfs.push(sc.to_number(date1904)?);
                }
            }
            _ => {
                let arr = session.to_array(arg)?;
                for sc in &arr.values {
                    if let Some(e) = sc.as_error() {
                        return Err(e);
                    }
                    if let EvalScalar::Number(n) = sc {
                        cfs.push(*n);
                    }
                }
            }
        }
    }
    Ok(cfs)
}

fn fn_npv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let rate = match session.to_scalar(&args[0]).to_number(date1904) {
        Ok(r) => r,
        Err(e) => return EvalValue::error(e),
    };
    if excel_float_eq(rate, -1.0) {
        return EvalValue::error(CellError::Div0);
    }
    let cfs = match collect_cashflows(session, &args[1..]) {
        Ok(c) => c,
        Err(e) => return EvalValue::error(e),
    };
    let mut acc = 0.0;
    let base = 1.0 + rate;
    for (i, &cf) in cfs.iter().enumerate() {
        acc += cf / base.powi((i + 1) as i32);
    }
    EvalValue::Scalar(EvalScalar::from_f64(acc))
}

fn fn_xnpv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let rate = match session.to_scalar(&args[0]).to_number(date1904) {
        Ok(r) => r,
        Err(e) => return EvalValue::error(e),
    };
    if rate <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    let vals = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let dates = match session.to_array(&args[2]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    if vals.values.len() != dates.values.len() || vals.values.is_empty() {
        return EvalValue::error(CellError::Num);
    }

    let mut pairs = Vec::with_capacity(vals.values.len());
    for (v_sc, d_sc) in vals.values.iter().zip(dates.values.iter()) {
        let v = match v_sc.to_number(date1904) {
            Ok(n) => n,
            Err(e) => return EvalValue::error(e),
        };
        let d = match coerce_date_serial(d_sc, date1904) {
            Ok(n) => n.floor(),
            Err(e) => return EvalValue::error(e),
        };
        pairs.push((v, d));
    }
    let d0 = pairs[0].1;
    let mut acc = 0.0;
    for &(v, d) in &pairs {
        if d < d0 {
            return EvalValue::error(CellError::Num);
        }
        acc += v / (1.0 + rate).powf((d - d0) / 365.0);
    }
    EvalValue::Scalar(EvalScalar::from_f64(acc))
}

fn solve_root_analytic_newton_with_bisection<F, DF>(
    eval_f: F,
    eval_df: DF,
    guess: f64,
) -> Option<f64>
where
    F: Fn(f64) -> f64,
    DF: Fn(f64) -> f64,
{
    if !guess.is_finite() || guess <= -1.0 {
        return None;
    }
    let mut r = guess;
    for _ in 0..100 {
        if !r.is_finite() || r <= -1.0 {
            break;
        }
        let f = eval_f(r);
        if !f.is_finite() {
            break;
        }
        if f.abs() < 1e-10 {
            return (r > -1.0).then_some(r);
        }
        let df = eval_df(r);
        if !df.is_finite() || df.abs() < 1e-15 {
            break;
        }
        let next = r - f / df;
        if !next.is_finite() || next <= -1.0 {
            break;
        }
        if (next - r).abs() < 1e-11 && eval_f(next).abs() < 1e-7 {
            return (next > -1.0).then_some(next);
        }
        r = next;
    }

    // Bracket search + Bisection fallback up to 200.0 for steep cashflow polynomials
    let probes = [
        -0.999, -0.95, -0.75, -0.5, -0.25, -0.1, 0.0, 0.05, 0.1, 0.25, 0.5, 1.0, 2.0, 5.0, 10.0,
        25.0, 50.0, 100.0, 200.0,
    ];
    for win in probes.windows(2) {
        let (mut a, mut b) = (win[0], win[1]);
        let mut fa = eval_f(a);
        let fb = eval_f(b);
        if !fa.is_finite() || !fb.is_finite() {
            continue;
        }
        if fa.abs() < 1e-10 {
            return (a > -1.0).then_some(a);
        }
        if fb.abs() < 1e-10 {
            return (b > -1.0).then_some(b);
        }
        if fa.signum() != fb.signum() {
            for _ in 0..100 {
                let mid = 0.5 * (a + b);
                let fm = eval_f(mid);
                if !fm.is_finite() {
                    break;
                }
                if fm.abs() < 1e-10 || (b - a).abs() < 1e-12 {
                    return (mid > -1.0).then_some(mid);
                }
                if fa.signum() == fm.signum() {
                    a = mid;
                    fa = fm;
                } else {
                    b = mid;
                }
            }
            let mid = 0.5 * (a + b);
            return (mid > -1.0).then_some(mid);
        }
    }
    None
}

fn fn_irr(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let cfs = match collect_cashflows(session, &args[0..1]) {
        Ok(c) => c,
        Err(e) => return EvalValue::error(e),
    };
    let has_pos = cfs.iter().any(|&v| v > 0.0);
    let has_neg = cfs.iter().any(|&v| v < 0.0);
    if !has_pos || !has_neg {
        return EvalValue::error(CellError::Num);
    }
    let guess = match parse_opt_num(session, args, 1, 0.10) {
        Ok(g) => g,
        Err(e) => return EvalValue::error(e),
    };
    if guess <= -1.0 {
        return EvalValue::error(CellError::Value);
    }

    let root = solve_root_analytic_newton_with_bisection(
        |r| {
            let base = 1.0 + r;
            if base <= 0.0 {
                return f64::NAN;
            }
            let mut sum = 0.0;
            let mut p = 1.0;
            for &cf in &cfs {
                sum += cf / p;
                p *= base;
            }
            sum
        },
        |r| {
            let base = 1.0 + r;
            if base <= 0.0 {
                return f64::NAN;
            }
            let mut dsum = 0.0;
            let mut p = base * base;
            for (i, &cf) in cfs.iter().enumerate().skip(1) {
                dsum -= (i as f64) * cf / p;
                p *= base;
            }
            dsum
        },
        guess,
    );
    match root {
        Some(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        None => EvalValue::error(CellError::Num),
    }
}

fn fn_xirr(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let vals = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let dates = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    if vals.values.len() != dates.values.len() || vals.values.len() < 2 {
        return EvalValue::error(CellError::Num);
    }
    let guess = match parse_opt_num(session, args, 2, 0.10) {
        Ok(g) => g,
        Err(e) => return EvalValue::error(e),
    };
    if guess <= -1.0 {
        return EvalValue::error(CellError::Value);
    }

    let mut pairs = Vec::with_capacity(vals.values.len());
    let mut has_pos = false;
    let mut has_neg = false;
    for (vs, ds) in vals.values.iter().zip(dates.values.iter()) {
        let v = match vs.to_number(date1904) {
            Ok(n) => n,
            Err(e) => return EvalValue::error(e),
        };
        let d = match coerce_date_serial(ds, date1904) {
            Ok(n) => n.floor(),
            Err(e) => return EvalValue::error(e),
        };
        if v > 0.0 {
            has_pos = true;
        } else if v < 0.0 {
            has_neg = true;
        }
        pairs.push((v, d));
    }
    if !has_pos || !has_neg {
        return EvalValue::error(CellError::Num);
    }
    let d0 = pairs[0].1;

    let root = solve_root_analytic_newton_with_bisection(
        |r| {
            let base = 1.0 + r;
            if base <= 0.0 {
                return f64::NAN;
            }
            pairs
                .iter()
                .map(|&(v, d)| v / base.powf((d - d0) / 365.0))
                .sum()
        },
        |r| {
            let base = 1.0 + r;
            if base <= 0.0 {
                return f64::NAN;
            }
            pairs
                .iter()
                .map(|&(v, d)| {
                    let t = (d - d0) / 365.0;
                    -t * v / base.powf(t + 1.0)
                })
                .sum()
        },
        guess,
    );
    match root {
        Some(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        None => EvalValue::error(CellError::Num),
    }
}

fn fn_mirr(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let cfs = match collect_cashflows(session, &args[0..1]) {
        Ok(c) => c,
        Err(e) => return EvalValue::error(e),
    };
    let fin_rate = match parse_opt_num(session, args, 1, 0.0) {
        Ok(r) => r,
        Err(e) => return EvalValue::error(e),
    };
    let reinv_rate = match parse_opt_num(session, args, 2, 0.0) {
        Ok(r) => r,
        Err(e) => return EvalValue::error(e),
    };
    let n = cfs.len();
    if n < 2 || excel_float_eq(fin_rate, -1.0) || excel_float_eq(reinv_rate, -1.0) {
        return EvalValue::error(CellError::Div0);
    }
    let mut pv_neg = 0.0;
    let mut fv_pos = 0.0;
    for (i, &cf) in cfs.iter().enumerate() {
        if cf < 0.0 {
            pv_neg += cf / (1.0 + fin_rate).powi(i as i32);
        } else if cf > 0.0 {
            fv_pos += cf * (1.0 + reinv_rate).powi((n - 1 - i) as i32);
        }
    }
    if excel_float_eq(pv_neg, 0.0) || excel_float_eq(fv_pos, 0.0) {
        return EvalValue::error(CellError::Div0);
    }
    let mirr = (-fv_pos / pv_neg).powf(1.0 / ((n - 1) as f64)) - 1.0;
    EvalValue::Scalar(EvalScalar::from_f64(mirr))
}

fn fn_sln(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let cost = parse_opt_num(session, args, 0, 0.0)?;
        let salvage = parse_opt_num(session, args, 1, 0.0)?;
        let life = parse_opt_num(session, args, 2, 0.0)?;
        if excel_float_eq(life, 0.0) {
            return Err(CellError::Div0);
        }
        Ok((cost - salvage) / life)
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_syd(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let cost = parse_opt_num(session, args, 0, 0.0)?;
        let salvage = parse_opt_num(session, args, 1, 0.0)?;
        let life = parse_opt_num(session, args, 2, 0.0)?;
        let per = parse_opt_num(session, args, 3, 0.0)?;
        if life <= 0.0 || per <= 0.0 || per > life {
            return Err(CellError::Num);
        }
        Ok((cost - salvage) * (life - per + 1.0) * 2.0 / (life * (life + 1.0)))
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_db(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 4 || args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let cost = parse_opt_num(session, args, 0, 0.0)?;
        let salvage = parse_opt_num(session, args, 1, 0.0)?;
        let life = parse_opt_num(session, args, 2, 0.0)?;
        let period = parse_opt_num(session, args, 3, 0.0)?;
        let month = parse_opt_num(session, args, 4, 12.0)?.trunc();
        if cost < 0.0
            || salvage < 0.0
            || life <= 0.0
            || period < 1.0
            || !(1.0..=12.0).contains(&month)
        {
            return Err(CellError::Num);
        }
        let max_per = if excel_float_eq(month, 12.0) {
            life
        } else {
            life + 1.0
        };
        if period > max_per {
            return Err(CellError::Num);
        }
        if excel_float_eq(cost, 0.0) {
            return Ok(0.0);
        }
        // Excel `DB` rounds `rate = 1 - (salvage / cost)^(1 / life)` to 3 decimal places!
        let raw_rate = 1.0 - (salvage / cost).powf(1.0 / life);
        let rate = (raw_rate * 1000.0).round() / 1000.0;

        // Closed-form O(1) depreciation (100% equivalent to iterative period accumulation, immune to
        // huge-period DoS such as `=DB(1000, 100, 1e9, 1e9)` and `wasm32` `as usize` overflow).
        let p_trunc = period.trunc();
        let first_factor = rate * month / 12.0;
        if p_trunc <= 1.0 {
            return Ok(cost * first_factor);
        }
        let life_trunc = life.trunc();
        let rem_book = cost * (1.0 - first_factor) * (1.0 - rate).powf(p_trunc - 2.0);
        if !rem_book.is_finite() {
            return Err(CellError::Num);
        }
        if !excel_float_eq(month, 12.0) && p_trunc == life_trunc + 1.0 {
            Ok(rem_book * rate * (12.0 - month) / 12.0)
        } else {
            Ok(rem_book * rate)
        }
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_ddb(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 4 || args.len() > 5 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let cost = parse_opt_num(session, args, 0, 0.0)?;
        let salvage = parse_opt_num(session, args, 1, 0.0)?;
        let life = parse_opt_num(session, args, 2, 0.0)?;
        let period = parse_opt_num(session, args, 3, 0.0)?;
        let factor = parse_opt_num(session, args, 4, 2.0)?;
        if cost < 0.0 || salvage < 0.0 || life <= 0.0 || period <= 0.0 || period > life || factor <= 0.0 {
            return Err(CellError::Num);
        }
        let p_trunc = period.trunc();
        if p_trunc < 1.0 || cost <= salvage {
            return Ok(0.0);
        }
        // Closed-form O(1) double-declining balance (geometric decay until hitting `salvage` floor).
        let r = factor / life;
        if r >= 1.0 {
            return Ok(if p_trunc == 1.0 {
                (cost - salvage).max(0.0)
            } else {
                0.0
            });
        }
        let book_before = cost * (1.0 - r).powf(p_trunc - 1.0);
        if !book_before.is_finite() {
            return Err(CellError::Num);
        }
        if book_before <= salvage {
            Ok(0.0)
        } else {
            Ok((book_before * r).min(book_before - salvage))
        }
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_effect_or_nominal(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_effect: bool,
) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let r = parse_opt_num(session, args, 0, 0.0)?;
        let npery = parse_opt_num(session, args, 1, 0.0)?.trunc();
        if r <= 0.0 || npery < 1.0 {
            return Err(CellError::Num);
        }
        if is_effect {
            Ok((1.0 + r / npery).powf(npery) - 1.0)
        } else {
            Ok(npery * ((1.0 + r).powf(1.0 / npery) - 1.0))
        }
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_pduration(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let rate = parse_opt_num(session, args, 0, 0.0)?;
        let pv = parse_opt_num(session, args, 1, 0.0)?;
        let fv = parse_opt_num(session, args, 2, 0.0)?;
        if rate <= 0.0 || pv <= 0.0 || fv <= 0.0 {
            return Err(CellError::Num);
        }
        Ok((fv.ln() - pv.ln()) / (1.0 + rate).ln())
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_rri(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let nper = parse_opt_num(session, args, 0, 0.0)?;
        let pv = parse_opt_num(session, args, 1, 0.0)?;
        let fv = parse_opt_num(session, args, 2, 0.0)?;
        if nper <= 0.0 || excel_float_eq(pv, 0.0) || fv / pv < 0.0 {
            return Err(CellError::Num);
        }
        Ok((fv / pv).powf(1.0 / nper) - 1.0)
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_cum_ipmt_or_princ(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_ipmt: bool,
) -> EvalValue {
    if args.len() != 6 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let rate = parse_opt_num(session, args, 0, 0.0)?;
        let nper = parse_opt_num(session, args, 1, 0.0)?;
        let pv = parse_opt_num(session, args, 2, 0.0)?;
        let start_p = parse_opt_num(session, args, 3, 0.0)?.trunc();
        let end_p = parse_opt_num(session, args, 4, 0.0)?.trunc();
        let pay_type = parse_opt_num(session, args, 5, 0.0)?;
        if rate <= 0.0
            || nper <= 0.0
            || pv <= 0.0
            || !start_p.is_finite()
            || !end_p.is_finite()
            || start_p < 1.0
            || end_p < start_p
            || end_p > nper
            || !(excel_float_eq(pay_type, 0.0) || excel_float_eq(pay_type, 1.0))
        {
            return Err(CellError::Num);
        }
        let ln_q = rate.ln_1p();
        let one_minus_inv_qn = -(-nper * ln_q).exp_m1();
        if !one_minus_inv_qn.is_finite() || one_minus_inv_qn == 0.0 {
            return Err(CellError::Num);
        }
        let is_due = !excel_float_eq(pay_type, 0.0);

        // Overflow-free & cancellation-free O(1) closed-form geometric series sum:
        // All exponentials have non-positive arguments (`<= 0`), so large `nper * ln(1 + rate)`
        // converges cleanly to the perpetuity limit instead of overflowing to `#NUM!`, and
        // `sum_ipmt` factors `m*r - e^{-(N-e)ln q}(1 - e^{-m ln q})` into strictly non-negative
        // terms using `expm1`, eliminating catastrophic cancellation for tiny `rate` (`1e-8`).
        let (sum_ipmt, sum_princ) = if !is_due {
            let m = end_p - start_p + 1.0;
            let rem = nper - end_p;
            let one_minus_inv_qm = -(-m * ln_q).exp_m1();
            let inv_q_rem = (-rem * ln_q).exp();
            let princ = -pv * inv_q_rem * one_minus_inv_qm / one_minus_inv_qn;
            let part1 = m * r_minus_ln1p(rate) + u_plus_expm1_neg(m * ln_q);
            let part2 = (-(-rem * ln_q).exp_m1()) * one_minus_inv_qm;
            let ipmt = -pv * (part1 + part2) / one_minus_inv_qn;
            (ipmt, princ)
        } else {
            let due_scale = (1.0 + rate) * one_minus_inv_qn;
            let pmt = -pv * rate / due_scale;
            let s2 = start_p.max(2.0);
            let (ipmt, princ_from_2) = if end_p >= s2 {
                let m2 = end_p - s2 + 1.0;
                let rem = nper - end_p;
                let one_minus_inv_qm2 = -(-m2 * ln_q).exp_m1();
                let inv_q_rem = (-rem * ln_q).exp();
                let p2 = -pv * inv_q_rem * one_minus_inv_qm2 / due_scale;
                let part1 = m2 * r_minus_ln1p(rate) + u_plus_expm1_neg(m2 * ln_q);
                let part2 = (-(-rem * ln_q).exp_m1()) * one_minus_inv_qm2;
                let i2 = -pv * (part1 + part2) / due_scale;
                (i2, p2)
            } else {
                (0.0, 0.0)
            };
            let princ = (if start_p <= 1.0 { pmt } else { 0.0 }) + princ_from_2;
            (ipmt, princ)
        };
        let out = if is_ipmt { sum_ipmt } else { sum_princ };
        if !out.is_finite() {
            return Err(CellError::Num);
        }
        Ok(out)
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_fvschedule(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let mut principal = match session.to_scalar(&args[0]).to_number(date1904) {
        Ok(p) => p,
        Err(e) => return EvalValue::error(e),
    };
    let sched = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    for sc in &sched.values {
        if sc.is_empty() {
            continue;
        }
        match sc.to_number(date1904) {
            Ok(r) => principal *= 1.0 + r,
            Err(e) => return EvalValue::error(e),
        }
    }
    EvalValue::Scalar(EvalScalar::from_f64(principal))
}

fn fn_dollarde_or_fr(session: &mut EvalSession<'_>, args: &[EvalValue], to_dec: bool) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let res = (|| -> Result<f64, CellError> {
        let dollar = parse_opt_num(session, args, 0, 0.0)?;
        let frac = parse_opt_num(session, args, 1, 0.0)?.trunc();
        if frac < 0.0 {
            return Err(CellError::Num);
        }
        if excel_float_eq(frac, 0.0) {
            return Err(CellError::Div0);
        }
        let sign = if dollar < 0.0 { -1.0 } else { 1.0 };
        let abs_d = dollar.abs();
        let whole = abs_d.floor();
        let rem = abs_d - whole;
        let digits = (frac.log10().floor() as i32 + 1).max(1);
        let scale = 10f64.powi(digits);
        if to_dec {
            Ok(sign * (whole + (rem * scale) / frac))
        } else {
            Ok(sign * (whole + (rem * frac) / scale))
        }
    })();
    match res {
        Ok(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        Err(e) => EvalValue::error(e),
    }
}
