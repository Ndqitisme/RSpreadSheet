//! Excel Engineering radix conversions (`BIN2*`, `DEC2*`, `HEX2*`, `OCT2*`).
//!
//! All 12 functions enforce Excel's 10-character two's-complement limits:
//! - Binary (10 bits): `-512 ..= 511`
//! - Octal (10 octal digits, 30 bits): `-536_870_912 ..= 536_870_911`
//! - Hexadecimal (10 hex digits, 40 bits): `-549_755_813_888 ..= 549_755_813_887`

use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::value::{EvalScalar, EvalValue};

use super::arg_num_no_bool;

const BIN_MOD: i64 = 1_024; // 2^10
const BIN_HALF: i64 = 512; // 2^9

const OCT_MOD: i64 = 1_073_741_824; // 8^10
const OCT_HALF: i64 = 536_870_912; // 8^10 / 2

const HEX_MOD: i64 = 1_099_511_627_776; // 16^10
const HEX_HALF: i64 = 549_755_813_888; // 16^10 / 2

#[derive(Clone, Copy)]
enum Radix {
    Bin,
    Oct,
    Hex,
}

impl Radix {
    #[inline]
    const fn base(self) -> u32 {
        match self {
            Radix::Bin => 2,
            Radix::Oct => 8,
            Radix::Hex => 16,
        }
    }

    #[inline]
    const fn modulo(self) -> i64 {
        match self {
            Radix::Bin => BIN_MOD,
            Radix::Oct => OCT_MOD,
            Radix::Hex => HEX_MOD,
        }
    }

    #[inline]
    const fn half(self) -> i64 {
        match self {
            Radix::Bin => BIN_HALF,
            Radix::Oct => OCT_HALF,
            Radix::Hex => HEX_HALF,
        }
    }
}

/// Parses an Excel radix-encoded argument (number or text, never bool) into its signed `i64` value.
fn parse_radix_arg(
    session: &mut EvalSession<'_>,
    arg: &EvalValue,
    radix: Radix,
) -> Result<i64, CellError> {
    let sc = session.to_scalar(arg);
    let raw = match sc {
        EvalScalar::Error(e) => return Err(e),
        EvalScalar::Bool(_) => return Err(CellError::Value),
        EvalScalar::Empty => String::from("0"),
        EvalScalar::Number(n) => {
            if !n.is_finite() || n < 0.0 || n.fract() != 0.0 {
                return Err(CellError::Num);
            }
            // Any 10-digit value in base 2/8/16 fits well below 10^10 when passed as a numeric literal.
            if n >= 1e10 {
                return Err(CellError::Num);
            }
            format!("{n:.0}")
        }
        EvalScalar::Text(s) => s.to_string(),
    };

    if raw.is_empty() || raw.len() > 10 {
        return Err(CellError::Num);
    }
    let base = radix.base();
    if !raw.bytes().all(|b| (b as char).is_digit(base)) {
        return Err(CellError::Num);
    }
    let unsigned = u64::from_str_radix(&raw, base).map_err(|_| CellError::Num)?;
    let val = unsigned as i64;
    if val >= radix.half() {
        Ok(val - radix.modulo())
    } else {
        Ok(val)
    }
}

/// Parses the optional `places` argument (`1..=10` after truncation toward zero).
fn parse_places_opt(
    session: &mut EvalSession<'_>,
    arg: Option<&EvalValue>,
) -> Result<Option<usize>, CellError> {
    let Some(v) = arg else {
        return Ok(None);
    };
    if v.is_omitted() {
        return Ok(None);
    }
    let raw = arg_num_no_bool(session, v)?;
    if !raw.is_finite() {
        return Err(CellError::Num);
    }
    let p = raw.trunc() as i64;
    if !(1..=10).contains(&p) {
        return Err(CellError::Num);
    }
    Ok(Some(p as usize))
}

/// Formats a signed decimal `i64` into target `radix` with optional zero-padding `places`.
fn format_radix(value: i64, target: Radix, places: Option<usize>) -> Result<String, CellError> {
    let half = target.half();
    if value < -half || value >= half {
        return Err(CellError::Num);
    }
    if value < 0 {
        // Negative numbers always render in full 10-character two's complement; `places` is ignored.
        let twos = (value + target.modulo()) as u64;
        let out = match target {
            Radix::Bin => format!("{twos:010b}"),
            Radix::Oct => format!("{twos:010o}"),
            Radix::Hex => format!("{twos:010X}"),
        };
        return Ok(out);
    }
    let unsigned = value as u64;
    let minimal = match target {
        Radix::Bin => format!("{unsigned:b}"),
        Radix::Oct => format!("{unsigned:o}"),
        Radix::Hex => format!("{unsigned:X}"),
    };
    if let Some(p) = places {
        if p < minimal.len() {
            return Err(CellError::Num);
        }
        let padded = match target {
            Radix::Bin => format!("{unsigned:0width$b}", width = p),
            Radix::Oct => format!("{unsigned:0width$o}", width = p),
            Radix::Hex => format!("{unsigned:0width$X}", width = p),
        };
        return Ok(padded);
    }
    Ok(minimal)
}

fn eval_radix_to_dec(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    src: Radix,
) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match parse_radix_arg(session, &args[0], src) {
        Ok(v) => EvalValue::number(v as f64),
        Err(e) => EvalValue::error(e),
    }
}

fn eval_radix_to_radix(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    src: Radix,
    dst: Radix,
) -> EvalValue {
    if !(1..=2).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let val = match parse_radix_arg(session, &args[0], src) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let places = match parse_places_opt(session, args.get(1)) {
        Ok(p) => p,
        Err(e) => return EvalValue::error(e),
    };
    match format_radix(val, dst, places) {
        Ok(s) => EvalValue::text(s),
        Err(e) => EvalValue::error(e),
    }
}

fn eval_dec_to_radix(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    dst: Radix,
) -> EvalValue {
    if !(1..=2).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let raw = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let places = match parse_places_opt(session, args.get(1)) {
        Ok(p) => p,
        Err(e) => return EvalValue::error(e),
    };
    if !raw.is_finite() {
        return EvalValue::error(CellError::Num);
    }
    let trunc = raw.trunc();
    if trunc < (i64::MIN as f64) || trunc >= (i64::MAX as f64) {
        return EvalValue::error(CellError::Num);
    }
    match format_radix(trunc as i64, dst, places) {
        Ok(s) => EvalValue::text(s),
        Err(e) => EvalValue::error(e),
    }
}

pub(super) fn fn_bin2dec(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_radix_to_dec(session, args, Radix::Bin)
}

pub(super) fn fn_bin2hex(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_radix_to_radix(session, args, Radix::Bin, Radix::Hex)
}

pub(super) fn fn_bin2oct(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_radix_to_radix(session, args, Radix::Bin, Radix::Oct)
}

pub(super) fn fn_dec2bin(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_dec_to_radix(session, args, Radix::Bin)
}

pub(super) fn fn_dec2hex(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_dec_to_radix(session, args, Radix::Hex)
}

pub(super) fn fn_dec2oct(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_dec_to_radix(session, args, Radix::Oct)
}

pub(super) fn fn_hex2bin(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_radix_to_radix(session, args, Radix::Hex, Radix::Bin)
}

pub(super) fn fn_hex2dec(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_radix_to_dec(session, args, Radix::Hex)
}

pub(super) fn fn_hex2oct(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_radix_to_radix(session, args, Radix::Hex, Radix::Oct)
}

pub(super) fn fn_oct2bin(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_radix_to_radix(session, args, Radix::Oct, Radix::Bin)
}

pub(super) fn fn_oct2dec(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_radix_to_dec(session, args, Radix::Oct)
}

pub(super) fn fn_oct2hex(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    eval_radix_to_radix(session, args, Radix::Oct, Radix::Hex)
}
