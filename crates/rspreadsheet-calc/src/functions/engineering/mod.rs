//! Excel Engineering functions (49 functions):
//! - Base conversions (`BIN2*`, `DEC2*`, `HEX2*`, `OCT2*`) in `number_basis`
//! - Complex number arithmetic & trigonometry (`COMPLEX`, `IM*`) in `complex`
//! - Modified & ordinary Bessel functions (`BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`) in `bessel`
//! - Physical unit conversion (`CONVERT`) in `convert`
//! - Error functions & step indicators (`ERF`, `ERF.PRECISE`, `ERFC`, `ERFC.PRECISE`, `DELTA`, `GESTEP`)

mod bessel;
mod complex;
mod convert;
mod number_basis;

use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::functions::special_math;
use crate::value::EvalValue;

/// Dispatches an eagerly-evaluated Engineering function call, once per element for array arguments.
pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    // These two add and multiply everything a range holds.
    if matches!(upper_name, "IMSUM" | "IMPRODUCT") {
        return eval_single(session, upper_name, args);
    }
    let mut known = true;
    let res = lift_leading_args(session, args, args.len(), |session, args| {
        if let Err(e) = require_args(args, toolpak_required_args(upper_name)) {
            return EvalValue::error(e);
        }
        eval_single(session, upper_name, args).unwrap_or_else(|| {
            known = false;
            EvalValue::error(CellError::Name)
        })
    });
    known.then_some(res)
}

/// Number of mandatory arguments of the functions that Excel took over from the Analysis ToolPak;
/// `0` for the engineering functions added later.
fn toolpak_required_args(upper_name: &str) -> usize {
    match upper_name {
        "CONVERT" => 3,
        "COMPLEX" | "IMDIV" | "IMSUB" | "IMPOWER" | "BESSELI" | "BESSELJ" | "BESSELK"
        | "BESSELY" => 2,
        "BIN2DEC" | "BIN2HEX" | "BIN2OCT" | "DEC2BIN" | "DEC2HEX" | "DEC2OCT" | "HEX2BIN"
        | "HEX2DEC" | "HEX2OCT" | "OCT2BIN" | "OCT2DEC" | "OCT2HEX" | "DELTA" | "GESTEP"
        | "ERF" | "ERFC" | "IMABS" | "IMAGINARY" | "IMARGUMENT" | "IMCONJUGATE" | "IMCOS"
        | "IMEXP" | "IMLN" | "IMLOG10" | "IMLOG2" | "IMREAL" | "IMSIN" | "IMSQRT" => 1,
        _ => 0,
    }
}

fn eval_single(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    let res = match upper_name {
        // Base conversions (12)
        "BIN2DEC" => number_basis::fn_bin2dec(session, args),
        "BIN2HEX" => number_basis::fn_bin2hex(session, args),
        "BIN2OCT" => number_basis::fn_bin2oct(session, args),
        "DEC2BIN" => number_basis::fn_dec2bin(session, args),
        "DEC2HEX" => number_basis::fn_dec2hex(session, args),
        "DEC2OCT" => number_basis::fn_dec2oct(session, args),
        "HEX2BIN" => number_basis::fn_hex2bin(session, args),
        "HEX2DEC" => number_basis::fn_hex2dec(session, args),
        "HEX2OCT" => number_basis::fn_hex2oct(session, args),
        "OCT2BIN" => number_basis::fn_oct2bin(session, args),
        "OCT2DEC" => number_basis::fn_oct2dec(session, args),
        "OCT2HEX" => number_basis::fn_oct2hex(session, args),

        // Complex numbers (26)
        "COMPLEX" => complex::fn_complex(session, args),
        "IMABS" => complex::fn_imabs(session, args),
        "IMAGINARY" => complex::fn_imaginary(session, args),
        "IMARGUMENT" => complex::fn_imargument(session, args),
        "IMCONJUGATE" => complex::fn_imconjugate(session, args),
        "IMCOS" => complex::fn_imcos(session, args),
        "IMCOSH" => complex::fn_imcosh(session, args),
        "IMCOT" => complex::fn_imcot(session, args),
        "IMCSC" => complex::fn_imcsc(session, args),
        "IMCSCH" => complex::fn_imcsch(session, args),
        "IMDIV" => complex::fn_imdiv(session, args),
        "IMEXP" => complex::fn_imexp(session, args),
        "IMLN" => complex::fn_imln(session, args),
        "IMLOG10" => complex::fn_imlog10(session, args),
        "IMLOG2" => complex::fn_imlog2(session, args),
        "IMPOWER" => complex::fn_impower(session, args),
        "IMPRODUCT" => complex::fn_improduct(session, args),
        "IMREAL" => complex::fn_imreal(session, args),
        "IMSEC" => complex::fn_imsec(session, args),
        "IMSECH" => complex::fn_imsech(session, args),
        "IMSIN" => complex::fn_imsin(session, args),
        "IMSINH" => complex::fn_imsinh(session, args),
        "IMSQRT" => complex::fn_imsqrt(session, args),
        "IMSUB" => complex::fn_imsub(session, args),
        "IMSUM" => complex::fn_imsum(session, args),
        "IMTAN" => complex::fn_imtan(session, args),

        // Bessel functions (4)
        "BESSELI" => bessel::fn_besseli(session, args),
        "BESSELJ" => bessel::fn_besselj(session, args),
        "BESSELK" => bessel::fn_besselk(session, args),
        "BESSELY" => bessel::fn_bessely(session, args),

        // Unit conversion (1)
        "CONVERT" => convert::fn_convert(session, args),

        // Error functions & threshold indicators (6)
        "DELTA" => fn_delta(session, args),
        "ERF" => fn_erf(session, args),
        "ERF.PRECISE" => fn_erf_precise(session, args),
        "ERFC" => fn_erfc(session, args),
        "ERFC.PRECISE" => fn_erfc_precise(session, args),
        "GESTEP" => fn_gestep(session, args),

        _ => return None,
    };
    Some(res)
}

pub(super) use super::{arg_num_no_bool, finite_or_num};
use super::{lift_leading_args, require_args};

/// Coerces an argument to text string, propagating errors cleanly.
pub(super) fn arg_text(
    session: &mut EvalSession<'_>,
    val: &EvalValue,
) -> Result<String, CellError> {
    session.to_scalar(val).to_text(session.culture)
}

/// Rounds `x` to 15 significant decimal digits (Excel IEEE 754 display/comparison precision).
pub(super) fn round_sig_15(x: f64) -> f64 {
    if !x.is_finite() || x == 0.0 {
        return if x == 0.0 { 0.0 } else { x };
    }
    let formatted = format!("{x:.14e}");
    let parsed = formatted.parse::<f64>().unwrap_or(x);
    if parsed == 0.0 {
        0.0
    } else {
        parsed
    }
}

// DELTA, GESTEP, ERF, ERF.PRECISE, ERFC, ERFC.PRECISE

fn fn_delta(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(1..=2).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let n1 = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let n2 = match args.get(1) {
        None | Some(EvalValue::Omitted) => 0.0,
        Some(v) => match arg_num_no_bool(session, v) {
            Ok(x) => x,
            Err(e) => return EvalValue::error(e),
        },
    };
    if n1 == n2 {
        EvalValue::number(1.0)
    } else {
        EvalValue::number(0.0)
    }
}

fn fn_gestep(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(1..=2).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let number = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let step = match args.get(1) {
        None | Some(EvalValue::Omitted) => 0.0,
        Some(v) => match arg_num_no_bool(session, v) {
            Ok(x) => x,
            Err(e) => return EvalValue::error(e),
        },
    };
    if number >= step {
        EvalValue::number(1.0)
    } else {
        EvalValue::number(0.0)
    }
}

fn fn_erf(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(1..=2).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let lower = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    match args.get(1) {
        None | Some(EvalValue::Omitted) => finite_or_num(special_math::erf(lower)),
        Some(v) => match arg_num_no_bool(session, v) {
            Ok(upper) => finite_or_num(special_math::erf(upper) - special_math::erf(lower)),
            Err(e) => EvalValue::error(e),
        },
    }
}

fn fn_erf_precise(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match arg_num_no_bool(session, &args[0]) {
        Ok(x) => finite_or_num(special_math::erf(x)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_erfc(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match arg_num_no_bool(session, &args[0]) {
        Ok(x) => finite_or_num(special_math::erfc(x)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_erfc_precise(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    fn_erfc(session, args)
}
