//! Excel Engineering functions (49 functions):
//! - Base conversions (`BIN2*`, `DEC2*`, `HEX2*`, `OCT2*`) in [`number_basis`]
//! - Complex number arithmetic & trigonometry (`COMPLEX`, `IM*`) in [`complex`]
//! - Modified & ordinary Bessel functions (`BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`) in [`bessel`]
//! - Physical unit conversion (`CONVERT`) in [`convert`]
//! - Error functions & step indicators (`ERF`, `ERF.PRECISE`, `ERFC`, `ERFC.PRECISE`, `DELTA`, `GESTEP`)

mod bessel;
mod complex;
mod convert;
mod number_basis;

use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::functions::special_math;
use crate::value::{EvalScalar, EvalValue};

/// Dispatches an eagerly-evaluated Engineering function call.
pub fn try_eval_eager(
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

/// Coerces an argument to `f64`, rejecting booleans with `#VALUE!` (standard for Engineering functions).
pub(super) fn arg_num_no_bool(
    session: &mut EvalSession<'_>,
    val: &EvalValue,
) -> Result<f64, CellError> {
    let sc = session.to_scalar(val);
    match sc {
        EvalScalar::Error(e) => Err(e),
        EvalScalar::Bool(_) => Err(CellError::Value),
        other => other.to_number(session.date1904()),
    }
}

/// Coerces an argument to `f64`, allowing boolean coercion (used by `COMPLEX` and `CONVERT`).
pub(super) fn arg_num(session: &mut EvalSession<'_>, val: &EvalValue) -> Result<f64, CellError> {
    session.to_scalar(val).to_number(session.date1904())
}

/// Coerces an argument to text string, propagating errors cleanly.
pub(super) fn arg_text(
    session: &mut EvalSession<'_>,
    val: &EvalValue,
) -> Result<String, CellError> {
    session.to_scalar(val).to_text(session.culture)
}

/// Returns `EvalValue::number(v)` if finite (normalizing `-0.0`), else `#NUM!`.
#[inline]
pub(super) fn finite_or_num(v: f64) -> EvalValue {
    if v.is_finite() {
        EvalValue::number(if v == 0.0 { 0.0 } else { v })
    } else {
        EvalValue::error(CellError::Num)
    }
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

// ============================================================================
// DELTA, GESTEP, ERF, ERF.PRECISE, ERFC, ERFC.PRECISE
// ============================================================================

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
    if round_sig_15(n1) == round_sig_15(n2) {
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
    if round_sig_15(number) >= round_sig_15(step) {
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
