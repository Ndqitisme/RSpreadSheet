//! Excel Engineering complex-number functions (`COMPLEX` and all 25 `IM*` functions).
//!
//! Preserves `"i"` and `"j"` imaginary suffixes across unary and variadic operations, rejects
//! mismatched suffixes with `#VALUE!`, allows pure real numbers to compose with either suffix,
//! and supports multi-argument + range/array inputs in `IMSUM` and `IMPRODUCT`.

use std::f64::consts::{LOG10_E, LOG2_E};

use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::value::{EvalScalar, EvalValue};

use super::{arg_num_no_bool, finite_or_num, round_sig_15};

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Suffix {
    I,
    J,
}

impl Suffix {
    #[inline]
    const fn as_char(self) -> char {
        match self {
            Suffix::I => 'i',
            Suffix::J => 'j',
        }
    }
}

#[derive(Clone, Copy, Debug)]
struct ComplexNum {
    re: f64,
    im: f64,
    /// `None` for pure real inputs without an explicit `"i"` / `"j"` unit.
    suffix: Option<Suffix>,
}

impl ComplexNum {
    #[inline]
    fn resolved_suffix(self) -> Suffix {
        self.suffix.unwrap_or(Suffix::I)
    }
}

/// Combines suffixes from two complex operands; pure reals (`None`) adapt to an explicit suffix.
#[inline]
fn merge_suffix(a: Option<Suffix>, b: Option<Suffix>) -> Result<Option<Suffix>, CellError> {
    match (a, b) {
        (None, s) | (s, None) => Ok(s),
        (Some(x), Some(y)) if x == y => Ok(Some(x)),
        _ => Err(CellError::Value),
    }
}

/// Parses an unsigned floating-point number (optional scientific exponent) from a complex token.
/// Rejects whitespace, leading signs, `inf`, and `nan`.
fn parse_unsigned_float(s: &str) -> Option<f64> {
    if s.is_empty() {
        return None;
    }
    let bytes = s.as_bytes();
    if matches!(bytes[0], b'+' | b'-') || bytes.iter().any(u8::is_ascii_whitespace) {
        return None;
    }
    let v = s.parse::<f64>().ok()?;
    if v.is_finite() {
        Some(v)
    } else {
        None
    }
}

/// Finds the byte index of the binary `+` or `-` splitting real and imaginary parts,
/// skipping any leading sign at index `0` and any exponent sign immediately after `e`/`E`.
fn find_split_sign(body: &str) -> Option<usize> {
    let bytes = body.as_bytes();
    let mut i = 1usize;
    while i < bytes.len() {
        let b = bytes[i];
        if (b == b'+' || b == b'-') && !matches!(bytes[i - 1], b'e' | b'E') {
            return Some(i);
        }
        i += 1;
    }
    None
}

/// Parses a signed floating-point number with no embedded whitespace or non-finite values.
fn parse_signed_float(s: &str) -> Option<f64> {
    if let Some(rest) = s.strip_prefix('-') {
        parse_unsigned_float(rest).map(|v| -v)
    } else if let Some(rest) = s.strip_prefix('+') {
        parse_unsigned_float(rest)
    } else {
        parse_unsigned_float(s)
    }
}

/// Parses an Excel complex string (`"a"`, `"bi"`, `"a+bi"`, `"a-bi"`, `"i"`, `"-j"`, `"1e-3+2E2i"`).
fn parse_complex_str(s: &str) -> Result<ComplexNum, CellError> {
    if s.is_empty() {
        return Ok(ComplexNum {
            re: 0.0,
            im: 0.0,
            suffix: None,
        });
    }
    let (body, suffix) = if let Some(b) = s.strip_suffix('i') {
        (b, Some(Suffix::I))
    } else if let Some(b) = s.strip_suffix('j') {
        (b, Some(Suffix::J))
    } else {
        let re = parse_signed_float(s).ok_or(CellError::Num)?;
        return Ok(ComplexNum {
            re,
            im: 0.0,
            suffix: None,
        });
    };

    // Ends with `i` or `j`.
    if body.is_empty() || body == "+" {
        return Ok(ComplexNum {
            re: 0.0,
            im: 1.0,
            suffix,
        });
    }
    if body == "-" {
        return Ok(ComplexNum {
            re: 0.0,
            im: -1.0,
            suffix,
        });
    }

    if let Some(split) = find_split_sign(body) {
        let real_part = &body[..split];
        let imag_part = &body[split..]; // includes '+' or '-'
        let re = parse_signed_float(real_part).ok_or(CellError::Num)?;
        let im = if imag_part == "+" {
            1.0
        } else if imag_part == "-" {
            -1.0
        } else {
            parse_signed_float(imag_part).ok_or(CellError::Num)?
        };
        Ok(ComplexNum { re, im, suffix })
    } else {
        let im = parse_signed_float(body).ok_or(CellError::Num)?;
        Ok(ComplexNum {
            re: 0.0,
            im,
            suffix,
        })
    }
}

fn parse_complex_scalar(sc: &EvalScalar) -> Result<ComplexNum, CellError> {
    match sc {
        EvalScalar::Error(e) => Err(*e),
        EvalScalar::Bool(_) => Err(CellError::Value),
        EvalScalar::Empty => Ok(ComplexNum {
            re: 0.0,
            im: 0.0,
            suffix: None,
        }),
        EvalScalar::Number(n) => {
            if n.is_finite() {
                Ok(ComplexNum {
                    re: *n,
                    im: 0.0,
                    suffix: None,
                })
            } else {
                Err(CellError::Num)
            }
        }
        EvalScalar::Text(s) => parse_complex_str(s),
    }
}

fn arg_complex(session: &mut EvalSession<'_>, val: &EvalValue) -> Result<ComplexNum, CellError> {
    let sc = session.to_scalar(val);
    parse_complex_scalar(&sc)
}

/// Longest plain decimal Excel writes for a number below 1; longer ones turn scientific.
const MAX_PLAIN_CHARS: usize = 20;

/// Formats a single real/imag component as Excel turns a number into text: all 15 digits, plain
/// (`0.000000000000000001`) as long as that fits, else scientific (`1E-20`, `1.2E-45`).
fn format_component(v: f64) -> String {
    let magnitude = v.abs();
    if magnitude < 1e21 {
        let plain = format!("{v}");
        if magnitude >= 1.0 || plain.trim_start_matches('-').len() <= MAX_PLAIN_CHARS {
            return plain;
        }
    }
    let scientific = format!("{v:E}");
    match scientific.split_once('E') {
        Some((mantissa, exponent)) => {
            let (sign, digits) = match exponent.strip_prefix('-') {
                Some(digits) => ('-', digits),
                None => ('+', exponent),
            };
            format!("{mantissa}E{sign}{digits:0>2}")
        }
        None => scientific,
    }
}

fn format_complex(re: f64, im: f64, suffix: Suffix) -> EvalValue {
    if !re.is_finite() || !im.is_finite() {
        return EvalValue::error(CellError::Num);
    }
    let x = round_sig_15(re);
    let y = round_sig_15(im);
    let suf = suffix.as_char();

    if x == 0.0 && y == 0.0 {
        return EvalValue::text("0");
    }
    if y == 0.0 {
        return EvalValue::text(format_component(x));
    }

    let y_str = if y == 1.0 {
        String::new()
    } else if y == -1.0 {
        String::from("-")
    } else {
        format_component(y)
    };

    if x == 0.0 {
        return EvalValue::text(format!("{y_str}{suf}"));
    }
    let x_str = format_component(x);
    if y > 0.0 {
        EvalValue::text(format!("{x_str}+{y_str}{suf}"))
    } else {
        EvalValue::text(format!("{x_str}{y_str}{suf}"))
    }
}

/// Overflow-safe complex division `(a + bi) / (c + di)` via Smith's algorithm.
fn complex_div(a: f64, b: f64, c: f64, d: f64) -> Option<(f64, f64)> {
    if c == 0.0 && d == 0.0 {
        return None;
    }
    let (re, im) = if c.abs() >= d.abs() {
        let r = d / c;
        let denom = c + d * r;
        ((a + b * r) / denom, (b - a * r) / denom)
    } else {
        let r = c / d;
        let denom = d + c * r;
        ((a * r + b) / denom, (b * r - a) / denom)
    };
    if re.is_finite() && im.is_finite() {
        Some((re, im))
    } else {
        None
    }
}

/// Collects complex operands from variadic arguments, expanding ranges/arrays and skipping blank
/// cells inside ranges (matching Excel's `IMSUM` / `IMPRODUCT` behavior). A blank cell given on its
/// own is zero.
fn collect_variadic_complex(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<(Vec<ComplexNum>, Suffix), CellError> {
    let mut items = Vec::new();
    let mut merged_suffix: Option<Suffix> = None;

    for arg in args {
        match arg {
            EvalValue::Omitted => {}
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    if matches!(sc, EvalScalar::Empty) {
                        continue;
                    }
                    let c = parse_complex_scalar(sc)?;
                    merged_suffix = merge_suffix(merged_suffix, c.suffix)?;
                    items.push(c);
                }
            }
            EvalValue::Reference(rref)
                if rref.areas.len() > 1 || !rref.areas.iter().all(|a| a.rect.is_single_cell()) =>
            {
                for area in &rref.areas {
                    if session.record_active_cycles_in_area(&area.target, area.rect) {
                        return Err(CellError::Calc);
                    }
                    let arr = session.materialize_area(area)?;
                    for sc in &arr.values {
                        if matches!(sc, EvalScalar::Empty) {
                            continue;
                        }
                        let c = parse_complex_scalar(sc)?;
                        merged_suffix = merge_suffix(merged_suffix, c.suffix)?;
                        items.push(c);
                    }
                }
            }
            _ => {
                let c = arg_complex(session, arg)?;
                merged_suffix = merge_suffix(merged_suffix, c.suffix)?;
                items.push(c);
            }
        }
    }
    Ok((items, merged_suffix.unwrap_or(Suffix::I)))
}

// 26 Complex Number Functions

pub(super) fn fn_complex(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(2..=3).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let re = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let im = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let suffix = match args.get(2) {
        None | Some(EvalValue::Omitted) => Suffix::I,
        Some(v) => match session.to_scalar(v) {
            EvalScalar::Empty => Suffix::I,
            EvalScalar::Text(s) if matches!(s.as_ref(), "" | "i") => Suffix::I,
            EvalScalar::Text(s) if s.as_ref() == "j" => Suffix::J,
            EvalScalar::Error(e) => return EvalValue::error(e),
            _ => return EvalValue::error(CellError::Value),
        },
    };
    format_complex(re, im, suffix)
}

pub(super) fn fn_imabs(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    finite_or_num(z.re.hypot(z.im))
}

pub(super) fn fn_imaginary(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match arg_complex(session, &args[0]) {
        Ok(z) => finite_or_num(z.im),
        Err(e) => EvalValue::error(e),
    }
}

pub(super) fn fn_imreal(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match arg_complex(session, &args[0]) {
        Ok(z) => finite_or_num(z.re),
        Err(e) => EvalValue::error(e),
    }
}

pub(super) fn fn_imargument(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    if z.re == 0.0 && z.im == 0.0 {
        return EvalValue::error(CellError::Div0);
    }
    finite_or_num(z.im.atan2(z.re))
}

pub(super) fn fn_imconjugate(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    format_complex(z.re, -z.im, z.resolved_suffix())
}

pub(super) fn fn_imsum(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let (items, suffix) = match collect_variadic_complex(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mut re = 0.0;
    let mut im = 0.0;
    for z in items {
        re += z.re;
        im += z.im;
    }
    format_complex(re, im, suffix)
}

pub(super) fn fn_imsub(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let z1 = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let z2 = match arg_complex(session, &args[1]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let suffix = match merge_suffix(z1.suffix, z2.suffix) {
        Ok(s) => s.unwrap_or(Suffix::I),
        Err(e) => return EvalValue::error(e),
    };
    format_complex(z1.re - z2.re, z1.im - z2.im, suffix)
}

pub(super) fn fn_improduct(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let (items, suffix) = match collect_variadic_complex(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if items.is_empty() {
        return EvalValue::text("0");
    }
    let mut re = 1.0;
    let mut im = 0.0;
    for z in items {
        let next_re = re * z.re - im * z.im;
        let next_im = re * z.im + im * z.re;
        re = next_re;
        im = next_im;
    }
    format_complex(re, im, suffix)
}

pub(super) fn fn_imdiv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let z1 = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let z2 = match arg_complex(session, &args[1]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let suffix = match merge_suffix(z1.suffix, z2.suffix) {
        Ok(s) => s.unwrap_or(Suffix::I),
        Err(e) => return EvalValue::error(e),
    };
    match complex_div(z1.re, z1.im, z2.re, z2.im) {
        Some((re, im)) => format_complex(re, im, suffix),
        None => EvalValue::error(CellError::Num),
    }
}

pub(super) fn fn_imsqrt(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let r = z.re.hypot(z.im);
    let (re, im) = if r == 0.0 {
        (0.0, 0.0)
    } else if z.re >= 0.0 {
        let u = ((r + z.re) * 0.5).sqrt();
        (u, z.im / (2.0 * u))
    } else {
        let v = ((r - z.re) * 0.5).sqrt();
        let signed_v = if z.im < 0.0 { -v } else { v };
        (z.im.abs() / (2.0 * v), signed_v)
    };
    format_complex(re, im, z.resolved_suffix())
}

pub(super) fn fn_impower(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let n = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let r = z.re.hypot(z.im);
    if r == 0.0 {
        if n > 0.0 {
            return format_complex(0.0, 0.0, z.resolved_suffix());
        }
        return EvalValue::error(CellError::Num);
    }
    let theta = z.im.atan2(z.re);
    let mag = r.powf(n);
    let angle = theta * n;
    format_complex(mag * angle.cos(), mag * angle.sin(), z.resolved_suffix())
}

pub(super) fn fn_imexp(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let ex = z.re.exp();
    format_complex(ex * z.im.cos(), ex * z.im.sin(), z.resolved_suffix())
}

pub(super) fn fn_imln(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let r = z.re.hypot(z.im);
    if r == 0.0 {
        return EvalValue::error(CellError::Num);
    }
    format_complex(r.ln(), z.im.atan2(z.re), z.resolved_suffix())
}

pub(super) fn fn_imlog10(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let r = z.re.hypot(z.im);
    if r == 0.0 {
        return EvalValue::error(CellError::Num);
    }
    format_complex(r.log10(), z.im.atan2(z.re) * LOG10_E, z.resolved_suffix())
}

pub(super) fn fn_imlog2(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    let r = z.re.hypot(z.im);
    if r == 0.0 {
        return EvalValue::error(CellError::Num);
    }
    format_complex(r.log2(), z.im.atan2(z.re) * LOG2_E, z.resolved_suffix())
}

pub(super) fn fn_imsin(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    format_complex(
        z.re.sin() * z.im.cosh(),
        z.re.cos() * z.im.sinh(),
        z.resolved_suffix(),
    )
}

pub(super) fn fn_imcos(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    format_complex(
        z.re.cos() * z.im.cosh(),
        -z.re.sin() * z.im.sinh(),
        z.resolved_suffix(),
    )
}

pub(super) fn fn_imtan(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    // tan(x + iy) = (sin(2x) + i sinh(2y)) / (cos(2x) + cosh(2y)), written without the
    // cancellation that dividing sin by cos brings.
    let cos_re = z.re.cos();
    let sinh_im = z.im.sinh();
    let denominator = 2.0 * (cos_re * cos_re + sinh_im * sinh_im);
    match double_angle_quotient(z, denominator) {
        Some((re, im)) => format_complex(re, im, z.resolved_suffix()),
        None => EvalValue::error(CellError::Num),
    }
}

/// `(sin(2x), sinh(2y)) / denominator`: the parts of `tan(z)`, and of `cot(z)` up to the sign.
fn double_angle_quotient(z: ComplexNum, denominator: f64) -> Option<(f64, f64)> {
    if z.im.abs() > 20.0 {
        // sinh(2y) and the denominator are both exp(2|y|)/2 to full precision and may overflow.
        let re = 2.0 * (2.0 * z.re).sin() * (-2.0 * z.im.abs()).exp();
        return Some((re, z.im.signum()));
    }
    let re = (2.0 * z.re).sin() / denominator;
    let im = (2.0 * z.im).sinh() / denominator;
    (re.is_finite() && im.is_finite()).then_some((re, im))
}

pub(super) fn fn_imcot(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    // cot(x + iy) = (sin(2x) - i sinh(2y)) / (cosh(2y) - cos(2x)).
    let sin_re = z.re.sin();
    let sinh_im = z.im.sinh();
    let denominator = 2.0 * (sin_re * sin_re + sinh_im * sinh_im);
    match double_angle_quotient(z, denominator) {
        Some((re, im)) => format_complex(re, -im, z.resolved_suffix()),
        None => EvalValue::error(CellError::Num),
    }
}

pub(super) fn fn_imsec(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    if z.im.abs() > 710.0 {
        return format_complex(0.0, 0.0, z.resolved_suffix());
    }
    let cos_re = z.re.cos() * z.im.cosh();
    let cos_im = -z.re.sin() * z.im.sinh();
    match complex_div(1.0, 0.0, cos_re, cos_im) {
        Some((re, im)) => format_complex(re, im, z.resolved_suffix()),
        None => EvalValue::error(CellError::Num),
    }
}

pub(super) fn fn_imcsc(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    if z.im.abs() > 710.0 {
        return format_complex(0.0, 0.0, z.resolved_suffix());
    }
    let sin_re = z.re.sin() * z.im.cosh();
    let sin_im = z.re.cos() * z.im.sinh();
    match complex_div(1.0, 0.0, sin_re, sin_im) {
        Some((re, im)) => format_complex(re, im, z.resolved_suffix()),
        None => EvalValue::error(CellError::Num),
    }
}

pub(super) fn fn_imsinh(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    format_complex(
        z.re.sinh() * z.im.cos(),
        z.re.cosh() * z.im.sin(),
        z.resolved_suffix(),
    )
}

pub(super) fn fn_imcosh(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    format_complex(
        z.re.cosh() * z.im.cos(),
        z.re.sinh() * z.im.sin(),
        z.resolved_suffix(),
    )
}

pub(super) fn fn_imsech(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    if z.re.abs() > 710.0 {
        return format_complex(0.0, 0.0, z.resolved_suffix());
    }
    let cosh_re = z.re.cosh() * z.im.cos();
    let cosh_im = z.re.sinh() * z.im.sin();
    match complex_div(1.0, 0.0, cosh_re, cosh_im) {
        Some((re, im)) => format_complex(re, im, z.resolved_suffix()),
        None => EvalValue::error(CellError::Num),
    }
}

pub(super) fn fn_imcsch(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let z = match arg_complex(session, &args[0]) {
        Ok(z) => z,
        Err(e) => return EvalValue::error(e),
    };
    if z.re.abs() > 710.0 {
        return format_complex(0.0, 0.0, z.resolved_suffix());
    }
    let sinh_re = z.re.sinh() * z.im.cos();
    let sinh_im = z.re.cosh() * z.im.sin();
    match complex_div(1.0, 0.0, sinh_re, sinh_im) {
        Some((re, im)) => format_complex(re, im, z.resolved_suffix()),
        None => EvalValue::error(CellError::Num),
    }
}
