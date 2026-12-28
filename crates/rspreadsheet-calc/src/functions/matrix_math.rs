//! Matrix, series, Roman numeral & ceiling math functions (`MDETERM`, `MINVERSE`,
//! `SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`, `ISO.CEILING`, `ECMA.CEILING`, `ROMAN`, `SERIESSUM`).

use rspreadsheet_locale::{excel_float_eq, excel_snap_add, round_15_significant};
use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::value::{Array2D, EvalScalar, EvalValue};

/// Maximum dimension `n` for `O(n^3)` matrix LU decomposition (`MDETERM` / `MINVERSE`).
const MAX_MATRIX_DIM: usize = 256;

#[inline(never)]
pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        "MDETERM" => Some(fn_mdeterm(session, args)),
        "MINVERSE" => Some(fn_minverse(session, args)),
        "SUMX2MY2" => Some(fn_sum_xy_pair(session, args, PairSumOp::X2MinusY2)),
        "SUMX2PY2" => Some(fn_sum_xy_pair(session, args, PairSumOp::X2PlusY2)),
        "SUMXMY2" => Some(fn_sum_xy_pair(session, args, PairSumOp::XMinusYSq)),
        "ISO.CEILING" => Some(fn_iso_or_ecma_ceiling(session, args, false)),
        "ECMA.CEILING" => Some(fn_iso_or_ecma_ceiling(session, args, true)),
        "ROMAN" => Some(fn_roman(session, args)),
        "SERIESSUM" => Some(fn_seriessum(session, args)),
        _ => None,
    }
}

// ============================================================================
// Matrix LU Decomposition (`MDETERM`, `MINVERSE`)
// ============================================================================

fn extract_square_matrix(
    session: &mut EvalSession<'_>,
    arg: &EvalValue,
) -> Result<(usize, Vec<f64>), CellError> {
    let arr = session.to_array(arg)?;
    let n = arr.rows;
    if n == 0 || arr.cols != n {
        return Err(CellError::Value);
    }
    if n > MAX_MATRIX_DIM {
        return Err(CellError::Num);
    }
    let mut mat = Vec::with_capacity(n * n);
    for sc in &arr.values {
        match *sc {
            EvalScalar::Number(v) if v.is_finite() => mat.push(v),
            EvalScalar::Number(_) => return Err(CellError::Num),
            EvalScalar::Error(e) => return Err(e),
            EvalScalar::Empty | EvalScalar::Text(_) | EvalScalar::Bool(_) => {
                return Err(CellError::Value);
            }
        }
    }
    Ok((n, mat))
}

/// In-place LU decomposition with row-scaled partial pivoting.
///
/// Using per-row infinity norms (`row_scale[i]`) avoids false singularity on well-conditioned
/// matrices whose rows differ by many orders of magnitude (e.g. `diag(1e10, 1e-6)`).
/// Returns `Ok((det_sign, row_swaps))` or `Err(())` when the matrix is numerically singular.
pub(crate) fn lu_decompose(mat: &mut [f64], n: usize) -> Result<(f64, Vec<usize>), ()> {
    let mut row_scale = vec![0.0f64; n];
    for (row, scale_slot) in row_scale.iter_mut().enumerate() {
        let mut rmax = 0.0f64;
        let off = row * n;
        for &v in &mat[off..off + n] {
            let av = v.abs();
            if av > rmax {
                rmax = av;
            }
        }
        if rmax == 0.0 || !rmax.is_finite() {
            return Err(());
        }
        *scale_slot = rmax;
    }

    let mut swaps = vec![0usize; n];
    let mut sign = 1.0f64;

    for col in 0..n {
        let mut max_scaled = mat[col * n + col].abs() / row_scale[col];
        let mut max_row = col;
        for row in (col + 1)..n {
            let v = mat[row * n + col].abs() / row_scale[row];
            if v > max_scaled {
                max_scaled = v;
                max_row = row;
            }
        }
        if max_scaled <= 1e-15 || !max_scaled.is_finite() {
            return Err(());
        }
        swaps[col] = max_row;
        if max_row != col {
            for k in 0..n {
                mat.swap(col * n + k, max_row * n + k);
            }
            row_scale.swap(col, max_row);
            sign = -sign;
        }
        let pivot = mat[col * n + col];
        if pivot == 0.0 || !pivot.is_finite() {
            return Err(());
        }
        for row in (col + 1)..n {
            let factor = mat[row * n + col] / pivot;
            mat[row * n + col] = factor;
            for k in (col + 1)..n {
                let top = mat[col * n + k];
                mat[row * n + k] -= factor * top;
            }
        }
    }
    Ok((sign, swaps))
}

/// Solves `A * x = rhs` given LU factors and `swaps` produced by [`lu_decompose`].
pub(crate) fn lu_solve_in_place(lu: &[f64], swaps: &[usize], n: usize, rhs: &mut [f64]) {
    for (i, &s) in swaps.iter().enumerate() {
        rhs.swap(i, s);
    }
    // Forward substitution: L * y = P * rhs (L has unit diagonal).
    for i in 1..n {
        let mut sum = rhs[i];
        let row_off = i * n;
        for k in 0..i {
            sum -= lu[row_off + k] * rhs[k];
        }
        rhs[i] = sum;
    }
    // Back substitution: U * x = y.
    for i in (0..n).rev() {
        let mut sum = rhs[i];
        let row_off = i * n;
        for k in (i + 1)..n {
            sum -= lu[row_off + k] * rhs[k];
        }
        rhs[i] = sum / lu[row_off + i];
    }
}

fn fn_mdeterm(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let (n, mut mat) = match extract_square_matrix(session, &args[0]) {
        Ok(m) => m,
        Err(e) => return EvalValue::error(e),
    };
    if n == 1 {
        return EvalValue::Scalar(EvalScalar::from_f64(mat[0]));
    }
    match lu_decompose(&mut mat, n) {
        Err(()) => EvalValue::number(0.0),
        Ok((sign, _)) => {
            let mut det = sign;
            for i in 0..n {
                det *= mat[i * n + i];
            }
            if excel_float_eq(det, 0.0) {
                EvalValue::number(0.0)
            } else {
                EvalValue::Scalar(EvalScalar::from_f64(det))
            }
        }
    }
}

fn fn_minverse(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let (n, mut mat) = match extract_square_matrix(session, &args[0]) {
        Ok(m) => m,
        Err(e) => return EvalValue::error(e),
    };
    if n == 1 {
        if mat[0] == 0.0 {
            return EvalValue::error(CellError::Num);
        }
        return EvalValue::Scalar(EvalScalar::from_f64(1.0 / mat[0]));
    }
    let (_, swaps) = match lu_decompose(&mut mat, n) {
        Ok(res) => res,
        Err(()) => return EvalValue::error(CellError::Num),
    };

    let mut inv = vec![0.0f64; n * n];
    let mut rhs = vec![0.0f64; n];
    for col in 0..n {
        rhs.fill(0.0);
        rhs[col] = 1.0;
        lu_solve_in_place(&mat, &swaps, n, &mut rhs);
        for row in 0..n {
            let v = rhs[row];
            if !v.is_finite() {
                return EvalValue::error(CellError::Num);
            }
            inv[row * n + col] = v;
        }
    }

    let values = inv.into_iter().map(EvalScalar::from_f64).collect();
    EvalValue::Array(Array2D::new(n, n, values))
}

// ============================================================================
// Pairwise Vector Square Sums (`SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`)
// ============================================================================

#[derive(Clone, Copy)]
enum PairSumOp {
    X2MinusY2,
    X2PlusY2,
    XMinusYSq,
}

fn fn_sum_xy_pair(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    op: PairSumOp,
) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let ax = match session.to_array(&args[0]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    let ay = match session.to_array(&args[1]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };
    if ax.values.len() != ay.values.len() {
        return EvalValue::error(CellError::NA);
    }

    let mut acc = 0.0f64;
    for (sx, sy) in ax.values.iter().zip(ay.values.iter()) {
        if let Some(e) = sx.as_error() {
            return EvalValue::error(e);
        }
        if let Some(e) = sy.as_error() {
            return EvalValue::error(e);
        }
        if let (EvalScalar::Number(x), EvalScalar::Number(y)) = (sx, sy) {
            let term = match op {
                PairSumOp::X2MinusY2 => x * x - y * y,
                PairSumOp::X2PlusY2 => x * x + y * y,
                PairSumOp::XMinusYSq => {
                    let d = x - y;
                    d * d
                }
            };
            acc = excel_snap_add(acc, term);
        }
    }
    EvalValue::Scalar(EvalScalar::from_f64(acc))
}

// ============================================================================
// `ISO.CEILING` & `ECMA.CEILING`
// ============================================================================

fn fn_iso_or_ecma_ceiling(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    require_significance: bool,
) -> EvalValue {
    if args.is_empty() || args.len() > 2 || (require_significance && args.len() != 2) {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let sig_arg = match args.get(1) {
        None | Some(EvalValue::Omitted) if !require_significance => EvalValue::number(1.0),
        None => return EvalValue::error(CellError::Value),
        Some(EvalValue::Omitted) => EvalValue::number(0.0),
        Some(v) => v.clone(),
    };
    session.lift_binary(&args[0], &sig_arg, |sc_num, sc_sig| {
        let num = match sc_num.to_number(date1904) {
            Ok(v) => v,
            Err(e) => return EvalScalar::Error(e),
        };
        let sig_abs = match sc_sig.to_number(date1904) {
            Ok(v) => v.abs(),
            Err(e) => return EvalScalar::Error(e),
        };
        if excel_float_eq(num, 0.0) || excel_float_eq(sig_abs, 0.0) {
            return EvalScalar::Number(0.0);
        }
        let q = round_15_significant(num / sig_abs);
        EvalScalar::from_f64(q.ceil() * sig_abs)
    })
}

// ============================================================================
// `ROMAN(number, [form])`
// ============================================================================

fn encode_roman_classic(mut n: u32) -> String {
    const TABLE: &[(u32, &str)] = &[
        (1000, "M"),
        (900, "CM"),
        (500, "D"),
        (400, "CD"),
        (100, "C"),
        (90, "XC"),
        (50, "L"),
        (40, "XL"),
        (10, "X"),
        (9, "IX"),
        (5, "V"),
        (4, "IV"),
        (1, "I"),
    ];
    let mut out = String::with_capacity(15);
    for &(val, sym) in TABLE {
        while n >= val {
            out.push_str(sym);
            n -= val;
        }
        if n == 0 {
            break;
        }
    }
    out
}

fn encode_roman_form(n: u32, form: u8) -> String {
    let mut s = encode_roman_classic(n);
    if form == 0 {
        return s;
    }
    const LVL1: &[(&str, &str)] = &[
        ("CDXC", "LDXL"),
        ("CMXC", "LMXL"),
        ("CDL", "LD"),
        ("CML", "LM"),
        ("XLIX", "VLIV"),
        ("XCIX", "VCIV"),
        ("XLV", "VL"),
        ("XCV", "VC"),
    ];
    const LVL2: &[(&str, &str)] = &[
        ("VLIV", "IL"),
        ("VCIV", "IC"),
        ("LDXL", "XD"),
        ("LMXL", "XM"),
        ("LDVL", "XDV"),
        ("LMVL", "XMV"),
        ("LDIL", "XDIX"),
        ("LMIL", "XMIX"),
    ];
    const LVL3: &[(&str, &str)] = &[
        ("XDV", "VD"),
        ("XMV", "VM"),
        ("XDIX", "VDIV"),
        ("XMIX", "VMIV"),
    ];
    const LVL4: &[(&str, &str)] = &[("VDIV", "ID"), ("VMIV", "IM")];

    for (level, rules) in [(1u8, LVL1), (2, LVL2), (3, LVL3), (4, LVL4)] {
        if form >= level {
            for &(from, to) in rules {
                if s.contains(from) {
                    s = s.replace(from, to);
                }
            }
        }
    }
    s
}

fn fn_roman(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let form_arg = match args.get(1) {
        None | Some(EvalValue::Omitted) => EvalValue::number(0.0),
        Some(v) => v.clone(),
    };
    session.lift_binary(&args[0], &form_arg, |sc_num, sc_form| {
        let num = match sc_num.to_number(date1904) {
            Ok(v) => v.trunc(),
            Err(e) => return EvalScalar::Error(e),
        };
        if !(0.0..=3999.0).contains(&num) {
            return EvalScalar::Error(CellError::Value);
        }
        let form: u8 = match sc_form {
            EvalScalar::Error(e) => return EvalScalar::Error(*e),
            EvalScalar::Empty => 0,
            EvalScalar::Bool(true) => 0,
            EvalScalar::Bool(false) => 4,
            other => match other.to_number(date1904) {
                Ok(f) => {
                    let t = f.trunc() as i64;
                    if (0..=4).contains(&t) {
                        t as u8
                    } else {
                        return EvalScalar::Error(CellError::Value);
                    }
                }
                Err(e) => return EvalScalar::Error(e),
            },
        };
        let n = num as u32;
        if n == 0 {
            EvalScalar::text("")
        } else {
            EvalScalar::text(encode_roman_form(n, form))
        }
    })
}

// ============================================================================
// `SERIESSUM(x, n, m, coefficients)`
// ============================================================================

fn strict_numeric_no_bool(sc: &EvalScalar, date1904: bool) -> Result<f64, CellError> {
    if matches!(sc, EvalScalar::Bool(_)) {
        return Err(CellError::Value);
    }
    sc.to_number(date1904)
}

fn fn_seriessum(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let x = match strict_numeric_no_bool(&session.to_scalar(&args[0]), date1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let n = match strict_numeric_no_bool(&session.to_scalar(&args[1]), date1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let m = match strict_numeric_no_bool(&session.to_scalar(&args[2]), date1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let coeffs = match session.to_array(&args[3]) {
        Ok(a) => a,
        Err(e) => return EvalValue::error(e),
    };

    let mut sum = 0.0f64;
    for (idx, sc) in coeffs.values.iter().enumerate() {
        let coeff = match *sc {
            EvalScalar::Number(v) => v,
            EvalScalar::Empty => 0.0,
            EvalScalar::Error(e) => return EvalValue::error(e),
            EvalScalar::Text(_) | EvalScalar::Bool(_) => return EvalValue::error(CellError::Value),
        };
        let exp = n + (idx as f64) * m;
        let power = if x == 0.0 {
            if exp <= 0.0 {
                return EvalValue::error(CellError::Num);
            }
            0.0
        } else {
            let p = x.powf(exp);
            if !p.is_finite() {
                return EvalValue::error(CellError::Num);
            }
            p
        };
        sum += coeff * power;
        if !sum.is_finite() {
            return EvalValue::error(CellError::Num);
        }
    }
    EvalValue::Scalar(EvalScalar::from_f64(sum))
}
