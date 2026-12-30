//! Module 6: Math, Trigonometry, Matrix, Bitwise, Combinatorics & Statistical Functions (137 functions).

use std::cmp::Ordering;
use std::f64::consts::PI;

use rspreadsheet_locale::{
    excel_float_cmp, excel_float_eq, excel_snap_add, round_15_significant,
};
use rspreadsheet_model::CompactSort;
use rspreadsheet_model::{CellError, FormulaId};

use crate::ast::{BuiltinOrLambda, ExprAst};
use crate::column_index::{Fold, MatchedRows};
use crate::criteria::CompiledCriteria;
use crate::eval::{EvalSession, MAX_ARRAY_CELLS};
use crate::value::{Array2D, EvalScalar, EvalValue, ResolvedArea, ScalarKey, SheetTarget};

pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        // Core Aggregations
        "SUM" => Some(fn_sum(session, args)),
        "SUMSQ" => Some(fn_sumsq(session, args)),
        "PRODUCT" => Some(fn_product(session, args)),
        "COUNT" => Some(fn_count(session, args)),
        "COUNTA" => Some(fn_counta(session, args)),
        "COUNTBLANK" => Some(fn_countblank(session, args)),
        "AVERAGE" => Some(fn_average(session, args, false)),
        "AVERAGEA" => Some(fn_average(session, args, true)),
        "MIN" => Some(fn_min_or_max(session, args, true, false)),
        "MINA" => Some(fn_min_or_max(session, args, true, true)),
        "MAX" => Some(fn_min_or_max(session, args, false, false)),
        "MAXA" => Some(fn_min_or_max(session, args, false, true)),

        // Conditional Aggregations (`*IF` / `*IFS`)
        "COUNTIF" => Some(fn_countif(session, args)),
        "COUNTIFS" => Some(fn_countifs(session, args)),
        "COUNTUNIQUE" => Some(fn_countunique(session, args)),
        "COUNTUNIQUEIFS" => Some(fn_countuniqueifs(session, args)),
        "SUMIF" => Some(fn_sumif_or_averageif(session, args, false)),
        "AVERAGEIF" => Some(fn_sumif_or_averageif(session, args, true)),
        "SUMIFS" => Some(fn_multi_ifs(session, args, IfsOp::Sum)),
        "AVERAGEIFS" => Some(fn_multi_ifs(session, args, IfsOp::Average)),
        "MINIFS" => Some(fn_multi_ifs(session, args, IfsOp::Min)),
        "MAXIFS" => Some(fn_multi_ifs(session, args, IfsOp::Max)),

        // Subtotal & Aggregate
        "SUBTOTAL" => Some(fn_subtotal(session, args)),
        "AGGREGATE" => Some(fn_aggregate(session, args)),

        // Matrix & Pairwise Vector Products
        "SUMPRODUCT" => Some(fn_sumproduct(session, args)),
        "MMULT" => Some(fn_mmult(session, args)),
        "MUNIT" => Some(fn_munit(session, args)),

        // Order Statistics & Dispersions
        "MEDIAN" => Some(fn_median(session, args)),
        "MODE" | "MODE.SNGL" => Some(fn_mode_sngl(session, args)),
        "MODE.MULT" => Some(fn_mode_mult(session, args)),
        "FREQUENCY" => Some(fn_frequency(session, args)),
        "LARGE" => Some(fn_large_or_small(session, args, true)),
        "SMALL" => Some(fn_large_or_small(session, args, false)),
        "PERCENTILE" | "PERCENTILE.INC" => Some(fn_percentile(session, args, false)),
        "PERCENTILE.EXC" => Some(fn_percentile(session, args, true)),
        "QUARTILE" | "QUARTILE.INC" => Some(fn_quartile(session, args, false)),
        "QUARTILE.EXC" => Some(fn_quartile(session, args, true)),
        "RANK" | "RANK.EQ" => Some(fn_rank(session, args, false)),
        "RANK.AVG" => Some(fn_rank(session, args, true)),
        "STDEV" | "STDEV.S" => Some(fn_var_or_stdev(session, args, true, true)),
        "STDEVP" | "STDEV.P" => Some(fn_var_or_stdev(session, args, false, true)),
        "VAR" | "VAR.S" => Some(fn_var_or_stdev(session, args, true, false)),
        "VARP" | "VAR.P" => Some(fn_var_or_stdev(session, args, false, false)),
        "AVEDEV" => Some(fn_avedev(session, args)),
        "DEVSQ" => Some(fn_devsq(session, args)),
        "GEOMEAN" => Some(fn_geomean(session, args)),
        "HARMEAN" => Some(fn_harmean(session, args)),
        "TRIMMEAN" => Some(fn_trimmean(session, args)),

        // Linear Regression & Correlation
        "CORREL" => Some(fn_xy_stat(session, args, XyStat::Correl)),
        "PEARSON" => Some(fn_xy_stat(session, args, XyStat::Pearson)),
        "COVARIANCE.P" => Some(fn_xy_stat(session, args, XyStat::CovP)),
        "COVARIANCE.S" => Some(fn_xy_stat(session, args, XyStat::CovS)),
        "SLOPE" => Some(fn_xy_stat(session, args, XyStat::Slope)),
        "INTERCEPT" => Some(fn_xy_stat(session, args, XyStat::Intercept)),
        "RSQ" => Some(fn_xy_stat(session, args, XyStat::Rsq)),
        "STEYX" => Some(fn_xy_stat(session, args, XyStat::Steyx)),
        "FORECAST" | "FORECAST.LINEAR" => Some(fn_forecast_linear(session, args)),

        // Normal Distribution (Pure-Rust Rational Approximation, 0 `statrs` bloat)
        "NORM.S.DIST" => Some(lift_single_value_args(session, args, &|_| true, fn_norm_s_dist)),
        "NORM.S.INV" => Some(fn_norm_s_inv(session, args)),
        "NORM.DIST" => Some(lift_single_value_args(session, args, &|_| true, fn_norm_dist)),
        "NORM.INV" => Some(lift_single_value_args(session, args, &|_| true, fn_norm_inv)),

        // Rounding, Modulo & Sign
        "ABS" => Some(lift_num_1(session, args, |x| Ok(x.abs()))),
        "SIGN" => Some(lift_num_1(session, args, |x| {
            Ok(if excel_float_eq(x, 0.0) {
                0.0
            } else if x > 0.0 {
                1.0
            } else {
                -1.0
            })
        })),
        "INT" => Some(lift_num_1(session, args, |x| Ok(x.floor()))),
        "TRUNC" => Some(fn_round_family(session, args, RoundMode::Down, true)),
        "ROUND" => Some(fn_round_family(session, args, RoundMode::HalfAway, false)),
        "ROUNDUP" => Some(fn_round_family(session, args, RoundMode::Up, false)),
        "ROUNDDOWN" => Some(fn_round_family(session, args, RoundMode::Down, false)),
        "MROUND" => Some(fn_mround(session, args)),
        "CEILING" => Some(fn_ceiling_classic(session, args, true)),
        "FLOOR" => Some(fn_ceiling_classic(session, args, false)),
        "CEILING.MATH" => Some(fn_ceiling_or_floor_math(session, args, true, false)),
        "CEILING.PRECISE" => Some(fn_ceiling_or_floor_math(session, args, true, true)),
        "FLOOR.MATH" => Some(fn_ceiling_or_floor_math(session, args, false, false)),
        "FLOOR.PRECISE" => Some(fn_ceiling_or_floor_math(session, args, false, true)),
        "EVEN" => Some(lift_num_1(session, args, |x| {
            if excel_float_eq(x, 0.0) {
                return Ok(0.0);
            }
            let c = x.abs().ceil();
            let adj = if (c % 2.0) != 0.0 { c + 1.0 } else { c };
            Ok(adj.copysign(x))
        })),
        "ODD" => Some(lift_num_1(session, args, |x| {
            if excel_float_eq(x, 0.0) {
                return Ok(1.0);
            }
            let c = x.abs().ceil();
            let adj = if (c % 2.0) == 0.0 { c + 1.0 } else { c };
            Ok(adj.copysign(x))
        })),
        "QUOTIENT" => Some(lift_toolpak_2(session, args, |num, den| {
            if excel_float_eq(den, 0.0) {
                Err(CellError::Div0)
            } else {
                Ok((num / den).trunc())
            }
        })),
        "MOD" => Some(lift_num_2(session, args, |n, d| {
            if excel_float_eq(d, 0.0) {
                Err(CellError::Div0)
            } else {
                // The exact remainder, as Excel computes it: `n - d * INT(n / d)` loses it once
                // `n / d` is rounded.
                let r = n % d;
                Ok(if r != 0.0 && (r < 0.0) != (d < 0.0) { r + d } else { r })
            }
        })),

        // Exponents, Logarithms & Roots
        "POWER" => Some(lift_num_2(session, args, |x, y| {
            match crate::eval::eval_excel_pow(x, y) {
                EvalScalar::Number(r) => Ok(r),
                EvalScalar::Error(e) => Err(e),
                _ => Err(CellError::Num),
            }
        })),
        "SQRT" => Some(lift_num_1(session, args, |x| {
            if x < 0.0 {
                Err(CellError::Num)
            } else {
                Ok(x.sqrt())
            }
        })),
        "SQRTPI" => Some(lift_toolpak_1(session, args, |x| {
            if x < 0.0 {
                Err(CellError::Num)
            } else {
                Ok((x * PI).sqrt())
            }
        })),
        "EXP" => Some(lift_num_1(session, args, |x| {
            let r = x.exp();
            if r.is_finite() {
                Ok(r)
            } else {
                Err(CellError::Num)
            }
        })),
        "LN" => Some(lift_num_1(session, args, |x| {
            if x <= 0.0 {
                Err(CellError::Num)
            } else {
                Ok(x.ln())
            }
        })),
        "LOG10" => Some(lift_num_1(session, args, |x| {
            if x <= 0.0 {
                Err(CellError::Num)
            } else {
                Ok(x.log10())
            }
        })),
        "LOG" => Some(fn_log(session, args)),

        // Trigonometry & Constants
        "PI" => Some(if args.is_empty() {
            EvalValue::number(PI)
        } else {
            EvalValue::error(CellError::Value)
        }),
        "DEGREES" => Some(lift_num_1(session, args, |r| Ok(r.to_degrees()))),
        "RADIANS" => Some(lift_num_1(session, args, |d| Ok(d.to_radians()))),
        "SIN" => Some(lift_num_1(session, args, |x| Ok(x.sin()))),
        "COS" => Some(lift_num_1(session, args, |x| Ok(x.cos()))),
        "TAN" => Some(lift_num_1(session, args, |x| Ok(x.tan()))),
        "ASIN" => Some(lift_num_1(session, args, |x| {
            if !(-1.0..=1.0).contains(&x) {
                Err(CellError::Num)
            } else {
                Ok(x.asin())
            }
        })),
        "ACOS" => Some(lift_num_1(session, args, |x| {
            if !(-1.0..=1.0).contains(&x) {
                Err(CellError::Num)
            } else {
                Ok(x.acos())
            }
        })),
        "ATAN" => Some(lift_num_1(session, args, |x| Ok(x.atan()))),
        // Note: Excel `ATAN2(x_num, y_num)` takes `(x, y)`, which is `y.atan2(x)` in standard math!!
        "ATAN2" => Some(lift_num_2(session, args, |x, y| {
            if excel_float_eq(x, 0.0) && excel_float_eq(y, 0.0) {
                Err(CellError::Div0)
            } else {
                Ok(y.atan2(x))
            }
        })),
        "SINH" => Some(lift_num_1(session, args, |x| {
            let r = x.sinh();
            if r.is_finite() { Ok(r) } else { Err(CellError::Num) }
        })),
        "COSH" => Some(lift_num_1(session, args, |x| {
            let r = x.cosh();
            if r.is_finite() { Ok(r) } else { Err(CellError::Num) }
        })),
        "TANH" => Some(lift_num_1(session, args, |x| Ok(x.tanh()))),
        "ASINH" => Some(lift_num_1(session, args, |x| Ok(x.asinh()))),
        "ACOSH" => Some(lift_num_1(session, args, |x| {
            if x < 1.0 { Err(CellError::Num) } else { Ok(x.acosh()) }
        })),
        "ATANH" => Some(lift_num_1(session, args, |x| {
            if x <= -1.0 || x >= 1.0 {
                Err(CellError::Num)
            } else {
                Ok(x.atanh())
            }
        })),
        "COT" => Some(lift_num_1(session, args, |x| {
            check_angle(x)?;
            let t = x.tan();
            if t == 0.0 { Err(CellError::Div0) } else { Ok(1.0 / t) }
        })),
        "COTH" => Some(lift_num_1(session, args, |x| {
            if excel_float_eq(x, 0.0) {
                Err(CellError::Div0)
            } else {
                Ok(1.0 / x.tanh())
            }
        })),
        "CSC" => Some(lift_num_1(session, args, |x| {
            check_angle(x)?;
            let s = x.sin();
            if excel_float_eq(s, 0.0) { Err(CellError::Div0) } else { Ok(1.0 / s) }
        })),
        "CSCH" => Some(lift_num_1(session, args, |x| {
            if excel_float_eq(x, 0.0) { Err(CellError::Div0) } else { Ok(1.0 / x.sinh()) }
        })),
        "SEC" => Some(lift_num_1(session, args, |x| {
            check_angle(x)?;
            let c = x.cos();
            if excel_float_eq(c, 0.0) { Err(CellError::Div0) } else { Ok(1.0 / c) }
        })),
        "SECH" => Some(lift_num_1(session, args, |x| Ok(1.0 / x.cosh()))),
        "ACOT" => Some(lift_num_1(session, args, |x| {
            Ok(if excel_float_eq(x, 0.0) {
                PI / 2.0
            } else if x > 0.0 {
                (1.0 / x).atan()
            } else {
                PI + (1.0 / x).atan()
            })
        })),
        "ACOTH" => Some(lift_num_1(session, args, |x| {
            if x.abs() <= 1.0 {
                Err(CellError::Num)
            } else {
                Ok(0.5 * ((x + 1.0) / (x - 1.0)).ln())
            }
        })),

        // Combinatorics, Number Theory & Random
        "FACT" => Some(lift_num_1(session, args, |x| {
            if x < 0.0 || x >= 171.0 {
                return Err(CellError::Num);
            }
            let n = x.trunc() as u64;
            let mut acc = 1.0f64;
            for i in 2..=n {
                acc *= i as f64;
            }
            Ok(acc)
        })),
        "FACTDOUBLE" => Some(lift_toolpak_1(session, args, |x| {
            let n = x.trunc();
            if !(0.0..=300.0).contains(&n) {
                return Err(CellError::Num);
            }
            let n = n as i64;
            if n <= 0 {
                return Ok(1.0);
            }
            let mut acc = 1.0f64;
            let mut k = n;
            while k > 1 {
                acc *= k as f64;
                k -= 2;
            }
            if acc.is_finite() { Ok(acc) } else { Err(CellError::Num) }
        })),
        "MULTINOMIAL" => Some(fn_multinomial(session, args)),
        "COMBIN" => Some(lift_num_2(session, args, |n_f, k_f| {
            let n = n_f.trunc();
            let k = k_f.trunc();
            if n < 0.0 || k < 0.0 || k > n {
                return Err(CellError::Num);
            }
            binom_coeff(n, k)
        })),
        "COMBINA" => Some(lift_num_2(session, args, |n_f, k_f| {
            let n = n_f.trunc();
            let k = k_f.trunc();
            if n < 0.0 || k < 0.0 || (n == 0.0 && k > 0.0) {
                return Err(CellError::Num);
            }
            if k == 0.0 {
                return Ok(1.0);
            }
            binom_coeff(n + k - 1.0, k)
        })),
        "PERMUT" => Some(lift_num_2(session, args, |n_f, k_f| {
            let n = n_f.trunc();
            let k = k_f.trunc();
            if n < 0.0 || k < 0.0 || k > n {
                return Err(CellError::Num);
            }
            let mut acc = 1.0f64;
            let mut i = 0.0f64;
            // Past 170 factors no product fits in a number.
            while i < k {
                acc *= n - i;
                if !acc.is_finite() {
                    return Err(CellError::Num);
                }
                i += 1.0;
            }
            Ok(acc)
        })),
        "PERMUTATIONA" => Some(lift_num_2(session, args, |n_f, k_f| {
            let n = n_f.trunc();
            let k = k_f.trunc();
            if n < 0.0 || k < 0.0 {
                return Err(CellError::Num);
            }
            if n == 0.0 && k == 0.0 {
                return Ok(1.0);
            }
            let r = n.powf(k);
            if r.is_finite() { Ok(r) } else { Err(CellError::Num) }
        })),
        "GCD" => Some(fn_gcd_or_lcm(session, args, true)),
        "LCM" => Some(fn_gcd_or_lcm(session, args, false)),
        "RAND" => Some(if args.is_empty() {
            EvalValue::number(session.next_rand_f64())
        } else {
            EvalValue::error(CellError::Value)
        }),
        "RANDBETWEEN" => Some(fn_randbetween(session, args)),

        // Base Conversion, Roman & Bitwise
        "BASE" => Some(fn_base(session, args)),
        "DECIMAL" => Some(fn_decimal(session, args)),
        "ARABIC" => Some(fn_arabic(session, args)),
        "BITAND" => Some(fn_bitop(session, args, BitOp::And)),
        "BITOR" => Some(fn_bitop(session, args, BitOp::Or)),
        "BITXOR" => Some(fn_bitop(session, args, BitOp::Xor)),
        "BITLSHIFT" => Some(fn_bitshift(session, args, true)),
        "BITRSHIFT" => Some(fn_bitshift(session, args, false)),

        _ => None,
    }
}

/// `COT`, `CSC` and `SEC` take angles below 2^27 only.
fn check_angle(x: f64) -> Result<(), CellError> {
    if x.abs() < 134_217_728.0 {
        Ok(())
    } else {
        Err(CellError::Num)
    }
}

/// `n` over `k` for whole numbers. Every factor is at least 2, so a result too large for a number
/// ends the loop within about a thousand steps, whatever the arguments.
fn binom_coeff(n: f64, k: f64) -> Result<f64, CellError> {
    let k = k.min(n - k);
    let mut res = 1.0f64;
    let mut i = 1.0f64;
    while i <= k {
        res = res * (n - k + i) / i;
        if !res.is_finite() {
            return Err(CellError::Num);
        }
        i += 1.0;
    }
    Ok(res.round())
}

fn lift_num_1<F>(session: &mut EvalSession<'_>, args: &[EvalValue], mut f: F) -> EvalValue
where
    F: FnMut(f64) -> Result<f64, CellError>,
{
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc.to_number(date1904) {
        Ok(x) => match f(x) {
            Ok(y) => EvalScalar::from_f64(y),
            Err(e) => EvalScalar::Error(e),
        },
        Err(e) => EvalScalar::Error(e),
    })
}

/// Lifts a scalar function over up to three broadcast arguments.
fn lift_args(
    session: &mut EvalSession<'_>,
    args: &[&EvalValue],
    f: &mut dyn FnMut(&[EvalScalar]) -> EvalScalar,
) -> EvalValue {
    let mut scalars = Vec::with_capacity(args.len());
    for arg in args {
        match session.try_as_legacy_or_fast_scalar(arg) {
            Some(sc) => scalars.push(sc),
            None => break,
        }
    }
    if scalars.len() == args.len() {
        return EvalValue::Scalar(f(&scalars));
    }
    let mut arrays = Vec::with_capacity(args.len());
    let (mut rows, mut cols) = (1usize, 1usize);
    for arg in args {
        match session.to_array(arg) {
            Ok(arr) => {
                rows = rows.max(arr.rows);
                cols = cols.max(arr.cols);
                arrays.push(arr);
            }
            Err(e) => return EvalValue::error(e),
        }
    }
    let Some(total) = rows.checked_mul(cols).filter(|&t| t <= MAX_ARRAY_CELLS) else {
        return EvalValue::error(CellError::Num);
    };
    let mut values = Vec::with_capacity(total);
    for r in 0..rows {
        for c in 0..cols {
            scalars.clear();
            scalars.extend(arrays.iter().map(|arr| arr.get_broadcast(r, c)));
            values.push(f(&scalars));
        }
    }
    EvalValue::Array(Array2D::new(rows, cols, values))
}

/// Coerces an argument of a function that came from the Analysis ToolPak: unlike the other math
/// functions they refuse booleans.
fn toolpak_number(sc: &EvalScalar, date1904: bool) -> Result<f64, CellError> {
    match sc {
        EvalScalar::Bool(_) => Err(CellError::Value),
        other => other.to_number(date1904),
    }
}

/// `lift_num_1` for the Analysis ToolPak functions.
fn lift_toolpak_1<F>(session: &mut EvalSession<'_>, args: &[EvalValue], mut f: F) -> EvalValue
where
    F: FnMut(f64) -> Result<f64, CellError>,
{
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match toolpak_number(sc, date1904).and_then(&mut f) {
        Ok(y) => EvalScalar::from_f64(y),
        Err(e) => EvalScalar::Error(e),
    })
}

/// `lift_num_2` for the Analysis ToolPak functions, which answer `#N/A` to an omitted argument.
fn lift_toolpak_2<F>(session: &mut EvalSession<'_>, args: &[EvalValue], mut f: F) -> EvalValue
where
    F: FnMut(f64, f64) -> Result<f64, CellError>,
{
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    if args.iter().any(|a| matches!(a, EvalValue::Omitted)) {
        return EvalValue::error(CellError::NA);
    }
    let date1904 = session.date1904();
    session.lift_binary(&args[0], &args[1], |sa, sb| {
        let result = toolpak_number(sa, date1904)
            .and_then(|a| toolpak_number(sb, date1904).and_then(|b| f(a, b)));
        match result {
            Ok(v) => EvalScalar::from_f64(v),
            Err(e) => EvalScalar::Error(e),
        }
    })
}

fn lift_num_2<F>(session: &mut EvalSession<'_>, args: &[EvalValue], mut f: F) -> EvalValue
where
    F: FnMut(f64, f64) -> Result<f64, CellError>,
{
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_binary(&args[0], &args[1], |sa, sb| {
        match (sa.to_number(date1904), sb.to_number(date1904)) {
            (Ok(a), Ok(b)) => match f(a, b) {
                Ok(v) => EvalScalar::from_f64(v),
                Err(e) => EvalScalar::Error(e),
            },
            (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
        }
    })
}

/// Visits numeric values across arbitrary Excel function arguments:
/// - An omitted argument (`AVERAGE(4,)`) counts as zero.
/// - Direct `Scalar` arguments coerce booleans (`TRUE=1`) and numeric strings (`"5"=5`).
/// - `Array` and `Reference` elements ONLY include `Number` (unless `include_a_types == true` for `AVERAGEA`/`MINA`/`MAXA`,
///   in which case `Bool(true)=1`, `Bool(false)=0`, `Text=0`, while `Empty` is always skipped!).
/// - Any `Error` encountered immediately aborts and returns `Err(e)`.
/// - Uses zero-allocation `SheetStore::for_each_cell_in_visual_rect` on `Reference`s!
#[inline(never)]
fn for_each_numeric_arg(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    include_a_types: bool,
    visit: &mut dyn FnMut(f64),
) -> Result<(), CellError> {
    let date1904 = session.date1904();
    for arg in args {
        match arg {
            EvalValue::Omitted => visit(0.0),
            EvalValue::Callable(_) => return Err(CellError::Calc),
            EvalValue::Scalar(sc) => {
                if !sc.is_empty() {
                    visit(sc.to_number(date1904)?);
                }
            }
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    match sc {
                        EvalScalar::Error(e) => return Err(*e),
                        EvalScalar::Number(n) => visit(*n),
                        EvalScalar::Bool(b) if include_a_types => {
                            visit(if *b { 1.0 } else { 0.0 });
                        }
                        EvalScalar::Text(_) if include_a_types => visit(0.0),
                        _ => {}
                    }
                }
            }
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    visit_area_numbers(
                        session,
                        area,
                        include_a_types,
                        SkippedRows::None,
                        false,
                        false,
                        visit,
                    )?;
                }
            }
        }
    }
    Ok(())
}

/// Sum, count, smallest and largest of the numbers of a single range, shared by the formulas of a
/// pass that read it from the same first row.
fn shared_fold(session: &EvalSession<'_>, args: &[EvalValue]) -> Option<Result<Fold, CellError>> {
    let [EvalValue::Reference(range)] = args else {
        return None;
    };
    let [area] = range.areas.as_slice() else {
        return None;
    };
    let SheetTarget::Local(sheet) = area.target else {
        return None;
    };
    session.fold_numbers(sheet, area.rect)
}

/// Rows `SUBTOTAL` and `AGGREGATE` leave out.
#[derive(Clone, Copy)]
enum SkippedRows {
    None,
    /// Those a filter of the sheet or of a table hides.
    Filtered,
    Hidden,
}

impl SkippedRows {
    fn skips(self, sheet: &rspreadsheet_model::SheetStore, row: rspreadsheet_model::RowId) -> bool {
        match self {
            Self::None => false,
            Self::Hidden => sheet.rows.metric_of(row).hidden,
            Self::Filtered => {
                let metric = sheet.rows.metric_of(row);
                metric.hidden
                    && (metric.hidden_by_filter || !metric.hidden_by_hand && sheet.is_filtering())
            }
        }
    }
}

#[inline(never)]
fn visit_area_numbers(
    session: &mut EvalSession<'_>,
    area: &ResolvedArea,
    include_a_types: bool,
    skipped_rows: SkippedRows,
    skip_nested_subtotals: bool,
    ignore_errors: bool,
    visit: &mut dyn FnMut(f64),
) -> Result<(), CellError> {
    let Some((sheet, _strings)) = session.resolve_target_sheet(&area.target) else {
        return Err(CellError::Ref);
    };
    let flags = session.area_scan_flags(&area.target, sheet, area.rect);
    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
    let mut err_hit: Option<CellError> = None;

    session.for_each_sheet_cell_in_rect(sheet, area.rect, |vr, vc, rid, cid, view| {
        if err_hit.is_some() {
            return;
        }
        if skipped_rows.skips(sheet, rid) {
            return;
        }
        if skip_nested_subtotals {
            let fid_opt = view.formula.or_else(|| {
                flags
                    .local_sheet
                    .and_then(|sid| session.graph.formula_id_at((sid, rid, cid)))
            });
            if let Some(fid) = fid_opt {
                if formula_contains_subtotal_or_aggregate(session, fid) {
                    return;
                }
            } else if view.formula.is_none() && flags.local_sheet.is_none() {
                let _ = (vr, vc);
            }
        }

        if let Some(sid) = flags.local_sheet {
            if flags.check_active || flags.check_overlay {
                let coord = rspreadsheet_model::CellCoord::new(sid, rid, cid);
                if flags.check_active && session.active_cells.contains(&coord) {
                    if cycle_hit.is_none() {
                        cycle_hit = Some(coord);
                    }
                    if !ignore_errors {
                        err_hit = Some(CellError::Calc);
                    }
                    return;
                }
                if flags.check_overlay {
                    if let Some(ov) = session.overlay_values.get(&coord) {
                        match ov {
                            EvalScalar::Error(e) => {
                                if !ignore_errors {
                                    err_hit = Some(*e);
                                }
                            }
                            EvalScalar::Number(n) => visit(*n),
                            EvalScalar::Bool(b) if include_a_types => {
                                visit(if *b { 1.0 } else { 0.0 });
                            }
                            EvalScalar::Text(_) if include_a_types => visit(0.0),
                            _ => {}
                        }
                        return;
                    }
                }
            }
        }

        // Fast zero-lookup, zero-allocation inspection of `view.value` directly!
        match view.value {
            rspreadsheet_model::CellValue::Number(n) => visit(n),
            rspreadsheet_model::CellValue::Error(e) => {
                if !ignore_errors {
                    err_hit = Some(e);
                }
            }
            rspreadsheet_model::CellValue::Bool(b) if include_a_types => {
                visit(if b { 1.0 } else { 0.0 });
            }
            rspreadsheet_model::CellValue::Text(_) if include_a_types => visit(0.0),
            _ => {}
        }
    });

    if flags.check_active {
        if let Some(sid) = flags.local_sheet {
            for &ac in session.active_cells {
                if ac.sheet == sid {
                    if let (Some(vr), Some(vc)) =
                        (sheet.rows.index_of(ac.row), sheet.cols.index_of(ac.col))
                    {
                        if area.rect.contains(vr, vc) {
                            if skipped_rows.skips(sheet, ac.row) {
                                continue;
                            }
                            cycle_hit = Some(ac);
                            if !ignore_errors && err_hit.is_none() {
                                err_hit = Some(CellError::Calc);
                            }
                        }
                    }
                }
            }
        }
    }
    if let Some(ch) = cycle_hit {
        session.record_cycle_hit(ch);
    }
    if let Some(e) = err_hit {
        return Err(e);
    }

    if flags.check_overlay {
        if let Some(sid) = flags.local_sheet {
            let mut ov_err: Option<CellError> = None;
            session.for_each_overlay_in_rect(sid, sheet, area.rect, |coord, vr, vc, ov| {
                if ov_err.is_some() {
                    return;
                }
                let underlying = sheet.get_cell(coord.row, coord.col);
                if underlying.value.is_empty()
                    && underlying.formula.is_none()
                    && !underlying.has_extra
                {
                    if skipped_rows.skips(sheet, coord.row) {
                        return;
                    }
                    if skip_nested_subtotals {
                        if let Some(fid) = session.formula_id_at_visual(&area.target, vr, vc) {
                            if formula_contains_subtotal_or_aggregate(session, fid) {
                                return;
                            }
                        }
                    }
                    match ov {
                        EvalScalar::Error(e) => {
                            if !ignore_errors {
                                ov_err = Some(*e);
                            }
                        }
                        EvalScalar::Number(n) => visit(*n),
                        EvalScalar::Bool(b) if include_a_types => {
                            visit(if *b { 1.0 } else { 0.0 });
                        }
                        EvalScalar::Text(_) if include_a_types => visit(0.0),
                        _ => {}
                    }
                }
            });
            if let Some(e) = ov_err {
                return Err(e);
            }
        }
    }
    Ok(())
}

fn formula_contains_subtotal_or_aggregate(sess: &EvalSession<'_>, fid: FormulaId) -> bool {
    let Some(ast) = sess.graph.ast_of(fid) else {
        return false;
    };
    ast_calls_subtotal_or_aggregate(ast)
}

pub(crate) fn ast_calls_subtotal_or_aggregate(root: &ExprAst) -> bool {
    let mut stack = vec![root];
    while let Some(ast) = stack.pop() {
        match ast {
            ExprAst::FuncCall { func, args } => {
                match func {
                    BuiltinOrLambda::Named(name)
                        if matches!(name.as_ref(), "SUBTOTAL" | "AGGREGATE") =>
                    {
                        return true;
                    }
                    BuiltinOrLambda::Named(_) => {}
                    BuiltinOrLambda::Callee(c) => stack.push(c),
                }
                for arg in args {
                    stack.push(arg);
                }
            }
            ExprAst::UnaryOp { expr, .. } => stack.push(expr),
            ExprAst::BinaryOp { lhs, rhs, .. } => {
                stack.push(rhs);
                stack.push(lhs);
            }
            _ => {}
        }
    }
    false
}

fn collect_numbers_vec(session: &mut EvalSession<'_>, args: &[EvalValue]) -> Result<Vec<f64>, CellError> {
    let mut nums = Vec::new();
    for_each_numeric_arg(session, args, false, &mut |n| nums.push(n))?;
    Ok(nums)
}

/// Visits numeric values inside `area` in deterministic strict row-major `(visual_row, visual_col)`
/// order even when overlay/spill-ghost values intersect `area.rect`.
///
/// When no overlays intersect `area.rect`, delegates directly to the zero-allocation
/// [`visit_area_numbers`] fast path (which already emits in strict row-major order).
#[inline(never)]
fn visit_area_numbers_row_major(
    session: &mut EvalSession<'_>,
    area: &ResolvedArea,
    skipped_rows: SkippedRows,
    skip_nested_subtotals: bool,
    ignore_errors: bool,
    visit: &mut dyn FnMut(f64),
) -> Result<(), CellError> {
    let Some((sheet, _strings)) = session.resolve_target_sheet(&area.target) else {
        return Err(CellError::Ref);
    };
    let flags = session.area_scan_flags(&area.target, sheet, area.rect);
    if !flags.check_overlay {
        return visit_area_numbers(
            session,
            area,
            false,
            skipped_rows,
            skip_nested_subtotals,
            ignore_errors,
            visit,
        );
    }

    let mut items: Vec<(u32, u32, Result<f64, CellError>)> = Vec::new();
    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;

    session.for_each_sheet_cell_in_rect(sheet, area.rect, |vr, vc, rid, cid, view| {
        if skipped_rows.skips(sheet, rid) {
            return;
        }
        if skip_nested_subtotals {
            let fid_opt = view.formula.or_else(|| {
                flags
                    .local_sheet
                    .and_then(|sid| session.graph.formula_id_at((sid, rid, cid)))
            });
            if let Some(fid) = fid_opt {
                if formula_contains_subtotal_or_aggregate(session, fid) {
                    return;
                }
            }
        }
        if let Some(sid) = flags.local_sheet {
            let coord = rspreadsheet_model::CellCoord::new(sid, rid, cid);
            if flags.check_active && session.active_cells.contains(&coord) {
                if cycle_hit.is_none() {
                    cycle_hit = Some(coord);
                }
                if !ignore_errors {
                    items.push((vr, vc, Err(CellError::Calc)));
                }
                return;
            }
            if let Some(ov) = session.overlay_values.get(&coord) {
                match ov {
                    EvalScalar::Error(e) if !ignore_errors => items.push((vr, vc, Err(*e))),
                    EvalScalar::Number(n) => items.push((vr, vc, Ok(*n))),
                    _ => {}
                }
                return;
            }
        }
        match view.value {
            rspreadsheet_model::CellValue::Number(n) => items.push((vr, vc, Ok(n))),
            rspreadsheet_model::CellValue::Error(e) if !ignore_errors => {
                items.push((vr, vc, Err(e)));
            }
            _ => {}
        }
    });

    if flags.check_active {
        if let Some(sid) = flags.local_sheet {
            for &ac in session.active_cells {
                if ac.sheet == sid {
                    if let (Some(vr), Some(vc)) =
                        (sheet.rows.index_of(ac.row), sheet.cols.index_of(ac.col))
                    {
                        if area.rect.contains(vr, vc) && !skipped_rows.skips(sheet, ac.row) {
                            cycle_hit = Some(ac);
                            if !ignore_errors {
                                items.push((vr, vc, Err(CellError::Calc)));
                            }
                        }
                    }
                }
            }
        }
    }
    if let Some(ch) = cycle_hit {
        session.record_cycle_hit(ch);
    }

    if let Some(sid) = flags.local_sheet {
        session.for_each_overlay_in_rect(sid, sheet, area.rect, |coord, vr, vc, ov| {
            let underlying = sheet.get_cell(coord.row, coord.col);
            if underlying.value.is_empty() && underlying.formula.is_none() && !underlying.has_extra {
                if skipped_rows.skips(sheet, coord.row) {
                    return;
                }
                if skip_nested_subtotals {
                    if let Some(fid) = session.formula_id_at_visual(&area.target, vr, vc) {
                        if formula_contains_subtotal_or_aggregate(session, fid) {
                            return;
                        }
                    }
                }
                match ov {
                    EvalScalar::Error(e) if !ignore_errors => items.push((vr, vc, Err(*e))),
                    EvalScalar::Number(n) => items.push((vr, vc, Ok(*n))),
                    _ => {}
                }
            }
        });
    }

    items.compact_sort_by_key(|&(vr, vc, _)| (vr, vc));
    for (_, _, item) in items {
        visit(item?);
    }
    Ok(())
}

fn collect_numbers_row_major_vec(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<Vec<f64>, CellError> {
    let date1904 = session.date1904();
    let mut nums = Vec::new();
    for arg in args {
        match arg {
            EvalValue::Omitted => {}
            EvalValue::Callable(_) => return Err(CellError::Calc),
            EvalValue::Scalar(sc) => {
                if !sc.is_empty() {
                    nums.push(sc.to_number(date1904)?);
                }
            }
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    match sc {
                        EvalScalar::Error(e) => return Err(*e),
                        EvalScalar::Number(n) => nums.push(*n),
                        _ => {}
                    }
                }
            }
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    visit_area_numbers_row_major(
                        session,
                        area,
                        SkippedRows::None,
                        false,
                        false,
                        &mut |n| nums.push(n),
                    )?;
                }
            }
        }
    }
    Ok(nums)
}

fn fn_sum(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    if let Some(fold) = shared_fold(session, args) {
        return EvalValue::Scalar(fold.map_or_else(EvalScalar::Error, |f| EvalScalar::from_f64(f.sum)));
    }
    let mut acc = 0.0f64;
    match for_each_numeric_arg(session, args, false, &mut |n| {
        acc = excel_snap_add(acc, n);
    }) {
        Ok(()) => EvalValue::Scalar(EvalScalar::from_f64(acc)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_sumsq(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let mut acc = 0.0f64;
    match for_each_numeric_arg(session, args, false, &mut |n| {
        acc += n * n;
    }) {
        Ok(()) => EvalValue::Scalar(EvalScalar::from_f64(acc)),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_product(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let mut acc = 1.0f64;
    let mut saw_any = false;
    match for_each_numeric_arg(session, args, false, &mut |n| {
        saw_any = true;
        acc *= n;
    }) {
        Ok(()) => EvalValue::Scalar(EvalScalar::from_f64(if saw_any { acc } else { 0.0 })),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_count(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let mut cnt = 0u64;
    for arg in args {
        match arg {
            EvalValue::Omitted => cnt += 1,
            EvalValue::Callable(_) => {}
            EvalValue::Scalar(sc) => {
                // `COUNT` counts numbers and direct numeric-parseable scalars, NEVER errors!
                if !sc.is_empty() && sc.as_error().is_none() && sc.to_number(date1904).is_ok() {
                    cnt += 1;
                }
            }
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    if matches!(sc, EvalScalar::Number(_)) {
                        cnt += 1;
                    }
                }
            }
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    let Some((sheet, _)) = session.resolve_target_sheet(&area.target) else {
                        continue;
                    };
                    let flags = session.area_scan_flags(&area.target, sheet, area.rect);
                    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
                    session.for_each_sheet_cell_in_rect(sheet, area.rect, |_, _, rid, cid, view| {
                        let is_num = if let Some(sid) = flags.local_sheet {
                            if flags.check_active || flags.check_overlay {
                                let coord = rspreadsheet_model::CellCoord::new(sid, rid, cid);
                                if flags.check_active && session.active_cells.contains(&coord) {
                                    if cycle_hit.is_none() {
                                        cycle_hit = Some(coord);
                                    }
                                    false
                                } else if flags.check_overlay {
                                    if let Some(ov) = session.overlay_values.get(&coord) {
                                        matches!(ov, EvalScalar::Number(_))
                                    } else {
                                        matches!(view.value, rspreadsheet_model::CellValue::Number(_))
                                    }
                                } else {
                                    matches!(view.value, rspreadsheet_model::CellValue::Number(_))
                                }
                            } else {
                                matches!(view.value, rspreadsheet_model::CellValue::Number(_))
                            }
                        } else {
                            matches!(view.value, rspreadsheet_model::CellValue::Number(_))
                        };
                        if is_num {
                            cnt += 1;
                        }
                    });
                    if let Some(ch) = cycle_hit {
                        session.record_cycle_hit(ch);
                    }
                    if flags.check_overlay {
                        if let Some(sid) = flags.local_sheet {
                            session.for_each_overlay_in_rect(
                                sid,
                                sheet,
                                area.rect,
                                |coord, _vr, _vc, ov| {
                                    if matches!(ov, EvalScalar::Number(_)) {
                                        let underlying = sheet.get_cell(coord.row, coord.col);
                                        if underlying.value.is_empty()
                                            && underlying.formula.is_none()
                                            && !underlying.has_extra
                                        {
                                            cnt += 1;
                                        }
                                    }
                                },
                            );
                        }
                    }
                }
            }
        }
    }
    EvalValue::number(cnt as f64)
}

fn fn_counta(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let mut cnt = 0u64;
    for arg in args {
        match arg {
            EvalValue::Omitted => {
                cnt += 1;
            }
            EvalValue::Callable(_) => cnt += 1,
            EvalValue::Scalar(sc) => {
                if !sc.is_empty() {
                    cnt += 1;
                }
            }
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    if !sc.is_empty() {
                        cnt += 1;
                    }
                }
            }
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    let Some((sheet, _)) = session.resolve_target_sheet(&area.target) else {
                        continue;
                    };
                    let flags = session.area_scan_flags(&area.target, sheet, area.rect);
                    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
                    session.for_each_sheet_cell_in_rect(sheet, area.rect, |_, _, rid, cid, view| {
                        let non_empty = if let Some(sid) = flags.local_sheet {
                            if flags.check_active || flags.check_overlay {
                                let coord = rspreadsheet_model::CellCoord::new(sid, rid, cid);
                                if flags.check_active && session.active_cells.contains(&coord) {
                                    if cycle_hit.is_none() {
                                        cycle_hit = Some(coord);
                                    }
                                    true
                                } else if flags.check_overlay {
                                    if let Some(ov) = session.overlay_values.get(&coord) {
                                        !ov.is_empty()
                                    } else {
                                        !view.value.is_empty()
                                    }
                                } else {
                                    !view.value.is_empty()
                                }
                            } else {
                                !view.value.is_empty()
                            }
                        } else {
                            !view.value.is_empty()
                        };
                        if non_empty {
                            cnt += 1;
                        }
                    });
                    if let Some(ch) = cycle_hit {
                        session.record_cycle_hit(ch);
                    }
                    if flags.check_overlay {
                        if let Some(sid) = flags.local_sheet {
                            session.for_each_overlay_in_rect(
                                sid,
                                sheet,
                                area.rect,
                                |coord, _vr, _vc, ov| {
                                    if !ov.is_empty() {
                                        let underlying = sheet.get_cell(coord.row, coord.col);
                                        if underlying.value.is_empty()
                                            && underlying.formula.is_none()
                                            && !underlying.has_extra
                                        {
                                            cnt += 1;
                                        }
                                    }
                                },
                            );
                        }
                    }
                }
            }
        }
    }
    EvalValue::number(cnt as f64)
}

fn fn_countblank(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    match &args[0] {
        EvalValue::Reference(rref) => {
            if rref.areas.len() != 1 {
                return EvalValue::error(CellError::Value);
            }
            let area = &rref.areas[0];
            let Some((sheet, strings)) = session.resolve_target_sheet(&area.target) else {
                return EvalValue::error(CellError::Ref);
            };
            let total_cells =
                (area.rect.row_span() as u64).saturating_mul(area.rect.col_span() as u64);
            let flags = session.area_scan_flags(&area.target, sheet, area.rect);
            let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
            let mut non_blank = 0u64;
            session.for_each_sheet_cell_in_rect(sheet, area.rect, |_, _, rid, cid, view| {
                let is_blank = if flags.check_active || flags.check_overlay {
                    let sc = session.resolve_visited_value(
                        flags,
                        rid,
                        cid,
                        &view.value,
                        strings,
                        &mut cycle_hit,
                    );
                    matches!(sc, EvalScalar::Empty)
                        || matches!(sc, EvalScalar::Text(ref s) if s.is_empty())
                } else {
                    match view.value {
                        rspreadsheet_model::CellValue::Empty => true,
                        rspreadsheet_model::CellValue::Text(sid) => strings.get(sid).is_empty(),
                        _ => false,
                    }
                };
                if !is_blank {
                    non_blank += 1;
                }
            });
            if let Some(ch) = cycle_hit {
                session.record_cycle_hit(ch);
            }
            if flags.check_overlay {
                if let Some(sid) = flags.local_sheet {
                    session.for_each_overlay_in_rect(
                        sid,
                        sheet,
                        area.rect,
                        |coord, _vr, _vc, ov| {
                            if !matches!(ov, EvalScalar::Empty)
                                && !matches!(ov, EvalScalar::Text(s) if s.is_empty())
                            {
                                let underlying = sheet.get_cell(coord.row, coord.col);
                                if underlying.value.is_empty()
                                    && underlying.formula.is_none()
                                    && !underlying.has_extra
                                {
                                    non_blank += 1;
                                }
                            }
                        },
                    );
                }
            }
            EvalValue::number(total_cells.saturating_sub(non_blank) as f64)
        }
        other => match session.to_array(other) {
            Ok(arr) => {
                let blanks = arr
                    .values
                    .iter()
                    .filter(|sc| matches!(sc, EvalScalar::Empty) || matches!(sc, EvalScalar::Text(s) if s.is_empty()))
                    .count();
                EvalValue::number(blanks as f64)
            }
            Err(e) => EvalValue::error(e),
        },
    }
}

fn fn_average(session: &mut EvalSession<'_>, args: &[EvalValue], include_a: bool) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    if !include_a {
        if let Some(fold) = shared_fold(session, args) {
            return EvalValue::Scalar(match fold {
                Ok(f) if f.count == 0 => EvalScalar::Error(CellError::Div0),
                Ok(f) => EvalScalar::from_f64(f.sum / (f.count as f64)),
                Err(e) => EvalScalar::Error(e),
            });
        }
    }
    let mut sum = 0.0f64;
    let mut cnt = 0u64;
    match for_each_numeric_arg(session, args, include_a, &mut |n| {
        sum = excel_snap_add(sum, n);
        cnt += 1;
    }) {
        Ok(()) => {
            if cnt == 0 {
                EvalValue::error(CellError::Div0)
            } else {
                EvalValue::Scalar(EvalScalar::from_f64(sum / (cnt as f64)))
            }
        }
        Err(e) => EvalValue::error(e),
    }
}

fn fn_min_or_max(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_min: bool,
    include_a: bool,
) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    if !include_a {
        if let Some(fold) = shared_fold(session, args) {
            return EvalValue::Scalar(match fold {
                Ok(f) if f.count == 0 => EvalScalar::Number(0.0),
                Ok(f) => EvalScalar::from_f64(if is_min { f.min } else { f.max }),
                Err(e) => EvalScalar::Error(e),
            });
        }
    }
    let mut best: Option<f64> = None;
    match for_each_numeric_arg(session, args, include_a, &mut |n| {
        best = Some(match best {
            None => n,
            Some(cur) => {
                if is_min {
                    cur.min(n)
                } else {
                    cur.max(n)
                }
            }
        });
    }) {
        Ok(()) => EvalValue::Scalar(EvalScalar::from_f64(best.unwrap_or(0.0))),
        Err(e) => EvalValue::error(e),
    }
}

// Conditional Aggregations (`COUNTIF`, `COUNTIFS`, `SUMIF`, `AVERAGEIF`, `SUMIFS`, `AVERAGEIFS`, `MINIFS`, `MAXIFS`)

enum RangeOrArray<'a> {
    Ref(ResolvedArea),
    Arr(&'a Array2D),
    OwnedArr(Array2D),
}

impl<'a> RangeOrArray<'a> {
    fn from_eval(
        session: &mut EvalSession<'_>,
        val: &'a EvalValue,
        override_dims: Option<(u32, u32)>,
    ) -> Result<Self, CellError> {
        match val {
            EvalValue::Reference(rref) => {
                if rref.areas.len() != 1 {
                    return Err(CellError::Value);
                }
                let mut area = rref.areas[0].clone();
                if let Some((r_span, c_span)) = override_dims {
                    let orig_rect = area.rect;
                    area.rect.bottom_row = area
                        .rect
                        .top_row
                        .saturating_add(r_span.saturating_sub(1))
                        .min(rspreadsheet_model::EXCEL_MAX_ROWS - 1);
                    area.rect.right_col = area
                        .rect
                        .left_col
                        .saturating_add(c_span.saturating_sub(1))
                        .min(rspreadsheet_model::EXCEL_MAX_COLS - 1);
                    area.whole_row_span = false;
                    area.whole_col_span = false;
                    // Register `DynamicDep` whenever `SUMIF`/`AVERAGEIF` implicitly expands/resizes `sum_range`!
                    if area.rect != orig_rect {
                        if let SheetTarget::Local(sid) = area.target {
                            let dep = crate::eval::DynamicDep {
                                sheet: sid,
                                rect: area.rect,
                            };
                            if !session.dynamic_deps.contains(&dep) {
                                session.dynamic_deps.push(dep);
                            }
                        }
                    }
                }
                Ok(Self::Ref(area))
            }
            EvalValue::Array(arr) => Ok(Self::Arr(arr)),
            other => Ok(Self::OwnedArr(session.to_array(other)?)),
        }
    }

    fn dims(&self) -> (u32, u32) {
        match self {
            Self::Ref(area) => (area.rect.row_span(), area.rect.col_span()),
            Self::Arr(arr) => (arr.rows as u32, arr.cols as u32),
            Self::OwnedArr(arr) => (arr.rows as u32, arr.cols as u32),
        }
    }

    fn get_offset(
        &self,
        sess: &EvalSession<'_>,
        r_off: u32,
        c_off: u32,
        cycle_hit: &mut Option<rspreadsheet_model::CellCoord>,
    ) -> EvalScalar {
        match self {
            Self::Ref(area) => {
                let (sc, hit) = sess.peek_cell_at(
                    &area.target,
                    area.rect.top_row + r_off,
                    area.rect.left_col + c_off,
                );
                if cycle_hit.is_none() {
                    *cycle_hit = hit;
                }
                sc
            }
            Self::Arr(arr) => arr.get(r_off as usize, c_off as usize).clone(),
            Self::OwnedArr(arr) => arr.get(r_off as usize, c_off as usize).clone(),
        }
    }

    /// Visits populated offsets `(r_off, c_off, EvalScalar)` sparsely without redundant `read_cell_at` probes!
    fn for_each_populated<F>(
        &self,
        sess: &EvalSession<'_>,
        cycle_hit: &mut Option<rspreadsheet_model::CellCoord>,
        mut f: F,
    ) -> Result<(), CellError>
    where
        F: FnMut(u32, u32, EvalScalar, &mut Option<rspreadsheet_model::CellCoord>),
    {
        match self {
            Self::Ref(area) => {
                let Some((sheet, strings)) = sess.resolve_target_sheet(&area.target) else {
                    return Err(CellError::Ref);
                };
                let flags = sess.area_scan_flags(&area.target, sheet, area.rect);
                sess.for_each_sheet_cell_in_rect(sheet, area.rect, |vr, vc, rid, cid, view| {
                    let sc = sess.resolve_visited_value(
                        flags,
                        rid,
                        cid,
                        &view.value,
                        strings,
                        cycle_hit,
                    );
                    if !sc.is_empty() {
                        f(
                            vr - area.rect.top_row,
                            vc - area.rect.left_col,
                            sc,
                            cycle_hit,
                        );
                    }
                });
                if flags.check_active {
                    if let Some(sid) = flags.local_sheet {
                        for &ac in sess.active_cells {
                            if ac.sheet == sid {
                                let underlying = sheet.get_cell(ac.row, ac.col);
                                if underlying.value.is_empty()
                                    && underlying.formula.is_none()
                                    && !underlying.has_extra
                                {
                                    if let (Some(vr), Some(vc)) = (
                                        sheet.rows.index_of(ac.row),
                                        sheet.cols.index_of(ac.col),
                                    ) {
                                        if area.rect.contains(vr, vc) {
                                            if cycle_hit.is_none() {
                                                *cycle_hit = Some(ac);
                                            }
                                            f(
                                                vr - area.rect.top_row,
                                                vc - area.rect.left_col,
                                                EvalScalar::Error(CellError::Calc),
                                                cycle_hit,
                                            );
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                if flags.check_overlay {
                    if let Some(sid) = flags.local_sheet {
                        sess.for_each_overlay_in_rect(
                            sid,
                            sheet,
                            area.rect,
                            |coord, vr, vc, ov| {
                                if !ov.is_empty() && !sess.is_active_cell(coord) {
                                    let underlying = sheet.get_cell(coord.row, coord.col);
                                    if underlying.value.is_empty()
                                        && underlying.formula.is_none()
                                        && !underlying.has_extra
                                    {
                                        f(
                                            vr - area.rect.top_row,
                                            vc - area.rect.left_col,
                                            ov.clone(),
                                            cycle_hit,
                                        );
                                    }
                                }
                            },
                        );
                    }
                }
                Ok(())
            }
            Self::Arr(arr) => {
                for r in 0..arr.rows {
                    for c in 0..arr.cols {
                        let sc = arr.get(r, c);
                        if !sc.is_empty() {
                            f(r as u32, c as u32, sc.clone(), cycle_hit);
                        }
                    }
                }
                Ok(())
            }
            Self::OwnedArr(arr) => {
                for r in 0..arr.rows {
                    for c in 0..arr.cols {
                        let sc = arr.get(r, c);
                        if !sc.is_empty() {
                            f(r as u32, c as u32, sc.clone(), cycle_hit);
                        }
                    }
                }
                Ok(())
            }
        }
    }

    fn validate_target(&self, sess: &EvalSession<'_>) -> Result<(), CellError> {
        if let Self::Ref(area) = self {
            if sess.resolve_target_sheet(&area.target).is_none() {
                return Err(CellError::Ref);
            }
        }
        Ok(())
    }

    fn record_active_cycles(&self, sess: &EvalSession<'_>) -> bool {
        match self {
            Self::Ref(area) => sess.record_active_cycles_in_area(&area.target, area.rect),
            Self::Arr(_) | Self::OwnedArr(_) => false,
        }
    }

    fn try_exact_offsets(
        &self,
        sess: &EvalSession<'_>,
        crit: &CompiledCriteria,
        date1904: bool,
    ) -> Option<MatchedRows> {
        if let Self::Ref(area) = self {
            if let SheetTarget::Local(sid) = area.target {
                return sess.criteria_exact_offsets_in_local_1d(sid, area.rect, crit, date1904);
            }
        }
        None
    }

    fn local_1d_rect(&self) -> Option<(rspreadsheet_model::SheetId, rspreadsheet_model::VisualRect)> {
        if let Self::Ref(area) = self {
            if let SheetTarget::Local(sid) = area.target {
                if area.rect.left_col == area.rect.right_col
                    || area.rect.top_row == area.rect.bottom_row
                {
                    return Some((sid, area.rect));
                }
            }
        }
        None
    }
}

/// Checks whether all `(roa, crit)` pairs are numeric range inequalities (`<`, `<=`, `>`, `>=`) on
/// the SAME 1D local worksheet range, returning tightened `(sid, rect, low_bound, high_bound)`.
#[allow(clippy::type_complexity)]
fn extract_numeric_inequality_window(
    roas: &[RangeOrArray<'_>],
    crits: &[CompiledCriteria],
) -> Option<(
    rspreadsheet_model::SheetId,
    rspreadsheet_model::VisualRect,
    Option<(f64, bool)>,
    Option<(f64, bool)>,
)> {
    if roas.is_empty() || roas.len() != crits.len() {
        return None;
    }
    let (sid, rect) = roas[0].local_1d_rect()?;
    let mut low: Option<(f64, bool)> = None;
    let mut high: Option<(f64, bool)> = None;

    for (roa, crit) in roas.iter().zip(crits.iter()) {
        if roa.local_1d_rect()? != (sid, rect) {
            return None;
        }
        let CompiledCriteria::Numeric { op, target } = *crit else {
            return None;
        };
        match op {
            crate::criteria::CmpOp::Gt | crate::criteria::CmpOp::Ge => {
                let inc = op == crate::criteria::CmpOp::Ge;
                low = Some(match low {
                    None => (target, inc),
                    Some((cur, cur_inc)) => match excel_float_cmp(target, cur) {
                        Ordering::Greater => (target, inc),
                        Ordering::Less => (cur, cur_inc),
                        Ordering::Equal => (cur, cur_inc && inc),
                    },
                });
            }
            crate::criteria::CmpOp::Lt | crate::criteria::CmpOp::Le => {
                let inc = op == crate::criteria::CmpOp::Le;
                high = Some(match high {
                    None => (target, inc),
                    Some((cur, cur_inc)) => match excel_float_cmp(target, cur) {
                        Ordering::Less => (target, inc),
                        Ordering::Greater => (cur, cur_inc),
                        Ordering::Equal => (cur, cur_inc && inc),
                    },
                });
            }
            _ => return None,
        }
    }
    Some((sid, rect, low, high))
}

/// Pre-resolved fast reader for a `RangeOrArray` avoiding per-row `Workbook::sheet(sid)` and
/// `AreaScanFlags` lookups during `*IF` / `*IFS` inner loops.
enum FastRoaReader<'a, 'b> {
    DirectLocal {
        sheet: &'a rspreadsheet_model::SheetStore,
        strings: &'a rspreadsheet_model::StringInterner,
        top_row: u32,
        left_col: u32,
    },
    Fallback(&'b RangeOrArray<'a>),
}

impl<'a, 'b> FastRoaReader<'a, 'b> {
    fn new(sess: &'a EvalSession<'a>, roa: &'b RangeOrArray<'a>) -> Self {
        if let RangeOrArray::Ref(area) = roa {
            if let Some((sheet, strings)) = sess.resolve_target_sheet(&area.target) {
                let flags = sess.area_scan_flags(&area.target, sheet, area.rect);
                if !flags.check_active && !flags.check_overlay && !sess.track_uneval_reads {
                    return Self::DirectLocal {
                        sheet,
                        strings,
                        top_row: area.rect.top_row,
                        left_col: area.rect.left_col,
                    };
                }
            }
        }
        Self::Fallback(roa)
    }

    #[inline]
    fn get_offset(
        &self,
        sess: &EvalSession<'_>,
        r_off: u32,
        c_off: u32,
        cycle_hit: &mut Option<rspreadsheet_model::CellCoord>,
    ) -> EvalScalar {
        match *self {
            Self::DirectLocal {
                sheet,
                strings,
                top_row,
                left_col,
            } => {
                if let Some((rid, cid)) = sheet.cell_ids_at(top_row + r_off, left_col + c_off) {
                    let val = sheet.get_value(rid, cid);
                    EvalScalar::from_cell_value(&val, strings)
                } else {
                    EvalScalar::Empty
                }
            }
            Self::Fallback(roa) => roa.get_offset(sess, r_off, c_off, cycle_hit),
        }
    }
}

/// Intersects two strictly ascending sorted offset slices into `out` (galloping binary search
/// when one slice is much smaller than the other, linear merge otherwise).
enum CriteriaGrid {
    Scalar(EvalScalar),
    Array(Array2D),
}

impl CriteriaGrid {
    fn from_eval(session: &mut EvalSession<'_>, val: &EvalValue) -> Result<Self, CellError> {
        if let EvalValue::Reference(rref) = val {
            if rref.areas.len() != 1 {
                return Err(CellError::Value);
            }
            let area = &rref.areas[0];
            if session.record_active_cycles_in_area(&area.target, area.rect) {
                return Err(CellError::Calc);
            }
            if let Some(sc) = session.try_as_legacy_or_fast_scalar(val) {
                return Ok(Self::Scalar(sc));
            }
            let arr = session.materialize_area(area)?;
            return if arr.is_single() {
                Ok(Self::Scalar(
                    arr.values.into_iter().next().unwrap_or(EvalScalar::Empty),
                ))
            } else {
                Ok(Self::Array(arr))
            };
        }
        if let Some(sc) = session.try_as_fast_scalar(val) {
            return Ok(Self::Scalar(sc));
        }
        let arr = session.to_array(val)?;
        if arr.is_single() {
            Ok(Self::Scalar(
                arr.values.into_iter().next().unwrap_or(EvalScalar::Empty),
            ))
        } else {
            Ok(Self::Array(arr))
        }
    }

    #[inline]
    fn shape(&self) -> (usize, usize) {
        match self {
            Self::Scalar(_) => (1, 1),
            Self::Array(arr) => (arr.rows, arr.cols),
        }
    }

    #[inline]
    fn is_array(&self) -> bool {
        matches!(self, Self::Array(_))
    }

    /// Returns `Some(&EvalScalar)` at `(r, c)` under Excel 365 2D broadcast rules, or `None`
    /// when `(r, c)` exceeds a `>1`-sized axis (distinct from a literal `#N/A` criterion).
    #[inline]
    fn get_broadcast_checked(&self, r: usize, c: usize) -> Option<&EvalScalar> {
        match self {
            Self::Scalar(sc) => Some(sc),
            Self::Array(arr) => {
                let rr = if arr.rows == 1 { 0 } else { r };
                let cc = if arr.cols == 1 { 0 } else { c };
                if rr >= arr.rows || cc >= arr.cols {
                    None
                } else {
                    Some(arr.get(rr, cc))
                }
            }
        }
    }
}

fn compute_criteria_broadcast_shape(
    grids: &[CriteriaGrid],
) -> Result<Option<(usize, usize)>, CellError> {
    if !grids.iter().any(CriteriaGrid::is_array) {
        return Ok(None);
    }
    let mut rows = 1usize;
    let mut cols = 1usize;
    for g in grids {
        let (gr, gc) = g.shape();
        rows = rows.max(gr);
        cols = cols.max(gc);
    }
    let total = rows.checked_mul(cols).ok_or(CellError::Num)?;
    if total > MAX_ARRAY_CELLS {
        return Err(CellError::Num);
    }
    Ok(Some((rows, cols)))
}

fn collect_indexed_candidates(
    sess: &EvalSession<'_>,
    roas: &[RangeOrArray<'_>],
    crits: &[CompiledCriteria],
    date1904: bool,
) -> Option<(Vec<u32>, Vec<usize>)> {
    let mut indexed: Vec<MatchedRows> = Vec::new();
    let mut unindexed: Vec<usize> = Vec::new();
    for (idx, (roa, crit)) in roas.iter().zip(crits.iter()).enumerate() {
        if let Some(offsets) = roa.try_exact_offsets(sess, crit, date1904) {
            indexed.push(offsets);
        } else {
            unindexed.push(idx);
        }
    }
    if indexed.is_empty() {
        return None;
    }
    indexed.compact_sort_by_key(MatchedRows::len);
    let mut cur: Vec<u32> = indexed[0].offsets().collect();
    for next in &indexed[1..] {
        if cur.is_empty() {
            break;
        }
        next.retain_matched(&mut cur);
    }
    Some((cur, unindexed))
}

fn eval_countifs_single(
    session: &EvalSession<'_>,
    roas: &[RangeOrArray<'_>],
    crits: &[CompiledCriteria],
    dims: (u32, u32),
    date1904: bool,
) -> EvalScalar {
    let (r_span, c_span) = dims;

    // Per-recalc-pass sorted-column `O(log N)` fast path for numeric inequality criteria (`<, <=, >, >=`)
    if let Some((sid, rect, low, high)) = extract_numeric_inequality_window(roas, crits) {
        if let Some(Ok(sorted)) = session.cached_sorted_numbers_in_local_area(sid, rect) {
            let n = sorted.len();
            let lo = match low {
                None => 0,
                Some((v, true)) => {
                    sorted.partition_point(|&k| excel_float_cmp(k, v) == Ordering::Less)
                }
                Some((v, false)) => {
                    sorted.partition_point(|&k| excel_float_cmp(k, v) != Ordering::Greater)
                }
            };
            let hi = match high {
                None => n,
                Some((v, true)) => {
                    sorted.partition_point(|&k| excel_float_cmp(k, v) != Ordering::Greater)
                }
                Some((v, false)) => {
                    sorted.partition_point(|&k| excel_float_cmp(k, v) == Ordering::Less)
                }
            };
            return EvalScalar::Number(hi.saturating_sub(lo) as f64);
        }
    }

    // Per-recalc-pass exact criteria posting-list fast path (`O(|min_matches|)`!).
    if r_span == 1 || c_span == 1 {
        let is_vertical = c_span == 1;
        if let Some((candidates, unindexed)) =
            collect_indexed_candidates(session, roas, crits, date1904)
        {
            for roa in roas {
                if let Err(e) = roa.validate_target(session) {
                    return EvalScalar::Error(e);
                }
            }
            if unindexed.is_empty() || candidates.is_empty() {
                return EvalScalar::Number(candidates.len() as f64);
            }
            let readers: Vec<(FastRoaReader<'_, '_>, &CompiledCriteria)> = unindexed
                .iter()
                .map(|&idx| (FastRoaReader::new(session, &roas[idx]), &crits[idx]))
                .collect();
            let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
            let mut count = 0u64;
            for off in candidates {
                let (r_off, c_off) = if is_vertical { (off, 0) } else { (0, off) };
                let mut ok = true;
                for (reader, crit) in &readers {
                    let osc = reader.get_offset(session, r_off, c_off, &mut cycle_hit);
                    if !crit.matches(&osc, date1904) {
                        ok = false;
                        break;
                    }
                }
                if ok {
                    count += 1;
                }
            }
            if let Some(ch) = cycle_hit {
                session.record_cycle_hit(ch);
            }
            return EvalScalar::Number(count as f64);
        }
    }

    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;

    if let Some(driver_idx) = crits.iter().position(|c| !c.matches_empty()) {
        let other_readers: Vec<(FastRoaReader<'_, '_>, &CompiledCriteria)> = roas
            .iter()
            .zip(crits.iter())
            .enumerate()
            .filter(|&(idx, _)| idx != driver_idx)
            .map(|(_, (roa, crit))| (FastRoaReader::new(session, roa), crit))
            .collect();
        let mut count = 0u64;
        let res = roas[driver_idx].for_each_populated(
            session,
            &mut cycle_hit,
            |r_off, c_off, sc, cyc| {
                if !crits[driver_idx].matches(&sc, date1904) {
                    return;
                }
                for (reader, other_crit) in &other_readers {
                    let osc = reader.get_offset(session, r_off, c_off, cyc);
                    if !other_crit.matches(&osc, date1904) {
                        return;
                    }
                }
                count += 1;
            },
        );
        if let Some(ch) = cycle_hit {
            session.record_cycle_hit(ch);
        }
        return match res {
            Ok(()) => EvalScalar::Number(count as f64),
            Err(e) => EvalScalar::Error(e),
        };
    }

    let total_cells = (r_span as u64).saturating_mul(c_span as u64);
    let mut non_empty_coords = std::collections::HashSet::new();
    for roa in roas {
        let r = roa.for_each_populated(session, &mut cycle_hit, |r_off, c_off, _, _| {
            non_empty_coords.insert((r_off, c_off));
        });
        if let Err(e) = r {
            if let Some(ch) = cycle_hit {
                session.record_cycle_hit(ch);
            }
            return EvalScalar::Error(e);
        }
    }
    let mut failed = 0u64;
    for (r_off, c_off) in non_empty_coords {
        let all_ok = roas.iter().zip(crits.iter()).all(|(roa, crit)| {
            crit.matches(
                &roa.get_offset(session, r_off, c_off, &mut cycle_hit),
                date1904,
            )
        });
        if !all_ok {
            failed += 1;
        }
    }
    if let Some(ch) = cycle_hit {
        session.record_cycle_hit(ch);
    }
    EvalScalar::Number(total_cells.saturating_sub(failed) as f64)
}

fn fn_countif(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    fn_countifs(session, args)
}

fn fn_countifs(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() % 2 != 0 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let pair_count = args.len() / 2;

    let mut roas: Vec<RangeOrArray<'_>> = Vec::with_capacity(pair_count);
    let mut crit_grids: Vec<CriteriaGrid> = Vec::with_capacity(pair_count);
    let mut expected_dims: Option<(u32, u32)> = None;

    for p in 0..pair_count {
        let roa = match RangeOrArray::from_eval(session, &args[p * 2], None) {
            Ok(r) => r,
            Err(e) => return EvalValue::error(e),
        };
        let dims = roa.dims();
        if let Some(exp) = expected_dims {
            if dims != exp {
                return EvalValue::error(CellError::Value);
            }
        } else {
            expected_dims = Some(dims);
        }
        let grid = match CriteriaGrid::from_eval(session, &args[p * 2 + 1]) {
            Ok(g) => g,
            Err(e) => return EvalValue::error(e),
        };
        roas.push(roa);
        crit_grids.push(grid);
    }

    let Some(dims) = expected_dims else {
        return EvalValue::error(CellError::Value);
    };

    // Check EVERY referenced criteria range against `active_cells` / circular spills BEFORE
    // taking any indexed/sparse shortcut so 0-match self-cycles or 2-cell cycles never bypass `#CALC!`.
    let mut any_cycle = false;
    for roa in &roas {
        any_cycle |= roa.record_active_cycles(session);
    }
    if any_cycle {
        return EvalValue::error(CellError::Calc);
    }

    let broadcast_shape = match compute_criteria_broadcast_shape(&crit_grids) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };

    let Some((out_rows, out_cols)) = broadcast_shape else {
        let crits: Vec<CompiledCriteria> = crit_grids
            .iter()
            .map(|g| {
                let sc = g.get_broadcast_checked(0, 0).unwrap_or(&EvalScalar::Empty);
                CompiledCriteria::compile(sc, date1904)
            })
            .collect();
        return EvalValue::Scalar(eval_countifs_single(session, &roas, &crits, dims, date1904));
    };

    let mut values = Vec::with_capacity(out_rows * out_cols);
    let mut crits = Vec::with_capacity(pair_count);
    for r in 0..out_rows {
        for c in 0..out_cols {
            crits.clear();
            let mut out_of_bounds = false;
            for g in &crit_grids {
                match g.get_broadcast_checked(r, c) {
                    Some(sc) => crits.push(CompiledCriteria::compile(sc, date1904)),
                    None => {
                        out_of_bounds = true;
                        break;
                    }
                }
            }
            if out_of_bounds {
                values.push(EvalScalar::Error(CellError::NA));
            } else {
                values.push(eval_countifs_single(session, &roas, &crits, dims, date1904));
            }
        }
    }
    EvalValue::Array(Array2D::new(out_rows, out_cols, values))
}

#[inline]
fn is_empty_for_countunique(sc: &EvalScalar) -> bool {
    match sc {
        EvalScalar::Empty => true,
        EvalScalar::Text(s) => s.is_empty(),
        _ => false,
    }
}

/// Google Sheets `COUNTUNIQUE(value1, ...)`:
/// Counts distinct non-empty values across ranges, arrays, and scalars using Excel-consistent
/// Unicode case-insensitive text equality and 15-digit IEEE 754 float equality (`ScalarKey`).
/// Blank cells and empty strings (`""`) are ignored (matching Google Sheets); error values are
/// counted as distinct values while active circular references still return `#CALC!`.
fn fn_countunique(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let mut seen: std::collections::HashSet<ScalarKey> = std::collections::HashSet::new();
    for arg in args {
        match arg {
            EvalValue::Omitted => {}
            EvalValue::Callable(_) => return EvalValue::error(CellError::Calc),
            EvalValue::Scalar(sc) => {
                if !is_empty_for_countunique(sc) {
                    seen.insert(ScalarKey::from_scalar(sc));
                }
            }
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    if !is_empty_for_countunique(sc) {
                        seen.insert(ScalarKey::from_scalar(sc));
                    }
                }
            }
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    let Some((sheet, strings)) = session.resolve_target_sheet(&area.target) else {
                        return EvalValue::error(CellError::Ref);
                    };
                    if session.record_active_cycles_in_area(&area.target, area.rect) {
                        return EvalValue::error(CellError::Calc);
                    }
                    let flags = session.area_scan_flags(&area.target, sheet, area.rect);
                    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
                    session.for_each_sheet_cell_in_rect(sheet, area.rect, |_, _, rid, cid, view| {
                        let sc = session.resolve_visited_value(
                            flags,
                            rid,
                            cid,
                            &view.value,
                            strings,
                            &mut cycle_hit,
                        );
                        if !is_empty_for_countunique(&sc) {
                            seen.insert(ScalarKey::from_scalar(&sc));
                        }
                    });
                    if let Some(ch) = cycle_hit {
                        session.record_cycle_hit(ch);
                        return EvalValue::error(CellError::Calc);
                    }
                    if flags.check_overlay {
                        if let Some(sid) = flags.local_sheet {
                            session.for_each_overlay_in_rect(
                                sid,
                                sheet,
                                area.rect,
                                |coord, _vr, _vc, ov| {
                                    if !is_empty_for_countunique(ov) {
                                        let underlying = sheet.get_cell(coord.row, coord.col);
                                        if underlying.value.is_empty()
                                            && underlying.formula.is_none()
                                            && !underlying.has_extra
                                        {
                                            seen.insert(ScalarKey::from_scalar(ov));
                                        }
                                    }
                                },
                            );
                        }
                    }
                }
            }
        }
    }
    EvalValue::number(seen.len() as f64)
}

fn eval_countuniqueifs_single(
    session: &EvalSession<'_>,
    count_roa: &RangeOrArray<'_>,
    roas: &[RangeOrArray<'_>],
    crits: &[CompiledCriteria],
    dims: (u32, u32),
    date1904: bool,
) -> EvalScalar {
    if dims.0 == 1 || dims.1 == 1 {
        let is_vertical = dims.1 == 1;
        if let Some((candidates, unindexed)) =
            collect_indexed_candidates(session, roas, crits, date1904)
        {
            let count_reader = FastRoaReader::new(session, count_roa);
            let unindexed_readers: Vec<(FastRoaReader<'_, '_>, &CompiledCriteria)> = unindexed
                .iter()
                .map(|&idx| (FastRoaReader::new(session, &roas[idx]), &crits[idx]))
                .collect();
            let mut seen: std::collections::HashSet<ScalarKey> = std::collections::HashSet::new();
            let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;

            for off in candidates {
                let (r_off, c_off) = if is_vertical { (off, 0) } else { (0, off) };
                let mut ok = true;
                for (reader, crit) in &unindexed_readers {
                    if !crit.matches(
                        &reader.get_offset(session, r_off, c_off, &mut cycle_hit),
                        date1904,
                    ) {
                        ok = false;
                        break;
                    }
                }
                if !ok {
                    continue;
                }
                let v_sc = count_reader.get_offset(session, r_off, c_off, &mut cycle_hit);
                if !is_empty_for_countunique(&v_sc) {
                    seen.insert(ScalarKey::from_scalar(&v_sc));
                }
            }
            if let Some(ch) = cycle_hit {
                session.record_cycle_hit(ch);
            }
            return EvalScalar::Number(seen.len() as f64);
        }
    }

    let crit_readers: Vec<(FastRoaReader<'_, '_>, &CompiledCriteria)> = roas
        .iter()
        .zip(crits.iter())
        .map(|(croa, crit)| (FastRoaReader::new(session, croa), crit))
        .collect();
    let mut seen: std::collections::HashSet<ScalarKey> = std::collections::HashSet::new();
    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;

    let res = count_roa.for_each_populated(session, &mut cycle_hit, |r_off, c_off, v_sc, cyc| {
        if is_empty_for_countunique(&v_sc) {
            return;
        }
        for (reader, crit) in &crit_readers {
            if !crit.matches(&reader.get_offset(session, r_off, c_off, cyc), date1904) {
                return;
            }
        }
        seen.insert(ScalarKey::from_scalar(&v_sc));
    });
    if let Some(ch) = cycle_hit {
        session.record_cycle_hit(ch);
    }
    match res {
        Ok(()) => EvalScalar::Number(seen.len() as f64),
        Err(e) => EvalScalar::Error(e),
    }
}

/// Google Sheets `COUNTUNIQUEIFS(count_range, criteria_range1, criterion1, ...)`:
/// Counts distinct non-empty values in `count_range` at positions satisfying every
/// `(criteria_range, criterion)` pair, preserving `record_active_cycles_in_area` safety.
fn fn_countuniqueifs(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 || (args.len() - 1) % 2 != 0 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let count_roa = match RangeOrArray::from_eval(session, &args[0], None) {
        Ok(r) => r,
        Err(e) => return EvalValue::error(e),
    };
    let dims = count_roa.dims();
    let pair_count = (args.len() - 1) / 2;

    let mut roas: Vec<RangeOrArray<'_>> = Vec::with_capacity(pair_count);
    let mut crit_grids: Vec<CriteriaGrid> = Vec::with_capacity(pair_count);
    for p in 0..pair_count {
        let croa = match RangeOrArray::from_eval(session, &args[1 + p * 2], None) {
            Ok(r) => r,
            Err(e) => return EvalValue::error(e),
        };
        if croa.dims() != dims {
            return EvalValue::error(CellError::Value);
        }
        let grid = match CriteriaGrid::from_eval(session, &args[2 + p * 2]) {
            Ok(g) => g,
            Err(e) => return EvalValue::error(e),
        };
        roas.push(croa);
        crit_grids.push(grid);
    }

    let mut any_cycle = count_roa.record_active_cycles(session);
    for croa in &roas {
        any_cycle |= croa.record_active_cycles(session);
    }
    if any_cycle {
        return EvalValue::error(CellError::Calc);
    }

    if let Err(e) = count_roa.validate_target(session) {
        return EvalValue::error(e);
    }
    for croa in &roas {
        if let Err(e) = croa.validate_target(session) {
            return EvalValue::error(e);
        }
    }

    let broadcast_shape = match compute_criteria_broadcast_shape(&crit_grids) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };

    let Some((out_rows, out_cols)) = broadcast_shape else {
        let crits: Vec<CompiledCriteria> = crit_grids
            .iter()
            .map(|g| {
                let sc = g.get_broadcast_checked(0, 0).unwrap_or(&EvalScalar::Empty);
                CompiledCriteria::compile(sc, date1904)
            })
            .collect();
        return EvalValue::Scalar(eval_countuniqueifs_single(
            session, &count_roa, &roas, &crits, dims, date1904,
        ));
    };

    let mut values = Vec::with_capacity(out_rows * out_cols);
    let mut crits = Vec::with_capacity(pair_count);
    for r in 0..out_rows {
        for c in 0..out_cols {
            crits.clear();
            let mut out_of_bounds = false;
            for g in &crit_grids {
                match g.get_broadcast_checked(r, c) {
                    Some(sc) => crits.push(CompiledCriteria::compile(sc, date1904)),
                    None => {
                        out_of_bounds = true;
                        break;
                    }
                }
            }
            if out_of_bounds {
                values.push(EvalScalar::Error(CellError::NA));
            } else {
                values.push(eval_countuniqueifs_single(
                    session, &count_roa, &roas, &crits, dims, date1904,
                ));
            }
        }
    }
    EvalValue::Array(Array2D::new(out_rows, out_cols, values))
}

fn eval_sumif_or_averageif_single(
    session: &EvalSession<'_>,
    crit_roa: &RangeOrArray<'_>,
    val_roa: &RangeOrArray<'_>,
    crit: &CompiledCriteria,
    dims: (u32, u32),
    is_average: bool,
    date1904: bool,
) -> EvalScalar {
    // Per-recalc-pass sorted prefix-sum `O(log N)` fast path for numeric inequality criteria!
    if let (Some((c_sid, c_rect)), Some((t_sid, t_rect))) =
        (crit_roa.local_1d_rect(), val_roa.local_1d_rect())
    {
        if let CompiledCriteria::Numeric { op, target } = *crit {
            let bounds = match op {
                crate::criteria::CmpOp::Gt => Some((Some((target, false)), None)),
                crate::criteria::CmpOp::Ge => Some((Some((target, true)), None)),
                crate::criteria::CmpOp::Lt => Some((None, Some((target, false)))),
                crate::criteria::CmpOp::Le => Some((None, Some((target, true)))),
                _ => None,
            };
            if let Some((low, high)) = bounds {
                if let Some((sum, cnt, _, _)) = session.query_sorted_agg_pair_local_1d(
                    c_sid, c_rect, t_sid, t_rect, low, high,
                ) {
                    return if is_average {
                        if cnt == 0 {
                            EvalScalar::Error(CellError::Div0)
                        } else {
                            EvalScalar::from_f64(sum / (cnt as f64))
                        }
                    } else {
                        EvalScalar::from_f64(sum)
                    };
                }
            }
        }
    }

    // Per-recalc-pass exact criteria posting-list fast path!
    if dims.0 == 1 || dims.1 == 1 {
        let is_vertical = dims.1 == 1;
        if let Some(offsets) = crit_roa.try_exact_offsets(session, crit, date1904) {
            if let Err(e) = val_roa.validate_target(session) {
                return EvalScalar::Error(e);
            }
            let val_reader = FastRoaReader::new(session, val_roa);
            let mut sum = 0.0f64;
            let mut cnt = 0u64;
            let mut err_hit: Option<CellError> = None;
            let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
            for off in offsets.offsets() {
                let (r_off, c_off) = if is_vertical { (off, 0) } else { (0, off) };
                match val_reader.get_offset(session, r_off, c_off, &mut cycle_hit) {
                    EvalScalar::Error(e) => {
                        err_hit = Some(e);
                        break;
                    }
                    EvalScalar::Number(n) => {
                        sum = excel_snap_add(sum, n);
                        cnt += 1;
                    }
                    _ => {}
                }
            }
            if let Some(ch) = cycle_hit {
                session.record_cycle_hit(ch);
            }
            if let Some(e) = err_hit {
                return EvalScalar::Error(e);
            }
            return if is_average {
                if cnt == 0 {
                    EvalScalar::Error(CellError::Div0)
                } else {
                    EvalScalar::from_f64(sum / (cnt as f64))
                }
            } else {
                EvalScalar::from_f64(sum)
            };
        }
    }

    let crit_reader = FastRoaReader::new(session, crit_roa);
    let mut sum = 0.0f64;
    let mut cnt = 0u64;
    let mut err_hit: Option<CellError> = None;
    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;

    let res = val_roa.for_each_populated(session, &mut cycle_hit, |r_off, c_off, v_sc, cyc| {
        if err_hit.is_some() {
            return;
        }
        let c_sc = crit_reader.get_offset(session, r_off, c_off, cyc);
        if crit.matches(&c_sc, date1904) {
            match v_sc {
                EvalScalar::Error(e) => err_hit = Some(e),
                EvalScalar::Number(n) => {
                    sum = excel_snap_add(sum, n);
                    cnt += 1;
                }
                _ => {}
            }
        }
    });
    if let Some(ch) = cycle_hit {
        session.record_cycle_hit(ch);
    }

    if let Err(e) = res {
        return EvalScalar::Error(e);
    }
    if let Some(e) = err_hit {
        return EvalScalar::Error(e);
    }
    if is_average {
        if cnt == 0 {
            EvalScalar::Error(CellError::Div0)
        } else {
            EvalScalar::from_f64(sum / (cnt as f64))
        }
    } else {
        EvalScalar::from_f64(sum)
    }
}

fn fn_sumif_or_averageif(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_average: bool,
) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let crit_roa = match RangeOrArray::from_eval(session, &args[0], None) {
        Ok(r) => r,
        Err(e) => return EvalValue::error(e),
    };
    let dims = crit_roa.dims();
    let crit_grid = match CriteriaGrid::from_eval(session, &args[1]) {
        Ok(g) => g,
        Err(e) => return EvalValue::error(e),
    };

    let val_roa = match args.get(2) {
        None | Some(EvalValue::Omitted) => match RangeOrArray::from_eval(session, &args[0], None) {
            Ok(r) => r,
            Err(e) => return EvalValue::error(e),
        },
        Some(v) => match RangeOrArray::from_eval(session, v, Some(dims)) {
            Ok(r) => r,
            Err(e) => return EvalValue::error(e),
        },
    };
    if val_roa.dims() != dims {
        return EvalValue::error(CellError::Value);
    }

    // Check BOTH criteria and value ranges against `active_cells` / circular spills BEFORE
    // taking any indexed/sparse shortcut.
    let c1 = crit_roa.record_active_cycles(session);
    let c2 = val_roa.record_active_cycles(session);
    if c1 || c2 {
        return EvalValue::error(CellError::Calc);
    }

    match crit_grid {
        CriteriaGrid::Scalar(sc) => {
            let crit = CompiledCriteria::compile(&sc, date1904);
            EvalValue::Scalar(eval_sumif_or_averageif_single(
                session, &crit_roa, &val_roa, &crit, dims, is_average, date1904,
            ))
        }
        CriteriaGrid::Array(arr) => {
            if arr
                .rows
                .checked_mul(arr.cols)
                .map_or(true, |n| n > MAX_ARRAY_CELLS)
            {
                return EvalValue::error(CellError::Num);
            }
            let values: Vec<EvalScalar> = arr
                .values
                .iter()
                .map(|sc| {
                    let crit = CompiledCriteria::compile(sc, date1904);
                    eval_sumif_or_averageif_single(
                        session, &crit_roa, &val_roa, &crit, dims, is_average, date1904,
                    )
                })
                .collect();
            EvalValue::Array(Array2D::new(arr.rows, arr.cols, values))
        }
    }
}

#[derive(Clone, Copy)]
enum IfsOp {
    Sum,
    Average,
    Min,
    Max,
}

fn eval_multi_ifs_single(
    session: &EvalSession<'_>,
    val_roa: &RangeOrArray<'_>,
    roas: &[RangeOrArray<'_>],
    crits: &[CompiledCriteria],
    dims: (u32, u32),
    op: IfsOp,
    date1904: bool,
) -> EvalScalar {
    // Per-recalc-pass sorted prefix/suffix `O(log N)` fast path for numeric inequality criteria!
    if let (Some((c_sid, c_rect, low, high)), Some((t_sid, t_rect))) = (
        extract_numeric_inequality_window(roas, crits),
        val_roa.local_1d_rect(),
    ) {
        if let Some((sum, cnt, min_opt, max_opt)) =
            session.query_sorted_agg_pair_local_1d(c_sid, c_rect, t_sid, t_rect, low, high)
        {
            match op {
                IfsOp::Sum => return EvalScalar::from_f64(sum),
                IfsOp::Average => {
                    return if cnt == 0 {
                        EvalScalar::Error(CellError::Div0)
                    } else {
                        EvalScalar::from_f64(sum / (cnt as f64))
                    };
                }
                IfsOp::Min => {
                    if cnt == 0 {
                        return EvalScalar::Number(0.0);
                    }
                    if let Some(m) = min_opt {
                        return EvalScalar::from_f64(m);
                    }
                }
                IfsOp::Max => {
                    if cnt == 0 {
                        return EvalScalar::Number(0.0);
                    }
                    if let Some(m) = max_opt {
                        return EvalScalar::from_f64(m);
                    }
                }
            }
        }
    }

    // Per-recalc-pass exact criteria posting-list fast path (`O(|min_matches|)`!).
    if dims.0 == 1 || dims.1 == 1 {
        let is_vertical = dims.1 == 1;
        if let Some((candidates, unindexed)) =
            collect_indexed_candidates(session, roas, crits, date1904)
        {
            if let Err(e) = val_roa.validate_target(session) {
                return EvalScalar::Error(e);
            }
            for croa in roas {
                if let Err(e) = croa.validate_target(session) {
                    return EvalScalar::Error(e);
                }
            }
            let val_reader = FastRoaReader::new(session, val_roa);
            let unindexed_readers: Vec<(FastRoaReader<'_, '_>, &CompiledCriteria)> = unindexed
                .iter()
                .map(|&idx| (FastRoaReader::new(session, &roas[idx]), &crits[idx]))
                .collect();
            let mut sum = 0.0f64;
            let mut cnt = 0u64;
            let mut best: Option<f64> = None;
            let mut err_hit: Option<CellError> = None;
            let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;

            for off in candidates {
                let (r_off, c_off) = if is_vertical { (off, 0) } else { (0, off) };
                let mut ok = true;
                for (reader, crit) in &unindexed_readers {
                    if !crit.matches(
                        &reader.get_offset(session, r_off, c_off, &mut cycle_hit),
                        date1904,
                    ) {
                        ok = false;
                        break;
                    }
                }
                if !ok {
                    continue;
                }
                match val_reader.get_offset(session, r_off, c_off, &mut cycle_hit) {
                    EvalScalar::Error(e) => {
                        err_hit = Some(e);
                        break;
                    }
                    EvalScalar::Number(n) => {
                        sum = excel_snap_add(sum, n);
                        cnt += 1;
                        best = Some(match best {
                            None => n,
                            Some(cur) => match op {
                                IfsOp::Min => cur.min(n),
                                IfsOp::Max => cur.max(n),
                                _ => cur,
                            },
                        });
                    }
                    _ => {}
                }
            }
            if let Some(ch) = cycle_hit {
                session.record_cycle_hit(ch);
            }
            if let Some(e) = err_hit {
                return EvalScalar::Error(e);
            }
            return match op {
                IfsOp::Sum => EvalScalar::from_f64(sum),
                IfsOp::Average => {
                    if cnt == 0 {
                        EvalScalar::Error(CellError::Div0)
                    } else {
                        EvalScalar::from_f64(sum / (cnt as f64))
                    }
                }
                IfsOp::Min | IfsOp::Max => EvalScalar::from_f64(best.unwrap_or(0.0)),
            };
        }
    }

    let crit_readers: Vec<(FastRoaReader<'_, '_>, &CompiledCriteria)> = roas
        .iter()
        .zip(crits.iter())
        .map(|(croa, crit)| (FastRoaReader::new(session, croa), crit))
        .collect();
    let mut sum = 0.0f64;
    let mut cnt = 0u64;
    let mut best: Option<f64> = None;
    let mut err_hit: Option<CellError> = None;
    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;

    let res = val_roa.for_each_populated(session, &mut cycle_hit, |r_off, c_off, v_sc, cyc| {
        if err_hit.is_some() {
            return;
        }
        for (reader, crit) in &crit_readers {
            if !crit.matches(&reader.get_offset(session, r_off, c_off, cyc), date1904) {
                return;
            }
        }
        match v_sc {
            EvalScalar::Error(e) => err_hit = Some(e),
            EvalScalar::Number(n) => {
                sum = excel_snap_add(sum, n);
                cnt += 1;
                best = Some(match best {
                    None => n,
                    Some(cur) => match op {
                        IfsOp::Min => cur.min(n),
                        IfsOp::Max => cur.max(n),
                        _ => cur,
                    },
                });
            }
            _ => {}
        }
    });
    if let Some(ch) = cycle_hit {
        session.record_cycle_hit(ch);
    }

    if let Err(e) = res {
        return EvalScalar::Error(e);
    }
    if let Some(e) = err_hit {
        return EvalScalar::Error(e);
    }

    match op {
        IfsOp::Sum => EvalScalar::from_f64(sum),
        IfsOp::Average => {
            if cnt == 0 {
                EvalScalar::Error(CellError::Div0)
            } else {
                EvalScalar::from_f64(sum / (cnt as f64))
            }
        }
        IfsOp::Min | IfsOp::Max => EvalScalar::from_f64(best.unwrap_or(0.0)),
    }
}

fn fn_multi_ifs(session: &mut EvalSession<'_>, args: &[EvalValue], op: IfsOp) -> EvalValue {
    if args.len() < 3 || (args.len() - 1) % 2 != 0 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let val_roa = match RangeOrArray::from_eval(session, &args[0], None) {
        Ok(r) => r,
        Err(e) => return EvalValue::error(e),
    };
    let dims = val_roa.dims();
    let pair_count = (args.len() - 1) / 2;

    let mut roas: Vec<RangeOrArray<'_>> = Vec::with_capacity(pair_count);
    let mut crit_grids: Vec<CriteriaGrid> = Vec::with_capacity(pair_count);
    for p in 0..pair_count {
        let croa = match RangeOrArray::from_eval(session, &args[1 + p * 2], None) {
            Ok(r) => r,
            Err(e) => return EvalValue::error(e),
        };
        if croa.dims() != dims {
            return EvalValue::error(CellError::Value);
        }
        let grid = match CriteriaGrid::from_eval(session, &args[2 + p * 2]) {
            Ok(g) => g,
            Err(e) => return EvalValue::error(e),
        };
        roas.push(croa);
        crit_grids.push(grid);
    }

    // Check `val_roa` and ALL criteria ranges against `active_cells` / circular spills BEFORE
    // taking any indexed/sparse shortcut.
    let mut any_cycle = val_roa.record_active_cycles(session);
    for croa in &roas {
        any_cycle |= croa.record_active_cycles(session);
    }
    if any_cycle {
        return EvalValue::error(CellError::Calc);
    }

    let broadcast_shape = match compute_criteria_broadcast_shape(&crit_grids) {
        Ok(s) => s,
        Err(e) => return EvalValue::error(e),
    };

    let Some((out_rows, out_cols)) = broadcast_shape else {
        let crits: Vec<CompiledCriteria> = crit_grids
            .iter()
            .map(|g| {
                let sc = g.get_broadcast_checked(0, 0).unwrap_or(&EvalScalar::Empty);
                CompiledCriteria::compile(sc, date1904)
            })
            .collect();
        return EvalValue::Scalar(eval_multi_ifs_single(
            session, &val_roa, &roas, &crits, dims, op, date1904,
        ));
    };

    let mut values = Vec::with_capacity(out_rows * out_cols);
    let mut crits = Vec::with_capacity(pair_count);
    for r in 0..out_rows {
        for c in 0..out_cols {
            crits.clear();
            let mut out_of_bounds = false;
            for g in &crit_grids {
                match g.get_broadcast_checked(r, c) {
                    Some(sc) => crits.push(CompiledCriteria::compile(sc, date1904)),
                    None => {
                        out_of_bounds = true;
                        break;
                    }
                }
            }
            if out_of_bounds {
                values.push(EvalScalar::Error(CellError::NA));
            } else {
                values.push(eval_multi_ifs_single(
                    session, &val_roa, &roas, &crits, dims, op, date1904,
                ));
            }
        }
    }
    EvalValue::Array(Array2D::new(out_rows, out_cols, values))
}

// `SUBTOTAL` & `AGGREGATE`

fn fn_subtotal(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 {
        return EvalValue::error(CellError::Value);
    }
    let fn_num = match session.to_scalar(&args[0]).to_i64_trunc(session.date1904()) {
        Ok(n) => n,
        Err(e) => return EvalValue::error(e),
    };
    let (base_fn, skipped_rows) = if (1..=11).contains(&fn_num) {
        (fn_num, SkippedRows::Filtered)
    } else if (101..=111).contains(&fn_num) {
        (fn_num - 100, SkippedRows::Hidden)
    } else {
        return EvalValue::error(CellError::Value);
    };
    eval_subtotal_core(session, base_fn, skipped_rows, true, false, &args[1..], None)
}

/// The reference form of `AGGREGATE` and `SUBTOTAL` take cells, never computed values.
fn is_reference_or_error(arg: &EvalValue) -> bool {
    matches!(
        arg,
        EvalValue::Reference(_) | EvalValue::Scalar(EvalScalar::Error(_))
    )
}

fn fn_aggregate(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let fn_num = match session.to_scalar(&args[0]).to_i64_trunc(date1904) {
        Ok(n) if (1..=19).contains(&n) => n,
        Ok(_) => return EvalValue::error(CellError::Value),
        Err(e) => return EvalValue::error(e),
    };
    let options = match session.to_scalar(&args[1]).to_i64_trunc(date1904) {
        Ok(o) if (0..=7).contains(&o) => o,
        Ok(_) => return EvalValue::error(CellError::Value),
        Err(e) => return EvalValue::error(e),
    };

    let skip_nested = matches!(options, 0..=3);
    let skipped_rows = if matches!(options, 1 | 3 | 5 | 7) {
        SkippedRows::Hidden
    } else {
        SkippedRows::None
    };
    let ignore_errors = matches!(options, 2 | 3 | 6 | 7);

    if fn_num < 14 && args[2..].iter().any(|a| !is_reference_or_error(a)) {
        return EvalValue::error(CellError::Value);
    }

    if fn_num >= 14 {
        // Array form with required `k` parameter: `AGGREGATE(14..19, options, array, k)`
        if args.len() != 4 {
            return EvalValue::error(CellError::Value);
        }
        // An error in `k` is not passed on, and `LARGE` takes a fraction as the next whole number.
        let k_val = match session.to_scalar(&args[3]).to_number(date1904) {
            Ok(k) if fn_num == 14 => k.ceil(),
            Ok(k) => k,
            Err(_) => return EvalValue::error(CellError::Value),
        };
        eval_subtotal_core(
            session,
            fn_num,
            skipped_rows,
            skip_nested,
            ignore_errors,
            &args[2..3],
            Some(k_val),
        )
    } else {
        eval_subtotal_core(
            session,
            fn_num,
            skipped_rows,
            skip_nested,
            ignore_errors,
            &args[2..],
            None,
        )
    }
}

fn eval_subtotal_core(
    session: &mut EvalSession<'_>,
    base_fn: i64,
    skipped_rows: SkippedRows,
    skip_nested: bool,
    ignore_errors: bool,
    refs: &[EvalValue],
    k_param: Option<f64>,
) -> EvalValue {
    // Function 3 (`COUNTA`) counts non-empty cells (including text!)
    if base_fn == 3 {
        let mut count = 0u64;
        for rarg in refs {
            match rarg {
                EvalValue::Reference(rref) => {
                    for area in &rref.areas {
                        let Some((sheet, strings)) = session.resolve_target_sheet(&area.target)
                        else {
                            if !ignore_errors {
                                return EvalValue::error(CellError::Ref);
                            }
                            continue;
                        };
                        let flags = session.area_scan_flags(&area.target, sheet, area.rect);
                        let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
                        session.for_each_sheet_cell_in_rect(
                            sheet,
                            area.rect,
                            |_, _, rid, cid, view| {
                                if skipped_rows.skips(sheet, rid) {
                                    return;
                                }
                                if skip_nested {
                                    let fid_opt = view.formula.or_else(|| {
                                        flags.local_sheet.and_then(|sid| {
                                            session.graph.formula_id_at((sid, rid, cid))
                                        })
                                    });
                                    if let Some(fid) = fid_opt {
                                        if formula_contains_subtotal_or_aggregate(session, fid) {
                                            return;
                                        }
                                    }
                                }
                                let sc = session.resolve_visited_value(
                                    flags,
                                    rid,
                                    cid,
                                    &view.value,
                                    strings,
                                    &mut cycle_hit,
                                );
                                if !sc.is_empty() && !(ignore_errors && sc.as_error().is_some()) {
                                    count += 1;
                                }
                            },
                        );
                        if let Some(ch) = cycle_hit {
                            session.record_cycle_hit(ch);
                        }
                        if flags.check_overlay {
                            if let Some(sid) = flags.local_sheet {
                                session.for_each_overlay_in_rect(
                                    sid,
                                    sheet,
                                    area.rect,
                                    |coord, vr, vc, ov| {
                                        let underlying = sheet.get_cell(coord.row, coord.col);
                                        if underlying.value.is_empty()
                                            && underlying.formula.is_none()
                                            && !underlying.has_extra
                                        {
                                            if skipped_rows.skips(sheet, coord.row) {
                                                return;
                                            }
                                            if skip_nested {
                                                if let Some(fid) = session
                                                    .formula_id_at_visual(&area.target, vr, vc)
                                                {
                                                    if formula_contains_subtotal_or_aggregate(
                                                        session, fid,
                                                    ) {
                                                        return;
                                                    }
                                                }
                                            }
                                            if !ov.is_empty()
                                                && !(ignore_errors && ov.as_error().is_some())
                                            {
                                                count += 1;
                                            }
                                        }
                                    },
                                );
                            }
                        }
                    }
                }
                other => match session.to_array(other) {
                    Ok(arr) => {
                        for sc in &arr.values {
                            if !sc.is_empty() && !(ignore_errors && sc.as_error().is_some()) {
                                count += 1;
                            }
                        }
                    }
                    Err(e) if !ignore_errors => return EvalValue::error(e),
                    Err(_) => {}
                },
            }
        }
        return EvalValue::number(count as f64);
    }

    // Function 2 (`COUNT`) ignores errors even when `ignore_errors == false`!
    let eff_ignore_errors = ignore_errors || base_fn == 2;
    let mut nums = Vec::new();
    let date1904 = session.date1904();

    for rarg in refs {
        match rarg {
            EvalValue::Omitted => {}
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    let res = if base_fn == 13 {
                        visit_area_numbers_row_major(
                            session,
                            area,
                            skipped_rows,
                            skip_nested,
                            eff_ignore_errors,
                            &mut |n| nums.push(n),
                        )
                    } else {
                        visit_area_numbers(
                            session,
                            area,
                            false,
                            skipped_rows,
                            skip_nested,
                            eff_ignore_errors,
                            &mut |n| nums.push(n),
                        )
                    };
                    if let Err(e) = res {
                        return EvalValue::error(e);
                    }
                }
            }
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    match sc {
                        EvalScalar::Error(e) if !eff_ignore_errors => return EvalValue::error(*e),
                        EvalScalar::Number(n) => nums.push(*n),
                        _ => {}
                    }
                }
            }
            EvalValue::Scalar(sc) => {
                if !sc.is_empty() {
                    match sc.to_number(date1904) {
                        Ok(n) => nums.push(n),
                        Err(e) if !eff_ignore_errors => return EvalValue::error(e),
                        Err(_) => {}
                    }
                }
            }
            EvalValue::Callable(_) => {
                if !eff_ignore_errors {
                    return EvalValue::error(CellError::Calc);
                }
            }
        }
    }

    match base_fn {
        1 => {
            if nums.is_empty() {
                EvalValue::error(CellError::Div0)
            } else {
                let sum = nums.iter().fold(0.0, |a, &b| excel_snap_add(a, b));
                EvalValue::Scalar(EvalScalar::from_f64(sum / (nums.len() as f64)))
            }
        }
        2 => EvalValue::number(nums.len() as f64),
        4 => EvalValue::Scalar(EvalScalar::from_f64(
            nums.into_iter().reduce(f64::max).unwrap_or(0.0),
        )),
        5 => EvalValue::Scalar(EvalScalar::from_f64(
            nums.into_iter().reduce(f64::min).unwrap_or(0.0),
        )),
        6 => EvalValue::Scalar(EvalScalar::from_f64(if nums.is_empty() {
            0.0
        } else {
            nums.into_iter().product()
        })),
        7 => compute_var_or_stdev(&nums, true, true),
        8 => compute_var_or_stdev(&nums, false, true),
        9 => EvalValue::Scalar(EvalScalar::from_f64(
            nums.into_iter().fold(0.0, excel_snap_add),
        )),
        10 => compute_var_or_stdev(&nums, true, false),
        11 => compute_var_or_stdev(&nums, false, false),
        12 => compute_median(&mut nums),
        13 => compute_mode_sngl(&nums),
        14 => compute_kth(&mut nums, k_param.unwrap_or(1.0), true),
        15 => compute_kth(&mut nums, k_param.unwrap_or(1.0), false),
        16 => compute_percentile(&mut nums, k_param.unwrap_or(0.5), false),
        17 => compute_quartile(&mut nums, k_param.unwrap_or(0.0), false),
        18 => compute_percentile(&mut nums, k_param.unwrap_or(0.5), true),
        19 => compute_quartile(&mut nums, k_param.unwrap_or(1.0), true),
        _ => EvalValue::error(CellError::Value),
    }
}

// Matrix & `SUMPRODUCT`

fn fn_sumproduct(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let mut arrays = Vec::with_capacity(args.len());
    for arg in args {
        let arr = match session.to_array(arg) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        };
        arrays.push(arr);
    }
    let rows = arrays[0].rows;
    let cols = arrays[0].cols;
    for arr in &arrays[1..] {
        if arr.rows != rows || arr.cols != cols {
            return EvalValue::error(CellError::Value);
        }
    }

    let mut sum = 0.0f64;
    for i in 0..(rows * cols) {
        let mut prod = 1.0f64;
        for arr in &arrays {
            match &arr.values[i] {
                EvalScalar::Error(e) => return EvalValue::error(*e),
                EvalScalar::Number(n) => prod *= *n,
                // Excel `SUMPRODUCT` treats text, booleans, and empty cells inside arrays as `0.0`!
                _ => prod = 0.0,
            }
        }
        sum = excel_snap_add(sum, prod);
    }
    EvalValue::Scalar(EvalScalar::from_f64(sum))
}

fn fn_mmult(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let a = match session.to_array(&args[0]) {
        Ok(m) => m,
        Err(e) => return EvalValue::error(e),
    };
    let b = match session.to_array(&args[1]) {
        Ok(m) => m,
        Err(e) => return EvalValue::error(e),
    };
    if a.cols != b.rows {
        return EvalValue::error(CellError::Value);
    }
    let m = a.rows;
    let k_dim = a.cols;
    let n = b.cols;
    match m.checked_mul(n) {
        Some(cells) if cells <= 4_194_304 => {}
        _ => return EvalValue::error(CellError::Num),
    }

    // Every element in `MMULT` must be strictly numeric (`Empty`, `Text`, or `Bool` -> `#VALUE!`, `Error` propagates!).
    let mut a_f64 = Vec::with_capacity(a.values.len());
    for sc in &a.values {
        match *sc {
            EvalScalar::Number(v) => a_f64.push(v),
            EvalScalar::Error(e) => return EvalValue::error(e),
            _ => return EvalValue::error(CellError::Value),
        }
    }
    let mut b_f64 = Vec::with_capacity(b.values.len());
    for sc in &b.values {
        match *sc {
            EvalScalar::Number(v) => b_f64.push(v),
            EvalScalar::Error(e) => return EvalValue::error(e),
            _ => return EvalValue::error(CellError::Value),
        }
    }

    // Cache-friendly `i-p-j` loop order (contiguous row slices for auto-vectorization).
    let mut acc = vec![0.0f64; m * n];
    for i in 0..m {
        let a_row = &a_f64[i * k_dim..(i + 1) * k_dim];
        let c_row = &mut acc[i * n..(i + 1) * n];
        for p in 0..k_dim {
            let va = a_row[p];
            if va == 0.0 {
                continue;
            }
            let b_row = &b_f64[p * n..(p + 1) * n];
            for j in 0..n {
                c_row[j] += va * b_row[j];
            }
        }
    }
    let out: Vec<EvalScalar> = acc.into_iter().map(EvalScalar::from_f64).collect();
    EvalValue::Array(Array2D::new(m, n, out))
}

fn fn_munit(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let n = match session.to_scalar(&args[0]).to_i64_trunc(session.date1904()) {
        Ok(k) if k >= 1 => match usize::try_from(k) {
            Ok(v) => v,
            Err(_) => return EvalValue::error(CellError::Num),
        },
        Ok(_) => return EvalValue::error(CellError::Value),
        Err(e) => return EvalValue::error(e),
    };
    let total = match n.checked_mul(n) {
        Some(cells) if cells <= 4_194_304 => cells,
        _ => return EvalValue::error(CellError::Num),
    };
    let mut out = vec![EvalScalar::Number(0.0); total];
    for i in 0..n {
        out[i * n + i] = EvalScalar::Number(1.0);
    }
    EvalValue::Array(Array2D::new(n, n, out))
}

// Order Statistics, Variance, Regression & Normal Distribution

fn compute_median(nums: &mut [f64]) -> EvalValue {
    if nums.is_empty() {
        return EvalValue::error(CellError::Num);
    }
    crate::eval::sort_numbers(nums);
    let mid = nums.len() / 2;
    let med = if nums.len() % 2 == 1 {
        nums[mid]
    } else {
        0.5 * (nums[mid - 1] + nums[mid])
    };
    EvalValue::Scalar(EvalScalar::from_f64(med))
}

fn canonical_float_key(x: f64) -> u64 {
    let r = round_15_significant(x);
    if r == 0.0 {
        0.0f64.to_bits()
    } else {
        r.to_bits()
    }
}

fn compute_mode_sngl(nums: &[f64]) -> EvalValue {
    if nums.len() < 2 {
        return EvalValue::error(CellError::NA);
    }
    // `O(N)` frequency table keyed by 15-significant-digit canonical bit pattern (matches
    // `excel_float_eq` and preserves Excel's tie-break rule: earliest occurrence wins).
    let mut counts: std::collections::HashMap<u64, (usize, usize, f64)> =
        std::collections::HashMap::with_capacity(nums.len().min(4096));
    for (i, &x) in nums.iter().enumerate() {
        let key = canonical_float_key(x);
        counts
            .entry(key)
            .and_modify(|e| e.0 += 1)
            .or_insert((1, i, x));
    }
    let mut best_cnt = 1usize;
    let mut best_first = usize::MAX;
    let mut best_val: Option<f64> = None;
    for &(cnt, first_idx, val) in counts.values() {
        if cnt > best_cnt || (cnt == best_cnt && cnt > 1 && first_idx < best_first) {
            best_cnt = cnt;
            best_first = first_idx;
            best_val = Some(val);
        }
    }
    match best_val {
        Some(v) => EvalValue::Scalar(EvalScalar::from_f64(v)),
        None => EvalValue::error(CellError::NA),
    }
}

/// Excel `MODE.MULT(number1, ...)`:
/// Vertical dynamic array containing every tied most-frequent numeric value in order of first
/// appearance, or `#N/A` if no value occurs at least twice.
fn compute_mode_mult(nums: &[f64]) -> EvalValue {
    if nums.len() < 2 {
        return EvalValue::error(CellError::NA);
    }
    let mut counts: std::collections::HashMap<u64, (usize, usize, f64)> =
        std::collections::HashMap::with_capacity(nums.len().min(4096));
    for (i, &x) in nums.iter().enumerate() {
        let key = canonical_float_key(x);
        counts
            .entry(key)
            .and_modify(|e| e.0 += 1)
            .or_insert((1, i, x));
    }
    let max_cnt = counts.values().map(|&(c, _, _)| c).max().unwrap_or(0);
    if max_cnt < 2 {
        return EvalValue::error(CellError::NA);
    }
    let mut winners: Vec<(usize, f64)> = counts
        .values()
        .filter_map(|&(cnt, first_idx, val)| {
            if cnt == max_cnt {
                Some((first_idx, val))
            } else {
                None
            }
        })
        .collect();
    if winners.len() > MAX_ARRAY_CELLS {
        return EvalValue::error(CellError::Num);
    }
    winners.compact_sort_by_key(|&(first_idx, _)| first_idx);
    let out: Vec<EvalScalar> = winners
        .into_iter()
        .map(|(_, v)| EvalScalar::from_f64(v))
        .collect();
    let rows = out.len();
    EvalValue::Array(Array2D::new(rows, 1, out))
}

fn compute_kth(nums: &mut [f64], k_f: f64, largest: bool) -> EvalValue {
    let Some(k) = kth_offset(k_f, nums.len(), largest) else {
        return EvalValue::error(CellError::Num);
    };
    let (_, nth, _) = nums.select_nth_unstable_by(k, |a, b| {
        if largest {
            excel_float_cmp(*b, *a)
        } else {
            excel_float_cmp(*a, *b)
        }
    });
    EvalValue::Scalar(EvalScalar::from_f64(*nth))
}

fn compute_percentile_sorted_scalar(sorted: &[f64], k: f64, exclusive: bool) -> EvalScalar {
    if sorted.is_empty() || !k.is_finite() {
        return EvalScalar::Error(CellError::Num);
    }
    let n = sorted.len();
    if !exclusive {
        if !(0.0..=1.0).contains(&k) {
            return EvalScalar::Error(CellError::Num);
        }
        if n == 1 {
            return EvalScalar::from_f64(sorted[0]);
        }
        let pos = k * ((n - 1) as f64);
        let lo = pos.floor() as usize;
        let hi = (lo + 1).min(n - 1);
        let frac = pos - (lo as f64);
        EvalScalar::from_f64(sorted[lo] + frac * (sorted[hi] - sorted[lo]))
    } else {
        let min_k = 1.0 / ((n + 1) as f64);
        let max_k = (n as f64) / ((n + 1) as f64);
        if k < min_k || k > max_k || excel_float_eq(k, 0.0) || excel_float_eq(k, 1.0) {
            return EvalScalar::Error(CellError::Num);
        }
        let pos = k * ((n + 1) as f64) - 1.0;
        let lo = (pos.floor().max(0.0)) as usize;
        let hi = (lo + 1).min(n - 1);
        let frac = pos - (lo as f64);
        EvalScalar::from_f64(sorted[lo] + frac * (sorted[hi] - sorted[lo]))
    }
}

fn compute_quartile_sorted_scalar(sorted: &[f64], q_f: f64, exclusive: bool) -> EvalScalar {
    if !q_f.is_finite() {
        return EvalScalar::Error(CellError::Num);
    }
    let q = q_f.trunc() as i64;
    if exclusive {
        if !(1..=3).contains(&q) {
            return EvalScalar::Error(CellError::Num);
        }
        compute_percentile_sorted_scalar(sorted, (q as f64) * 0.25, true)
    } else {
        if !(0..=4).contains(&q) {
            return EvalScalar::Error(CellError::Num);
        }
        compute_percentile_sorted_scalar(sorted, (q as f64) * 0.25, false)
    }
}

fn compute_percentile(nums: &mut [f64], k: f64, exclusive: bool) -> EvalValue {
    if nums.is_empty() {
        return EvalValue::error(CellError::Num);
    }
    crate::eval::sort_numbers(nums);
    EvalValue::Scalar(compute_percentile_sorted_scalar(nums, k, exclusive))
}

fn compute_quartile(nums: &mut [f64], q_f: f64, exclusive: bool) -> EvalValue {
    if nums.is_empty() {
        return EvalValue::error(CellError::Num);
    }
    crate::eval::sort_numbers(nums);
    EvalValue::Scalar(compute_quartile_sorted_scalar(nums, q_f, exclusive))
}

fn compute_var_or_stdev(nums: &[f64], sample: bool, is_stdev: bool) -> EvalValue {
    let n = nums.len();
    if (sample && n < 2) || (!sample && n == 0) {
        return EvalValue::error(CellError::Div0);
    }
    // Welford's numerically stable online variance algorithm!
    let mut mean = 0.0f64;
    let mut m2 = 0.0f64;
    for (i, &x) in nums.iter().enumerate() {
        let delta = x - mean;
        mean += delta / ((i + 1) as f64);
        let delta2 = x - mean;
        m2 += delta * delta2;
    }
    let denom = if sample { (n - 1) as f64 } else { n as f64 };
    let var = (m2 / denom).max(0.0);
    EvalValue::Scalar(EvalScalar::from_f64(if is_stdev { var.sqrt() } else { var }))
}

fn fn_median(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    match collect_numbers_vec(session, args) {
        Ok(mut nums) => compute_median(&mut nums),
        Err(e) => EvalValue::error(e),
    }
}

/// Collects the arguments of the `MODE` functions. Unlike `AVERAGE` or `MEDIAN`, they do not convert
/// text, and a lone value that is not a number (typed in or in a single cell) is a `#VALUE!` error;
/// inside a range or an array it is skipped.
fn collect_mode_numbers(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<Vec<f64>, CellError> {
    let mut nums = Vec::new();
    for arg in args {
        match session.try_as_fast_scalar(arg) {
            Some(EvalScalar::Number(n)) => nums.push(n),
            Some(EvalScalar::Error(e)) => return Err(e),
            Some(_) => return Err(CellError::Value),
            None => nums.extend(collect_numbers_row_major_vec(session, std::slice::from_ref(arg))?),
        }
    }
    Ok(nums)
}

fn fn_mode_sngl(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    match collect_mode_numbers(session, args) {
        Ok(nums) => compute_mode_sngl(&nums),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_mode_mult(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    match collect_mode_numbers(session, args) {
        Ok(nums) => compute_mode_mult(&nums),
        Err(e) => EvalValue::error(e),
    }
}

/// Collects strictly numeric values from a single `FREQUENCY` argument (`data_array` or `bins_array`),
/// ignoring text, booleans, and empty cells while propagating errors and active cycle hits.
fn collect_frequency_numbers(
    session: &mut EvalSession<'_>,
    arg: &EvalValue,
    preserve_row_major_order: bool,
) -> Result<Vec<f64>, CellError> {
    let mut out = Vec::new();
    match arg {
        EvalValue::Omitted => {}
        EvalValue::Callable(_) => return Err(CellError::Calc),
        EvalValue::Scalar(sc) => match sc {
            EvalScalar::Error(e) => return Err(*e),
            EvalScalar::Number(n) => out.push(*n),
            EvalScalar::Empty | EvalScalar::Text(_) | EvalScalar::Bool(_) => {}
        },
        EvalValue::Array(arr) => {
            for sc in &arr.values {
                match sc {
                    EvalScalar::Error(e) => return Err(*e),
                    EvalScalar::Number(n) => out.push(*n),
                    EvalScalar::Empty | EvalScalar::Text(_) | EvalScalar::Bool(_) => {}
                }
            }
        }
        EvalValue::Reference(rref) => {
            if !preserve_row_major_order {
                for area in &rref.areas {
                    visit_area_numbers(
                        session,
                        area,
                        false,
                        SkippedRows::None,
                        false,
                        false,
                        &mut |n| out.push(n),
                    )?;
                }
            } else {
                for area in &rref.areas {
                    let arr = session.materialize_area(area)?;
                    for sc in &arr.values {
                        match sc {
                            EvalScalar::Error(e) => return Err(*e),
                            EvalScalar::Number(n) => out.push(*n),
                            EvalScalar::Empty | EvalScalar::Text(_) | EvalScalar::Bool(_) => {}
                        }
                    }
                }
            }
        }
    }
    Ok(out)
}

/// Excel `FREQUENCY(data_array, bins_array)`:
/// Vertical dynamic array of length `len(numeric_bins) + 1` counting numeric values in `data_array`
/// falling into each bin (`<= bin` and `> previous sorted bin`), handling unsorted and duplicate bins
/// identically to Excel (duplicate bin values attribute their count to the first occurrence and `0`
/// to subsequent duplicates; the final element counts values strictly greater than the maximum bin).
fn fn_frequency(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let data_nums = match collect_frequency_numbers(session, &args[0], false) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let bins = match collect_frequency_numbers(session, &args[1], true) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let Some(out_len) = bins.len().checked_add(1).filter(|&l| l <= MAX_ARRAY_CELLS) else {
        return EvalValue::error(CellError::Num);
    };
    if bins.is_empty() {
        return EvalValue::Array(Array2D::new(
            1,
            1,
            vec![EvalScalar::Number(data_nums.len() as f64)],
        ));
    }

    let mut sorted_bins: Vec<(f64, usize)> = bins
        .iter()
        .enumerate()
        .map(|(idx, &val)| (val, idx))
        .collect();
    sorted_bins.compact_sort_by(|a, b| excel_float_cmp(a.0, b.0).then_with(|| a.1.cmp(&b.1)));

    let mut counts = vec![0u64; out_len];
    let overflow_slot = bins.len();
    for &x in &data_nums {
        let pos = sorted_bins.partition_point(|&(b, _)| excel_float_cmp(b, x) == Ordering::Less);
        if pos < sorted_bins.len() {
            counts[sorted_bins[pos].1] += 1;
        } else {
            counts[overflow_slot] += 1;
        }
    }
    let out: Vec<EvalScalar> = counts
        .into_iter()
        .map(|c| EvalScalar::Number(c as f64))
        .collect();
    EvalValue::Array(Array2D::new(out_len, 1, out))
}

/// Zero-based offset of the `k`-th largest or smallest of `n` numbers. Excel rounds a fractional `k`
/// up for `LARGE` and down for `SMALL`.
fn kth_offset(k: f64, n: usize, largest: bool) -> Option<usize> {
    if !(1.0..=n as f64).contains(&k) {
        return None;
    }
    Some(if largest { k.ceil() } else { k.floor() } as usize - 1)
}

/// Attempts to fetch a per-pass cached sorted ascending `Arc<Vec<f64>>` for a single local
/// reference area, returning `None` for non-local/multi-area/uncached arguments.
fn try_cached_sorted_numbers_for_arg(
    session: &mut EvalSession<'_>,
    arg: &EvalValue,
) -> Option<Result<std::sync::Arc<Vec<f64>>, CellError>> {
    let EvalValue::Reference(rref) = arg else {
        return None;
    };
    if rref.areas.len() != 1 {
        return None;
    }
    let area = &rref.areas[0];
    let SheetTarget::Local(sid) = area.target else {
        return None;
    };
    session.cached_sorted_numbers_in_local_area(sid, area.rect)
}

/// Fetches a cached sorted ascending `Arc<Vec<f64>>` for a single local reference area, or collects
/// and sorts numbers once if uncached / multi-area / inline array.
fn get_sorted_numbers_for_arg(
    session: &mut EvalSession<'_>,
    arg: &EvalValue,
) -> Result<std::sync::Arc<Vec<f64>>, CellError> {
    if let Some(res) = try_cached_sorted_numbers_for_arg(session, arg) {
        return res;
    }
    let mut nums = collect_numbers_vec(session, std::slice::from_ref(arg))?;
    crate::eval::sort_numbers(&mut nums);
    Ok(std::sync::Arc::new(nums))
}

fn fn_large_or_small(session: &mut EvalSession<'_>, args: &[EvalValue], largest: bool) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    if let Some(res) = try_cached_sorted_numbers_for_arg(session, &args[0]) {
        let sorted = match res {
            Ok(s) => s,
            Err(e) => return EvalValue::error(e),
        };
        let n = sorted.len();
        return session.lift_unary(&args[1], |k_sc| match k_sc.to_number(date1904) {
            Ok(k_f) => match kth_offset(k_f, n, largest) {
                Some(k) => EvalScalar::from_f64(sorted[if largest { n - 1 - k } else { k }]),
                None => EvalScalar::Error(CellError::Num),
            },
            Err(e) => EvalScalar::Error(e),
        });
    }

    let mut nums = match collect_numbers_vec(session, &args[0..1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if let Some(k_sc) = session.try_as_fast_scalar(&args[1]) {
        return match k_sc.to_number(date1904) {
            Ok(k) => compute_kth(&mut nums, k, largest),
            Err(e) => EvalValue::error(e),
        };
    }
    nums.sort_by(|a, b| {
        if largest {
            excel_float_cmp(*b, *a)
        } else {
            excel_float_cmp(*a, *b)
        }
    });
    session.lift_unary(&args[1], |k_sc| match k_sc.to_number(date1904) {
        Ok(k_f) => match kth_offset(k_f, nums.len(), largest) {
            Some(k) => EvalScalar::from_f64(nums[k]),
            None => EvalScalar::Error(CellError::Num),
        },
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_percentile(session: &mut EvalSession<'_>, args: &[EvalValue], exclusive: bool) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let sorted = match get_sorted_numbers_for_arg(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let date1904 = session.date1904();
    session.lift_unary(&args[1], |k_sc| match k_sc.to_number(date1904) {
        Ok(k) => compute_percentile_sorted_scalar(&sorted, k, exclusive),
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_quartile(session: &mut EvalSession<'_>, args: &[EvalValue], exclusive: bool) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let sorted = match get_sorted_numbers_for_arg(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let date1904 = session.date1904();
    session.lift_unary(&args[1], |q_sc| match q_sc.to_number(date1904) {
        Ok(q) => compute_quartile_sorted_scalar(&sorted, q, exclusive),
        Err(e) => EvalScalar::Error(e),
    })
}

#[inline]
fn rank_in_sorted(sorted: &[f64], target: f64, ascending: bool, avg_ties: bool) -> EvalScalar {
    let lo = sorted.partition_point(|&x| excel_float_cmp(x, target) == Ordering::Less);
    let hi = sorted.partition_point(|&x| excel_float_cmp(x, target) != Ordering::Greater);
    let ties = hi.saturating_sub(lo);
    if ties == 0 {
        return EvalScalar::Error(CellError::NA);
    }
    let strictly_ahead = if ascending { lo } else { sorted.len() - hi };
    let rank = if !avg_ties {
        (strictly_ahead + 1) as f64
    } else {
        (strictly_ahead + 1) as f64 + ((ties - 1) as f64) * 0.5
    };
    EvalScalar::Number(rank)
}

fn fn_rank(session: &mut EvalSession<'_>, args: &[EvalValue], avg_ties: bool) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let sorted = get_sorted_numbers_for_arg(session, &args[1]);
    let sorted = sorted.as_ref().map_err(|e| *e);
    let descending = EvalValue::number(0.0);
    let order = args.get(2).filter(|v| !v.is_omitted()).unwrap_or(&descending);
    session.lift_binary(&args[0], order, |number, order| {
        match (number.to_number(date1904), sorted, order.to_number(date1904)) {
            (Ok(target), Ok(sorted), Ok(order)) => rank_in_sorted(sorted, target, order != 0.0, avg_ties),
            (Err(e), _, _) | (_, Err(e), _) | (_, _, Err(e)) => EvalScalar::Error(e),
        }
    })
}

fn fn_var_or_stdev(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    sample: bool,
    is_stdev: bool,
) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    match collect_numbers_vec(session, args) {
        Ok(nums) => compute_var_or_stdev(&nums, sample, is_stdev),
        Err(e) => EvalValue::error(e),
    }
}

fn fn_avedev(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let nums = match collect_numbers_vec(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if nums.is_empty() {
        return EvalValue::error(CellError::Num);
    }
    let mean: f64 = nums.iter().sum::<f64>() / (nums.len() as f64);
    let dev: f64 = nums.iter().map(|&x| (x - mean).abs()).sum::<f64>() / (nums.len() as f64);
    EvalValue::Scalar(EvalScalar::from_f64(dev))
}

fn fn_devsq(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let nums = match collect_numbers_vec(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if nums.is_empty() {
        return EvalValue::error(CellError::Num);
    }
    let mean: f64 = nums.iter().sum::<f64>() / (nums.len() as f64);
    let dsq: f64 = nums.iter().map(|&x| (x - mean).powi(2)).sum();
    EvalValue::Scalar(EvalScalar::from_f64(dsq))
}

fn fn_geomean(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let nums = match collect_numbers_vec(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if nums.is_empty() || nums.iter().any(|&x| x <= 0.0) {
        return EvalValue::error(CellError::Num);
    }
    let log_sum: f64 = nums.iter().map(|&x| x.ln()).sum();
    EvalValue::Scalar(EvalScalar::from_f64((log_sum / (nums.len() as f64)).exp()))
}

fn fn_harmean(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let nums = match collect_numbers_vec(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if nums.is_empty() || nums.iter().any(|&x| x <= 0.0) {
        return EvalValue::error(CellError::Num);
    }
    let inv_sum: f64 = nums.iter().map(|&x| 1.0 / x).sum();
    EvalValue::Scalar(EvalScalar::from_f64((nums.len() as f64) / inv_sum))
}

fn fn_trimmean(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let mut nums = match collect_numbers_vec(session, &args[0..1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    crate::eval::sort_numbers(&mut nums);
    let n = nums.len();
    let date1904 = session.date1904();
    session.lift_unary(&args[1], |percent| {
        let pct = match percent.to_number(date1904) {
            Ok(p) => p,
            Err(e) => return EvalScalar::Error(e),
        };
        if n == 0 || !(0.0..1.0).contains(&pct) {
            return EvalScalar::Error(CellError::Num);
        }
        let per_end = round_15_significant((n as f64) * pct / 2.0).floor() as usize;
        let per_end = per_end.min((n - 1) / 2);
        let kept = &nums[per_end..n - per_end];
        EvalScalar::from_f64(kept.iter().sum::<f64>() / (kept.len() as f64))
    })
}

#[derive(Clone, Copy)]
enum XyStat {
    Correl,
    Pearson,
    CovP,
    CovS,
    Slope,
    Intercept,
    Rsq,
    Steyx,
}

/// Collects paired numeric `(y, x)` observations where BOTH `y_i` and `x_i` are numeric (skipping pairs where either is blank/text!).
fn collect_paired_yx(
    session: &mut EvalSession<'_>,
    y_arg: &EvalValue,
    x_arg: &EvalValue,
) -> Result<Vec<(f64, f64)>, CellError> {
    let ay = session.to_array(y_arg)?;
    let ax = session.to_array(x_arg)?;
    if ay.values.len() != ax.values.len() {
        return Err(CellError::NA);
    }
    let mut pairs = Vec::with_capacity(ay.values.len());
    for (sy, sx) in ay.values.iter().zip(ax.values.iter()) {
        if let Some(e) = sy.as_error() {
            return Err(e);
        }
        if let Some(e) = sx.as_error() {
            return Err(e);
        }
        if let (EvalScalar::Number(y), EvalScalar::Number(x)) = (sy, sx) {
            pairs.push((*y, *x));
        }
    }
    Ok(pairs)
}

fn fn_xy_stat(session: &mut EvalSession<'_>, args: &[EvalValue], kind: XyStat) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let pairs = match collect_paired_yx(session, &args[0], &args[1]) {
        Ok(p) => p,
        Err(e) => return EvalValue::error(e),
    };
    let n = pairs.len();
    if n == 0 {
        // As documented for each function; they do not agree with each other.
        return EvalValue::error(match kind {
            XyStat::Pearson | XyStat::Slope | XyStat::Intercept | XyStat::Rsq => CellError::NA,
            XyStat::Correl | XyStat::CovP | XyStat::CovS | XyStat::Steyx => CellError::Div0,
        });
    }
    if (matches!(kind, XyStat::CovS) && n < 2) || (matches!(kind, XyStat::Steyx) && n < 3) {
        return EvalValue::error(CellError::Div0);
    }
    let nf = n as f64;
    let mean_y = pairs.iter().map(|&(y, _)| y).sum::<f64>() / nf;
    let mean_x = pairs.iter().map(|&(_, x)| x).sum::<f64>() / nf;

    let mut sxx = 0.0f64;
    let mut syy = 0.0f64;
    let mut sxy = 0.0f64;
    for &(y, x) in &pairs {
        let dy = y - mean_y;
        let dx = x - mean_x;
        sxx += dx * dx;
        syy += dy * dy;
        sxy += dx * dy;
    }

    match kind {
        XyStat::CovP => EvalValue::Scalar(EvalScalar::from_f64(sxy / nf)),
        XyStat::CovS => EvalValue::Scalar(EvalScalar::from_f64(sxy / ((n - 1) as f64))),
        XyStat::Correl | XyStat::Pearson => {
            let denom = (sxx * syy).sqrt();
            if excel_float_eq(denom, 0.0) {
                EvalValue::error(CellError::Div0)
            } else {
                EvalValue::Scalar(EvalScalar::from_f64((sxy / denom).clamp(-1.0, 1.0)))
            }
        }
        XyStat::Rsq => {
            let denom = sxx * syy;
            if excel_float_eq(denom, 0.0) {
                EvalValue::error(CellError::Div0)
            } else {
                EvalValue::Scalar(EvalScalar::from_f64(((sxy * sxy) / denom).clamp(0.0, 1.0)))
            }
        }
        XyStat::Slope => {
            if excel_float_eq(sxx, 0.0) {
                EvalValue::error(CellError::Div0)
            } else {
                EvalValue::Scalar(EvalScalar::from_f64(sxy / sxx))
            }
        }
        XyStat::Intercept => {
            if excel_float_eq(sxx, 0.0) {
                EvalValue::error(CellError::Div0)
            } else {
                let slope = sxy / sxx;
                EvalValue::Scalar(EvalScalar::from_f64(mean_y - slope * mean_x))
            }
        }
        XyStat::Steyx => {
            if excel_float_eq(sxx, 0.0) {
                EvalValue::error(CellError::Div0)
            } else {
                let rss = (syy - (sxy * sxy) / sxx).max(0.0);
                EvalValue::Scalar(EvalScalar::from_f64((rss / ((n - 2) as f64)).sqrt()))
            }
        }
    }
}

fn fn_forecast_linear(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let line = collect_paired_yx(session, &args[1], &args[2]).and_then(|pairs| {
        if pairs.is_empty() {
            return Err(CellError::NA);
        }
        let nf = pairs.len() as f64;
        let mean_y = pairs.iter().map(|&(y, _)| y).sum::<f64>() / nf;
        let mean_x = pairs.iter().map(|&(_, x)| x).sum::<f64>() / nf;
        let mut sxx = 0.0f64;
        let mut sxy = 0.0f64;
        for &(y, x) in &pairs {
            sxx += (x - mean_x).powi(2);
            sxy += (x - mean_x) * (y - mean_y);
        }
        if excel_float_eq(sxx, 0.0) {
            return Err(CellError::Div0);
        }
        let slope = sxy / sxx;
        Ok((slope, mean_y - slope * mean_x))
    });
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |x| match (x.to_number(date1904), line) {
        (Ok(x), Ok((slope, intercept))) => EvalScalar::from_f64(intercept + slope * x),
        (Err(e), _) | (_, Err(e)) => EvalScalar::Error(e),
    })
}

use super::special_math::{std_norm_cdf, std_norm_inv, std_norm_pdf};
use super::stat_dist::lift_single_value_args;

fn fn_norm_s_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let z = match session.to_scalar(&args[0]).to_number(session.date1904()) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let cum = match session.to_scalar(&args[1]).to_bool() {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    let val = if cum { std_norm_cdf(z) } else { std_norm_pdf(z) };
    EvalValue::Scalar(EvalScalar::from_f64(val))
}

fn fn_norm_s_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    lift_num_1(session, args, |p| std_norm_inv(p).ok_or(CellError::Num))
}

fn fn_norm_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let x = match session.to_scalar(&args[0]).to_number(date1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mean = match session.to_scalar(&args[1]).to_number(date1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let sd = match session.to_scalar(&args[2]).to_number(date1904) {
        Ok(v) if v > 0.0 => v,
        Ok(_) => return EvalValue::error(CellError::Num),
        Err(e) => return EvalValue::error(e),
    };
    let cum = match session.to_scalar(&args[3]).to_bool() {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    let z = (x - mean) / sd;
    let val = if cum {
        std_norm_cdf(z)
    } else {
        std_norm_pdf(z) / sd
    };
    EvalValue::Scalar(EvalScalar::from_f64(val))
}

fn fn_norm_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let p = match session.to_scalar(&args[0]).to_number(date1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mean = match session.to_scalar(&args[1]).to_number(date1904) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let sd = match session.to_scalar(&args[2]).to_number(date1904) {
        Ok(v) if v > 0.0 => v,
        Ok(_) => return EvalValue::error(CellError::Num),
        Err(e) => return EvalValue::error(e),
    };
    match std_norm_inv(p) {
        Some(z) => EvalValue::Scalar(EvalScalar::from_f64(mean + sd * z)),
        None => EvalValue::error(CellError::Num),
    }
}

// Rounding, Ceiling/Floor, Logarithm, Combinatorics, Bitwise & Base Conversion

#[derive(Clone, Copy)]
enum RoundMode {
    HalfAway,
    Up,
    Down,
}

fn fn_round_family(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    mode: RoundMode,
    digits_optional: bool,
) -> EvalValue {
    if args.is_empty() || args.len() > 2 || (!digits_optional && args.len() != 2) {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let digits_arg = match args.get(1) {
        None | Some(EvalValue::Omitted) if digits_optional => EvalValue::number(0.0),
        None => return EvalValue::error(CellError::Value),
        Some(EvalValue::Omitted) => EvalValue::number(0.0),
        Some(v) => v.clone(),
    };

    session.lift_binary(&args[0], &digits_arg, |sc_v, sc_d| {
        let v = match sc_v.to_number(date1904) {
            Ok(x) => x,
            Err(e) => return EvalScalar::Error(e),
        };
        let d = match sc_d.to_number(date1904) {
            Ok(n) => n.trunc().clamp(-400.0, 400.0) as i32,
            Err(e) => return EvalScalar::Error(e),
        };
        if v == 0.0 {
            return EvalScalar::Number(0.0);
        }
        // Dividing by a whole power of ten instead of multiplying by its inexact inverse.
        let power = 10f64.powi(d.abs());
        // `ROUNDDOWN(8.94-8, 2)` is 0.94 although the difference is a little less.
        let v = match mode {
            RoundMode::HalfAway => v,
            RoundMode::Up | RoundMode::Down => round_15_significant(v),
        };
        let scaled = if d >= 0 { v.abs() * power } else { v.abs() / power };
        if !scaled.is_finite() {
            return EvalScalar::from_f64(round_15_significant(v));
        }
        let scaled = round_15_significant(scaled);
        let mag = match mode {
            RoundMode::HalfAway => (scaled + 0.5).floor(),
            RoundMode::Up if scaled == 0.0 => 1.0,
            RoundMode::Up => scaled.ceil(),
            RoundMode::Down => scaled.floor(),
        };
        let rounded = if d >= 0 {
            mag / power
        } else if mag == 0.0 {
            0.0
        } else {
            mag * power
        };
        EvalScalar::from_f64(rounded.copysign(v))
    })
}

fn fn_mround(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    lift_toolpak_2(session, args, |num, mult| {
        if excel_float_eq(mult, 0.0) || excel_float_eq(num, 0.0) {
            return Ok(0.0);
        }
        if (num > 0.0 && mult < 0.0) || (num < 0.0 && mult > 0.0) {
            return Err(CellError::Num);
        }
        let q = round_15_significant((num / mult).abs());
        Ok(((q + 0.5).floor() * mult.abs()).copysign(num))
    })
}

fn fn_ceiling_classic(session: &mut EvalSession<'_>, args: &[EvalValue], is_ceil: bool) -> EvalValue {
    lift_num_2(session, args, |num, sig| {
        if excel_float_eq(num, 0.0) {
            return Ok(0.0);
        }
        if excel_float_eq(sig, 0.0) {
            return if is_ceil {
                Ok(0.0)
            } else {
                Err(CellError::Div0)
            };
        }
        // Classic Excel `CEILING`/`FLOOR`: positive `num` with negative `sig` returns `#NUM!`!
        if num > 0.0 && sig < 0.0 {
            return Err(CellError::Num);
        }
        let q = round_15_significant(num / sig);
        let steps = if is_ceil { q.ceil() } else { q.floor() };
        Ok(steps * sig)
    })
}

fn fn_ceiling_or_floor_math(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_ceil: bool,
    precise: bool,
) -> EvalValue {
    let max_args = if precise { 2 } else { 3 };
    if args.is_empty() || args.len() > max_args {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let one = EvalValue::number(1.0);
    let zero = EvalValue::number(0.0);
    let significance = match args.get(1) {
        None | Some(EvalValue::Omitted) => &one,
        Some(v) => v,
    };
    let mode = args.get(2).unwrap_or(&zero);

    lift_args(session, &[&args[0], significance, mode], &mut |scalars| {
        let mut nums = [0.0f64; 3];
        for (slot, sc) in nums.iter_mut().zip(scalars) {
            match sc.to_number(date1904) {
                Ok(n) => *slot = n,
                Err(e) => return EvalScalar::Error(e),
            }
        }
        let [num, sig, mode] = nums;
        let sig = sig.abs();
        if num == 0.0 || sig == 0.0 {
            return EvalScalar::Number(0.0);
        }
        // A negative number rounds towards the other side when `mode` is not zero.
        let up = is_ceil != (num < 0.0 && mode != 0.0);
        let q = round_15_significant(num / sig);
        EvalScalar::from_f64(if up { q.ceil() } else { q.floor() } * sig)
    })
}

fn fn_log(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() || args.len() > 2 {
        return EvalValue::error(CellError::Value);
    }
    let base_arg = match args.get(1) {
        None => EvalValue::number(10.0),
        Some(v) => v.clone(),
    };
    lift_num_2(session, &[args[0].clone(), base_arg], |x, base| {
        if x <= 0.0 || base <= 0.0 {
            Err(CellError::Num)
        } else if excel_float_eq(base, 1.0) {
            Err(CellError::Div0)
        } else {
            Ok(x.ln() / base.ln())
        }
    })
}

/// Reads the arguments of `GCD`, `LCM` and `MULTINOMIAL`. Unlike `SUM`, these read numeric text and
/// refuse booleans and other text wherever they stand. A blank cell counts as zero inside a range but
/// not as an argument of its own.
fn collect_toolpak_numbers(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<Vec<f64>, CellError> {
    let date1904 = session.date1904();
    let mut nums = Vec::new();
    for arg in args {
        match arg {
            EvalValue::Omitted => return Err(CellError::NA),
            EvalValue::Callable(_) => return Err(CellError::Calc),
            EvalValue::Scalar(sc) => nums.push(toolpak_number(sc, date1904)?),
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    nums.push(toolpak_number(sc, date1904)?);
                }
            }
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    let roa = RangeOrArray::Ref(area.clone());
                    let (rows, cols) = roa.dims();
                    let mut filled = 0u64;
                    let mut failure: Option<CellError> = None;
                    let mut cycle_hit: Option<rspreadsheet_model::CellCoord> = None;
                    roa.for_each_populated(session, &mut cycle_hit, |_, _, sc, _| {
                        filled += 1;
                        if failure.is_none() {
                            match toolpak_number(&sc, date1904) {
                                Ok(n) => nums.push(n),
                                Err(e) => failure = Some(e),
                            }
                        }
                    })?;
                    if let Some(ch) = cycle_hit {
                        session.record_cycle_hit(ch);
                    }
                    if let Some(e) = failure {
                        return Err(e);
                    }
                    if !area.rect.is_single_cell() && filled < u64::from(rows) * u64::from(cols) {
                        nums.push(0.0);
                    }
                }
            }
        }
    }
    if nums.is_empty() {
        return Err(CellError::Value);
    }
    Ok(nums)
}

fn fn_multinomial(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let nums = match collect_toolpak_numbers(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mut total = 0.0f64;
    let mut res = 1.0f64;
    for x in nums {
        if x < 0.0 {
            return EvalValue::error(CellError::Num);
        }
        let k = x.trunc();
        total += k;
        match binom_coeff(total, k) {
            Ok(c) => res *= c,
            Err(e) => return EvalValue::error(e),
        }
        if !res.is_finite() {
            return EvalValue::error(CellError::Num);
        }
    }
    EvalValue::Scalar(EvalScalar::from_f64(res))
}

fn gcd_u64(mut a: u64, mut b: u64) -> u64 {
    while b != 0 {
        let r = a % b;
        a = b;
        b = r;
    }
    a
}

fn fn_gcd_or_lcm(session: &mut EvalSession<'_>, args: &[EvalValue], is_gcd: bool) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let nums = match collect_toolpak_numbers(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    const MAX_INT: f64 = 9_007_199_254_740_992.0; // 2^53
    let mut acc: Option<u64> = None;
    for x in nums {
        if x < 0.0 || x >= MAX_INT {
            return EvalValue::error(CellError::Num);
        }
        let u = x.trunc() as u64;
        acc = Some(match acc {
            None => u,
            Some(cur) => {
                if is_gcd {
                    gcd_u64(cur, u)
                } else if cur == 0 || u == 0 {
                    0
                } else {
                    let g = gcd_u64(cur, u);
                    match (cur / g).checked_mul(u) {
                        Some(v) if (v as f64) < MAX_INT => v,
                        _ => return EvalValue::error(CellError::Num),
                    }
                }
            }
        });
    }
    EvalValue::number(acc.unwrap_or(0) as f64)
}

fn fn_randbetween(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let bot = match toolpak_number(&session.to_scalar(&args[0]), date1904) {
        Ok(b) => b.ceil(),
        Err(e) => return EvalValue::error(e),
    };
    let top = match toolpak_number(&session.to_scalar(&args[1]), date1904) {
        Ok(t) => t.floor(),
        Err(e) => return EvalValue::error(e),
    };
    if bot > top {
        return EvalValue::error(CellError::Num);
    }
    let u = session.next_rand_f64();
    let span = (top - bot + 1.0).max(1.0);
    let val = (bot + (u * span).floor()).min(top);
    EvalValue::Scalar(EvalScalar::from_f64(val))
}

fn fn_base(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() < 2 || args.len() > 3 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    let unpadded = EvalValue::number(1.0);
    let min_length = match args.get(2) {
        None | Some(EvalValue::Omitted) => &unpadded,
        Some(v) => v,
    };
    lift_args(session, &[&args[0], &args[1], min_length], &mut |scalars| {
        let mut nums = [0.0f64; 3];
        for (slot, sc) in nums.iter_mut().zip(scalars) {
            match sc.to_number(date1904) {
                Ok(n) => *slot = n,
                Err(e) => return EvalScalar::Error(e),
            }
        }
        let [number, radix, min_len] = nums;
        if !(0.0..9_007_199_254_740_992.0).contains(&number)
            || !(2.0..37.0).contains(&radix)
            || !(0.0..256.0).contains(&min_len)
        {
            return EvalScalar::Error(CellError::Num);
        }
        let mut n = number.trunc() as u64;
        let radix = radix.trunc() as u64;
        let min_len = min_len.trunc() as usize;
        // Zero has no digits of its own: `BASE(0, 2, 0)` is an empty text.
        let mut digits: Vec<char> = Vec::new();
        while n > 0 {
            let digit = char::from_digit((n % radix) as u32, radix as u32).unwrap_or('0');
            digits.push(digit.to_ascii_uppercase());
            n /= radix;
        }
        while digits.len() < min_len {
            digits.push('0');
        }
        EvalScalar::text(digits.into_iter().rev().collect::<String>())
    })
}

fn fn_decimal(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    let date1904 = session.date1904();
    session.lift_binary(&args[0], &args[1], |sc_text, sc_radix| {
        let text = match sc_text.to_text(&culture) {
            Ok(s) => s,
            Err(e) => return EvalScalar::Error(e),
        };
        let radix = match sc_radix.to_number(date1904) {
            Ok(r) if (2.0..37.0).contains(&r) => r.trunc() as u32,
            Ok(_) => return EvalScalar::Error(CellError::Num),
            Err(e) => return EvalScalar::Error(e),
        };
        if text.chars().count() > 255 {
            return EvalScalar::Error(CellError::Value);
        }
        let mut acc = 0.0f64;
        for ch in text.trim_start_matches(' ').chars() {
            let Some(d) = ch.to_digit(radix) else {
                return EvalScalar::Error(CellError::Num);
            };
            acc = acc * f64::from(radix) + f64::from(d);
        }
        EvalScalar::from_f64(acc)
    })
}

fn fn_arabic(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let culture = *session.culture;
    session.lift_unary(&args[0], |sc| {
        let s = match sc.to_text(&culture) {
            Ok(t) => t,
            Err(e) => return EvalScalar::Error(e),
        };
        let t = s.trim_matches(' ');
        if t.is_empty() {
            return EvalScalar::Number(0.0);
        }
        let (neg, body) = match t.strip_prefix('-') {
            Some(r) if !r.is_empty() => (true, r),
            Some(_) => return EvalScalar::Error(CellError::Value),
            None => (false, t),
        };
        let mut total = 0i64;
        let mut prev = 0i64;
        for ch in body.chars().rev() {
            let val = match ch.to_ascii_uppercase() {
                'I' => 1,
                'V' => 5,
                'X' => 10,
                'L' => 50,
                'C' => 100,
                'D' => 500,
                'M' => 1000,
                _ => return EvalScalar::Error(CellError::Value),
            };
            if val < prev {
                total -= val;
            } else {
                total += val;
                prev = val;
            }
        }
        EvalScalar::Number(if neg { -(total as f64) } else { total as f64 })
    })
}

#[derive(Clone, Copy)]
enum BitOp {
    And,
    Or,
    Xor,
}

const EXCEL_MAX_BIT48: u64 = (1u64 << 48) - 1;

fn fn_bitop(session: &mut EvalSession<'_>, args: &[EvalValue], op: BitOp) -> EvalValue {
    lift_num_2(session, args, |a, b| {
        if a < 0.0 || b < 0.0 || a.fract() != 0.0 || b.fract() != 0.0 {
            return Err(CellError::Num);
        }
        let ua = a as u64;
        let ub = b as u64;
        if ua > EXCEL_MAX_BIT48 || ub > EXCEL_MAX_BIT48 {
            return Err(CellError::Num);
        }
        let res = match op {
            BitOp::And => ua & ub,
            BitOp::Or => ua | ub,
            BitOp::Xor => ua ^ ub,
        };
        Ok(res as f64)
    })
}

fn fn_bitshift(session: &mut EvalSession<'_>, args: &[EvalValue], left: bool) -> EvalValue {
    lift_num_2(session, args, |num, shift_f| {
        if num < 0.0 || num.fract() != 0.0 || (num as u64) > EXCEL_MAX_BIT48 {
            return Err(CellError::Num);
        }
        if !shift_f.is_finite() {
            return Err(CellError::Num);
        }
        let shift_trunc = shift_f.trunc();
        if shift_trunc.abs() > 53.0 {
            return Err(CellError::Num);
        }
        let shift = shift_trunc as i64;
        let eff_left = if shift >= 0 { left } else { !left };
        let k = shift.unsigned_abs() as u32;
        let u = num as u64;
        if eff_left {
            if k >= 48 {
                return if u == 0 { Ok(0.0) } else { Err(CellError::Num) };
            }
            let shifted = u.checked_shl(k).ok_or(CellError::Num)?;
            if shifted > EXCEL_MAX_BIT48 {
                Err(CellError::Num)
            } else {
                Ok(shifted as f64)
            }
        } else {
            Ok((u.checked_shr(k).unwrap_or(0)) as f64)
        }
    })
}

