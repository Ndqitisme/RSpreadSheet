//! Probability distributions, hypothesis tests, descriptive statistics & Excel compatibility
//! wrappers (`BETA.*`, `BINOM.*`, `CHISQ.*`, `CONFIDENCE.*`, `EXPON.DIST`, `F.*`, `FISHER*`,
//! `GAMMA*`, `GAUSS`, `HYPGEOM.DIST`, `KURT`, `LOGNORM.*`, `NEGBINOM.DIST`, `PEARSON`,
//! `PERCENTRANK.*`, `PHI`, `POISSON.DIST`, `PROB`, `SKEW*`, `STANDARDIZE`, `STDEVA`, `STDEVPA`,
//! `T.*`, `VARA`, `VARPA`, `WEIBULL.DIST`, `Z.TEST`, and all 30 legacy compatibility functions).

use rspreadsheet_locale::{excel_float_cmp, excel_float_eq};
use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::functions::math_stat;
use crate::functions::special_math::{
    beta_density, binomial_cdf, binomial_pmf, cauchy_upper_quantile, f_cdf, f_density, f_inverse,
    gamma_density, hypergeometric_cdf, hypergeometric_pmf, incomplete_beta, incomplete_gamma,
    inverse_incomplete_beta, inverse_incomplete_gamma, ln_gamma, std_norm_cdf, std_norm_inv,
    std_norm_pdf, student_t_cdf, student_t_density, student_t_two_tailed_inverse, tgamma,
};
use crate::value::{EvalScalar, EvalValue};

const MAX_CHISQ_DF: f64 = 10_000_000_000.0;
const MAX_BINOM_TRIALS: f64 = 2_147_483_647.0;

#[inline(never)]
pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        // Beta
        "BETA.DIST" => Some(fn_beta_dist(session, args)),
        "BETADIST" => Some(fn_betadist_compat(session, args)),
        "BETA.INV" | "BETAINV" => Some(fn_beta_inv(session, args)),

        // Binomial & Negative Binomial
        "BINOM.DIST" | "BINOMDIST" => Some(fn_binom_dist(session, args)),
        "BINOM.DIST.RANGE" => Some(fn_binom_dist_range(session, args)),
        "BINOM.INV" | "CRITBINOM" => Some(fn_binom_inv(session, args)),
        "NEGBINOM.DIST" => Some(fn_negbinom_dist(session, args)),
        "NEGBINOMDIST" => Some(fn_negbinomdist_compat(session, args)),

        // Chi-Squared
        "CHISQ.DIST" => Some(fn_chisq_dist(session, args)),
        "CHISQ.DIST.RT" | "CHIDIST" => Some(fn_chisq_dist_rt(session, args)),
        "CHISQ.INV" => Some(fn_chisq_inv(session, args)),
        "CHISQ.INV.RT" | "CHIINV" => Some(fn_chisq_inv_rt(session, args)),
        "CHISQ.TEST" | "CHITEST" => Some(fn_chisq_test(session, args)),

        // Confidence Intervals
        "CONFIDENCE.NORM" | "CONFIDENCE" => Some(fn_confidence_norm(session, args)),
        "CONFIDENCE.T" => Some(fn_confidence_t(session, args)),

        // Exponential & Weibull
        "EXPON.DIST" | "EXPONDIST" => Some(fn_expon_dist(session, args)),
        "WEIBULL.DIST" | "WEIBULL" => Some(fn_weibull_dist(session, args)),

        // Fisher & F Distribution
        "FISHER" => Some(fn_fisher(session, args)),
        "FISHERINV" => Some(fn_fisher_inv(session, args)),
        "F.DIST" => Some(fn_f_dist(session, args)),
        "F.DIST.RT" | "FDIST" => Some(fn_f_dist_rt(session, args)),
        "F.INV" => Some(fn_f_inv(session, args)),
        "F.INV.RT" | "FINV" => Some(fn_f_inv_rt(session, args)),
        "F.TEST" | "FTEST" => Some(fn_f_test(session, args)),

        // Gamma
        "GAMMA" => Some(fn_gamma(session, args)),
        "GAMMA.DIST" | "GAMMADIST" => Some(fn_gamma_dist(session, args)),
        "GAMMA.INV" | "GAMMAINV" => Some(fn_gamma_inv(session, args)),
        "GAMMALN" | "GAMMALN.PRECISE" => Some(fn_gammaln(session, args)),

        // Normal Helpers & Compatibility Aliases/Wrappers
        "GAUSS" => Some(fn_gauss(session, args)),
        "PHI" => Some(fn_phi(session, args)),
        "STANDARDIZE" => Some(fn_standardize(session, args)),
        "NORMDIST" => math_stat::try_eval_eager(session, "NORM.DIST", args),
        "NORMINV" => math_stat::try_eval_eager(session, "NORM.INV", args),
        "NORMSINV" => math_stat::try_eval_eager(session, "NORM.S.INV", args),
        "NORMSDIST" => Some(fn_normsdist_compat(session, args)),
        "LOGNORM.DIST" => Some(fn_lognorm_dist(session, args)),
        "LOGNORMDIST" => Some(fn_lognormdist_compat(session, args)),
        "LOGNORM.INV" | "LOGINV" => Some(fn_lognorm_inv(session, args)),

        // Hypergeometric & Poisson
        "HYPGEOM.DIST" => Some(fn_hypgeom_dist(session, args)),
        "HYPGEOMDIST" => Some(fn_hypgeomdist_compat(session, args)),
        "POISSON.DIST" | "POISSON" => Some(fn_poisson_dist(session, args)),

        // Student's t
        "T.DIST" => Some(fn_t_dist(session, args)),
        "T.DIST.2T" => Some(fn_t_dist_2t(session, args)),
        "T.DIST.RT" => Some(fn_t_dist_rt(session, args)),
        "TDIST" => Some(fn_tdist_compat(session, args)),
        "T.INV" => Some(fn_t_inv(session, args)),
        "T.INV.2T" | "TINV" => Some(fn_t_inv_2t(session, args)),
        "T.TEST" | "TTEST" => Some(fn_t_test(session, args)),

        // Z-Test & Discrete Probability
        "Z.TEST" | "ZTEST" => Some(fn_z_test(session, args)),
        "PROB" => Some(fn_prob(session, args)),

        // Descriptive Stats & Aliases
        "PEARSON" => math_stat::try_eval_eager(session, "CORREL", args),
        "COVAR" => math_stat::try_eval_eager(session, "COVARIANCE.P", args),
        "PERCENTRANK" | "PERCENTRANK.INC" => Some(fn_percentrank(session, args, false)),
        "PERCENTRANK.EXC" => Some(fn_percentrank(session, args, true)),
        "SKEW" => Some(fn_skew(session, args, false)),
        "SKEW.P" => Some(fn_skew(session, args, true)),
        "KURT" => Some(fn_kurt(session, args)),
        "STDEVA" => Some(fn_var_or_stdev_a(session, args, true, true)),
        "STDEVPA" => Some(fn_var_or_stdev_a(session, args, false, true)),
        "VARA" => Some(fn_var_or_stdev_a(session, args, true, false)),
        "VARPA" => Some(fn_var_or_stdev_a(session, args, false, false)),

        _ => None,
    }
}

// ============================================================================
// Common Scalar / Sample Helpers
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
fn arg_bool(session: &mut EvalSession<'_>, arg: &EvalValue) -> Result<bool, CellError> {
    session.to_scalar(arg).to_bool()
}

#[inline]
fn finite_or_num(val: f64) -> EvalValue {
    if val.is_finite() {
        EvalValue::Scalar(EvalScalar::from_f64(val))
    } else {
        EvalValue::error(CellError::Num)
    }
}

fn collect_numeric_sample(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    include_text_bool_as_a: bool,
) -> Result<Vec<f64>, CellError> {
    let date1904 = session.date1904();
    let mut out = Vec::new();
    for arg in args {
        match arg {
            EvalValue::Omitted => {}
            EvalValue::Callable(_) => return Err(CellError::Calc),
            EvalValue::Scalar(sc) => {
                if !sc.is_empty() {
                    out.push(sc.to_number(date1904)?);
                }
            }
            EvalValue::Array(arr) => {
                for sc in &arr.values {
                    match sc {
                        EvalScalar::Error(e) => return Err(*e),
                        EvalScalar::Number(n) => out.push(*n),
                        EvalScalar::Bool(b) if include_text_bool_as_a => {
                            out.push(if *b { 1.0 } else { 0.0 });
                        }
                        EvalScalar::Text(_) if include_text_bool_as_a => out.push(0.0),
                        _ => {}
                    }
                }
            }
            EvalValue::Reference(rref) => {
                for area in &rref.areas {
                    if session.record_active_cycles_in_area(&area.target, area.rect) {
                        return Err(CellError::Calc);
                    }
                    let arr = session.materialize_area(area)?;
                    for sc in &arr.values {
                        match sc {
                            EvalScalar::Error(e) => return Err(*e),
                            EvalScalar::Number(n) => out.push(*n),
                            EvalScalar::Bool(b) if include_text_bool_as_a => {
                                out.push(if *b { 1.0 } else { 0.0 });
                            }
                            EvalScalar::Text(_) if include_text_bool_as_a => out.push(0.0),
                            _ => {}
                        }
                    }
                }
            }
        }
    }
    Ok(out)
}

fn collect_single_range_nums(
    session: &mut EvalSession<'_>,
    arg: &EvalValue,
) -> Result<(usize, usize, Vec<Option<f64>>), CellError> {
    if let EvalValue::Reference(rref) = arg {
        for area in &rref.areas {
            if session.record_active_cycles_in_area(&area.target, area.rect) {
                return Err(CellError::Calc);
            }
        }
    }
    let arr = session.to_array(arg)?;
    let mut vals = Vec::with_capacity(arr.values.len());
    for sc in &arr.values {
        match sc {
            EvalScalar::Error(e) => return Err(*e),
            EvalScalar::Number(n) => vals.push(Some(*n)),
            _ => vals.push(None),
        }
    }
    Ok((arr.rows, arr.cols, vals))
}

fn sample_mean_and_var(xs: &[f64]) -> (f64, f64) {
    let n = xs.len() as f64;
    let mean = xs.iter().copied().sum::<f64>() / n;
    let mut ss = 0.0;
    let mut comp = 0.0;
    for &x in xs {
        let d = x - mean;
        ss += d * d;
        comp += d;
    }
    let corrected = (ss - (comp * comp) / n).max(0.0);
    let var = if xs.len() >= 2 {
        corrected / (n - 1.0)
    } else {
        0.0
    };
    (mean, var)
}

// ============================================================================
// Beta Distribution (`BETA.DIST`, `BETADIST`, `BETA.INV`)
// ============================================================================

fn fn_beta_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(4..=6).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let alpha = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let beta_p = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[3]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    let lower = match args.get(4) {
        None | Some(EvalValue::Omitted) => 0.0,
        Some(v) => match arg_num_no_bool(session, v) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        },
    };
    let upper = match args.get(5) {
        None | Some(EvalValue::Omitted) => 1.0,
        Some(v) => match arg_num_no_bool(session, v) {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };
    if alpha <= 0.0 || beta_p <= 0.0 || upper <= lower || x < lower || x > upper {
        return EvalValue::error(CellError::Num);
    }
    let width = upper - lower;
    let t = (x - lower) / width;
    let t_comp = (upper - x) / width;
    let res = if cumulative {
        incomplete_beta(alpha, beta_p, t, t_comp).0
    } else {
        beta_density(alpha, beta_p, t, t_comp) / width
    };
    finite_or_num(res)
}

fn fn_betadist_compat(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(3..=5).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let mut forwarded = Vec::with_capacity(args.len() + 1);
    forwarded.extend_from_slice(&args[..3]);
    forwarded.push(EvalValue::boolean(true));
    forwarded.extend_from_slice(&args[3..]);
    fn_beta_dist(session, &forwarded)
}

fn fn_beta_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(3..=5).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let p = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let alpha = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let beta_p = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let lower = match args.get(3) {
        None | Some(EvalValue::Omitted) => 0.0,
        Some(v) => match arg_num_no_bool(session, v) {
            Ok(a) => a,
            Err(e) => return EvalValue::error(e),
        },
    };
    let upper = match args.get(4) {
        None | Some(EvalValue::Omitted) => 1.0,
        Some(v) => match arg_num_no_bool(session, v) {
            Ok(b) => b,
            Err(e) => return EvalValue::error(e),
        },
    };
    if alpha <= 0.0 || beta_p <= 0.0 || p <= 0.0 || p >= 1.0 || upper <= lower {
        return EvalValue::error(CellError::Num);
    }
    let (t, t_comp) = inverse_incomplete_beta(alpha, beta_p, p, 1.0 - p);
    let x = if t <= 0.5 {
        lower + t * (upper - lower)
    } else {
        upper - t_comp * (upper - lower)
    };
    finite_or_num(x)
}

// ============================================================================
// Binomial & Negative Binomial
// ============================================================================

fn fn_binom_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let number_s = match arg_num(session, &args[0]) {
        Ok(v) => v.floor(),
        Err(e) => return EvalValue::error(e),
    };
    let trials = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let p = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[3]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if trials < 0.0
        || trials >= MAX_BINOM_TRIALS
        || number_s < 0.0
        || number_s > trials
        || !(0.0..=1.0).contains(&p)
    {
        return EvalValue::error(CellError::Num);
    }
    let res = if cumulative {
        binomial_cdf(trials, number_s, p).0
    } else {
        binomial_pmf(trials, number_s, p)
    };
    finite_or_num(res)
}

fn fn_binom_dist_range(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(3..=4).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let trials = match arg_num(session, &args[0]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let p = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let number_s = match arg_num(session, &args[2]) {
        Ok(v) => v.floor(),
        Err(e) => return EvalValue::error(e),
    };
    let number_s2 = match args.get(3) {
        None | Some(EvalValue::Omitted) => number_s,
        Some(v) => match arg_num(session, v) {
            Ok(f) => f.floor(),
            Err(e) => return EvalValue::error(e),
        },
    };
    if trials < 0.0
        || trials >= MAX_BINOM_TRIALS
        || number_s < 0.0
        || number_s2 < 0.0
        || number_s > number_s2
        || number_s2 > trials
        || !(0.0..=1.0).contains(&p)
    {
        return EvalValue::error(CellError::Num);
    }
    let (below, from_lower) = if number_s == 0.0 {
        (0.0, 1.0)
    } else {
        binomial_cdf(trials, number_s - 1.0, p)
    };
    let (up_to_upper, above) = binomial_cdf(trials, number_s2, p);
    let prob = if below > 0.5 {
        from_lower - above
    } else {
        up_to_upper - below
    };
    finite_or_num(prob.clamp(0.0, 1.0))
}

fn fn_binom_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let trials = match arg_num(session, &args[0]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let p = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let alpha = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if trials < 0.0
        || trials >= MAX_BINOM_TRIALS
        || !(p > 0.0 && p < 1.0)
        || !(alpha > 0.0 && alpha < 1.0)
    {
        return EvalValue::error(CellError::Num);
    }
    let mut lo = 0u64;
    let mut hi = trials as u64;
    while lo < hi {
        let mid = lo + (hi - lo) / 2;
        if binomial_cdf(trials, mid as f64, p).0 >= alpha {
            hi = mid;
        } else {
            lo = mid + 1;
        }
    }
    EvalValue::number(lo as f64)
}

fn fn_negbinom_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let number_f = match arg_num(session, &args[0]) {
        Ok(v) => v.floor(),
        Err(e) => return EvalValue::error(e),
    };
    let number_s = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let p = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[3]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if number_f < 0.0 || number_s < 1.0 || !(p > 0.0 && p < 1.0) || number_f > (u64::MAX as f64) {
        return EvalValue::error(CellError::Num);
    }
    let comp = 1.0 - p;
    let res = if cumulative {
        incomplete_beta(number_s, number_f + 1.0, p, comp).0
    } else {
        beta_density(number_s, number_f + 1.0, p, comp) * p / (number_s + number_f)
    };
    finite_or_num(res)
}

fn fn_negbinomdist_compat(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let forwarded = [
        args[0].clone(),
        args[1].clone(),
        args[2].clone(),
        EvalValue::boolean(false),
    ];
    fn_negbinom_dist(session, &forwarded)
}

// ============================================================================
// Chi-Squared Distribution & Test
// ============================================================================

fn fn_chisq_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[2]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 || !(1.0..=MAX_CHISQ_DF).contains(&df) {
        return EvalValue::error(CellError::Num);
    }
    let res = if cumulative {
        incomplete_gamma(0.5 * df, 0.5 * x).0
    } else {
        0.5 * gamma_density(0.5 * df, 0.5 * x)
    };
    finite_or_num(res)
}

fn fn_chisq_dist_rt(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 || !(1.0..=MAX_CHISQ_DF).contains(&df) {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(incomplete_gamma(0.5 * df, 0.5 * x).1)
}

fn fn_chisq_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let p = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if !(0.0..=1.0).contains(&p) || !(1.0..=MAX_CHISQ_DF).contains(&df) {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(2.0 * inverse_incomplete_gamma(0.5 * df, p, 1.0 - p))
}

fn fn_chisq_inv_rt(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let p = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if !(0.0..=1.0).contains(&p) || !(1.0..=MAX_CHISQ_DF).contains(&df) {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(2.0 * inverse_incomplete_gamma(0.5 * df, 1.0 - p, p))
}

fn fn_chisq_test(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 || args[0].is_omitted() || args[1].is_omitted() {
        return EvalValue::error(CellError::Value);
    }
    let (r1, c1, actual) = match collect_single_range_nums(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let (r2, c2, expected) = match collect_single_range_nums(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let shape_ok =
        (r1 == r2 && c1 == c2) || (r1 == 1 && c2 == 1 && c1 == r2) || (r2 == 1 && c1 == 1 && c2 == r1);
    if !shape_ok || r1 * c1 <= 1 {
        return EvalValue::error(CellError::NA);
    }
    if actual.iter().all(Option::is_none) || expected.iter().all(Option::is_none) {
        return EvalValue::error(CellError::Div0);
    }
    let mut chi2 = 0.0f64;
    for (obs_opt, exp_opt) in actual.iter().zip(expected.iter()) {
        let (Some(obs), Some(exp)) = (obs_opt, exp_opt) else {
            continue;
        };
        if *exp == 0.0 {
            return EvalValue::error(CellError::Div0);
        }
        let d = obs - exp;
        chi2 += (d * d) / exp;
    }
    if chi2 < 0.0 {
        return EvalValue::error(CellError::Num);
    }
    let df = if r1 > 1 && c1 > 1 {
        (r1 - 1) * (c1 - 1)
    } else {
        r1 * c1 - 1
    };
    finite_or_num(incomplete_gamma(0.5 * (df as f64), 0.5 * chi2).1)
}

// ============================================================================
// Confidence Intervals, Exponential, Weibull, Fisher, F Distribution
// ============================================================================

fn fn_confidence_norm(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let alpha = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let sd = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let size = match arg_num(session, &args[2]) {
        Ok(v) => v.floor(),
        Err(e) => return EvalValue::error(e),
    };
    if !(alpha > 0.0 && alpha < 1.0) || sd <= 0.0 || size < 1.0 {
        return EvalValue::error(CellError::Num);
    }
    let Some(z) = std_norm_inv(0.5 * alpha) else {
        return EvalValue::error(CellError::Num);
    };
    finite_or_num(-z * sd / size.sqrt())
}

fn fn_confidence_t(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let alpha = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let sd = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let size = match arg_num(session, &args[2]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if !(alpha > 0.0 && alpha < 1.0) || sd <= 0.0 || size <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    if size < 2.0 {
        return EvalValue::error(CellError::Div0);
    }
    let t_crit = student_t_two_tailed_inverse(alpha, size - 1.0);
    finite_or_num(t_crit * sd / size.sqrt())
}

fn fn_expon_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let lambda = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[2]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 || lambda <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    let res = if cumulative {
        -(-lambda * x).exp_m1()
    } else {
        lambda * (-lambda * x).exp()
    };
    finite_or_num(res)
}

fn fn_weibull_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let alpha = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let beta = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[3]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 || alpha <= 0.0 || beta <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    let scaled = x / beta;
    let t = scaled.powf(alpha);
    let res = if cumulative {
        -(-t).exp_m1()
    } else if scaled == 0.0 {
        // Excel evaluates WEIBULL.DIST(0, alpha, beta, FALSE) as 0 for all valid alpha > 0.
        0.0
    } else {
        let d = (alpha / x) * t * (-t).exp();
        if d.is_finite() && d > 0.0 {
            d
        } else {
            (alpha.ln() + alpha * scaled.ln() - x.ln() - t).exp()
        }
    };
    finite_or_num(res)
}

fn fn_fisher(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc.to_number(date1904) {
        Ok(x) if x > -1.0 && x < 1.0 => EvalScalar::from_f64(0.5 * ((1.0 + x) / (1.0 - x)).ln()),
        Ok(_) => EvalScalar::Error(CellError::Num),
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_fisher_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc.to_number(date1904) {
        Ok(y) => EvalScalar::from_f64(y.tanh()),
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_f_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df1 = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let df2 = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[3]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 || df1 < 1.0 || df2 < 1.0 {
        return EvalValue::error(CellError::Num);
    }
    let res = if cumulative {
        f_cdf(x, df1, df2).0
    } else {
        f_density(x, df1, df2)
    };
    finite_or_num(res)
}

fn fn_f_dist_rt(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df1 = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let df2 = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 || df1 < 1.0 || df2 < 1.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(f_cdf(x, df1, df2).1)
}

fn fn_f_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let p = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df1 = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let df2 = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if !(0.0..=1.0).contains(&p) || df1 < 1.0 || df2 < 1.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(f_inverse(p, 1.0 - p, df1, df2))
}

fn fn_f_inv_rt(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let p = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df1 = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let df2 = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if !(p > 0.0 && p <= 1.0) || df1 < 1.0 || df2 < 1.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(f_inverse(1.0 - p, p, df1, df2))
}

fn fn_f_test(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let v1_opts = match collect_single_range_nums(session, &args[0]) {
        Ok((_, _, v)) => v,
        Err(e) => return EvalValue::error(e),
    };
    let v2_opts = match collect_single_range_nums(session, &args[1]) {
        Ok((_, _, v)) => v,
        Err(e) => return EvalValue::error(e),
    };
    let xs1: Vec<f64> = v1_opts.into_iter().flatten().collect();
    let xs2: Vec<f64> = v2_opts.into_iter().flatten().collect();
    if xs1.len() < 2 || xs2.len() < 2 {
        return EvalValue::error(CellError::Div0);
    }
    let var1 = sample_mean_and_var(&xs1).1;
    let var2 = sample_mean_and_var(&xs2).1;
    if var1 <= 0.0 || var2 <= 0.0 {
        return EvalValue::error(CellError::Div0);
    }
    let mut f = var1 / var2;
    let mut df1 = (xs1.len() - 1) as f64;
    let mut df2 = (xs2.len() - 1) as f64;
    if f < 1.0 {
        f = 1.0 / f;
        std::mem::swap(&mut df1, &mut df2);
    }
    let p = (2.0 * f_cdf(f, df1, df2).1).clamp(0.0, 1.0);
    finite_or_num(p)
}

// ============================================================================
// Gamma, Normal Helpers, Log-Normal, Hypergeometric, Poisson
// ============================================================================

fn fn_gamma(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc.to_number(date1904) {
        Ok(x) => {
            if x == 0.0 || (x < 0.0 && x.trunc() == x) {
                return EvalScalar::Error(CellError::Num);
            }
            EvalScalar::from_f64(tgamma(x))
        }
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_gammaln(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc.to_number(date1904) {
        Ok(x) if x > 0.0 => EvalScalar::from_f64(ln_gamma(x)),
        Ok(_) => EvalScalar::Error(CellError::Num),
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_gamma_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let alpha = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let beta_scale = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[3]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 || alpha <= 0.0 || beta_scale <= 0.0 || (!cumulative && x == 0.0 && alpha <= 1.0) {
        return EvalValue::error(CellError::Num);
    }
    let t = x / beta_scale;
    let res = if cumulative {
        incomplete_gamma(alpha, t).0
    } else {
        gamma_density(alpha, t) / beta_scale
    };
    finite_or_num(res)
}

fn fn_gamma_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let p = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let alpha = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let beta_scale = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if !(0.0..=1.0).contains(&p) || alpha <= 0.0 || beta_scale <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(beta_scale * inverse_incomplete_gamma(alpha, p, 1.0 - p))
}

fn fn_gauss(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc.to_number(date1904) {
        Ok(z) => EvalScalar::from_f64(std_norm_cdf(z) - 0.5),
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_phi(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc.to_number(date1904) {
        Ok(z) => EvalScalar::from_f64(std_norm_pdf(z)),
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_standardize(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mean = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let sd = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if sd <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num((x - mean) / sd)
}

fn fn_normsdist_compat(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 1 {
        return EvalValue::error(CellError::Value);
    }
    let date1904 = session.date1904();
    session.lift_unary(&args[0], |sc| match sc.to_number(date1904) {
        Ok(z) => EvalScalar::from_f64(std_norm_cdf(z)),
        Err(e) => EvalScalar::Error(e),
    })
}

fn fn_lognorm_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mean = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let sd = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[3]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if x <= 0.0 || sd <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    let z = (x.ln() - mean) / sd;
    let res = if cumulative {
        std_norm_cdf(z)
    } else {
        std_norm_pdf(z) / (x * sd)
    };
    finite_or_num(res)
}

fn fn_lognormdist_compat(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let forwarded = [
        args[0].clone(),
        args[1].clone(),
        args[2].clone(),
        EvalValue::boolean(true),
    ];
    fn_lognorm_dist(session, &forwarded)
}

fn fn_lognorm_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let p = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mean = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let sd = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if !(p > 0.0 && p < 1.0) || sd <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    let Some(z) = std_norm_inv(p) else {
        return EvalValue::error(CellError::Num);
    };
    finite_or_num((mean + sd * z).exp())
}

fn fn_hypgeom_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 5 {
        return EvalValue::error(CellError::Value);
    }
    let sample_s = match arg_num_no_bool(session, &args[0]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let number_sample = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let population_s = match arg_num_no_bool(session, &args[2]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let number_pop = match arg_num_no_bool(session, &args[3]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[4]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    const MAX_HYPGEOM_POP: f64 = 1e9;
    if sample_s < 0.0
        || number_pop > MAX_HYPGEOM_POP
        || sample_s > number_sample.min(population_s)
        || sample_s < (number_sample + population_s - number_pop).max(0.0)
        || number_sample <= 0.0
        || number_sample > number_pop
        || population_s <= 0.0
        || population_s > number_pop
    {
        return EvalValue::error(CellError::Num);
    }
    let prob = if cumulative {
        hypergeometric_cdf(sample_s, number_sample, population_s, number_pop)
    } else {
        hypergeometric_pmf(sample_s, number_sample, population_s, number_pop)
    };
    finite_or_num(prob)
}

fn fn_hypgeomdist_compat(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let forwarded = [
        args[0].clone(),
        args[1].clone(),
        args[2].clone(),
        args[3].clone(),
        EvalValue::boolean(false),
    ];
    fn_hypgeom_dist(session, &forwarded)
}

fn fn_poisson_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let lambda = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[2]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 || lambda < 0.0 || x > (u64::MAX as f64) {
        return EvalValue::error(CellError::Num);
    }
    let k = x.trunc() as u64;
    if lambda == 0.0 {
        return EvalValue::number(if cumulative || k == 0 { 1.0 } else { 0.0 });
    }
    let a = (k as f64) + 1.0;
    let res = if cumulative {
        incomplete_gamma(a, lambda).1
    } else {
        gamma_density(a, lambda)
    };
    finite_or_num(res)
}

// ============================================================================
// Student's t Distribution & T.TEST
// ============================================================================

fn fn_t_dist(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    let cumulative = match arg_bool(session, &args[2]) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    if df < 1.0 {
        return EvalValue::error(if !cumulative {
            CellError::Div0
        } else {
            CellError::Num
        });
    }
    let res = if cumulative {
        student_t_cdf(x, df).0
    } else {
        student_t_density(x, df)
    };
    finite_or_num(res)
}

fn fn_t_dist_2t(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 || df < 1.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num((2.0 * student_t_cdf(x, df).1).clamp(0.0, 1.0))
}

fn fn_t_dist_rt(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if df < 1.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(student_t_cdf(x, df).1)
}

fn fn_tdist_compat(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 3 {
        return EvalValue::error(CellError::Value);
    }
    let x = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if x < 0.0 {
        return EvalValue::error(CellError::Num);
    }
    let tails = match arg_num(session, &args[2]) {
        Ok(v) => v.trunc() as i64,
        Err(e) => return EvalValue::error(e),
    };
    match tails {
        1 => fn_t_dist_rt(session, &args[..2]),
        2 => fn_t_dist_2t(session, &args[..2]),
        _ => EvalValue::error(CellError::Num),
    }
}

fn fn_t_inv(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let p = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if p == 0.0 && df == 1.0 {
        return EvalValue::error(CellError::Div0);
    }
    if !(p > 0.0 && p < 1.0) || df < 1.0 {
        return EvalValue::error(CellError::Num);
    }
    let x = if df == 1.0 {
        if p < 0.5 {
            -cauchy_upper_quantile(p)
        } else {
            cauchy_upper_quantile(1.0 - p)
        }
    } else if p < 0.5 {
        -student_t_two_tailed_inverse(2.0 * p, df)
    } else {
        student_t_two_tailed_inverse(2.0 * (1.0 - p), df)
    };
    finite_or_num(x)
}

fn fn_t_inv_2t(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 2 {
        return EvalValue::error(CellError::Value);
    }
    let p = match arg_num(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let df = match arg_num(session, &args[1]) {
        Ok(v) => v.trunc(),
        Err(e) => return EvalValue::error(e),
    };
    if df == 1.0 && p == 0.0 {
        return EvalValue::error(CellError::Div0);
    }
    if !(p > 0.0 && p < 2.0) || df < 1.0 {
        return EvalValue::error(CellError::Num);
    }
    if df == 1.0 {
        return finite_or_num(cauchy_upper_quantile(0.5 * p));
    }
    let x = if p > 1.0 {
        -student_t_two_tailed_inverse(2.0 - p, df)
    } else {
        student_t_two_tailed_inverse(p, df)
    };
    finite_or_num(x)
}

fn fn_t_test(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.len() != 4 {
        return EvalValue::error(CellError::Value);
    }
    let (_, _, v1_opts) = match collect_single_range_nums(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let (_, _, v2_opts) = match collect_single_range_nums(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let tails = match arg_num(session, &args[2]) {
        Ok(v) if v.trunc() == 1.0 => 1,
        Ok(v) if v.trunc() == 2.0 => 2,
        Ok(_) => return EvalValue::error(CellError::Num),
        Err(e) => return EvalValue::error(e),
    };
    let test_type = match arg_num(session, &args[3]) {
        Ok(v) if v.trunc() == 1.0 => 1,
        Ok(v) if v.trunc() == 2.0 => 2,
        Ok(v) if v.trunc() == 3.0 => 3,
        Ok(_) => return EvalValue::error(CellError::Num),
        Err(e) => return EvalValue::error(e),
    };

    let (t_stat, df) = match test_type {
        1 => {
            if v1_opts.len() != v2_opts.len() {
                return EvalValue::error(CellError::NA);
            }
            let diffs: Vec<f64> = v1_opts
                .into_iter()
                .zip(v2_opts)
                .filter_map(|(a, b)| match (a, b) {
                    (Some(x), Some(y)) => Some(x - y),
                    _ => None,
                })
                .collect();
            if diffs.len() < 2 {
                return EvalValue::error(CellError::Div0);
            }
            let (md, vd) = sample_mean_and_var(&diffs);
            if vd <= 0.0 {
                return EvalValue::error(CellError::Div0);
            }
            let t = md / (vd.sqrt() / (diffs.len() as f64).sqrt());
            (t, (diffs.len() - 1) as f64)
        }
        2 => {
            let xs1: Vec<f64> = v1_opts.into_iter().flatten().collect();
            let xs2: Vec<f64> = v2_opts.into_iter().flatten().collect();
            if xs1.len() < 2 || xs2.len() < 2 {
                return EvalValue::error(CellError::Div0);
            }
            let (m1, v1) = sample_mean_and_var(&xs1);
            let (m2, v2) = sample_mean_and_var(&xs2);
            let df = (xs1.len() + xs2.len() - 2) as f64;
            let sp2 = (((xs1.len() - 1) as f64) * v1 + ((xs2.len() - 1) as f64) * v2) / df;
            if sp2 <= 0.0 {
                return EvalValue::error(CellError::Div0);
            }
            let denom = (sp2 * (1.0 / (xs1.len() as f64) + 1.0 / (xs2.len() as f64))).sqrt();
            if denom == 0.0 {
                return EvalValue::error(CellError::Div0);
            }
            ((m1 - m2) / denom, df)
        }
        _ => {
            let xs1: Vec<f64> = v1_opts.into_iter().flatten().collect();
            let xs2: Vec<f64> = v2_opts.into_iter().flatten().collect();
            if xs1.len() < 2 || xs2.len() < 2 {
                return EvalValue::error(CellError::Div0);
            }
            let (m1, v1) = sample_mean_and_var(&xs1);
            let (m2, v2) = sample_mean_and_var(&xs2);
            let s1n = v1 / (xs1.len() as f64);
            let s2n = v2 / (xs2.len() as f64);
            let denom = (s1n + s2n).sqrt();
            if denom == 0.0 {
                return EvalValue::error(CellError::Div0);
            }
            let num_df = (s1n + s2n) * (s1n + s2n);
            let den_df =
                (s1n * s1n) / ((xs1.len() - 1) as f64) + (s2n * s2n) / ((xs2.len() - 1) as f64);
            if den_df == 0.0 {
                return EvalValue::error(CellError::Div0);
            }
            ((m1 - m2) / denom, num_df / den_df)
        }
    };

    let upper_tail = student_t_cdf(t_stat.abs(), df).1;
    let p = if tails == 2 {
        (2.0 * upper_tail).clamp(0.0, 1.0)
    } else {
        upper_tail.clamp(0.0, 1.0)
    };
    finite_or_num(p)
}

// ============================================================================
// Z.TEST, PROB, PERCENTRANK.*, SKEW, SKEW.P, KURT, STDEVA/STDEVPA/VARA/VARPA
// ============================================================================

fn fn_z_test(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(2..=3).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let (_, _, vals) = match collect_single_range_nums(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let nums: Vec<f64> = vals.into_iter().flatten().collect();
    if nums.is_empty() {
        return EvalValue::error(CellError::NA);
    }
    let x_val = match arg_num_no_bool(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let sigma_opt = match args.get(2) {
        None | Some(EvalValue::Omitted) => None,
        Some(v) => match arg_num_no_bool(session, v) {
            Ok(s) => {
                if s <= 0.0 {
                    return EvalValue::error(CellError::Num);
                }
                Some(s)
            }
            Err(e) => return EvalValue::error(e),
        },
    };
    let (mean, var_s) = sample_mean_and_var(&nums);
    let sigma = match sigma_opt {
        Some(s) => s,
        None => {
            if nums.len() < 2 || var_s <= 0.0 {
                return EvalValue::error(CellError::Div0);
            }
            var_s.sqrt()
        }
    };
    let denom = sigma / (nums.len() as f64).sqrt();
    if denom == 0.0 {
        return EvalValue::error(CellError::Div0);
    }
    let z = (mean - x_val) / denom;
    finite_or_num((1.0 - std_norm_cdf(z)).clamp(0.0, 1.0))
}

fn fn_prob(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if !(3..=4).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let (_, _, x_opts) = match collect_single_range_nums(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let (_, _, p_opts) = match collect_single_range_nums(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let xs: Vec<f64> = x_opts.into_iter().flatten().collect();
    let ps: Vec<f64> = p_opts.into_iter().flatten().collect();
    if xs.len() != ps.len() {
        return EvalValue::error(CellError::NA);
    }
    if xs.is_empty() {
        return EvalValue::error(CellError::Div0);
    }
    let mut prob_sum = 0.0f64;
    for &p in &ps {
        if !(0.0..=1.0).contains(&p) {
            return EvalValue::error(CellError::Num);
        }
        prob_sum += p;
    }
    if (prob_sum - 1.0).abs() > 1e-12 {
        return EvalValue::error(CellError::Num);
    }
    let lower = match arg_num(session, &args[2]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let upper = match args.get(3) {
        None | Some(EvalValue::Omitted) => lower,
        Some(v) => match arg_num(session, v) {
            Ok(u) => u,
            Err(e) => return EvalValue::error(e),
        },
    };
    if lower > upper {
        return EvalValue::number(0.0);
    }
    let total: f64 = xs
        .iter()
        .zip(ps.iter())
        .filter(|&(&x, _)| x >= lower && x <= upper)
        .map(|(_, &p)| p)
        .sum();
    finite_or_num(total)
}

fn fn_percentrank(session: &mut EvalSession<'_>, args: &[EvalValue], exclusive: bool) -> EvalValue {
    if !(2..=3).contains(&args.len()) {
        return EvalValue::error(CellError::Value);
    }
    let (_, _, vals) = match collect_single_range_nums(session, &args[0]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let mut sorted: Vec<f64> = vals.into_iter().flatten().collect();
    if sorted.is_empty() {
        return EvalValue::error(CellError::NA);
    }
    sorted.sort_by(|a, b| excel_float_cmp(*a, *b));

    let x = match arg_num(session, &args[1]) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let sig: i32 = match args.get(2) {
        None | Some(EvalValue::Omitted) => 3,
        Some(v) => match arg_num(session, v) {
            Ok(s) if s.floor() >= 1.0 => (s.floor() as i64).clamp(1, 308) as i32,
            Ok(_) => return EvalValue::error(CellError::Num),
            Err(e) => return EvalValue::error(e),
        },
    };

    let n = sorted.len();
    if x < sorted[0] || x > sorted[n - 1] {
        return EvalValue::error(CellError::NA);
    }
    if n == 1 {
        // Single-element array matching x yields 1.0 in both PERCENTRANK.INC and PERCENTRANK.EXC.
        return EvalValue::number(1.0);
    }

    let k = sorted.partition_point(|&v| v < x);
    let rank = if !exclusive {
        if k == n || (k < n && sorted[k] == x) {
            (k as f64) / ((n - 1) as f64)
        } else {
            let frac = (x - sorted[k - 1]) / (sorted[k] - sorted[k - 1]);
            ((k as f64) - 1.0 + frac) / ((n - 1) as f64)
        }
    } else {
        let vpos = if k < n && sorted[k] == x {
            k as f64
        } else if k > 0 && k < n {
            let frac = (x - sorted[k - 1]) / (sorted[k] - sorted[k - 1]);
            (k as f64) - 1.0 + frac
        } else {
            k as f64
        };
        (vpos + 1.0) / ((n + 1) as f64)
    };
    let factor = 10f64.powi(sig);
    finite_or_num((rank * factor).floor() / factor)
}

fn fn_skew(session: &mut EvalSession<'_>, args: &[EvalValue], population: bool) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let nums = match collect_numeric_sample(session, args, false) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let n = nums.len();
    if n < 3 {
        return EvalValue::error(CellError::Div0);
    }
    let nf = n as f64;
    let mean = nums.iter().copied().sum::<f64>() / nf;
    let mut m2 = 0.0;
    for &x in &nums {
        let d = x - mean;
        m2 += d * d;
    }
    if excel_float_eq(m2, 0.0) {
        return EvalValue::error(CellError::Div0);
    }
    let res = if population {
        let sigma = (m2 / nf).sqrt();
        let sum3: f64 = nums.iter().map(|&x| ((x - mean) / sigma).powi(3)).sum();
        sum3 / nf
    } else {
        let s = (m2 / (nf - 1.0)).sqrt();
        let sum3: f64 = nums.iter().map(|&x| ((x - mean) / s).powi(3)).sum();
        (nf / ((nf - 1.0) * (nf - 2.0))) * sum3
    };
    finite_or_num(res)
}

fn fn_kurt(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let nums = match collect_numeric_sample(session, args, false) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let n = nums.len();
    if n < 4 {
        return EvalValue::error(CellError::Div0);
    }
    let nf = n as f64;
    let mean = nums.iter().copied().sum::<f64>() / nf;
    let mut m2 = 0.0;
    for &x in &nums {
        let d = x - mean;
        m2 += d * d;
    }
    if excel_float_eq(m2, 0.0) {
        return EvalValue::error(CellError::Div0);
    }
    let s = (m2 / (nf - 1.0)).sqrt();
    let sum4: f64 = nums.iter().map(|&x| ((x - mean) / s).powi(4)).sum();
    let term1 = (nf * (nf + 1.0)) / ((nf - 1.0) * (nf - 2.0) * (nf - 3.0)) * sum4;
    let term2 = (3.0 * (nf - 1.0) * (nf - 1.0)) / ((nf - 2.0) * (nf - 3.0));
    finite_or_num(term1 - term2)
}

fn fn_var_or_stdev_a(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_sample: bool,
    take_sqrt: bool,
) -> EvalValue {
    if args.is_empty() {
        return EvalValue::error(CellError::Value);
    }
    let nums = match collect_numeric_sample(session, args, true) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    let min_n = if is_sample { 2 } else { 1 };
    if nums.len() < min_n {
        return EvalValue::error(CellError::Div0);
    }
    let nf = nums.len() as f64;
    let mean = nums.iter().copied().sum::<f64>() / nf;
    let mut ss = 0.0;
    let mut comp = 0.0;
    for &x in &nums {
        let d = x - mean;
        ss += d * d;
        comp += d;
    }
    let corrected = (ss - (comp * comp) / nf).max(0.0);
    let denom = if is_sample { nf - 1.0 } else { nf };
    let var = if excel_float_eq(corrected, 0.0) {
        0.0
    } else {
        corrected / denom
    };
    finite_or_num(if take_sqrt { var.sqrt() } else { var })
}
