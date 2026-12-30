//! Linear & exponential regression array functions (`LINEST`, `LOGEST`, `TREND`, `GROWTH`).
//!
//! Uses column-pivoted Householder QR decomposition on mean-centered predictors (when
//! `const = TRUE`) for numerical stability, collinearity detection, and full 5-row Excel
//! regression statistics output (`stats = TRUE`).

use rspreadsheet_model::CellError;

use crate::eval::{EvalSession, MAX_ARRAY_CELLS};
use crate::functions::stat_dist::{lift_single_value_args, StatFn};
use crate::value::{Array2D, EvalScalar, EvalValue};

/// Relative residual norm below which a predictor column is dropped as collinear.
const COLLINEARITY_TOLERANCE: f64 = 5e-7;

#[inline(never)]
pub fn try_eval_eager(
    session: &mut EvalSession<'_>,
    upper_name: &str,
    args: &[EvalValue],
) -> Option<EvalValue> {
    match upper_name {
        "LINEST" => Some(lift_flags(session, args, 2, |s, a| fn_linest_or_logest(s, a, false))),
        "LOGEST" => Some(lift_flags(session, args, 2, |s, a| fn_linest_or_logest(s, a, true))),
        "TREND" => Some(lift_flags(session, args, 3, |s, a| fn_trend_or_growth(s, a, false))),
        "GROWTH" => Some(lift_flags(session, args, 3, |s, a| fn_trend_or_growth(s, a, true))),
        _ => None,
    }
}

/// Runs a regression once per element of an array passed as `const` or `stats`. A range passed there
/// is not an array to Excel: [`optional_bool_arg`] takes its first cell.
fn lift_flags(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    first_flag: usize,
    eval: StatFn,
) -> EvalValue {
    let is_flag_array = |i: usize| i >= first_flag && matches!(args[i], EvalValue::Array(_));
    lift_single_value_args(session, args, &is_flag_array, eval)
}

// Householder QR Least-Squares Solver

struct LeastSquares {
    beta: Vec<f64>,
    inverse: Vec<Vec<f64>>,
    kept: usize,
    ss_res: f64,
}

#[inline]
fn dot(a: &[f64], b: &[f64]) -> f64 {
    a.iter().zip(b).map(|(x, y)| x * y).sum()
}

#[inline]
fn norm(a: &[f64]) -> f64 {
    dot(a, a).sqrt()
}

fn solve_least_squares(
    mut columns: Vec<Vec<f64>>,
    sizes: &[f64],
    mut y: Vec<f64>,
    intercept_first: bool,
) -> LeastSquares {
    let n = y.len();
    let k = columns.len();
    let mut remaining: Vec<usize> = (0..k).collect();
    let mut order: Vec<usize> = Vec::with_capacity(k);

    for row in 0..n {
        let part_left = |col: &[f64]| norm(&col[row..]);
        let next = if intercept_first && row == 0 {
            0
        } else {
            remaining.retain(|&j| {
                let sz = sizes[j];
                !(sz > 0.0 && part_left(&columns[j]) <= COLLINEARITY_TOLERANCE * sz)
            });
            let mut best: Option<(usize, f64)> = None;
            for &j in &remaining {
                let left = part_left(&columns[j]);
                if best.map_or(true, |(_, best_left)| left > best_left) {
                    best = Some((j, left));
                }
            }
            match best {
                Some((j, _)) => j,
                None => break,
            }
        };
        remaining.retain(|&j| j != next);
        order.push(next);

        let s = norm(&columns[next][row..]);
        if s > 0.0 {
            let mut v = columns[next][row..].to_vec();
            v[0] += if v[0] > 0.0 { s } else { -s };
            let vv = dot(&v, &v);
            if vv > 0.0 {
                for column in columns.iter_mut().chain(std::iter::once(&mut y)) {
                    let factor = 2.0 * dot(&v, &column[row..]) / vv;
                    for (value, &vi) in column[row..].iter_mut().zip(&v) {
                        *value -= factor * vi;
                    }
                }
            }
        }
        if remaining.is_empty() {
            break;
        }
    }

    let kept = order.len();
    let pivots: Vec<usize> = (0..kept).filter(|&t| columns[order[t]][t] != 0.0).collect();
    let r_at = |row: usize, t: usize| columns[order[t]][row];

    let mut beta = vec![0.0; k];
    for (i, &t) in pivots.iter().enumerate().rev() {
        let rest: f64 = pivots[i + 1..]
            .iter()
            .map(|&u| r_at(t, u) * beta[order[u]])
            .sum();
        beta[order[t]] = (y[t] - rest) / r_at(t, t);
    }

    let m = pivots.len();
    let mut r_inv = vec![vec![0.0; m]; m];
    for i in (0..m).rev() {
        let diag = r_at(pivots[i], pivots[i]);
        r_inv[i][i] = 1.0 / diag;
        for c in (i + 1)..m {
            let sum: f64 = ((i + 1)..=c)
                .map(|u| r_at(pivots[i], pivots[u]) * r_inv[u][c])
                .sum();
            r_inv[i][c] = -sum / diag;
        }
    }

    let mut inverse = vec![vec![0.0; k]; k];
    for a in 0..m {
        for b in 0..m {
            inverse[order[pivots[a]]][order[pivots[b]]] =
                (0..m).map(|c| r_inv[a][c] * r_inv[b][c]).sum();
        }
    }

    let ss_res = y[kept.min(n)..].iter().map(|v| v * v).sum();
    LeastSquares {
        beta,
        inverse,
        kept,
        ss_res,
    }
}

// Data Extraction & Orientation

#[derive(Clone, Copy)]
enum Orientation {
    Column,
    Row,
    Grid,
}

impl Orientation {
    #[inline]
    fn of(rows: usize, cols: usize) -> Self {
        if cols == 1 {
            Self::Column
        } else if rows == 1 {
            Self::Row
        } else {
            Self::Grid
        }
    }
}

struct RegressionData {
    y: Vec<f64>,
    x: Vec<Vec<f64>>,
    p: usize,
    orientation: Orientation,
    y_cols: usize,
}

struct PredictionPoints {
    observations: Vec<Vec<f64>>,
    cols: usize,
}

fn transpose_2d(matrix: &[Vec<f64>]) -> Vec<Vec<f64>> {
    let rows = matrix.len();
    let cols = matrix.first().map_or(0, Vec::len);
    let mut out = vec![vec![0.0; rows]; cols];
    for (r, row) in matrix.iter().enumerate() {
        for (c, &val) in row.iter().enumerate() {
            out[c][r] = val;
        }
    }
    out
}

fn extract_numeric_matrix(
    session: &mut EvalSession<'_>,
    arg: &EvalValue,
) -> Result<(usize, usize, Vec<Vec<f64>>), CellError> {
    if let EvalValue::Reference(rref) = arg {
        for area in &rref.areas {
            if session.record_active_cycles_in_area(&area.target, area.rect) {
                return Err(CellError::Calc);
            }
        }
    }
    let arr = session.to_array(arg)?;
    if arr.rows == 0 || arr.cols == 0 {
        return Err(CellError::Value);
    }
    let mut mat = Vec::with_capacity(arr.rows);
    for r in 0..arr.rows {
        let mut row = Vec::with_capacity(arr.cols);
        for c in 0..arr.cols {
            match arr.values[r * arr.cols + c] {
                EvalScalar::Number(v) if v.is_finite() => row.push(v),
                EvalScalar::Number(_) => return Err(CellError::Num),
                EvalScalar::Error(e) => return Err(e),
                EvalScalar::Empty | EvalScalar::Text(_) | EvalScalar::Bool(_) => {
                    return Err(CellError::Value);
                }
            }
        }
        mat.push(row);
    }
    Ok((arr.rows, arr.cols, mat))
}

fn x_observations(
    x_mat: Vec<Vec<f64>>,
    orientation: Orientation,
    y_rows: usize,
    y_cols: usize,
) -> Option<Vec<Vec<f64>>> {
    let x_rows = x_mat.len();
    let x_cols = x_mat.first().map_or(0, Vec::len);
    match orientation {
        Orientation::Column => {
            if x_rows == y_rows {
                Some(x_mat)
            } else {
                None
            }
        }
        Orientation::Row => {
            if x_cols == y_cols {
                Some(transpose_2d(&x_mat))
            } else {
                None
            }
        }
        Orientation::Grid => {
            if x_rows == y_rows && x_cols == y_cols {
                Some(x_mat.into_iter().flatten().map(|v| vec![v]).collect())
            } else {
                None
            }
        }
    }
}

fn collect_regression_data(
    session: &mut EvalSession<'_>,
    y_arg: &EvalValue,
    x_arg: Option<&EvalValue>,
) -> Result<RegressionData, CellError> {
    let (y_rows, y_cols, y_mat) = extract_numeric_matrix(session, y_arg)?;
    let orientation = Orientation::of(y_rows, y_cols);
    let y: Vec<f64> = y_mat.into_iter().flatten().collect();
    let n = y.len();

    let x = match x_arg.filter(|v| !v.is_omitted()) {
        None => (1..=n).map(|i| vec![i as f64]).collect(),
        Some(xa) => {
            let (_, _, x_mat) = extract_numeric_matrix(session, xa)?;
            x_observations(x_mat, orientation, y_rows, y_cols).ok_or(CellError::Ref)?
        }
    };
    let p = x.first().map_or(0, Vec::len);
    Ok(RegressionData {
        y,
        x,
        p,
        orientation,
        y_cols,
    })
}

fn collect_prediction_points(
    session: &mut EvalSession<'_>,
    new_x_arg: Option<&EvalValue>,
    data: RegressionData,
) -> Result<PredictionPoints, CellError> {
    let Some(nx) = new_x_arg.filter(|v| !v.is_omitted()) else {
        return Ok(PredictionPoints {
            observations: data.x,
            cols: data.y_cols,
        });
    };
    let (rows, cols, new_x) = extract_numeric_matrix(session, nx)?;
    let pts = if data.p == 1 {
        Some(PredictionPoints {
            observations: new_x.into_iter().flatten().map(|v| vec![v]).collect(),
            cols,
        })
    } else {
        match data.orientation {
            Orientation::Column => (cols == data.p).then_some(PredictionPoints {
                observations: new_x,
                cols: 1,
            }),
            Orientation::Row => (rows == data.p).then(|| PredictionPoints {
                observations: transpose_2d(&new_x),
                cols,
            }),
            Orientation::Grid => None,
        }
    };
    pts.ok_or(CellError::Ref)
}

// Core Regression & Output Builders

struct RegResult {
    /// Coefficients in Excel output order: `[m_p, ..., m_1, b]`.
    coeffs: Vec<f64>,
    std_errors: Option<Vec<f64>>,
    r_squared: Option<f64>,
    se_y: Option<f64>,
    f_stat: Option<f64>,
    df_res: Option<f64>,
    ss_reg: Option<f64>,
    ss_res: Option<f64>,
}

fn fit_linear_regression(
    y: &[f64],
    x: &[Vec<f64>],
    p: usize,
    const_term: bool,
    compute_stats: bool,
) -> Option<RegResult> {
    let n = y.len();
    let k = p + usize::from(const_term);
    if n == 0 || k == 0 {
        return None;
    }

    let raw_cols: Vec<Vec<f64>> = (0..p).map(|j| x.iter().map(|row| row[j]).collect()).collect();
    let means: Vec<f64> = if const_term {
        raw_cols
            .iter()
            .map(|col| col.iter().sum::<f64>() / (n as f64))
            .collect()
    } else {
        vec![0.0; p]
    };
    let x_cols: Vec<Vec<f64>> = raw_cols
        .into_iter()
        .zip(&means)
        .map(|(col, &mean)| {
            if !const_term {
                col
            } else if col.iter().all(|&v| v == col[0]) {
                vec![0.0; n]
            } else {
                col.iter().map(|v| v - mean).collect()
            }
        })
        .collect();

    let mut sizes = Vec::with_capacity(k);
    let mut columns = Vec::with_capacity(k);
    if const_term {
        sizes.push(0.0);
        columns.push(vec![1.0; n]);
    }
    for col in x_cols {
        sizes.push(norm(&col));
        columns.push(col);
    }

    let sol = solve_least_squares(columns, &sizes, y.to_vec(), const_term);
    let beta = &sol.beta;

    let mut intercept_weights = Vec::with_capacity(p + 1);
    intercept_weights.push(1.0);
    for &m in &means {
        intercept_weights.push(-m);
    }
    let intercept = if const_term {
        dot(&intercept_weights, beta)
    } else {
        0.0
    };

    let mut coeffs: Vec<f64> = beta[usize::from(const_term)..].iter().rev().copied().collect();
    coeffs.push(intercept);

    if !compute_stats {
        return Some(RegResult {
            coeffs,
            std_errors: None,
            r_squared: None,
            se_y: None,
            f_stat: None,
            df_res: None,
            ss_reg: None,
            ss_res: None,
        });
    }

    let df = (n as f64) - (sol.kept as f64);
    let y_energy: f64 = y.iter().map(|&yi| yi * yi).sum();
    let ss_tot: f64 = if const_term {
        let mean_y = y.iter().sum::<f64>() / (n as f64);
        y.iter().map(|&yi| (yi - mean_y).powi(2)).sum()
    } else {
        y_energy
    };
    // Snap Householder QR floating-point residual noise (~1e-31 relative) on exact linear fits
    // to 0.0 without breaking scale invariance for tiny y (e.g. 1e-14), so exact-fit `F` yields `#NUM!`.
    let ss_res = if sol.ss_res <= 1e-26 * ss_tot.max(y_energy) {
        0.0
    } else {
        sol.ss_res
    };
    let ss_reg = (ss_tot - ss_res).max(0.0);
    let r_sq = if ss_tot > 0.0 {
        (1.0 - ss_res / ss_tot).clamp(0.0, 1.0)
    } else {
        1.0
    };
    let var_y = if df > 0.0 { ss_res / df } else { 0.0 };
    let se_y = var_y.sqrt();

    let df_model = (sol.kept.saturating_sub(usize::from(const_term))) as f64;
    let f_stat = if df > 0.0 && df_model > 0.0 && ss_res > 0.0 {
        (ss_reg / df_model) / (ss_res / df)
    } else {
        f64::NAN
    };

    let inv = &sol.inverse;
    let se_beta: Vec<f64> = (0..k)
        .map(|j| {
            let variance = if const_term && j == 0 {
                let quad: f64 = (0..k)
                    .map(|r| intercept_weights[r] * dot(&inv[r], &intercept_weights))
                    .sum();
                var_y * quad.max(0.0)
            } else {
                var_y * inv[j][j].max(0.0)
            };
            variance.sqrt()
        })
        .collect();

    let mut std_errors: Vec<f64> = se_beta[usize::from(const_term)..]
        .iter()
        .rev()
        .copied()
        .collect();
    std_errors.push(if const_term { se_beta[0] } else { f64::NAN });

    Some(RegResult {
        coeffs,
        std_errors: Some(std_errors),
        r_squared: Some(r_sq),
        se_y: Some(se_y),
        f_stat: Some(f_stat),
        df_res: Some(df),
        ss_reg: Some(ss_reg),
        ss_res: Some(ss_res),
    })
}

fn build_linest_array(reg: RegResult, stats: bool) -> EvalValue {
    let ncols = reg.coeffs.len();
    if !stats {
        let vals: Vec<EvalScalar> = reg.coeffs.into_iter().map(EvalScalar::from_f64).collect();
        return EvalValue::Array(Array2D::new(1, ncols, vals));
    }

    let mut out = vec![EvalScalar::Error(CellError::NA); 5 * ncols];
    // Row 0: slopes (reversed) + intercept
    for (c, &v) in reg.coeffs.iter().enumerate() {
        out[c] = EvalScalar::from_f64(v);
    }
    // Row 1: standard errors
    if let Some(ses) = reg.std_errors {
        for (c, v) in ses.into_iter().enumerate() {
            out[ncols + c] = if v.is_nan() {
                EvalScalar::Error(CellError::NA)
            } else {
                EvalScalar::from_f64(v)
            };
        }
    }
    // Row 2: [R^2, se_y, #N/A, ...]
    if let Some(r2) = reg.r_squared {
        out[2 * ncols] = EvalScalar::from_f64(r2);
    }
    if ncols > 1 {
        if let Some(sey) = reg.se_y.filter(|v| !v.is_nan()) {
            out[2 * ncols + 1] = EvalScalar::from_f64(sey);
        }
    }
    // Row 3: [F, df, #N/A, ...]
    out[3 * ncols] = match reg.f_stat {
        Some(f) if f.is_finite() => EvalScalar::from_f64(f),
        _ => EvalScalar::Error(CellError::Num),
    };
    if ncols > 1 {
        if let Some(df) = reg.df_res.filter(|v| !v.is_nan()) {
            out[3 * ncols + 1] = EvalScalar::from_f64(df);
        }
    }
    // Row 4: [SS_reg, SS_res, #N/A, ...]
    if let Some(ssr) = reg.ss_reg.filter(|v| !v.is_nan()) {
        out[4 * ncols] = EvalScalar::from_f64(ssr);
    }
    if ncols > 1 {
        if let Some(sse) = reg.ss_res.filter(|v| !v.is_nan()) {
            out[4 * ncols + 1] = EvalScalar::from_f64(sse);
        }
    }
    EvalValue::Array(Array2D::new(5, ncols, out))
}

fn optional_bool_arg(
    session: &mut EvalSession<'_>,
    arg: Option<&EvalValue>,
    default: bool,
) -> Result<bool, CellError> {
    match arg {
        None | Some(EvalValue::Omitted) => Ok(default),
        Some(EvalValue::Reference(rref)) => {
            let area = rref.first_area().ok_or(CellError::Ref)?;
            session
                .read_cell_at(&area.target, area.rect.top_row, area.rect.left_col)
                .to_bool()
        }
        Some(v) => session.to_scalar(v).to_bool(),
    }
}

fn fn_linest_or_logest(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_logest: bool,
) -> EvalValue {
    if args.is_empty() || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let const_term = match optional_bool_arg(session, args.get(2), true) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    let stats = match optional_bool_arg(session, args.get(3), false) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    let mut data = match collect_regression_data(session, &args[0], args.get(1)) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    if is_logest {
        if data.y.iter().any(|&v| v <= 0.0) {
            return EvalValue::error(CellError::Num);
        }
        data.y = data.y.iter().map(|&v| v.ln()).collect();
    }
    let Some(mut reg) = fit_linear_regression(&data.y, &data.x, data.p, const_term, stats) else {
        return EvalValue::error(CellError::Num);
    };
    if is_logest {
        for c in &mut reg.coeffs {
            *c = c.exp();
        }
    }
    build_linest_array(reg, stats)
}

fn fn_trend_or_growth(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
    is_growth: bool,
) -> EvalValue {
    if args.is_empty() || args.len() > 4 {
        return EvalValue::error(CellError::Value);
    }
    let const_term = match optional_bool_arg(session, args.get(3), true) {
        Ok(b) => b,
        Err(e) => return EvalValue::error(e),
    };
    let mut data = match collect_regression_data(session, &args[0], args.get(1)) {
        Ok(d) => d,
        Err(e) => return EvalValue::error(e),
    };
    if is_growth {
        if data.y.iter().any(|&v| v <= 0.0) {
            return EvalValue::error(CellError::Num);
        }
        data.y = data.y.iter().map(|&v| v.ln()).collect();
    }
    let p = data.p;
    let Some(reg) = fit_linear_regression(&data.y, &data.x, p, const_term, false) else {
        return EvalValue::error(CellError::Num);
    };
    // Reconstruct `[intercept, beta_1, ..., beta_p]` from Excel output order `[beta_p, ..., beta_1, intercept]`.
    let intercept = if const_term {
        reg.coeffs.last().copied().unwrap_or(0.0)
    } else {
        0.0
    };
    let slopes: Vec<f64> = reg.coeffs[..p].iter().rev().copied().collect();

    let points = match collect_prediction_points(session, args.get(2), data) {
        Ok(pts) => pts,
        Err(e) => return EvalValue::error(e),
    };
    let total = points.observations.len();
    if total == 0 || points.cols == 0 || total > MAX_ARRAY_CELLS {
        return EvalValue::error(CellError::Num);
    }
    let rows = total / points.cols;
    let mut vals = Vec::with_capacity(total);
    for obs in &points.observations {
        let mut pred = intercept;
        for (&s, &xv) in slopes.iter().zip(obs.iter()) {
            pred += s * xv;
        }
        let y_hat = if is_growth { pred.exp() } else { pred };
        vals.push(EvalScalar::from_f64(y_hat));
    }
    if rows == 1 && points.cols == 1 {
        match vals.pop() {
            Some(v) => EvalValue::Scalar(v),
            None => EvalValue::error(CellError::Value),
        }
    } else {
        EvalValue::Array(Array2D::new(rows, points.cols, vals))
    }
}
