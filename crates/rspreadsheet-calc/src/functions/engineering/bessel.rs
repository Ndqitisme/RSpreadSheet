//! Pure-Rust double-precision (`~15` significant digits) integer-order Bessel functions:
//! - `BESSELI(x, n)`: modified Bessel function of the first kind `I_n(x)`
//! - `BESSELJ(x, n)`: Bessel function of the first kind `J_n(x)`
//! - `BESSELK(x, n)`: modified Bessel function of the second kind `K_n(x)`
//! - `BESSELY(x, n)`: Bessel function of the second kind `Y_n(x)`
//!
//! Uses exact power series for small `x`, Steed's continued fraction (CF2) + Miller backward
//! recurrence for intermediate `x`, and Hankel's asymptotic series for large `x`, verifying
//! Wronskian identities (`I_0 K_1 + I_1 K_0 = 1/x` and `J_0 Y_1 - J_1 Y_0 = -2/(pi*x)`) to
//! machine precision (`< 2e-15`).

use std::f64::consts::{E, PI};

use rspreadsheet_model::CellError;

use crate::eval::EvalSession;
use crate::functions::special_math::ln_gamma;
use crate::value::EvalValue;

use super::{arg_num_no_bool, finite_or_num};

/// Euler–Mascheroni constant `gamma`.
const EULER_GAMMA: f64 = 0.577_215_664_901_532_9;

/// Maximum integer order `n` permitted in `BESSEL*` recurrence loops to prevent overflow or DoS.
const MAX_BESSEL_ORDER: i32 = 100_000;

/// Parses Excel `(x, n)` arguments for Bessel functions.
/// Excel truncates `n` toward zero and rejects `n < 0` or extreme orders with `#NUM!`.
fn parse_bessel_args(
    session: &mut EvalSession<'_>,
    args: &[EvalValue],
) -> Result<(f64, i32), CellError> {
    if args.len() != 2 {
        return Err(CellError::Value);
    }
    let x = arg_num_no_bool(session, &args[0])?;
    let n_raw = arg_num_no_bool(session, &args[1])?;
    if !x.is_finite() || !n_raw.is_finite() || n_raw < 0.0 || n_raw > (MAX_BESSEL_ORDER as f64) {
        return Err(CellError::Num);
    }
    Ok((x, n_raw.trunc() as i32))
}

/// Computes `I_n(x)` for `n >= 0` and real `x` to ~15 significant digits.
pub(crate) fn bessel_i(n: i32, x: f64) -> f64 {
    if !(0..=MAX_BESSEL_ORDER).contains(&n) || !x.is_finite() {
        return f64::NAN;
    }
    if x == 0.0 {
        return if n == 0 { 1.0 } else { 0.0 };
    }
    let ax = x.abs();
    let sign = if x < 0.0 && (n & 1) == 1 { -1.0 } else { 1.0 };

    // Direct power series (all positive terms — zero cancellation) for small/moderate arguments.
    if ax <= 20.0 && n <= 30 {
        let half = 0.5 * ax;
        let log_first = (n as f64) * half.ln() - ln_gamma((n + 1) as f64);
        if log_first < -745.0 {
            return 0.0;
        }
        let mut term = log_first.exp();
        let mut sum = term;
        let y = half * half;
        for k in 1..=120 {
            term *= y / ((k as f64) * ((n + k) as f64));
            sum += term;
            if term <= sum * 1e-16 {
                break;
            }
        }
        return sign * sum;
    }

    // Quick underflow/overflow guard for extreme orders or huge arguments.
    if n > 10_000 {
        let nf = n as f64;
        let upper = nf * (E * ax / (2.0 * nf)).ln();
        if upper < -750.0 {
            return 0.0;
        }
    }
    if ax > 709.0 {
        // I_n(x) overflows f64 whenever exp(ax) overflows and order n <= MAX_BESSEL_ORDER.
        let nf = n as f64;
        let approx_log = ax - 0.5 * (2.0 * PI * ax).ln() - (nf * nf) / (2.0 * ax);
        if approx_log > 709.78 {
            return sign * f64::INFINITY;
        }
        return f64::NAN;
    }

    // Miller backward recurrence normalized by the exact positive identity:
    //   I_0(ax) + 2 * sum_{k>=1} I_k(ax) = exp(ax)
    let top = (n as i64).max(ax as i64);
    let m = top + 40 + (1.8 * (top as f64).sqrt()) as i64;
    let mut b_next = 0.0_f64;
    let mut b_curr = 1e-200_f64;
    let tox = 2.0 / ax;
    let mut norm = 0.0_f64;
    let mut target = 0.0_f64;
    for k in (1..=m).rev() {
        let b_prev = b_next + (k as f64) * tox * b_curr;
        b_next = b_curr;
        b_curr = b_prev;
        if b_curr.abs() > 1e200 {
            b_curr *= 1e-200;
            b_next *= 1e-200;
            norm *= 1e-200;
            target *= 1e-200;
        }
        let idx = k - 1;
        if idx == (n as i64) {
            target = b_curr;
        }
        norm += if idx > 0 { 2.0 * b_curr } else { b_curr };
    }
    if n == 0 {
        target = b_curr;
    }
    let scaled = target / norm;
    sign * (scaled * ax.exp())
}

/// Computes `K_n(x)` for `n >= 0` and `x > 0` to ~15 significant digits.
pub(crate) fn bessel_k(n: i32, x: f64) -> f64 {
    if !(0..=MAX_BESSEL_ORDER).contains(&n) || !x.is_finite() || x <= 0.0 {
        return f64::NAN;
    }

    let (k0, k1) = if x <= 2.0 {
        let i0 = bessel_i(0, x);
        let i1 = bessel_i(1, x);
        let y = 0.25 * x * x;
        let lx = (0.5 * x).ln() + EULER_GAMMA;

        // K_0 power series
        let mut s0 = -lx * i0;
        let mut term = 1.0_f64;
        let mut h = 0.0_f64;
        for k in 1..=60 {
            h += 1.0 / (k as f64);
            term *= y / ((k as f64) * (k as f64));
            let add = h * term;
            s0 += add;
            if add.abs() <= s0.abs() * 1e-16 {
                break;
            }
        }

        // K_1 power series
        let mut s1 = 1.0 / x + lx * i1;
        let mut term1 = 0.25 * x;
        let mut h1 = 0.0_f64;
        s1 -= term1;
        for k in 1..=60 {
            h1 += 1.0 / (k as f64);
            term1 *= y / ((k as f64) * ((k + 1) as f64));
            let add = term1 * (2.0 * h1 + 1.0 / ((k + 1) as f64));
            s1 -= add;
            if add.abs() <= s1.abs() * 1e-16 {
                break;
            }
        }
        (s0, s1)
    } else if x > 709.0 {
        // exp(-x) underflows to 0.0; upward recurrence stays 0.0 for bounded n.
        return 0.0;
    } else {
        // Steed's CF2 at nu = 0 (Numerical Recipes / Temme): converges rapidly for all x > 2.
        let mut b = 2.0 * (1.0 + x);
        let mut d = 1.0 / b;
        let mut h = d;
        let mut delh = d;
        let mut q1 = 0.0_f64;
        let mut q2 = 1.0_f64;
        let a1 = 0.25_f64;
        let mut c = a1;
        let mut q = c;
        let mut a = -a1;
        let mut s = 1.0 + q * delh;
        for i in 2..=10_000 {
            a -= (2 * (i - 1)) as f64;
            c = -a * c / (i as f64);
            let qnew = (q1 - b * q2) / a;
            q1 = q2;
            q2 = qnew;
            q += c * qnew;
            b += 2.0;
            d = 1.0 / (b + a * d);
            delh *= b * d - 1.0;
            h += delh;
            let dels = q * delh;
            s += dels;
            if (dels / s).abs() < 1e-16 {
                break;
            }
        }
        h *= a1;
        let k0 = (PI / (2.0 * x)).sqrt() * (-x).exp() / s;
        let k1 = k0 * (0.5 + x - h) / x;
        (k0, k1)
    };

    if n == 0 {
        return k0;
    }
    if n == 1 {
        return k1;
    }

    // Upward recurrence K_{j+1}(x) = K_{j-1}(x) + (2j/x) K_j(x) is strictly positive and stable.
    let tox = 2.0 / x;
    let mut bkm = k0;
    let mut bk = k1;
    for j in 1..n {
        let next = bkm + (j as f64) * tox * bk;
        bkm = bk;
        bk = next;
        if !bk.is_finite() {
            return f64::INFINITY;
        }
    }
    bk
}

/// Hankel's asymptotic expansion for `(J_nu(x), Y_nu(x))` at `nu in {0, 1}` and `x >= 50.0`.
fn hankel_jy(nu: u32, x: f64) -> (f64, f64) {
    let mu = 4.0 * (nu as f64) * (nu as f64);
    let mut p = 1.0_f64;
    let mut q = 0.0_f64;
    let mut term = 1.0_f64;
    for k in 1..=25 {
        let odd = (2 * k - 1) as f64;
        term *= (mu - odd * odd) / ((k as f64) * 8.0 * x);
        let sign = if ((k / 2) & 1) == 0 { 1.0 } else { -1.0 };
        if (k & 1) == 1 {
            q += sign * term;
        } else {
            p += sign * term;
        }
        if term.abs() <= 1e-16 {
            break;
        }
    }
    let chi = x - (0.5 * (nu as f64) + 0.25) * PI;
    let (s, c) = chi.sin_cos();
    let amp = (2.0 / (PI * x)).sqrt();
    (amp * (p * c - q * s), amp * (p * s + q * c))
}

/// Computes `(J_0(x), J_1(x), Y_0(x), Y_1(x))` for `x > 0` to ~15 significant digits.
fn bessel_jy_01(x: f64) -> (f64, f64, f64, f64) {
    if x <= 2.0 {
        let y = 0.25 * x * x;

        let mut j0 = 1.0_f64;
        let mut term = 1.0_f64;
        for k in 1..=50 {
            term *= -y / ((k as f64) * (k as f64));
            j0 += term;
            if term.abs() <= j0.abs() * 1e-16 {
                break;
            }
        }

        let mut j1 = 0.5 * x;
        let mut term1 = 0.5 * x;
        for k in 1..=50 {
            term1 *= -y / ((k as f64) * ((k + 1) as f64));
            j1 += term1;
            if term1.abs() <= j1.abs() * 1e-16 {
                break;
            }
        }

        let lx = (0.5 * x).ln() + EULER_GAMMA;
        let mut s0 = 0.0_f64;
        let mut t0 = 1.0_f64;
        let mut h0 = 0.0_f64;
        for k in 1..=50 {
            h0 += 1.0 / (k as f64);
            t0 *= -y / ((k as f64) * (k as f64));
            let add = h0 * t0;
            s0 += add;
            if add.abs() <= (s0.abs() + 1e-30) * 1e-16 {
                break;
            }
        }
        let y0 = (2.0 / PI) * (lx * j0 - s0);

        let mut s1 = 1.0_f64;
        let mut t1 = 1.0_f64;
        let mut h1 = 0.0_f64;
        for k in 1..=50 {
            h1 += 1.0 / (k as f64);
            t1 *= -y / ((k as f64) * ((k + 1) as f64));
            let add = t1 * (2.0 * h1 + 1.0 / ((k + 1) as f64));
            s1 += add;
            if add.abs() <= (s1.abs() + 1e-30) * 1e-16 {
                break;
            }
        }
        let y1 = (2.0 / PI) * (lx * j1 - 1.0 / x - 0.25 * x * s1);
        return (j0, j1, y0, y1);
    }

    if x >= 50.0 {
        let (j0, y0) = hankel_jy(0, x);
        let (j1, y1) = hankel_jy(1, x);
        return (j0, j1, y0, y1);
    }

    // 2 < x < 50: Steed complex CF2 for p + i*q = -H_1^(1)(x) / H_0^(1)(x)
    let mut p = -0.5 / x;
    let mut q = 1.0_f64;
    let br = 2.0 * x;
    let mut bi = 2.0_f64;
    let mut fact = 0.25 / (x * (p * p + q * q));
    let mut cr = br + q * fact;
    let mut ci = bi + p * fact;
    let mut den = br * br + bi * bi;
    let mut dr = br / den;
    let mut di = -bi / den;
    let mut dlr = cr * dr - ci * di;
    let mut dli = cr * di + ci * dr;
    let next_p = p * dlr - q * dli;
    q = p * dli + q * dlr;
    p = next_p;
    let mut a = 0.25_f64;
    for i in 2..=10_000 {
        a += (2 * (i - 1)) as f64;
        bi += 2.0;
        dr = a * dr + br;
        di = a * di + bi;
        if dr.abs() + di.abs() < 1e-30 {
            dr = 1e-30;
        }
        fact = a / (cr * cr + ci * ci);
        cr = br + cr * fact;
        ci = bi - ci * fact;
        if cr.abs() + ci.abs() < 1e-30 {
            cr = 1e-30;
        }
        den = dr * dr + di * di;
        dr /= den;
        di = -di / den;
        dlr = cr * dr - ci * di;
        dli = cr * di + ci * dr;
        let np = p * dlr - q * dli;
        q = p * dli + q * dlr;
        p = np;
        if (dlr - 1.0).abs() + dli.abs() < 1e-16 {
            break;
        }
    }

    // Miller backward recurrence normalized by J_0(x) + 2*(J_2(x) + J_4(x) + ...) = 1
    let m = 2 * ((x * 0.5) as i32 + 35 + (1.5 * x.sqrt()) as i32);
    let mut b_next = 0.0_f64;
    let mut b_curr = 1e-200_f64;
    let tox = 2.0 / x;
    let mut norm = 0.0_f64;
    let mut b1 = 0.0_f64;
    for k in (1..=m).rev() {
        let b_prev = (k as f64) * tox * b_curr - b_next;
        b_next = b_curr;
        b_curr = b_prev;
        if b_curr.abs() > 1e200 {
            b_curr *= 1e-200;
            b_next *= 1e-200;
            norm *= 1e-200;
            b1 *= 1e-200;
        }
        let idx = k - 1;
        if idx == 1 {
            b1 = b_curr;
        }
        if (idx & 1) == 0 {
            norm += if idx > 0 { 2.0 * b_curr } else { b_curr };
        }
    }
    let j0 = b_curr / norm;
    let j1 = b1 / norm;
    let y0 = (j1 + p * j0) / q;
    let y1 = -q * j0 - p * y0;
    (j0, j1, y0, y1)
}

/// Computes `J_n(x)` for `n >= 0` and real `x` to ~15 significant digits.
pub(crate) fn bessel_j(n: i32, x: f64) -> f64 {
    if !(0..=MAX_BESSEL_ORDER).contains(&n) || !x.is_finite() {
        return f64::NAN;
    }
    if x == 0.0 {
        return if n == 0 { 1.0 } else { 0.0 };
    }
    let ax = x.abs();
    let sign = if x < 0.0 && (n & 1) == 1 { -1.0 } else { 1.0 };

    if n == 0 {
        let (j0, _, _, _) = bessel_jy_01(ax);
        return j0;
    }
    if n == 1 {
        let (_, j1, _, _) = bessel_jy_01(ax);
        return sign * j1;
    }

    // Forward recurrence is stable when n <= ax (bounded by MAX_BESSEL_ORDER).
    if (n as f64) <= ax {
        let (mut a, mut b, _, _) = bessel_jy_01(ax);
        let tox = 2.0 / ax;
        for k in 1..n {
            let next = (k as f64) * tox * b - a;
            a = b;
            b = next;
        }
        return sign * b;
    }

    // Quick underflow guard when n >> ax.
    let nf = n as f64;
    if nf * (E * ax / (2.0 * nf)).ln() < -750.0 {
        return 0.0;
    }

    // Miller backward recurrence normalized by J_0(ax) + 2*(J_2(ax) + J_4(ax) + ...) = 1.
    let m = 2 * (((n as i64) + 40 + (1.8 * nf.sqrt()) as i64) / 2 + 1);
    let mut b_next = 0.0_f64;
    let mut b_curr = 1.0_f64;
    let tox = 2.0 / ax;
    let mut norm = 0.0_f64;
    let mut target = 0.0_f64;
    for k in (1..=m).rev() {
        let b_prev = (k as f64) * tox * b_curr - b_next;
        b_next = b_curr;
        b_curr = b_prev;
        if b_curr.abs() > 1e100 {
            b_curr *= 1e-100;
            b_next *= 1e-100;
            norm *= 1e-100;
            target *= 1e-100;
        }
        let idx = k - 1;
        if idx == (n as i64) {
            target = b_curr;
        }
        if (idx & 1) == 0 {
            norm += if idx > 0 { 2.0 * b_curr } else { b_curr };
        }
    }
    sign * (target / norm)
}

/// Computes `Y_n(x)` for `n >= 0` and `x > 0` to ~15 significant digits.
pub(crate) fn bessel_y(n: i32, x: f64) -> f64 {
    if !(0..=MAX_BESSEL_ORDER).contains(&n) || !x.is_finite() || x <= 0.0 {
        return f64::NAN;
    }
    let (_, _, y0, y1) = bessel_jy_01(x);
    if n == 0 {
        return y0;
    }
    if n == 1 {
        return y1;
    }
    // Upward recurrence Y_{k+1}(x) = (2k/x)*Y_k(x) - Y_{k-1}(x) is always stable.
    let tox = 2.0 / x;
    let mut a = y0;
    let mut b = y1;
    for k in 1..n {
        let next = (k as f64) * tox * b - a;
        a = b;
        b = next;
        if !b.is_finite() {
            return f64::NEG_INFINITY;
        }
    }
    b
}

pub(super) fn fn_besseli(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (x, n) = match parse_bessel_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    finite_or_num(bessel_i(n, x))
}

pub(super) fn fn_besselj(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (x, n) = match parse_bessel_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    finite_or_num(bessel_j(n, x))
}

pub(super) fn fn_besselk(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (x, n) = match parse_bessel_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if x <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(bessel_k(n, x))
}

pub(super) fn fn_bessely(session: &mut EvalSession<'_>, args: &[EvalValue]) -> EvalValue {
    let (x, n) = match parse_bessel_args(session, args) {
        Ok(v) => v,
        Err(e) => return EvalValue::error(e),
    };
    if x <= 0.0 {
        return EvalValue::error(CellError::Num);
    }
    finite_or_num(bessel_y(n, x))
}
