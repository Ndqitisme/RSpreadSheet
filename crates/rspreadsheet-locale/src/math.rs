//! Excel 15-significant-digit IEEE 754 floating-point rounding and comparison semantics.

use std::cmp::Ordering;
use std::fmt::Write;

struct StackFmtBuf {
    buf: [u8; 48],
    len: usize,
}

impl StackFmtBuf {
    #[inline]
    const fn new() -> Self {
        Self {
            buf: [0u8; 48],
            len: 0,
        }
    }

    #[inline]
    fn as_str(&self) -> Option<&str> {
        std::str::from_utf8(&self.buf[..self.len]).ok()
    }
}

impl Write for StackFmtBuf {
    fn write_str(&mut self, s: &str) -> std::fmt::Result {
        let bytes = s.as_bytes();
        let next_len = self.len.saturating_add(bytes.len());
        if next_len > self.buf.len() {
            return Err(std::fmt::Error);
        }
        self.buf[self.len..next_len].copy_from_slice(bytes);
        self.len = next_len;
        Ok(())
    }
}

/// Rounds an `f64` to 15 significant base-10 digits following Excel's IEEE 754 display/comparison precision.
///
/// - Canonicalizes `-0.0` to `+0.0`.
/// - Preserves `NaN`, `+Infinity`, and `-Infinity`.
/// - Zero heap allocations (uses a 48-byte stack buffer with Rust's Ryū + Eisel-Lemire pipeline).
/// - Clamps near `f64::MAX` so rounding `1.7976931348623157e308` to 15 digits never overflows to `Infinity`.
#[inline]
pub fn round_15_significant(value: f64) -> f64 {
    if !value.is_finite() {
        return value;
    }
    if value == 0.0 {
        return 0.0;
    }
    // Every exact integer in (-10^15, 10^15) has <= 15 base-10 significant digits and is exact in IEEE 754 f64.
    if value.fract() == 0.0 && value.abs() < 1e15 {
        return value;
    }
    round_15_significant_slow(value)
}

#[inline(never)]
fn round_15_significant_slow(value: f64) -> f64 {
    let mut stack = StackFmtBuf::new();
    if write!(&mut stack, "{:.14e}", value).is_err() {
        return value;
    }
    let Some(s) = stack.as_str() else {
        return value;
    };
    match s.parse::<f64>() {
        Ok(parsed) if parsed.is_finite() => {
            if parsed == 0.0 {
                0.0
            } else {
                parsed
            }
        }
        // Values >= 1.797693134862315e308 (such as `±f64::MAX` and `next_down(±f64::MAX)`)
        // round to `"±1.79769313486232e308"`, which overflows `f64` to `±Infinity` on parse;
        // clamp both to `±f64::MAX` so 15-digit-equivalent extremes compare equal.
        Ok(parsed) if parsed.is_infinite() => f64::MAX.copysign(value),
        _ => value,
    }
}

/// Conservative relative separation threshold beyond which two finite same-sign `f64` values
/// cannot round to the same 15-significant-digit decimal (true max is `< 1.05e-14`, ~10x margin).
const FAST_SEP_REL_TOL: f64 = 1e-13;

/// Minimum magnitude where `max_ab * FAST_SEP_REL_TOL` is strictly normal (`>= 1e-303 > f64::MIN_POSITIVE`),
/// avoiding any subnormal underflow in the separation guard.
const FAST_SEP_MIN_NORMAL: f64 = 1e-290;

/// Compares two `f64` values using Excel's 15-significant-digit precision (`0.1 + 0.2 == 0.3`).
///
/// Provides a deterministic total ordering (placing `NaN` after `+Infinity`) so `SORT` / `RANK`
/// never panic on non-finite edge cases.
#[inline]
pub fn excel_float_cmp(a: f64, b: f64) -> Ordering {
    if a == b {
        return Ordering::Equal;
    }
    if a.is_nan() {
        return if b.is_nan() {
            Ordering::Equal
        } else {
            Ordering::Greater
        };
    }
    if b.is_nan() {
        return Ordering::Less;
    }
    if !a.is_finite() || !b.is_finite() || a == 0.0 || b == 0.0 || (a > 0.0) != (b > 0.0) {
        return if a < b {
            Ordering::Less
        } else {
            Ordering::Greater
        };
    }
    let max_ab = a.abs().max(b.abs());
    if max_ab >= FAST_SEP_MIN_NORMAL && (a - b).abs() > max_ab * FAST_SEP_REL_TOL {
        return if a < b {
            Ordering::Less
        } else {
            Ordering::Greater
        };
    }
    let ra = round_15_significant(a);
    let rb = round_15_significant(b);
    ra.partial_cmp(&rb).unwrap_or_else(|| ra.total_cmp(&rb))
}

/// Tests whether two `f64` values are equal under Excel's 15-significant-digit precision
/// (`excel_float_eq(0.1 + 0.2, 0.3) == true`, while `NaN != NaN` and `1e-17 != 0.0`).
#[inline]
pub fn excel_float_eq(a: f64, b: f64) -> bool {
    if a == b {
        return true;
    }
    if !a.is_finite() || !b.is_finite() {
        return false;
    }
    if a == 0.0 || b == 0.0 || (a > 0.0) != (b > 0.0) {
        return false;
    }
    let max_ab = a.abs().max(b.abs());
    if max_ab >= FAST_SEP_MIN_NORMAL && (a - b).abs() > max_ab * FAST_SEP_REL_TOL {
        return false;
    }
    round_15_significant(a) == round_15_significant(b)
}

/// Excel-compatible subtraction that snaps near-cancellation residuals to exact `0.0`
/// when `a` and `b` are equal to 15 significant digits (`excel_snap_sub(0.1 + 0.2, 0.3) == 0.0`).
#[inline]
pub fn excel_snap_sub(a: f64, b: f64) -> f64 {
    if a == b && a.is_finite() {
        return 0.0;
    }
    if !a.is_finite() || !b.is_finite() || a == 0.0 || b == 0.0 || (a > 0.0) != (b > 0.0) {
        return a - b;
    }
    let diff = a - b;
    let max_ab = a.abs().max(b.abs());
    if max_ab >= FAST_SEP_MIN_NORMAL && diff.abs() > max_ab * FAST_SEP_REL_TOL {
        return diff;
    }
    if round_15_significant(a) == round_15_significant(b) {
        0.0
    } else {
        diff
    }
}

/// Excel-compatible addition that snaps opposite-sign cancellation residuals to exact `0.0`
/// when `a` and `-b` are equal to 15 significant digits (`excel_snap_add(0.1 + 0.2, -0.3) == 0.0`).
#[inline]
pub fn excel_snap_add(a: f64, b: f64) -> f64 {
    let neg_b = -b;
    if a == neg_b && a.is_finite() {
        return 0.0;
    }
    if !a.is_finite() || !b.is_finite() || a == 0.0 || b == 0.0 || (a > 0.0) == (b > 0.0) {
        return a + b;
    }
    let sum = a + b;
    let max_ab = a.abs().max(b.abs());
    if max_ab >= FAST_SEP_MIN_NORMAL && sum.abs() > max_ab * FAST_SEP_REL_TOL {
        return sum;
    }
    if round_15_significant(a) == round_15_significant(neg_b) {
        0.0
    } else {
        sum
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn ref_round_15(value: f64) -> f64 {
        if !value.is_finite() {
            return value;
        }
        if value == 0.0 {
            return 0.0;
        }
        round_15_significant_slow(value)
    }

    fn ref_eq(a: f64, b: f64) -> bool {
        if a.is_nan() || b.is_nan() {
            return false;
        }
        ref_round_15(a) == ref_round_15(b)
    }

    fn ref_cmp(a: f64, b: f64) -> Ordering {
        match (a.is_nan(), b.is_nan()) {
            (true, true) => return Ordering::Equal,
            (true, false) => return Ordering::Greater,
            (false, true) => return Ordering::Less,
            (false, false) => {}
        }
        let ra = ref_round_15(a);
        let rb = ref_round_15(b);
        ra.partial_cmp(&rb).unwrap_or_else(|| ra.total_cmp(&rb))
    }

    fn ref_snap_sub(a: f64, b: f64) -> f64 {
        if a.is_finite() && b.is_finite() && ref_eq(a, b) {
            0.0
        } else {
            a - b
        }
    }

    fn ref_snap_add(a: f64, b: f64) -> f64 {
        if a.is_finite() && b.is_finite() && ref_eq(a, -b) {
            0.0
        } else {
            a + b
        }
    }

    fn assert_f64_same_bits_or_nan(got: f64, expected: f64, ctx: &str) {
        if expected.is_nan() {
            assert!(got.is_nan(), "{ctx}: expected NaN, got {got}");
        } else {
            assert_eq!(
                got.to_bits(),
                expected.to_bits(),
                "{ctx}: got {got:?} ({:#x}) != expected {expected:?} ({:#x})",
                got.to_bits(),
                expected.to_bits()
            );
        }
    }

    #[test]
    fn fast_paths_match_reference_15_digit_semantics_exhaustively() {
        let mut samples: Vec<f64> = vec![
            0.0,
            -0.0,
            f64::NAN,
            f64::INFINITY,
            f64::NEG_INFINITY,
            f64::MAX,
            -f64::MAX,
            f64::from_bits(f64::MAX.to_bits() - 1),
            f64::from_bits(f64::MAX.to_bits() - 10),
            f64::MIN_POSITIVE,
            -f64::MIN_POSITIVE,
            f64::from_bits(1),
            -f64::from_bits(1),
            f64::from_bits(2),
            f64::from_bits(f64::MIN_POSITIVE.to_bits() - 1),
            f64::from_bits(f64::MIN_POSITIVE.to_bits() - 2),
            f64::from_bits(f64::MIN_POSITIVE.to_bits() - 100),
            1e-309,
            f64::from_bits(1e-309_f64.to_bits() + 1),
            1e-290,
            f64::from_bits(1e-290_f64.to_bits() + 1),
            1e-17,
            -1e-17,
            0.1 + 0.2,
            0.3,
            -0.3,
            1.0,
            -1.0,
            1.0 + 1e-15,
            1.0 + 5e-15,
            1.0 + 1e-14,
            1.0 + 1e-13,
            1.0 + 1e-12,
            1e15 - 1.0,
            -(1e15 - 1.0),
            1e15,
            1e15 + 1.0,
            999_999_999_999_999.0,
            1_000_000_000_000_001.0,
            1e200,
            1e200 * (1.0 + 1e-15),
            1e200 * (1.0 + 1e-13),
        ];

        // Add ULP boundary perturbations around powers of 10 from 1e-308 to 1e307.
        for exp in [-308, -290, -100, -15, -1, 0, 1, 14, 15, 100, 307] {
            let base = 10f64.powi(exp);
            for ulp in [-100i64, -10, -2, -1, 0, 1, 2, 10, 100] {
                let bits = (base.to_bits() as i64).saturating_add(ulp) as u64;
                let v = f64::from_bits(bits);
                samples.push(v);
                samples.push(-v);
            }
        }

        for &a in &samples {
            assert_f64_same_bits_or_nan(round_15_significant(a), ref_round_15(a), "round_15");
        }

        for &a in &samples {
            for &b in &samples {
                assert_eq!(
                    excel_float_eq(a, b),
                    ref_eq(a, b),
                    "excel_float_eq({a:?}, {b:?})"
                );
                assert_eq!(
                    excel_float_cmp(a, b),
                    ref_cmp(a, b),
                    "excel_float_cmp({a:?}, {b:?})"
                );
                assert_f64_same_bits_or_nan(
                    excel_snap_sub(a, b),
                    ref_snap_sub(a, b),
                    &format!("excel_snap_sub({a:?}, {b:?})"),
                );
                assert_f64_same_bits_or_nan(
                    excel_snap_add(a, b),
                    ref_snap_add(a, b),
                    &format!("excel_snap_add({a:?}, {b:?})"),
                );
            }
        }

        assert_eq!(excel_snap_add(0.1 + 0.2, -0.3), 0.0);
        assert_eq!(excel_snap_sub(0.1 + 0.2, 0.3), 0.0);
        assert_eq!(excel_snap_add(-0.0, -0.0).to_bits(), 0.0f64.to_bits());
        assert_eq!(excel_snap_sub(-0.0, -0.0).to_bits(), 0.0f64.to_bits());
    }
}
