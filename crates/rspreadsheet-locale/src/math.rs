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
pub fn round_15_significant(value: f64) -> f64 {
    if !value.is_finite() {
        return value;
    }
    if value == 0.0 {
        return 0.0;
    }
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

/// Compares two `f64` values using Excel's 15-significant-digit precision (`0.1 + 0.2 == 0.3`).
///
/// Provides a deterministic total ordering (placing `NaN` after `+Infinity`) so `SORT` / `RANK`
/// never panic on non-finite edge cases.
pub fn excel_float_cmp(a: f64, b: f64) -> Ordering {
    match (a.is_nan(), b.is_nan()) {
        (true, true) => return Ordering::Equal,
        (true, false) => return Ordering::Greater,
        (false, true) => return Ordering::Less,
        (false, false) => {}
    }
    let ra = round_15_significant(a);
    let rb = round_15_significant(b);
    ra.partial_cmp(&rb).unwrap_or_else(|| ra.total_cmp(&rb))
}

/// Tests whether two `f64` values are equal under Excel's 15-significant-digit precision
/// (`excel_float_eq(0.1 + 0.2, 0.3) == true`, while `NaN != NaN` and `1e-17 != 0.0`).
#[inline]
pub fn excel_float_eq(a: f64, b: f64) -> bool {
    if a.is_nan() || b.is_nan() {
        return false;
    }
    round_15_significant(a) == round_15_significant(b)
}

/// Excel-compatible subtraction that snaps near-cancellation residuals to exact `0.0`
/// when `a` and `b` are equal to 15 significant digits (`excel_snap_sub(0.1 + 0.2, 0.3) == 0.0`).
#[inline]
pub fn excel_snap_sub(a: f64, b: f64) -> f64 {
    if a.is_finite() && b.is_finite() && excel_float_eq(a, b) {
        0.0
    } else {
        a - b
    }
}

/// Excel-compatible addition that snaps opposite-sign cancellation residuals to exact `0.0`
/// when `a` and `-b` are equal to 15 significant digits (`excel_snap_add(0.1 + 0.2, -0.3) == 0.0`).
#[inline]
pub fn excel_snap_add(a: f64, b: f64) -> f64 {
    if a.is_finite() && b.is_finite() && excel_float_eq(a, -b) {
        0.0
    } else {
        a + b
    }
}
