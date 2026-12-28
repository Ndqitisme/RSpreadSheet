//! Pure-Rust IEEE 754 special mathematical functions (0 external dependencies, MSRV 1.75).
//!
//! Provides high-precision (`~15` significant digits) error functions (`erf`, `erfc`) via Cody's
//! rational Chebyshev approximations (1969) and standard normal density/CDF/quantile via Wichura's
//! Algorithm AS 241 (1988).

use std::f64::consts::{PI, SQRT_2};

/// `1 / sqrt(pi)`.
const INV_SQRT_PI: f64 = 0.564_189_583_547_756_3;

/// Cody (1969) `calerf` core: computes `erf(x)` (`jint = 0`) or `erfc(x)` (`jint = 1`)
/// to near-full IEEE 754 `f64` precision across the entire real line.
fn cody_erf_core(x: f64, complementary: bool) -> f64 {
    if x.is_nan() {
        return f64::NAN;
    }
    let y = x.abs();
    if y.is_infinite() {
        return match (complementary, x.is_sign_negative()) {
            (false, false) => 1.0,
            (false, true) => -1.0,
            (true, false) => 0.0,
            (true, true) => 2.0,
        };
    }

    const THRESH: f64 = 0.46875;

    // Region 1: |x| <= 0.46875 — evaluate erf(x) directly to avoid cancellation near 0.
    const A: [f64; 5] = [
        3.161_123_743_870_565_6,
        1.138_641_541_510_501_6e2,
        3.774_852_376_853_02e2,
        3.209_377_589_138_469_5e3,
        1.857_777_061_846_031_5e-1,
    ];
    const B: [f64; 4] = [
        2.360_129_095_234_412_1e1,
        2.440_246_379_344_441_7e2,
        1.282_616_526_077_372_3e3,
        2.844_236_833_439_171e3,
    ];

    // Region 2: 0.46875 < |x| <= 4.0 — evaluate erfc(|x|) = exp(-y^2) * R(y).
    const C: [f64; 9] = [
        5.641_884_969_886_701e-1,
        8.883_149_794_388_375,
        6.611_919_063_714_163e1,
        2.986_351_381_974_001e2,
        8.819_522_212_417_69e2,
        1.712_047_612_634_070_6e3,
        2.051_078_377_826_071_5e3,
        1.230_339_354_797_997_3e3,
        2.153_115_354_744_038_5e-8,
    ];
    const D: [f64; 8] = [
        1.574_492_611_070_983_5e1,
        1.176_939_508_913_125e2,
        5.371_811_018_620_099e2,
        1.621_389_574_566_690_2e3,
        3.290_799_235_733_459_6e3,
        4.362_619_090_143_247e3,
        3.439_367_674_143_721_6e3,
        1.230_339_354_803_749_4e3,
    ];

    // Region 3: |x| > 4.0 — asymptotic expansion in 1 / y^2.
    const P: [f64; 6] = [
        3.053_266_349_612_323_4e-1,
        3.603_448_999_498_044_4e-1,
        1.257_817_261_112_292_5e-1,
        1.608_378_514_874_228e-2,
        6.587_491_615_298_378e-4,
        1.631_538_713_730_209_8e-2,
    ];
    const Q: [f64; 5] = [
        2.568_520_192_289_822,
        1.872_952_849_923_460_5,
        5.279_051_029_514_285e-1,
        6.051_834_131_244_132e-2,
        2.335_204_976_268_691_9e-3,
    ];

    if y <= THRESH {
        let ysq = if y > 1.11e-16 { y * y } else { 0.0 };
        let mut xnum = A[4] * ysq;
        let mut xden = ysq;
        for i in 0..3 {
            xnum = (xnum + A[i]) * ysq;
            xden = (xden + B[i]) * ysq;
        }
        let erf_val = x * (xnum + A[3]) / (xden + B[3]);
        return if complementary { 1.0 - erf_val } else { erf_val };
    }

    let mut erfc_pos = if y <= 4.0 {
        let mut xnum = C[8] * y;
        let mut xden = y;
        for i in 0..7 {
            xnum = (xnum + C[i]) * y;
            xden = (xden + D[i]) * y;
        }
        let ratio = (xnum + C[7]) / (xden + D[7]);
        // Split y^2 into exact 1/16-grid part + remainder to avoid exp() rounding amplification.
        let ysq = (y * 16.0).trunc() / 16.0;
        let del = (y - ysq) * (y + ysq);
        (-ysq * ysq).exp() * (-del).exp() * ratio
    } else if y >= 27.3 {
        0.0
    } else {
        let inv_ysq = 1.0 / (y * y);
        let mut xnum = P[5] * inv_ysq;
        let mut xden = inv_ysq;
        for i in 0..4 {
            xnum = (xnum + P[i]) * inv_ysq;
            xden = (xden + Q[i]) * inv_ysq;
        }
        let tail = inv_ysq * (xnum + P[4]) / (xden + Q[4]);
        let ratio = (INV_SQRT_PI - tail) / y;
        let ysq = (y * 16.0).trunc() / 16.0;
        let del = (y - ysq) * (y + ysq);
        (-ysq * ysq).exp() * (-del).exp() * ratio
    };

    if !erfc_pos.is_finite() {
        erfc_pos = 0.0;
    }

    if !complementary {
        let erf_mag = (0.5 - erfc_pos) + 0.5;
        if x.is_sign_negative() {
            -erf_mag
        } else {
            erf_mag
        }
    } else if x.is_sign_negative() {
        2.0 - erfc_pos
    } else {
        erfc_pos
    }
}

/// Gauss error function $\operatorname{erf}(x) = \frac{2}{\sqrt{\pi}} \int_0^x e^{-t^2} dt$.
#[allow(dead_code)]
#[inline]
pub(crate) fn erf(x: f64) -> f64 {
    cody_erf_core(x, false)
}

/// Complementary error function $\operatorname{erfc}(x) = 1 - \operatorname{erf}(x)$.
#[inline]
pub(crate) fn erfc(x: f64) -> f64 {
    cody_erf_core(x, true)
}

/// Standard normal probability density $\phi(z) = \frac{1}{\sqrt{2\pi}} e^{-z^2 / 2}$.
///
/// Splits the rounding residual of `z * z` via FMA so large `|z|` does not lose precision
/// inside the exponential.
#[inline]
pub(crate) fn std_norm_pdf(z: f64) -> f64 {
    let square = z * z;
    if !square.is_finite() {
        return 0.0;
    }
    let rest = z.mul_add(z, -square);
    (-0.5 * square).exp() * (-0.5 * rest).exp() / (2.0 * PI).sqrt()
}

/// Standard normal cumulative distribution $\Phi(z) = \frac{1}{2}\operatorname{erfc}(-z/\sqrt{2})$.
#[inline]
pub(crate) fn std_norm_cdf(z: f64) -> f64 {
    0.5 * erfc(-z / SQRT_2)
}

#[inline]
fn eval_poly_8(coeffs: &[f64; 8], x: f64) -> f64 {
    coeffs.iter().rev().fold(0.0, |acc, &c| acc * x + c)
}

/// Inverse standard normal CDF $\Phi^{-1}(p)$ for $0 < p < 1$.
///
/// Implements M. J. Wichura, "Algorithm AS 241: The Percentage Points of the Normal
/// Distribution", *Applied Statistics* 37 (1988), achieving full `f64` (~15–16 digit) accuracy.
pub(crate) fn std_norm_inv(p: f64) -> Option<f64> {
    if !(p > 0.0 && p < 1.0) {
        return None;
    }

    const A: [f64; 8] = [
        3.387_132_872_796_366_5,
        1.331_416_678_917_843_8e2,
        1.971_590_950_306_551_3e3,
        1.373_169_376_550_946e4,
        4.592_195_393_154_987e4,
        6.726_577_092_700_87e4,
        3.343_057_558_358_813e4,
        2.509_080_928_730_122_7e3,
    ];
    const B: [f64; 8] = [
        1.0,
        4.231_333_070_160_091e1,
        6.871_870_074_920_579e2,
        5.394_196_021_424_751e3,
        2.121_379_430_158_659_7e4,
        3.930_789_580_009_271e4,
        2.872_908_573_572_194_3e4,
        5.226_495_278_852_854e3,
    ];
    const C: [f64; 8] = [
        1.423_437_110_749_683_5,
        4.630_337_846_156_546,
        5.769_497_221_460_691,
        3.647_848_324_763_204_5,
        1.270_458_252_452_368_4,
        2.417_807_251_774_506e-1,
        2.272_384_498_926_918_4e-2,
        7.745_450_142_783_414e-4,
    ];
    const D: [f64; 8] = [
        1.0,
        2.053_191_626_637_759,
        1.676_384_830_183_803_8,
        6.897_673_349_851e-1,
        1.481_039_764_274_800_8e-1,
        1.519_866_656_361_645_7e-2,
        5.475_938_084_995_345e-4,
        1.050_750_071_644_416_9e-9,
    ];
    const E: [f64; 8] = [
        6.657_904_643_501_103,
        5.463_784_911_164_114,
        1.784_826_539_917_291_3,
        2.965_605_718_285_048_7e-1,
        2.653_218_952_657_612_4e-2,
        1.242_660_947_388_078_4e-3,
        2.711_555_568_743_487_6e-5,
        2.010_334_399_292_288_1e-7,
    ];
    const F: [f64; 8] = [
        1.0,
        5.998_322_065_558_88e-1,
        1.369_298_809_227_358e-1,
        1.487_536_129_085_061_5e-2,
        7.868_691_311_456_133e-4,
        1.846_318_317_510_054_8e-5,
        1.421_511_758_316_446e-7,
        2.044_263_103_389_939_7e-15,
    ];

    let q = p - 0.5;
    if q.abs() <= 0.425 {
        let r = 0.180625 - q * q;
        return Some(q * eval_poly_8(&A, r) / eval_poly_8(&B, r));
    }
    let tail = if q < 0.0 { p } else { 1.0 - p };
    let r = (-tail.ln()).sqrt();
    let z = if r <= 5.0 {
        eval_poly_8(&C, r - 1.6) / eval_poly_8(&D, r - 1.6)
    } else {
        eval_poly_8(&E, r - 5.0) / eval_poly_8(&F, r - 5.0)
    };
    Some(if q < 0.0 { -z } else { z })
}
