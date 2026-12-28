//! Pure-Rust IEEE 754 special mathematical functions (0 external dependencies, MSRV 1.75).
//!
//! Provides high-precision (`~14–15` significant digits) implementations of:
//! - Error functions (`erf`, `erfc`) via Cody's rational Chebyshev approximations (1969).
//! - Standard normal density/CDF/quantile via Wichura's Algorithm AS 241 (1988).
//! - Gamma and log-gamma (`tgamma`, `ln_gamma`) via Lanczos (`g = 7`) and Euler reflection.
//! - Regularized incomplete gamma (`incomplete_gamma`, `inverse_incomplete_gamma`) via
//!   DiDonato–Morris (1986) and Temme's uniform asymptotic expansion (1979).
//! - Regularized incomplete beta (`incomplete_beta`, `inverse_incomplete_beta`) via
//!   DiDonato–Morris Algorithm 708 (1992).
//! - Binomial, hypergeometric, Student's t, and Fisher–Snedecor F distribution primitives.

use std::f64::consts::{FRAC_2_SQRT_PI, PI, SQRT_2};

/// `1 / sqrt(pi)`.
const INV_SQRT_PI: f64 = 0.564_189_583_547_756_3;

/// `0.5 * ln(2 * pi)`.
const HALF_LN_2PI: f64 = 0.918_938_533_204_672_7;

/// `1 - gamma` where `gamma` is the Euler–Mascheroni constant.
const ONE_MINUS_EULER: f64 = 0.422_784_335_098_467_14;

/// Cody (1969) `calerf` core: computes `erf(x)` (`complementary = false`) or `erfc(x)`
/// (`complementary = true`) to near-full IEEE 754 `f64` precision across the entire real line.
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

/// Inverse standard normal CDF $\Phi^{-1}(p)$ for $0 < p < 1$ (Wichura AS 241).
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

// ============================================================================
// Gamma & Log-Gamma (Lanczos g = 7 + Reflection, 0 external deps)
// ============================================================================

const LANCZOS_P: [f64; 9] = [
    0.999_999_999_999_809_9,
    676.520_368_121_885_1,
    -1_259.139_216_722_402_8,
    771.323_428_777_653_1,
    -176.615_029_162_140_6,
    12.507_343_278_686_905,
    -0.138_571_095_265_720_12,
    9.984_369_578_019_572e-6,
    1.505_632_735_149_311_6e-7,
];

/// Natural logarithm of the Gamma function $\ln \Gamma(x)$ for $x > 0$.
pub(crate) fn ln_gamma(x: f64) -> f64 {
    if !x.is_finite() || x <= 0.0 {
        return f64::NAN;
    }
    if x == 1.0 || x == 2.0 {
        return 0.0;
    }
    if x < 0.5 {
        return ln_gamma(x + 1.0) - x.ln();
    }
    if x >= 10.0 {
        // Stirling asymptotic series for large x: avoids Lanczos cancellation.
        let inv = 1.0 / x;
        let inv2 = inv * inv;
        let series = inv
            * (1.0 / 12.0
                + inv2
                    * (-1.0 / 360.0
                        + inv2
                            * (1.0 / 1260.0
                                + inv2
                                    * (-1.0 / 1680.0
                                        + inv2
                                            * (1.0 / 1188.0
                                                + inv2
                                                    * (-691.0 / 360_360.0
                                                        + inv2
                                                            * (1.0 / 156.0
                                                                + inv2 * (-3617.0 / 122_400.0))))))));
        return (x - 0.5) * x.ln() - x + HALF_LN_2PI + series;
    }
    let z = x - 1.0;
    let mut sum = LANCZOS_P[0];
    for (i, &c) in LANCZOS_P.iter().enumerate().skip(1) {
        sum += c / (z + i as f64);
    }
    let t = z + 7.5;
    HALF_LN_2PI + (z + 0.5) * t.ln() - t + sum.ln()
}

/// Gamma function $\Gamma(x)$ for all real $x$ except non-positive integers.
pub(crate) fn tgamma(x: f64) -> f64 {
    if x.is_nan() {
        return f64::NAN;
    }
    if x == 0.0 || (x < 0.0 && x.trunc() == x) {
        return f64::NAN;
    }
    if x > 171.624_376_956_302_7 {
        return f64::INFINITY;
    }
    if x > 0.0 && x <= 23.0 && x.trunc() == x {
        let n = x as u32;
        let mut fact = 1.0f64;
        for k in 2..n {
            fact *= k as f64;
        }
        return fact;
    }
    if x < 0.5 {
        // Euler reflection formula: Gamma(x) = pi / (sin(pi * x) * Gamma(1 - x)).
        // Reduce x mod 2 to keep sin(pi * x) accurate for large negative x.
        let r = x - (x * 0.5).floor() * 2.0;
        let sin_pi_x = if r <= 0.5 {
            (PI * r).sin()
        } else if r <= 1.5 {
            (PI * (1.0 - r)).sin()
        } else {
            -(PI * (2.0 - r)).sin()
        };
        if sin_pi_x == 0.0 {
            return f64::NAN;
        }
        let g1mx = tgamma(1.0 - x);
        if !g1mx.is_finite() {
            return 0.0;
        }
        return PI / (sin_pi_x * g1mx);
    }
    if x <= 10.0 {
        let z = x - 1.0;
        let mut sum = LANCZOS_P[0];
        for (i, &c) in LANCZOS_P.iter().enumerate().skip(1) {
            sum += c / (z + i as f64);
        }
        let t = z + 7.5;
        return (2.0 * PI).sqrt() * t.powf(z + 0.5) * (-t).exp() * sum;
    }
    ln_gamma(x).exp()
}

/// Computes $\ln(1 + x) - x$ without catastrophic cancellation near $x = 0$.
pub(crate) fn log1pmx(x: f64) -> f64 {
    if !(-0.75 < x && x < 2.0) {
        return x.ln_1p() - x;
    }
    let z = x / (2.0 + x);
    let z2 = z * z;
    let mut power = 1.0;
    let mut sum = 0.0;
    let mut k = 3.0;
    for _ in 0..1_000 {
        let term = power / k;
        sum += term;
        if term < f64::EPSILON * sum {
            break;
        }
        power *= z2;
        k += 2.0;
    }
    2.0 * z * z2 * sum - x * z
}

/// Ratio $a^a e^{-a} \sqrt{2\pi / a} / \Gamma(a)$, approaching 1 for large $a$.
pub(crate) fn stirling_ratio(a: f64) -> f64 {
    if a < 10.0 {
        return a.powf(a) * (-a).exp() * (2.0 * PI / a).sqrt() / tgamma(a);
    }
    let w = 1.0 / (a * a);
    let series = (1.0 / 12.0
        + w * (-1.0 / 360.0
            + w * (1.0 / 1260.0
                + w * (-1.0 / 1680.0
                    + w * (1.0 / 1188.0
                        + w * (-691.0 / 360_360.0
                            + w * (1.0 / 156.0 + w * (-3617.0 / 122_400.0))))))))
        / a;
    (-series).exp()
}

const LN_GAMMA_1P_COEFFS: [f64; 21] = [
    0.322_467_033_424_113_2,
    0.067_352_301_053_198_1,
    0.020_580_808_427_784_546,
    0.007_385_551_028_673_986,
    0.002_890_510_330_741_523_4,
    0.001_192_753_911_703_261,
    0.000_509_669_524_743_042_5,
    0.000_223_154_758_453_579_4,
    9.945_751_278_180_853e-5,
    4.492_623_673_813_314e-5,
    2.050_721_277_567_069e-5,
    9.439_488_275_268_397e-6,
    4.374_866_789_907_488e-6,
    2.039_215_753_801_366e-6,
    9.551_412_130_407_42e-7,
    4.492_469_198_764_566e-7,
    2.120_718_480_555_466_5e-7,
    1.004_322_482_396_809_9e-7,
    4.769_810_169_363_980_4e-8,
    2.271_109_460_894_316_4e-8,
    1.083_865_921_489_695_5e-8,
];

/// Computes $\ln \Gamma(1 + a)$ for $0 < a < 1$ without cancellation near $a = 0$.
pub(crate) fn ln_gamma_1p(a: f64) -> f64 {
    if a >= 0.25 {
        return ln_gamma(1.0 + a);
    }
    let series = LN_GAMMA_1P_COEFFS
        .iter()
        .rev()
        .fold(0.0, |sum, &c| c - a * sum);
    a * (ONE_MINUS_EULER + a * series) - a.ln_1p()
}

// ============================================================================
// Regularized Incomplete Gamma P(a, x), Q(a, x) and Inverse
// ============================================================================

#[rustfmt::skip]
#[allow(clippy::excessive_precision)]
const TEMME_COEFFS: [[f64; 18]; 10] = [
    [
        -0.3333333333333333, 0.08333333333333333, -0.014814814814814815,
        0.0011574074074074073, 0.0003527336860670194, -0.0001787551440329218,
        3.919263178522438e-5, -2.185448510679992e-6, -1.85406221071516e-6,
        8.296711340953087e-7, -1.7665952736826078e-7, 6.707853543401498e-9,
        1.0261809784240309e-8, -4.382036018453353e-9, 9.14769958223679e-10,
        -2.5514193994946248e-11, -5.830772132550426e-11, 2.4361948020667415e-11,
    ],
    [
        -0.001851851851851852, -0.003472222222222222, 0.0026455026455026454,
        -0.0009902263374485596, 0.00020576131687242798, -4.018775720164609e-7,
        -1.8098550334489977e-5, 7.64916091608111e-6, -1.6120900894563446e-6,
        4.647127802807434e-9, 1.378633446915721e-7, -5.752545603517705e-8,
        1.1951628599778148e-8, -1.7543241719747647e-11, -1.0091543710600413e-9,
        4.162792991842583e-10, -8.56390702649298e-11, 6.067215101604758e-14,
    ],
    [
        0.004133597883597883, -0.0026813271604938273, 0.0007716049382716049,
        2.0093878600823047e-6, -0.0001073665322636516, 5.2923448829120125e-5,
        -1.2760635188618728e-5, 3.423578734096138e-8, 1.3721957309062934e-6,
        -6.298992138380055e-7, 1.4280614206064242e-7, -2.0477098421990866e-10,
        -1.409252991086752e-8, 6.228974084922022e-9, -1.3670488396617114e-9,
        9.428356159014678e-13, 1.2872252400089318e-10, -5.5645956134363323e-11,
    ],
    [
        0.0006494341563786008, 0.00022947209362139917, -0.0004691894943952557,
        0.00026772063206283885, -7.561801671883977e-5, -2.396505113867297e-7,
        1.1082654115347302e-5, -5.6749528269915965e-6, 1.4230900732435883e-6,
        -2.7861080291528143e-11, -1.6958404091930278e-7, 8.099464905388083e-8,
        -1.9111168485973655e-8, 2.3928620439808118e-12, 2.0620131815488797e-9,
        -9.460496661855133e-10, 2.1541049775774907e-10, -1.388823336813903e-14,
    ],
    [
        -0.0008618882909167117, 0.0007840392217200666, -0.0002990724803031902,
        -1.4638452578843418e-6, 6.641498215465122e-5, -3.968365047179435e-5,
        1.1375726970678419e-5, 2.507497226237533e-10, -1.6954149536558305e-6,
        8.907507532205309e-7, -2.292934834000805e-7, 2.956794137544049e-11,
        2.8865829742708783e-8, -1.4189739437803219e-8, 3.4463580499464896e-9,
        -2.3024517174528067e-13, -3.9409233028046403e-10, 1.86023389685045e-10,
    ],
    [
        -0.00033679855336635813, -6.972813758365857e-5, 0.0002772753244959392,
        -0.00019932570516188847, 6.797780477937208e-5, 1.419062920643967e-7,
        -1.3594048189768693e-5, 8.018470256334202e-6, -2.291481176508095e-6,
        -3.252473551298454e-10, 3.4652846491085265e-7, -1.8447187191171344e-7,
        4.8240967037894184e-8, -1.7989466721743514e-14, -6.306194500013523e-9,
        3.162417628774568e-9, -7.840924253697429e-10, 5.192679165254041e-15,
    ],
    [
        0.0005313079364639922, -0.0005921664373536939, 0.0002708782096718045,
        7.902353232660328e-7, -8.153969367561969e-5, 5.61168275310625e-5,
        -1.8329116582843375e-5, -3.0796134506033047e-9, 3.465155368803609e-6,
        -2.0291327396058603e-6, 5.788792863149004e-7, 2.338630673826657e-13,
        -8.828600746330484e-8, 4.7435958880408125e-8, -1.2545415020710383e-8,
        8.649648858010293e-14, 1.6846058979264062e-9, -8.575492823577594e-10,
    ],
    [
        0.00034436760689237765, 5.171790908260592e-5, -0.00033493161081142234,
        0.0002812695154763237, -0.00010976582244684731, -1.2741009095484485e-7,
        2.7744451511563645e-5, -1.8263488805711332e-5, 5.7876949497350525e-6,
        4.93875893393627e-10, -1.0595367014026043e-6, 6.166714376110408e-7,
        -1.7562973359060463e-7, -1.297447328701544e-12, 2.695423606288966e-8,
        -1.4578352908731272e-8, 3.887645959386175e-9, -3.881002251019412e-17,
    ],
    [
        -0.0006526239185953094, 0.0008394987206720873, -0.000438297098541721,
        -6.969091458420552e-7, 0.00016644846642067547, -0.00012783517679769218,
        4.629953263691304e-5, 4.557909867922708e-9, -1.0595271125805195e-5,
        6.783342904865167e-6, -2.1075476666258803e-6, -1.7213731432817144e-11,
        3.773587741611098e-7, -2.1867506700122867e-7, 6.220228804018927e-8,
        6.597703826733e-16, -9.590386497425686e-9, 5.213214492280807e-9,
    ],
    [
        -0.0005967612901927463, -7.204895416020011e-5, 0.0006782308837667328,
        -0.0006401475260262758, 0.00027750107634328704, 1.819700838046515e-7,
        -8.479507117068503e-5, 6.105192082501531e-5, -2.1073920183404862e-5,
        -8.858589014125599e-10, 4.5284535953805374e-6, -2.8427815022504407e-6,
        8.708234177864641e-7, 3.6886101871706966e-12, -1.534469519070206e-7,
        8.862466778790695e-8, -2.5184812301826817e-8, -1.0225912098215092e-14,
    ],
];

const MAX_SPECIAL_ITERS: usize = 100_000;

fn gamma_prefix(a: f64, x: f64) -> f64 {
    if a < 1.0 {
        return (a * x.ln() - x).exp() * a / tgamma(a + 1.0);
    }
    let sigma = (x - a) / a;
    let exponent = if sigma > -0.75 && sigma < 2.0 {
        a * log1pmx(sigma)
    } else {
        a * (x / a).ln() - (x - a)
    };
    (a / (2.0 * PI)).sqrt() * exponent.exp() * stirling_ratio(a)
}

/// Unit-scale gamma probability density $x^{a - 1} e^{-x} / \Gamma(a)$.
pub(crate) fn gamma_density(a: f64, x: f64) -> f64 {
    if x < 0.0 || x == f64::INFINITY {
        0.0
    } else if x == 0.0 {
        if a < 1.0 {
            f64::INFINITY
        } else if a == 1.0 {
            1.0
        } else {
            0.0
        }
    } else {
        gamma_prefix(a, x) / x
    }
}

fn gamma_lower_series(a: f64, x: f64) -> f64 {
    let mut term = 1.0;
    let mut sum = 1.0;
    let mut n = a;
    for _ in 0..MAX_SPECIAL_ITERS {
        n += 1.0;
        term *= x / n;
        sum += term;
        if term < f64::EPSILON * sum {
            break;
        }
    }
    gamma_prefix(a, x) * sum / a
}

fn gamma_upper_cf(a: f64, x: f64) -> f64 {
    const TINY: f64 = 1e-300;
    let mut b = x + 1.0 - a;
    let mut c = 1.0 / TINY;
    let mut d = 1.0 / b;
    let mut h = d;
    for i in 1..MAX_SPECIAL_ITERS {
        let fi = i as f64;
        let an = -fi * (fi - a);
        b += 2.0;
        d = an * d + b;
        if d.abs() < TINY {
            d = TINY;
        }
        c = b + an / c;
        if c.abs() < TINY {
            c = TINY;
        }
        d = 1.0 / d;
        let delta = d * c;
        h *= delta;
        if (delta - 1.0).abs() < f64::EPSILON {
            break;
        }
    }
    gamma_prefix(a, x) * h
}

fn gamma_upper_small(a: f64, x: f64) -> f64 {
    let u = ln_gamma_1p(a).exp_m1();
    let v = (a * x.ln()).exp_m1();
    let mut term = 1.0;
    let mut sum = 0.0;
    for n in 1..MAX_SPECIAL_ITERS {
        let fn_val = n as f64;
        term *= -x / fn_val;
        let t = term / (a + fn_val);
        sum += t;
        if t.abs() <= f64::EPSILON * sum.abs() {
            break;
        }
    }
    ((u - v) - a * (1.0 + v) * sum) / (1.0 + u)
}

fn gamma_temme(a: f64, sigma: f64) -> (f64, f64) {
    let half_eta2 = -log1pmx(sigma);
    let eta = (2.0 * half_eta2).sqrt().copysign(sigma);
    let mut sum = 0.0;
    let mut scale = 1.0;
    let mut prev = f64::INFINITY;
    for row in &TEMME_COEFFS {
        let c = row.iter().rev().fold(0.0, |acc, &d| acc * eta + d);
        let term = c * scale;
        if term.abs() > prev {
            break;
        }
        sum += term;
        if term.abs() <= f64::EPSILON * sum.abs() {
            break;
        }
        prev = term.abs();
        scale /= a;
    }
    let tail = 0.5 * erfc((a * half_eta2).sqrt());
    let corr = (-a * half_eta2).exp() / (2.0 * PI * a).sqrt() * sum;
    if sigma >= 0.0 {
        let q = (tail + corr).clamp(0.0, 1.0);
        (1.0 - q, q)
    } else {
        let p = (tail - corr).clamp(0.0, 1.0);
        (p, 1.0 - p)
    }
}

/// Returns `(P(a, x), Q(a, x))` for `a > 0` and `x >= 0`.
pub(crate) fn incomplete_gamma(a: f64, x: f64) -> (f64, f64) {
    if x <= 0.0 {
        return (0.0, 1.0);
    }
    if x == f64::INFINITY {
        return (1.0, 0.0);
    }
    let lower = if a < 1.0 {
        if x < 0.5 {
            -0.4 / x.ln() < a
        } else if x < 1.1 {
            x * 0.75 < a
        } else {
            false
        }
    } else {
        if a >= 20.0 && (x - a).abs() < 0.3 * a {
            return gamma_temme(a, (x - a) / a);
        }
        x < a + 1.0
    };
    if lower {
        let p = gamma_lower_series(a, x).clamp(0.0, 1.0);
        (p, 1.0 - p)
    } else {
        let q = if a < 1.0 && x < 1.1 {
            gamma_upper_small(a, x)
        } else {
            gamma_upper_cf(a, x)
        };
        let q = q.clamp(0.0, 1.0);
        (1.0 - q, q)
    }
}

fn inv_gamma_initial_guess(a: f64, p: f64, q: f64) -> f64 {
    let small = ((p.ln() + ln_gamma(a + 1.0)) / a).exp();
    if small < 0.2 * (a + 1.0) {
        return small.max(f64::MIN_POSITIVE);
    }
    if a < 1.0 {
        let y = -(q.ln() + ln_gamma(a));
        return if y > 1.0 { y - (1.0 - a) * y.ln() } else { 1.0 };
    }
    let z = std_norm_inv(p.clamp(1e-300, 1.0 - 1e-16)).unwrap_or(0.0);
    let cube_root = 1.0 - 1.0 / (9.0 * a) + z / (3.0 * a.sqrt());
    if cube_root > 0.0 {
        a * cube_root * cube_root * cube_root
    } else {
        small.max(f64::MIN_POSITIVE)
    }
}

/// Solves $P(a, x) = p$ and $Q(a, x) = q$ with $p + q = 1$.
pub(crate) fn inverse_incomplete_gamma(a: f64, p: f64, q: f64) -> f64 {
    if p <= 0.0 {
        return 0.0;
    }
    if q <= 0.0 {
        return f64::INFINITY;
    }
    let lower = p <= q;
    let target = if lower { p } else { q };
    let mut x = inv_gamma_initial_guess(a, p, q);
    let mut low = 0.0f64;
    let mut high = f64::INFINITY;

    for _ in 0..200 {
        let (px, qx) = incomplete_gamma(a, x);
        let value = if lower { px } else { qx };
        if value == target {
            break;
        }
        if (value < target) == lower {
            low = x;
        } else {
            high = x;
        }
        let density = gamma_density(a, x);
        let slope = if lower { density } else { -density };
        let ratio = value / target;
        let usable = density > 0.0 && density.is_finite() && value > 0.0;
        let mut next = if !usable {
            f64::NAN
        } else if !(0.5..=2.0).contains(&ratio) {
            x - value * ratio.ln() / slope
        } else {
            let step = (value - target) / slope;
            let curvature = step * ((a - 1.0) / x - 1.0);
            x - step / (1.0 - 0.5 * curvature.clamp(-1.0, 1.0))
        };
        if !(next > low && next < high) {
            next = if high.is_infinite() {
                2.0 * x
            } else if low == 0.0 {
                0.5 * x
            } else {
                0.5 * (low + high)
            };
        }
        let change = (next - x).abs();
        x = next;
        if change <= 2.0 * f64::EPSILON * x {
            break;
        }
    }
    x
}

// ============================================================================
// Regularized Incomplete Beta I_x(a, b) and Inverse (Algorithm 708)
// ============================================================================

#[inline]
fn beta_peak_distance(a: f64, b: f64, x: f64, y: f64) -> f64 {
    let ya = y * a;
    x.mul_add(b, -ya) - y.mul_add(a, -ya)
}

fn beta_prefix(a: f64, b: f64, x: f64, y: f64) -> f64 {
    let sum = a + b;
    let n = beta_peak_distance(a, b, x, y);
    let power = |alpha: f64, val: f64, dist: f64| {
        let u = dist / alpha;
        if u > -0.75 && u < 2.0 {
            alpha * log1pmx(u)
        } else {
            let ratio = val * sum / alpha;
            let ln_ratio = if ratio.is_finite() {
                ratio.ln()
            } else {
                val.ln() + sum.ln() - alpha.ln()
            };
            alpha * ln_ratio - dist
        }
    };
    let exponent = power(a, x, n) + power(b, y, -n);
    (a * b / (2.0 * PI * sum)).sqrt() * exponent.exp() * stirling_ratio(a) * stirling_ratio(b)
        / stirling_ratio(sum)
}

/// Computes $1 / B(a, b)$.
pub(crate) fn beta_reciprocal(a: f64, b: f64) -> f64 {
    let ln_peak = -a * (b / a).ln_1p() - b * (a / b).ln_1p();
    (a * b / (2.0 * PI * (a + b))).sqrt() * (-ln_peak).exp() * stirling_ratio(a) * stirling_ratio(b)
        / stirling_ratio(a + b)
}

/// Beta probability density $x^{a - 1} y^{b - 1} / B(a, b)$ with $y = 1 - x$.
pub(crate) fn beta_density(a: f64, b: f64, x: f64, y: f64) -> f64 {
    if x < 0.0 || y < 0.0 {
        0.0
    } else if x == 0.0 {
        if a < 1.0 {
            f64::INFINITY
        } else if a == 1.0 {
            b
        } else {
            0.0
        }
    } else if y == 0.0 {
        if b < 1.0 {
            f64::INFINITY
        } else if b == 1.0 {
            a
        } else {
            0.0
        }
    } else {
        beta_prefix(a, b, x, y) / (x * y)
    }
}

fn beta_continued_fraction(a: f64, b: f64, x: f64, y: f64) -> f64 {
    const TINY: f64 = 1e-300;
    let guard = |val: f64| if val.abs() < TINY { TINY } else { val };
    let lead = 1.0 - beta_peak_distance(a, b, x, y);
    let mut f = guard(a * lead / (a + 1.0));
    let mut c = f;
    let mut d = 0.0;
    for m in 1..MAX_SPECIAL_ITERS {
        let fm = m as f64;
        let odd = a + 2.0 * fm - 1.0;
        let num = (a + fm - 1.0) * (a + b + fm - 1.0) * fm * (b - fm) * x * x / (odd * odd);
        let den = fm + fm * (b - fm) * x / odd + (a + fm) * (lead + fm * (2.0 - x)) / (odd + 2.0);
        d = 1.0 / guard(den + num * d);
        c = guard(den + num / c);
        let delta = c * d;
        f *= delta;
        if (delta - 1.0).abs() < f64::EPSILON {
            break;
        }
    }
    f
}

fn beta_asymptotic(a: f64, b: f64, lambda: f64) -> f64 {
    const TERMS: usize = 20;
    const E1: f64 = 0.353_553_390_593_273_8;

    let (h, r1, w0) = if a < b {
        let h = a / b;
        (h, (b - a) / b, 1.0 / (a * (1.0 + h)).sqrt())
    } else {
        let h = b / a;
        (h, (b - a) / a, 1.0 / (b * (1.0 + h)).sqrt())
    };
    let r0 = 1.0 / (1.0 + h);
    let f = -(a * log1pmx(-lambda / a) + b * log1pmx(lambda / b));
    let t = (-f).exp();
    if t == 0.0 {
        return 0.0;
    }
    let z0 = f.sqrt();
    let z2 = f + f;

    let mut a0 = [0.0; TERMS + 2];
    let mut b0 = [0.0; TERMS + 2];
    let mut c = [0.0; TERMS + 2];
    let mut d = [0.0; TERMS + 2];
    a0[1] = (2.0 / 3.0) * r1;
    c[1] = -0.5 * a0[1];
    d[1] = -c[1];
    let mut j0 = 0.5 / FRAC_2_SQRT_PI * erfc(z0) / t;
    let mut j1 = E1;
    let mut sum = j0 + d[1] * w0 * j1;

    let mut s = 1.0;
    let h2 = h * h;
    let mut hn = 1.0;
    let mut w = w0;
    let mut znm1 = z0 * SQRT_2;
    let mut zn = z2;

    for n in (2..=TERMS).step_by(2) {
        hn *= h2;
        a0[n] = 2.0 * r0 * (1.0 + h * hn) / (n as f64 + 2.0);
        s += hn;
        a0[n + 1] = 2.0 * r1 * s / (n as f64 + 3.0);

        for i in n..=n + 1 {
            let r = -0.5 * (i as f64 + 1.0);
            b0[1] = r * a0[1];
            for m in 2..=i {
                let mut bsum = 0.0;
                for j in 1..m {
                    bsum += (j as f64 * r - (m - j) as f64) * a0[j] * b0[m - j];
                }
                b0[m] = r * a0[m] + bsum / m as f64;
            }
            c[i] = b0[i] / (i as f64 + 1.0);
            let mut dsum = 0.0;
            for j in 1..i {
                dsum += d[i - j] * c[j];
            }
            d[i] = -(dsum + c[i]);
        }

        j0 = E1 * znm1 + (n as f64 - 1.0) * j0;
        j1 = E1 * zn + n as f64 * j1;
        znm1 *= z2;
        zn *= z2;
        w *= w0;
        let t0 = d[n] * w * j0;
        w *= w0;
        let t1 = d[n + 1] * w * j1;
        sum += t0 + t1;
        if t0.abs() + t1.abs() <= 0.25 * f64::EPSILON * sum {
            break;
        }
    }

    let stirling = stirling_ratio(a) * stirling_ratio(b) / stirling_ratio(a + b);
    (FRAC_2_SQRT_PI * t * stirling * sum).clamp(0.0, 1.0)
}

fn ln_gamma_step(b: f64, a: f64) -> f64 {
    let mut z = b;
    let mut result = 0.0;
    while z < 10.0 {
        result -= (a / z).ln_1p();
        z += 1.0;
    }
    const STIRLING: [f64; 8] = [
        1.0 / 12.0,
        -1.0 / 360.0,
        1.0 / 1260.0,
        -1.0 / 1680.0,
        1.0 / 1188.0,
        -691.0 / 360_360.0,
        1.0 / 156.0,
        -3617.0 / 122_400.0,
    ];
    let r = (a / z).ln_1p();
    let w = 1.0 / (z * z);
    let mut power = 1.0 / z;
    let mut series = 0.0;
    for (k, &coeff) in STIRLING.iter().enumerate() {
        series += coeff * power * (-(2.0 * k as f64 + 1.0) * r).exp_m1();
        power *= w;
    }
    result + z * log1pmx(a / z) - 0.5 * r + a * (z + a).ln() + series
}

fn beta_upper_small_a(a: f64, b: f64, x: f64) -> f64 {
    let g = (ln_gamma_step(b, a) - ln_gamma_1p(a)).exp_m1();
    let v = (a * x.ln()).exp_m1();
    let mut c = 1.0;
    let mut sum = 0.0;
    for n in 1..MAX_SPECIAL_ITERS {
        let fn_val = n as f64;
        c *= (fn_val - b) * x / fn_val;
        let term = c / (a + fn_val);
        sum += term;
        if term.abs() <= f64::EPSILON * sum.abs() {
            break;
        }
    }
    (-(g + (1.0 + g) * (v + (1.0 + v) * a * sum))).clamp(0.0, 1.0)
}

/// Returns `(I_x(a, b), 1 - I_x(a, b))` for `a > 0`, `b > 0`, and `x, y >= 0` with `x + y = 1`.
pub(crate) fn incomplete_beta(a: f64, b: f64, x: f64, y: f64) -> (f64, f64) {
    if x <= 0.0 {
        return (0.0, 1.0);
    }
    if y <= 0.0 {
        return (1.0, 0.0);
    }
    let small = a.min(b);
    if small >= 1000.0 {
        let n = beta_peak_distance(a, b, x, y);
        if n * n <= 10.0 * small {
            if n <= 0.0 {
                let p = beta_asymptotic(a, b, -n);
                return (p, 1.0 - p);
            }
            let q = beta_asymptotic(b, a, n);
            return (1.0 - q, q);
        }
    }
    if x * (a + b + 2.0) < a + 1.0 {
        let p = (beta_prefix(a, b, x, y) / beta_continued_fraction(a, b, x, y)).clamp(0.0, 1.0);
        if p > 0.9 && a < 1.0 {
            let q = beta_upper_small_a(a, b, x);
            return (1.0 - q, q);
        }
        (p, 1.0 - p)
    } else {
        let q = (beta_prefix(a, b, x, y) / beta_continued_fraction(b, a, y, x)).clamp(0.0, 1.0);
        if q > 0.9 && b < 1.0 {
            let p = beta_upper_small_a(b, a, y);
            return (p, 1.0 - p);
        }
        (1.0 - q, q)
    }
}

fn inv_beta_initial_guess(a: f64, b: f64, p: f64, q: f64) -> f64 {
    let ln_beta = ln_gamma(a) + ln_gamma(b) - ln_gamma(a + b);
    let small = ((p.ln() + a.ln() + ln_beta) / a).exp();
    if small * (a + b) < 0.2 * (a + 1.0) {
        return small.clamp(f64::MIN_POSITIVE, 0.5);
    }
    let z = std_norm_inv(p.clamp(1e-300, 1.0 - 1e-16)).unwrap_or(0.0);
    let mean = a / (a + b);
    let dev = (mean * (1.0 - mean) / (a + b + 1.0)).sqrt();
    let guess = mean + z * dev;
    if guess > 0.0 && guess.is_finite() {
        guess.min(0.5)
    } else {
        let _ = q;
        small.clamp(f64::MIN_POSITIVE, 0.5)
    }
}

fn inv_beta_lower_half(a: f64, b: f64, p: f64, q: f64) -> (f64, f64) {
    let lower = p <= q;
    let target = if lower { p } else { q };
    let mut x = inv_beta_initial_guess(a, b, p, q);
    let mut low = 0.0f64;
    let mut high = 0.5f64;

    for _ in 0..200 {
        let y = 1.0 - x;
        let (px, qx) = incomplete_beta(a, b, x, y);
        let value = if lower { px } else { qx };
        if value == target {
            break;
        }
        if (value < target) == lower {
            low = x;
        } else {
            high = x;
        }
        let density = beta_density(a, b, x, y);
        let slope = if lower { density } else { -density };
        let ratio = value / target;
        let usable = density > 0.0 && density.is_finite() && value > 0.0;
        let mut next = if !usable {
            f64::NAN
        } else if !(0.5..=2.0).contains(&ratio) {
            x - value * ratio.ln() / slope
        } else {
            let step = (value - target) / slope;
            let curvature = step * ((a - 1.0) / x - (b - 1.0) / y);
            x - step / (1.0 - 0.5 * curvature.clamp(-1.0, 1.0))
        };
        if !(next > low && next < high) {
            next = if low == 0.0 {
                0.5 * x
            } else {
                0.5 * (low + high)
            };
        }
        let change = (next - x).abs();
        x = next;
        if change <= 2.0 * f64::EPSILON * x {
            break;
        }
    }
    (x, 1.0 - x)
}

/// Solves `(x, y)` with `x + y = 1` such that `I_x(a, b) = p` and `1 - I_x(a, b) = q`.
pub(crate) fn inverse_incomplete_beta(a: f64, b: f64, p: f64, q: f64) -> (f64, f64) {
    if p <= 0.0 {
        return (0.0, 1.0);
    }
    if q <= 0.0 {
        return (1.0, 0.0);
    }
    let (half_p, half_q) = incomplete_beta(a, b, 0.5, 0.5);
    let above = if p <= q { p > half_p } else { q < half_q };
    if above {
        let (y, x) = inv_beta_lower_half(b, a, q, p);
        (x, y)
    } else {
        inv_beta_lower_half(a, b, p, q)
    }
}

// ============================================================================
// Distribution Helpers (Binomial, Hypergeometric, Student's t, F)
// ============================================================================

/// Binomial PMF $C(n, k) p^k (1 - p)^{n - k}$.
#[inline]
pub(crate) fn binomial_pmf(n: f64, k: f64, p: f64) -> f64 {
    beta_density(k + 1.0, n - k + 1.0, p, 1.0 - p) / (n + 1.0)
}

/// Binomial `(P(X <= k), P(X > k))`.
#[inline]
pub(crate) fn binomial_cdf(n: f64, k: f64, p: f64) -> (f64, f64) {
    if k >= n {
        return (1.0, 0.0);
    }
    incomplete_beta(n - k, k + 1.0, 1.0 - p, p)
}

/// Exact binomial coefficient for moderate arguments via multiplicative loop,
/// falling back to `ln_gamma` when large.
fn binomial_coeff_f64(n: f64, k: f64) -> f64 {
    if k < 0.0 || k > n {
        return 0.0;
    }
    let kk = k.min(n - k);
    if kk == 0.0 {
        return 1.0;
    }
    if kk <= 60.0 {
        let mut res = 1.0f64;
        let ki = kk as u64;
        for i in 1..=ki {
            res = res * (n - (ki - i) as f64) / (i as f64);
        }
        return res;
    }
    (ln_gamma(n + 1.0) - ln_gamma(k + 1.0) - ln_gamma(n - k + 1.0)).exp()
}

/// Hypergeometric PMF using Loader's binomial-ratio identity to avoid intermediate overflow.
pub(crate) fn hypergeometric_pmf(k: f64, n: f64, successes: f64, total: f64) -> f64 {
    const EXACT_INT_LIMIT: f64 = 9_007_199_254_740_992.0;
    let failures = total - successes;
    if k < 0.0 || k > n || k > successes || n - k > failures {
        return 0.0;
    }
    let ways = binomial_coeff_f64(total, n);
    if ways < EXACT_INT_LIMIT && ways.is_finite() {
        return binomial_coeff_f64(successes, k) * binomial_coeff_f64(failures, n - k) / ways;
    }
    let p = n / total;
    binomial_pmf(successes, k, p) * binomial_pmf(failures, n - k, p) / binomial_pmf(total, n, p)
}

/// Hypergeometric CDF $P(X \le k)$.
pub(crate) fn hypergeometric_cdf(k: f64, n: f64, successes: f64, total: f64) -> f64 {
    const MAX_HYPGEOM_STEPS: usize = 1_000_000;
    let failures = total - successes;
    let tail = |k0: f64, s0: f64, f0: f64| {
        let mut term = 1.0;
        let mut sum = 1.0;
        let mut j = k0;
        for _ in 0..MAX_HYPGEOM_STEPS {
            if j <= 0.0 {
                break;
            }
            term *= j * (f0 - n + j) / ((n - j + 1.0) * (s0 - j + 1.0));
            sum += term;
            if term <= f64::EPSILON * sum || !sum.is_finite() {
                break;
            }
            let next_j = j - 1.0;
            // Guard against IEEE 754 precision stagnation when j >= 2^53.
            if next_j >= j {
                break;
            }
            j = next_j;
        }
        sum * hypergeometric_pmf(k0, n, s0, total)
    };
    if k * total <= n * successes {
        tail(k, successes, failures)
    } else if k >= n.min(successes) {
        1.0
    } else {
        1.0 - tail(n - k - 1.0, failures, successes)
    }
}

#[inline]
fn student_t_to_beta(t: f64, df: f64) -> (f64, f64) {
    if t * t <= df {
        let u = t * t / df;
        (1.0 / (1.0 + u), u / (1.0 + u))
    } else {
        let s = df.sqrt() / t.abs();
        let u = s * s;
        (u / (1.0 + u), 1.0 / (1.0 + u))
    }
}

/// Student's t `(P(T <= t), P(T > t))`.
pub(crate) fn student_t_cdf(t: f64, df: f64) -> (f64, f64) {
    let (x, y) = student_t_to_beta(t, df);
    let tail = 0.5 * incomplete_beta(0.5 * df, 0.5, x, y).0;
    if t >= 0.0 {
        (1.0 - tail, tail)
    } else {
        (tail, 1.0 - tail)
    }
}

/// Student's t probability density.
pub(crate) fn student_t_density(t: f64, df: f64) -> f64 {
    let (x, _) = student_t_to_beta(t, df);
    let decay = if t * t <= df {
        (-0.5 * (df + 1.0) * (t * t / df).ln_1p()).exp()
    } else {
        x.powf(0.5 * (df + 1.0))
    };
    decay * beta_reciprocal(0.5 * df, 0.5) / df.sqrt()
}

/// Upper quantile of standard Cauchy (`df == 1` Student's t): $P(X > x) = q$.
#[inline]
pub(crate) fn cauchy_upper_quantile(q: f64) -> f64 {
    if q == 0.5 {
        0.0
    } else {
        1.0 / (PI * q).tan()
    }
}

/// Positive `t` such that $P(|T| > t) = p$.
pub(crate) fn student_t_two_tailed_inverse(p: f64, df: f64) -> f64 {
    let (x, y) = inverse_incomplete_beta(0.5 * df, 0.5, p, 1.0 - p);
    (df * y / x).sqrt()
}

#[inline]
fn f_to_beta(x: f64, d1: f64, d2: f64) -> (f64, f64) {
    let r = d1 * x / d2;
    if r <= 1.0 {
        (r / (1.0 + r), 1.0 / (1.0 + r))
    } else {
        let s = 1.0 / r;
        (1.0 / (1.0 + s), s / (1.0 + s))
    }
}

/// Fisher–Snedecor F `(P(F <= x), P(F > x))`.
pub(crate) fn f_cdf(x: f64, d1: f64, d2: f64) -> (f64, f64) {
    let (z, w) = f_to_beta(x, d1, d2);
    incomplete_beta(0.5 * d1, 0.5 * d2, z, w)
}

/// Fisher–Snedecor F probability density.
pub(crate) fn f_density(x: f64, d1: f64, d2: f64) -> f64 {
    let (z, w) = f_to_beta(x, d1, d2);
    beta_density(0.5 * d1, 0.5 * d2, z, w) * (d1 / d2) * w * w
}

/// Inverse Fisher–Snedecor F quantile for `(p, q)` with `p + q = 1`.
pub(crate) fn f_inverse(p: f64, q: f64, d1: f64, d2: f64) -> f64 {
    let (z, w) = inverse_incomplete_beta(0.5 * d1, 0.5 * d2, p, q);
    d2 * z / (d1 * w)
}
