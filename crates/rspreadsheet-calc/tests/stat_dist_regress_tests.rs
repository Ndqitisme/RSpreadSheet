use rspreadsheet_calc::{CalcGraph, EvalScalar, builtin_function_count};
use rspreadsheet_model::{CellError, CellValue, SheetId, Workbook};

fn read_cell(wb: &Workbook, sid: SheetId, r: u32, c: u32) -> EvalScalar {
    let sheet = wb.sheet(sid).unwrap();
    let Some((rid, cid)) = sheet.cell_ids_at(r, c) else {
        return EvalScalar::Empty;
    };
    EvalScalar::from_cell_value(&sheet.get_cell(rid, cid).value, &wb.strings)
}

fn eval_formula(wb: &mut Workbook, graph: &mut CalcGraph, r: u32, c: u32, formula: &str) -> EvalScalar {
    let sid = wb.active_sheet;
    let (rid, cid) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(r, c).unwrap();
    graph
        .parse_and_bind(wb, (sid, rid, cid), formula)
        .expect("formula parses");
    graph.recalculate_dirty(wb, &[(sid, rid, cid)]);
    read_cell(wb, sid, r, c)
}

fn eval_single(formula: &str) -> EvalScalar {
    let mut wb = Workbook::new();
    let mut graph = CalcGraph::new();
    eval_formula(&mut wb, &mut graph, 0, 0, formula)
}

fn assert_close(actual: &EvalScalar, expected: f64, tol: f64, label: &str) {
    match actual {
        EvalScalar::Number(v) => assert!(
            (*v - expected).abs() <= tol,
            "{label}: expected {expected}, got {v} (diff {})",
            (*v - expected).abs()
        ),
        other => panic!("{label}: expected Number({expected}), got {other:?}"),
    }
}

#[test]
fn function_registry_count_reaches_at_least_427() {
    assert!(builtin_function_count() >= 427);
}

#[test]
fn continuous_distributions_accuracy_and_inverse_roundtrips() {
    // GAMMA & GAMMALN / GAMMALN.PRECISE
    assert_close(&eval_single("=GAMMA(5)"), 24.0, 1e-12, "GAMMA(5)");
    assert_close(
        &eval_single("=GAMMA(0.5)"),
        std::f64::consts::PI.sqrt(),
        1e-13,
        "GAMMA(0.5)",
    );
    assert_close(
        &eval_single("=GAMMA(-0.5)"),
        -2.0 * std::f64::consts::PI.sqrt(),
        1e-12,
        "GAMMA(-0.5)",
    );
    assert_eq!(eval_single("=GAMMA(0)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=GAMMA(-3)"), EvalScalar::Error(CellError::Num));
    assert_close(&eval_single("=GAMMALN(1)"), 0.0, 1e-15, "GAMMALN(1)");
    assert_close(
        &eval_single("=GAMMALN(4)"),
        6.0_f64.ln(),
        1e-13,
        "GAMMALN(4)",
    );
    assert_close(
        &eval_single("=GAMMALN.PRECISE(10.5)"),
        13.940_625_219_403_763,
        1e-13,
        "GAMMALN.PRECISE(10.5)",
    );

    // GAMMA.DIST & GAMMA.INV round-trip
    assert_close(
        &eval_single("=GAMMA.DIST(10.00001131, 9, 2, FALSE)"),
        0.032_639_13,
        1e-7,
        "GAMMA.DIST PDF",
    );
    assert_close(
        &eval_single("=GAMMA.DIST(10.00001131, 9, 2, TRUE)"),
        0.068_094,
        1e-6,
        "GAMMA.DIST CDF",
    );
    assert_close(
        &eval_single("=GAMMA.INV(GAMMA.DIST(12.5, 4.5, 3.0, TRUE), 4.5, 3.0)"),
        12.5,
        1e-11,
        "GAMMA.INV round-trip",
    );

    // BETA.DIST & BETA.INV round-trip (standard & shifted [A, B])
    // Exact dyadic value: I_0.5(8, 10) = 89846 / 131072 = 0.6854705810546875
    assert_close(
        &eval_single("=BETA.DIST(2, 8, 10, TRUE, 1, 3)"),
        0.685_470_581_054_687_5,
        1e-14,
        "BETA.DIST CDF shifted",
    );
    assert_close(
        &eval_single("=BETA.DIST(2, 8, 10, FALSE, 1, 3)"),
        1.483_764_648_437_5,
        1e-11,
        "BETA.DIST PDF shifted",
    );
    assert_close(
        &eval_single("=BETA.INV(BETA.DIST(2, 8, 10, TRUE, 1, 3), 8, 10, 1, 3)"),
        2.0,
        1e-11,
        "BETA.INV round-trip",
    );
    assert_eq!(
        eval_single("=BETA.DIST(0.5, -1, 2, TRUE)"),
        EvalScalar::Error(CellError::Num)
    );

    // CHISQ.DIST, CHISQ.DIST.RT, CHISQ.INV, CHISQ.INV.RT
    assert_close(
        &eval_single("=CHISQ.DIST(0.5, 1, TRUE)"),
        0.520_499_877_813_046_5,
        1e-12,
        "CHISQ.DIST(0.5, 1, TRUE)",
    );
    assert_close(
        &eval_single("=CHISQ.DIST(2, 5, FALSE)"),
        0.138_369_165_806_897_05,
        1e-12,
        "CHISQ.DIST PDF",
    );
    assert_close(
        &eval_single("=CHISQ.DIST.RT(18.307, 10)"),
        0.050_000_589_091_398_26,
        1e-11,
        "CHISQ.DIST.RT",
    );
    assert_close(
        &eval_single("=CHISQ.INV(CHISQ.DIST(7.5, 6, TRUE), 6)"),
        7.5,
        1e-11,
        "CHISQ.INV round-trip",
    );
    assert_close(
        &eval_single("=CHISQ.INV.RT(0.05, 10)"),
        18.307_038_053_275_146,
        1e-10,
        "CHISQ.INV.RT(0.05, 10)",
    );

    // T.DIST, T.DIST.RT, T.DIST.2T, T.INV, T.INV.2T (including Cauchy df=1!)
    assert_close(
        &eval_single("=T.DIST(1.96, 60, TRUE)"),
        0.972_677_535_131_736_7,
        1e-13,
        "T.DIST CDF",
    );
    assert_close(
        &eval_single("=T.DIST(0, 10, FALSE)"),
        0.389_108_383_966_031_4,
        1e-13,
        "T.DIST PDF",
    );
    assert_close(
        &eval_single("=T.DIST.2T(1.96, 60)"),
        0.054_644_929_736_526_57,
        1e-13,
        "T.DIST.2T",
    );
    assert_close(
        &eval_single("=T.DIST.RT(1.96, 60)"),
        0.027_322_464_868_263_285,
        1e-13,
        "T.DIST.RT",
    );
    assert_close(
        &eval_single("=T.INV(T.DIST(-2.1, 15, TRUE), 15)"),
        -2.1,
        1e-11,
        "T.INV round-trip",
    );
    assert_close(
        &eval_single("=T.INV.2T(0.05, 10)"),
        2.228_138_851_964_938_5,
        1e-10,
        "T.INV.2T(0.05, 10)",
    );
    assert_close(
        &eval_single("=T.INV(0.75, 1)"),
        1.0,
        1e-13,
        "T.INV Cauchy df=1",
    );

    // F.DIST, F.DIST.RT, F.INV, F.INV.RT
    assert_close(
        &eval_single("=F.DIST(15.2068649, 6, 4, TRUE)"),
        0.99,
        1e-7,
        "F.DIST CDF",
    );
    assert_close(
        &eval_single("=F.DIST.RT(15.2068649, 6, 4)"),
        0.01,
        1e-7,
        "F.DIST.RT",
    );
    assert_close(
        &eval_single("=F.INV(F.DIST(3.2, 5, 12, TRUE), 5, 12)"),
        3.2,
        1e-11,
        "F.INV round-trip",
    );
    assert_close(
        &eval_single("=F.INV.RT(0.01, 6, 4)"),
        15.206_864_861_157_87,
        1e-9,
        "F.INV.RT",
    );

    // EXPON.DIST, WEIBULL.DIST, LOGNORM.DIST, LOGNORM.INV
    assert_close(
        &eval_single("=EXPON.DIST(0.2, 10, TRUE)"),
        1.0 - (-2.0_f64).exp(),
        1e-14,
        "EXPON.DIST CDF",
    );
    assert_close(
        &eval_single("=EXPON.DIST(0.2, 10, FALSE)"),
        10.0 * (-2.0_f64).exp(),
        1e-13,
        "EXPON.DIST PDF",
    );
    assert_close(
        &eval_single("=WEIBULL.DIST(105, 20, 100, TRUE)"),
        0.929_581_390_069_276_9,
        1e-12,
        "WEIBULL.DIST CDF",
    );
    assert_close(
        &eval_single("=WEIBULL.DIST(105, 20, 100, FALSE)"),
        0.035_588_864_024_504_35,
        1e-12,
        "WEIBULL.DIST PDF",
    );
    assert_close(
        &eval_single("=LOGNORM.INV(LOGNORM.DIST(4, 3.5, 1.2, TRUE), 3.5, 1.2)"),
        4.0,
        1e-11,
        "LOGNORM round-trip",
    );
    assert_close(
        &eval_single("=LOGNORM.DIST(4, 3.5, 1.2, FALSE)"),
        0.017_617_596_681_819_24,
        1e-12,
        "LOGNORM.DIST PDF",
    );
}

#[test]
fn discrete_distributions_and_hypothesis_tests() {
    // BINOM.DIST, BINOM.DIST.RANGE, BINOM.INV
    assert_close(
        &eval_single("=BINOM.DIST(6, 10, 0.5, FALSE)"),
        210.0 / 1024.0,
        1e-13,
        "BINOM.DIST PMF",
    );
    assert_close(
        &eval_single("=BINOM.DIST(6, 10, 0.5, TRUE)"),
        848.0 / 1024.0,
        1e-13,
        "BINOM.DIST CDF",
    );
    assert_close(
        &eval_single("=BINOM.DIST.RANGE(10, 0.5, 4, 6)"),
        (210.0 + 252.0 + 210.0) / 1024.0,
        1e-13,
        "BINOM.DIST.RANGE",
    );
    assert_close(
        &eval_single("=BINOM.INV(6, 0.5, 0.75)"),
        4.0,
        1e-12,
        "BINOM.INV",
    );

    // NEGBINOM.DIST
    assert_close(
        &eval_single("=NEGBINOM.DIST(10, 5, 0.25, FALSE)"),
        0.055_048_660_375_177_86,
        1e-12,
        "NEGBINOM.DIST PMF",
    );
    assert_close(
        &eval_single("=NEGBINOM.DIST(10, 5, 0.25, TRUE)"),
        0.313_514_058_478_176_6,
        1e-12,
        "NEGBINOM.DIST CDF",
    );

    // HYPGEOM.DIST
    assert_close(
        &eval_single("=HYPGEOM.DIST(1, 4, 8, 20, FALSE)"),
        0.363_261_093_911_248_7,
        1e-12,
        "HYPGEOM.DIST PMF",
    );
    assert_close(
        &eval_single("=HYPGEOM.DIST(1, 4, 8, 20, TRUE)"),
        0.465_428_276_573_787_4,
        1e-12,
        "HYPGEOM.DIST CDF",
    );

    // POISSON.DIST
    assert_close(
        &eval_single("=POISSON.DIST(2, 5, FALSE)"),
        12.5 * (-5.0_f64).exp(),
        1e-13,
        "POISSON.DIST PMF",
    );
    assert_close(
        &eval_single("=POISSON.DIST(2, 5, TRUE)"),
        18.5 * (-5.0_f64).exp(),
        1e-13,
        "POISSON.DIST CDF",
    );
    assert_close(&eval_single("=POISSON.DIST(0, 0, FALSE)"), 1.0, 1e-15, "POISSON lambda=0");

    // CHISQ.TEST, T.TEST (types 1, 2, 3), F.TEST, Z.TEST
    assert_close(
        &eval_single("=CHISQ.TEST({58,35;11,25;10,23},{45.35,47.65;17.56,18.44;16.09,16.91})"),
        0.000_308_192_017_092_43,
        1e-9,
        "CHISQ.TEST",
    );
    assert_close(
        &eval_single("=T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,1)"),
        0.196_015_784_925_284_82,
        1e-12,
        "T.TEST paired",
    );
    assert_close(
        &eval_single("=T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,2)"),
        0.191_995_886_760_398_8,
        1e-12,
        "T.TEST homoscedastic",
    );
    assert_close(
        &eval_single("=T.TEST({3,4,5,8,9,1,2,4,5},{6,19,3,2,14,4,5,17,1},2,3)"),
        0.202_293_923_368_672_7,
        1e-12,
        "T.TEST Welch",
    );
    assert_close(
        &eval_single("=F.TEST({6,7,9,15,21},{20,28,31,38,40})"),
        0.648_317_846_786_175,
        1e-11,
        "F.TEST",
    );
    assert_close(
        &eval_single("=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4)"),
        0.090_574_196_851_363_81,
        1e-11,
        "Z.TEST default sigma",
    );
    assert_close(
        &eval_single("=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4, 2)"),
        0.040_995_160_500_191_55,
        1e-13,
        "Z.TEST explicit sigma",
    );
}

#[test]
fn descriptive_stats_and_all_30_compatibility_aliases() {
    // CONFIDENCE.NORM & CONFIDENCE.T
    assert_close(
        &eval_single("=CONFIDENCE.NORM(0.05, 2.5, 50)"),
        0.692_951_912_174_839,
        1e-11,
        "CONFIDENCE.NORM",
    );
    assert_close(
        &eval_single("=CONFIDENCE.T(0.05, 1, 50)"),
        0.284_196_855_495_735_3,
        1e-12,
        "CONFIDENCE.T",
    );

    // FISHER, FISHERINV, PHI, GAUSS, STANDARDIZE
    assert_close(&eval_single("=FISHERINV(FISHER(0.75))"), 0.75, 1e-14, "FISHER round-trip");
    assert_close(&eval_single("=PHI(0)"), 0.398_942_280_401_432_7, 1e-13, "PHI(0)");
    assert_close(&eval_single("=GAUSS(2)"), 0.477_249_868_051_820_8, 1e-13, "GAUSS(2)");
    assert_close(&eval_single("=STANDARDIZE(42, 40, 1.5)"), 4.0 / 3.0, 1e-14, "STANDARDIZE");

    // PROB, PERCENTRANK.INC, PERCENTRANK.EXC
    assert_close(
        &eval_single("=PROB({0,1,2,3},{0.2,0.3,0.1,0.4},1,3)"),
        0.8,
        1e-14,
        "PROB range",
    );
    assert_close(
        &eval_single("=PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1}, 2)"),
        0.333,
        1e-12,
        "PERCENTRANK.INC",
    );
    assert_close(
        &eval_single("=PERCENTRANK.EXC({1,2,3,4,6,6,7,8,9}, 7)"),
        0.7,
        1e-12,
        "PERCENTRANK.EXC",
    );

    // SKEW, SKEW.P, KURT, PEARSON
    assert_close(
        &eval_single("=SKEW(3,4,5,2,3,4,5,6,4,7)"),
        0.359_543_071_406_797_4,
        1e-11,
        "SKEW",
    );
    assert_close(
        &eval_single("=SKEW.P(3,4,5,2,3,4,5,6,4,7)"),
        0.303_193_339_354_144,
        1e-11,
        "SKEW.P",
    );
    assert_close(
        &eval_single("=KURT(3,4,5,2,3,4,5,6,4,7)"),
        -0.151_799_637_208_416_3,
        1e-11,
        "KURT",
    );
    assert_close(
        &eval_single("=PEARSON({9,7,5,3,1},{10,6,1,5,3})"),
        0.699_378_606_180_235_4,
        1e-12,
        "PEARSON",
    );

    // STDEVA, STDEVPA, VARA, VARPA (text in range = 0, TRUE = 1, FALSE = 0)
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let mut graph = CalcGraph::new();
    wb.sheet_mut(sid).unwrap().set_value_at(0, 0, CellValue::Number(10.0)).unwrap();
    wb.sheet_mut(sid).unwrap().set_value_at(1, 0, CellValue::Number(20.0)).unwrap();
    let tid = wb.strings.intern("note");
    wb.sheet_mut(sid).unwrap().set_value_at(2, 0, CellValue::Text(tid)).unwrap();
    wb.sheet_mut(sid).unwrap().set_value_at(3, 0, CellValue::Bool(true)).unwrap();
    // Sample [10, 20, 0, 1] -> mean = 7.75, sum_sq = 2.25^2 + 12.25^2 + 7.75^2 + 6.75^2 = 260.75
    // var_s = 260.75 / 3, var_p = 260.75 / 4
    assert_close(&eval_formula(&mut wb, &mut graph, 0, 1, "=VARA(A1:A4)"), 260.75 / 3.0, 1e-12, "VARA");
    assert_close(&eval_formula(&mut wb, &mut graph, 1, 1, "=STDEVA(A1:A4)"), (260.75_f64 / 3.0).sqrt(), 1e-12, "STDEVA");
    assert_close(&eval_formula(&mut wb, &mut graph, 2, 1, "=VARPA(A1:A4)"), 260.75 / 4.0, 1e-12, "VARPA");
    assert_close(&eval_formula(&mut wb, &mut graph, 3, 1, "=STDEVPA(A1:A4)"), (260.75_f64 / 4.0).sqrt(), 1e-12, "STDEVPA");

    // All 30 legacy Compatibility functions match modern counterparts
    let pairs: &[(&str, &str)] = &[
        ("=BETADIST(2,8,10,1,3)", "=BETA.DIST(2,8,10,TRUE,1,3)"),
        ("=BETAINV(0.685470581,8,10,1,3)", "=BETA.INV(0.685470581,8,10,1,3)"),
        ("=BINOMDIST(6,10,0.5,FALSE)", "=BINOM.DIST(6,10,0.5,FALSE)"),
        ("=CHIDIST(18.307,10)", "=CHISQ.DIST.RT(18.307,10)"),
        ("=CHIINV(0.05,10)", "=CHISQ.INV.RT(0.05,10)"),
        ("=CHITEST({58,35;11,25},{45.35,47.65;17.56,18.44})", "=CHISQ.TEST({58,35;11,25},{45.35,47.65;17.56,18.44})"),
        ("=CONFIDENCE(0.05,2.5,50)", "=CONFIDENCE.NORM(0.05,2.5,50)"),
        ("=COVAR({3,2,4,5,6},{9,7,12,15,17})", "=COVARIANCE.P({3,2,4,5,6},{9,7,12,15,17})"),
        ("=CRITBINOM(6,0.5,0.75)", "=BINOM.INV(6,0.5,0.75)"),
        ("=EXPONDIST(0.2,10,TRUE)", "=EXPON.DIST(0.2,10,TRUE)"),
        ("=FDIST(15.2068649,6,4)", "=F.DIST.RT(15.2068649,6,4)"),
        ("=FINV(0.01,6,4)", "=F.INV.RT(0.01,6,4)"),
        ("=FTEST({6,7,9,15,21},{20,28,31,38,40})", "=F.TEST({6,7,9,15,21},{20,28,31,38,40})"),
        ("=GAMMADIST(10,9,2,TRUE)", "=GAMMA.DIST(10,9,2,TRUE)"),
        ("=GAMMAINV(0.068094,9,2)", "=GAMMA.INV(0.068094,9,2)"),
        ("=HYPGEOMDIST(1,4,8,20)", "=HYPGEOM.DIST(1,4,8,20,FALSE)"),
        ("=LOGINV(0.039084,3.5,1.2)", "=LOGNORM.INV(0.039084,3.5,1.2)"),
        ("=LOGNORMDIST(4,3.5,1.2)", "=LOGNORM.DIST(4,3.5,1.2,TRUE)"),
        ("=NEGBINOMDIST(10,5,0.25)", "=NEGBINOM.DIST(10,5,0.25,FALSE)"),
        ("=NORMDIST(42,40,1.5,TRUE)", "=NORM.DIST(42,40,1.5,TRUE)"),
        ("=NORMINV(0.908789,40,1.5)", "=NORM.INV(0.908789,40,1.5)"),
        ("=NORMSDIST(1.333333)", "=NORM.S.DIST(1.333333,TRUE)"),
        ("=NORMSINV(0.908789)", "=NORM.S.INV(0.908789)"),
        ("=PERCENTRANK({13,12,11,8,4,3,2,1,1,1},2)", "=PERCENTRANK.INC({13,12,11,8,4,3,2,1,1,1},2)"),
        ("=POISSON(2,5,TRUE)", "=POISSON.DIST(2,5,TRUE)"),
        ("=TDIST(1.96,60,1)", "=T.DIST.RT(1.96,60)"),
        ("=TDIST(1.96,60,2)", "=T.DIST.2T(1.96,60)"),
        ("=TINV(0.05,10)", "=T.INV.2T(0.05,10)"),
        ("=TTEST({3,4,5,8,9},{6,19,3,2,14},2,1)", "=T.TEST({3,4,5,8,9},{6,19,3,2,14},2,1)"),
        ("=WEIBULL(105,20,100,TRUE)", "=WEIBULL.DIST(105,20,100,TRUE)"),
        ("=ZTEST({3,6,7,8,6,5,4,2,1,9},4)", "=Z.TEST({3,6,7,8,6,5,4,2,1,9},4)"),
    ];
    for &(legacy, modern) in pairs {
        let lv = eval_single(legacy);
        let mv = eval_single(modern);
        match (lv, mv) {
            (EvalScalar::Number(a), EvalScalar::Number(b)) => {
                assert!(
                    (a - b).abs() <= 1e-12,
                    "{legacy} ({a}) != {modern} ({b})"
                );
            }
            (l, m) => panic!("{legacy} -> {l:?}, {modern} -> {m:?}"),
        }
    }
}

#[test]
fn regression_linest_logest_trend_and_growth() {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let mut graph = CalcGraph::new();

    // Exact linear model: y = 5 + 2*x1 + 3*x2 -> [10, 18, 23, 25, 36]
    // LINEST outputs slopes in REVERSE order: [m2=3, m1=2, b=5]
    eval_formula(
        &mut wb,
        &mut graph,
        0,
        0,
        "=LINEST({10;18;23;25;36}, {1,1;2,3;3,4;4,4;5,7}, TRUE, TRUE)",
    );
    assert_close(&read_cell(&wb, sid, 0, 0), 3.0, 1e-11, "LINEST m2");
    assert_close(&read_cell(&wb, sid, 0, 1), 2.0, 1e-11, "LINEST m1");
    assert_close(&read_cell(&wb, sid, 0, 2), 5.0, 1e-11, "LINEST intercept");
    assert_close(&read_cell(&wb, sid, 2, 0), 1.0, 1e-12, "LINEST R^2");
    assert_close(&read_cell(&wb, sid, 3, 1), 2.0, 1e-12, "LINEST df = n - 3");
    assert_eq!(read_cell(&wb, sid, 2, 2), EvalScalar::Error(CellError::NA));

    // LINEST with const=FALSE: y = 3*x (intercept forced to 0, se_b = #N/A)
    eval_formula(
        &mut wb,
        &mut graph,
        6,
        0,
        "=LINEST({3;6;9;12}, {1;2;3;4}, FALSE, TRUE)",
    );
    assert_close(&read_cell(&wb, sid, 6, 0), 3.0, 1e-12, "LINEST no-const slope");
    assert_close(&read_cell(&wb, sid, 6, 1), 0.0, 1e-12, "LINEST no-const intercept=0");
    assert_eq!(read_cell(&wb, sid, 7, 1), EvalScalar::Error(CellError::NA));

    // LOGEST: y = 10 * 2^x -> [m=2, b=10]
    eval_formula(&mut wb, &mut graph, 12, 0, "=LOGEST({20;40;80;160}, {1;2;3;4})");
    assert_close(&read_cell(&wb, sid, 12, 0), 2.0, 1e-11, "LOGEST base m");
    assert_close(&read_cell(&wb, sid, 12, 1), 10.0, 1e-11, "LOGEST intercept b");
    assert_eq!(
        eval_single("=LOGEST({-1;2;3})"),
        EvalScalar::Error(CellError::Num)
    );

    // TREND predicting new_x = {5; 6} for y = 2*x + 1 -> {11; 13}
    eval_formula(&mut wb, &mut graph, 14, 0, "=TREND({3;5;7;9}, {1;2;3;4}, {5;6})");
    assert_close(&read_cell(&wb, sid, 14, 0), 11.0, 1e-11, "TREND(5)");
    assert_close(&read_cell(&wb, sid, 15, 0), 13.0, 1e-11, "TREND(6)");

    // GROWTH predicting new_x = {5; 6} for y = 10 * 2^x -> {320; 640}
    eval_formula(&mut wb, &mut graph, 17, 0, "=GROWTH({20;40;80;160}, {1;2;3;4}, {5;6})");
    assert_close(&read_cell(&wb, sid, 17, 0), 320.0, 1e-10, "GROWTH(5)");
    assert_close(&read_cell(&wb, sid, 18, 0), 640.0, 1e-10, "GROWTH(6)");

    // Exact linear fit F statistic must be #NUM! (no QR rounding noise leakage).
    assert_eq!(
        eval_single("=INDEX(LINEST({3,5,7},{1,2,3},TRUE,TRUE),4,1)"),
        EvalScalar::Error(CellError::Num)
    );
    // Scale-invariant LINEST on tiny y (1e-14) must not zero out genuine residuals.
    assert_close(
        &eval_single("=INDEX(LINEST({1E-14,2E-14,4E-14},{1,2,3},TRUE,TRUE),3,1)"),
        0.964_285_714_285_714_4,
        1e-12,
        "LINEST tiny y R^2",
    );
    assert_close(
        &eval_single("=INDEX(LINEST({1E-14,2E-14,4E-14},{1,2,3},TRUE,TRUE),4,1)"),
        27.0,
        1e-10,
        "LINEST tiny y F",
    );
    assert_close(
        &eval_single("=INDEX(LINEST({1E-14,2E-14,4E-14},{1,2,3},TRUE,TRUE),5,2)"),
        1.666_666_666_666_666_6e-29,
        1e-40,
        "LINEST tiny y ss_res",
    );
    // Exact linear fit on tiny y (1e-14) still cleanly yields #NUM! for F.
    assert_eq!(
        eval_single("=INDEX(LINEST({3E-14,5E-14,7E-14},{1,2,3},TRUE,TRUE),4,1)"),
        EvalScalar::Error(CellError::Num)
    );
}

#[test]
fn statistical_boundary_and_termination_edge_cases() {
    // Huge HYPGEOM.DIST population returns #NUM! immediately without hanging.
    assert_eq!(
        eval_single("=HYPGEOM.DIST(1E16, 2E16, 2E16, 4E16, TRUE)"),
        EvalScalar::Error(CellError::Num)
    );
    // T.INV.2T validates upper probability bound even when df = 1.
    assert_eq!(
        eval_single("=T.INV.2T(2.5, 1)"),
        EvalScalar::Error(CellError::Num)
    );
    // Z.TEST rejects negative sigma.
    assert_eq!(
        eval_single("=Z.TEST({1,2,3,4,5}, 3, -1)"),
        EvalScalar::Error(CellError::Num)
    );
    // WEIBULL.DIST(0, alpha, beta, FALSE) evaluates to 0 across all valid alpha > 0.
    assert_close(&eval_single("=WEIBULL.DIST(0, 0.5, 2, FALSE)"), 0.0, 1e-12, "WEIBULL pdf x=0 a=0.5");
    assert_close(&eval_single("=WEIBULL.DIST(0, 1, 2, FALSE)"), 0.0, 1e-12, "WEIBULL pdf x=0 a=1");
    assert_close(&eval_single("=WEIBULL.DIST(0, 2, 2, FALSE)"), 0.0, 1e-12, "WEIBULL pdf x=0 a=2");
    // Single-element PERCENTRANK.INC / PERCENTRANK.EXC parity with Excel.
    assert_close(&eval_single("=PERCENTRANK.INC({10}, 10)"), 1.0, 1e-12, "PERCENTRANK.INC single");
    assert_close(&eval_single("=PERCENTRANK.EXC({10}, 10)"), 1.0, 1e-12, "PERCENTRANK.EXC single");
    assert_eq!(
        eval_single("=PERCENTRANK.INC({10}, 5)"),
        EvalScalar::Error(CellError::NA)
    );
    assert_eq!(
        eval_single("=PERCENTRANK.EXC({10}, 5)"),
        EvalScalar::Error(CellError::NA)
    );
}
