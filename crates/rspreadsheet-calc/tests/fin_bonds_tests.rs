use rspreadsheet_calc::{CalcGraph, EvalScalar, builtin_function_count};
use rspreadsheet_model::{CellError, Workbook};

fn eval_single(formula: &str) -> EvalScalar {
    let mut wb = Workbook::new();
    let sid = wb.active_sheet;
    let mut graph = CalcGraph::new();
    let (rid, cid) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 0).unwrap();
    graph
        .parse_and_bind(&wb, (sid, rid, cid), formula)
        .expect("formula parses");
    graph.recalculate_dirty(&mut wb, &[(sid, rid, cid)]);
    let sheet = wb.sheet(sid).unwrap();
    EvalScalar::from_cell_value(&sheet.get_cell(rid, cid).value, &wb.strings)
}

fn eval_single_1904(formula: &str) -> EvalScalar {
    let mut wb = Workbook::new();
    wb.date_system_1904 = true;
    let sid = wb.active_sheet;
    let mut graph = CalcGraph::new();
    let (rid, cid) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 0).unwrap();
    graph
        .parse_and_bind(&wb, (sid, rid, cid), formula)
        .expect("formula parses");
    graph.recalculate_dirty(&mut wb, &[(sid, rid, cid)]);
    let sheet = wb.sheet(sid).unwrap();
    EvalScalar::from_cell_value(&sheet.get_cell(rid, cid).value, &wb.strings)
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
fn function_registry_count_reaches_at_least_457() {
    assert!(builtin_function_count() >= 457);
}

#[test]
fn coupon_schedule_all_bases_and_1904_system() {
    // Settlement 2007-01-25, Maturity 2008-11-15, semi-annual (freq=2), basis 1 (Act/Act)
    assert_close(
        &eval_single("=COUPDAYBS(DATE(2007,1,25), DATE(2008,11,15), 2, 1)"),
        71.0,
        1e-12,
        "COUPDAYBS basis 1",
    );
    assert_close(
        &eval_single("=COUPDAYS(DATE(2007,1,25), DATE(2008,11,15), 2, 1)"),
        181.0,
        1e-12,
        "COUPDAYS basis 1",
    );
    assert_close(
        &eval_single("=COUPDAYSNC(DATE(2007,1,25), DATE(2008,11,15), 2, 1)"),
        110.0,
        1e-12,
        "COUPDAYSNC basis 1",
    );
    assert_close(
        &eval_single("=COUPNUM(DATE(2007,1,25), DATE(2008,11,15), 2, 1)"),
        4.0,
        1e-12,
        "COUPNUM",
    );
    assert_close(
        &eval_single("=COUPPCD(DATE(2007,1,25), DATE(2008,11,15), 2, 1) - DATE(2006,11,15)"),
        0.0,
        1e-12,
        "COUPPCD",
    );
    assert_close(
        &eval_single("=COUPNCD(DATE(2007,1,25), DATE(2008,11,15), 2, 1) - DATE(2007,5,15)"),
        0.0,
        1e-12,
        "COUPNCD",
    );

    // Check all 5 day-count bases 0..=4 cleanly
    for basis in 0..=4 {
        let f_bs = format!("=COUPDAYBS(DATE(2024,4,15), DATE(2026,8,31), 2, {basis})");
        let f_d = format!("=COUPDAYS(DATE(2024,4,15), DATE(2026,8,31), 2, {basis})");
        let f_nc = format!("=COUPDAYSNC(DATE(2024,4,15), DATE(2026,8,31), 2, {basis})");
        assert!(matches!(eval_single(&f_bs), EvalScalar::Number(_)), "basis {basis} COUPDAYBS");
        assert!(matches!(eval_single(&f_d), EvalScalar::Number(_)), "basis {basis} COUPDAYS");
        assert!(matches!(eval_single(&f_nc), EvalScalar::Number(_)), "basis {basis} COUPDAYSNC");
    }

    // 1904 date system parity for coupon count and day counts
    assert_close(
        &eval_single_1904("=COUPNUM(DATE(2007,1,25), DATE(2008,11,15), 2, 1)"),
        4.0,
        1e-12,
        "COUPNUM 1904",
    );
    assert_close(
        &eval_single_1904("=COUPDAYBS(DATE(2007,1,25), DATE(2008,11,15), 2, 1)"),
        71.0,
        1e-12,
        "COUPDAYBS 1904",
    );

    // Invalid frequency / basis / date order
    assert_eq!(
        eval_single("=COUPNUM(DATE(2008,11,15), DATE(2007,1,25), 2, 1)"),
        EvalScalar::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=COUPNUM(DATE(2007,1,25), DATE(2008,11,15), 3, 1)"),
        EvalScalar::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=COUPNUM(DATE(2007,1,25), DATE(2008,11,15), 2, 5)"),
        EvalScalar::Error(CellError::Num)
    );
}

#[test]
fn bond_price_yield_duration_accrint_and_odd_coupons() {
    // Official Excel PRICE / YIELD / DURATION / MDURATION examples
    assert_close(
        &eval_single("=PRICE(DATE(2008,2,15), DATE(2017,11,15), 0.0575, 0.065, 100, 2, 0)"),
        94.634_361_621_322_13,
        1e-9,
        "PRICE standard",
    );
    // Exact PRICE <-> YIELD round-trip across all 5 bases
    for basis in 0..=4 {
        let f = format!(
            "=YIELD(DATE(2008,2,15), DATE(2017,11,15), 0.0575, PRICE(DATE(2008,2,15), DATE(2017,11,15), 0.0575, 0.065, 100, 2, {basis}), 100, 2, {basis})"
        );
        assert_close(&eval_single(&f), 0.065, 1e-8, &format!("YIELD(PRICE) basis {basis}"));
    }

    // DURATION & MDURATION
    assert_close(
        &eval_single("=DURATION(DATE(2018,7,1), DATE(2048,1,1), 0.08, 0.09, 2, 1)"),
        10.919_145_281_591_925,
        1e-9,
        "DURATION",
    );
    assert_close(
        &eval_single("=MDURATION(DATE(2008,1,1), DATE(2016,1,1), 0.08, 0.09, 2, 1)"),
        5.735_669_813_918_838,
        1e-9,
        "MDURATION",
    );

    // ACCRINT & ACCRINTM
    assert_close(
        &eval_single("=ACCRINT(DATE(2008,3,1), DATE(2008,8,31), DATE(2008,5,1), 0.1, 1000, 2, 0)"),
        16.666_666_666_666_668,
        1e-11,
        "ACCRINT basis 0",
    );
    assert_close(
        &eval_single("=ACCRINTM(DATE(2008,4,1), DATE(2008,6,15), 0.1, 1000, 3)"),
        20.547_945_205_479_454,
        1e-11,
        "ACCRINTM basis 3",
    );

    // ODDFPRICE <-> ODDFYIELD round-trip (short & long odd first coupon)
    assert_close(
        &eval_single("=ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1)"),
        113.597_717_474_079_22,
        1e-7,
        "ODDFPRICE short odd first",
    );
    assert_close(
        &eval_single("=ODDFYIELD(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, ODDFPRICE(DATE(2008,11,11), DATE(2021,3,1), DATE(2008,10,15), DATE(2009,3,1), 0.0785, 0.0625, 100, 2, 1), 100, 2, 1)"),
        0.0625,
        1e-8,
        "ODDFYIELD(ODDFPRICE) round-trip",
    );

    // ODDLPRICE <-> ODDLYIELD round-trip
    assert_close(
        &eval_single("=ODDLPRICE(DATE(2008,2,7), DATE(2008,6,15), DATE(2007,10,15), 0.0375, 0.0405, 100, 2, 0)"),
        99.878_286_014_721_44,
        1e-8,
        "ODDLPRICE",
    );
    assert_close(
        &eval_single("=ODDLYIELD(DATE(2008,2,7), DATE(2008,6,15), DATE(2007,10,15), 0.0375, ODDLPRICE(DATE(2008,2,7), DATE(2008,6,15), DATE(2007,10,15), 0.0375, 0.0405, 100, 2, 0), 100, 2, 0)"),
        0.0405,
        1e-10,
        "ODDLYIELD(ODDLPRICE) round-trip",
    );
}

#[test]
fn discount_maturity_tbill_and_depreciation_functions() {
    // DISC, PRICEDISC, YIELDDISC, RECEIVED, INTRATE
    assert_close(
        &eval_single("=DISC(DATE(2018,7,1), DATE(2048,1,1), 97.975, 100, 1)"),
        0.000_686_384_169_121_348_3,
        1e-12,
        "DISC multi-year basis 1",
    );
    assert_close(
        &eval_single("=DISC(DATE(2007,1,25), DATE(2007,6,15), 97.975, 100, 1)"),
        0.052_420_212_765_957_446,
        1e-12,
        "DISC sub-year basis 1",
    );
    assert_close(
        &eval_single("=PRICEDISC(DATE(2008,2,16), DATE(2008,3,1), 0.0525, 100, 2)"),
        99.795_833_333_333_33,
        1e-10,
        "PRICEDISC",
    );
    assert_close(
        &eval_single("=YIELDDISC(DATE(2008,2,16), DATE(2008,3,1), 99.795, 100, 2)"),
        0.052_822_571_986_858_77,
        1e-10,
        "YIELDDISC",
    );
    assert_close(
        &eval_single("=RECEIVED(DATE(2008,2,15), DATE(2008,5,15), 1000000, 0.0575, 2)"),
        1_014_584.654_407_102_1,
        1e-9,
        "RECEIVED",
    );
    assert_close(
        &eval_single("=INTRATE(DATE(2008,2,15), DATE(2008,5,15), 1000000, 1014420, 2)"),
        0.057_68,
        1e-10,
        "INTRATE",
    );

    // PRICEMAT <-> YIELDMAT round-trip
    assert_close(
        &eval_single("=PRICEMAT(DATE(2008,2,15), DATE(2008,4,13), DATE(2007,11,11), 0.061, 0.061, 0)"),
        99.984_498_875_556_94,
        1e-8,
        "PRICEMAT",
    );
    assert_close(
        &eval_single("=YIELDMAT(DATE(2008,2,15), DATE(2008,4,13), DATE(2007,11,11), 0.061, PRICEMAT(DATE(2008,2,15), DATE(2008,4,13), DATE(2007,11,11), 0.061, 0.061, 0), 0)"),
        0.061,
        1e-11,
        "YIELDMAT(PRICEMAT)",
    );

    // TBILLEQ, TBILLPRICE, TBILLYIELD (both < 183 days and >= 183 days)
    assert_close(
        &eval_single("=TBILLPRICE(DATE(2008,3,31), DATE(2008,6,1), 0.09)"),
        98.45,
        1e-12,
        "TBILLPRICE",
    );
    assert_close(
        &eval_single("=TBILLYIELD(DATE(2008,3,31), DATE(2008,6,1), 98.45)"),
        0.091_416_962_925_342_8,
        1e-12,
        "TBILLYIELD",
    );
    assert_close(
        &eval_single("=TBILLEQ(DATE(2008,3,31), DATE(2008,6,1), 0.0914)"),
        0.094_151_493_565_943_02,
        1e-12,
        "TBILLEQ < 183 days",
    );
    assert_close(
        &eval_single("=TBILLEQ(DATE(2008,1,1), DATE(2008,10,1), 0.05)"),
        0.052_244_231_049_341_214,
        1e-12,
        "TBILLEQ >= 183 days",
    );
    assert_eq!(
        eval_single("=TBILLPRICE(DATE(2008,1,1), DATE(2009,6,1), 0.05)"),
        EvalScalar::Error(CellError::Num)
    );

    // ISPMT, VDB, AMORLINC, AMORDEGRC
    assert_close(&eval_single("=ISPMT(0.1/12, 1, 36, 8000000)"), -64_814.814_814_814_82, 1e-9, "ISPMT");
    assert_eq!(eval_single("=ISPMT(0.1, 1, 0, 1000)"), EvalScalar::Error(CellError::Div0));

    assert_close(
        &eval_single("=VDB(2400, 300, 10, 0, 1)"),
        480.0,
        1e-12,
        "VDB year 1",
    );
    assert_close(
        &eval_single("=VDB(2400, 300, 10, 0.875, 1.875)"),
        396.0,
        1e-12,
        "VDB fractional",
    );
    assert_close(
        &eval_single("=VDB(2400, 300, 10, 0, 10)"),
        2100.0,
        1e-11,
        "VDB full life equals cost - salvage",
    );

    assert_close(
        &eval_single("=AMORLINC(2400, DATE(2008,8,19), DATE(2008,12,31), 300, 1, 0.15, 1)"),
        360.0,
        1e-12,
        "AMORLINC period 1",
    );
    assert_close(
        &eval_single("=AMORDEGRC(2400, DATE(2008,8,19), DATE(2008,12,31), 300, 1, 0.15, 1)"),
        776.0,
        1e-12,
        "AMORDEGRC period 1",
    );
    assert_eq!(
        eval_single("=AMORLINC(2400, DATE(2008,8,19), DATE(2008,12,31), 300, 1, 0.15, 2)"),
        EvalScalar::Error(CellError::Num)
    );

    // TBILLEQ / TBILLPRICE reject settlement == maturity with #NUM!
    assert_eq!(
        eval_single("=TBILLEQ(DATE(2020,1,1), DATE(2020,1,1), 0.05)"),
        EvalScalar::Error(CellError::Num)
    );
    assert_eq!(
        eval_single("=TBILLPRICE(DATE(2020,1,1), DATE(2020,1,1), 0.05)"),
        EvalScalar::Error(CellError::Num)
    );

    // Extreme period counts in AMORLINC and AMORDEGRC terminate immediately in O(1),
    // fractional period truncates toward zero, and penultimate transition stays exact.
    assert_close(
        &eval_single("=AMORLINC(1000, DATE(2020,7,1), DATE(2020,12,31), 100, 8.9, 0.1)"),
        100.0,
        1e-12,
        "AMORLINC fractional period truncates",
    );
    assert_close(
        &eval_single("=AMORDEGRC(1000, DATE(2020,1,1), DATE(2020,12,31), 10, 199998, 0.000005)"),
        41.0,
        1e-12,
        "AMORDEGRC fast-path penultimate period",
    );
    assert_close(
        &eval_single("=AMORDEGRC(1000, DATE(2020,1,1), DATE(2020,12,31), 10, 199999, 0.000005)"),
        41.0,
        1e-12,
        "AMORDEGRC fast-path final period",
    );
    assert!(matches!(
        eval_single("=AMORLINC(1000, DATE(2020,1,1), DATE(2020,12,31), 100, 1E16, 1E-16)"),
        EvalScalar::Number(v) if v.is_finite()
    ));
    assert!(matches!(
        eval_single("=AMORDEGRC(1000, DATE(2020,1,1), DATE(2020,12,31), 100, 1E16, 1E-16)"),
        EvalScalar::Number(v) if v.is_finite()
    ));
}
