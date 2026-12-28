use rspreadsheet_calc::{CalcGraph, EvalScalar, builtin_function_count};
use rspreadsheet_model::{CellError, CellValue, Workbook};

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

fn assert_text(actual: &EvalScalar, expected: &str, label: &str) {
    match actual {
        EvalScalar::Text(s) => assert_eq!(s.as_ref(), expected, "{label}"),
        other => panic!("{label}: expected Text({expected:?}), got {other:?}"),
    }
}

#[test]
fn function_registry_count_reaches_506() {
    assert_eq!(builtin_function_count(), 506);
}

#[test]
fn engineering_radix_conversions_all_12_and_twos_complement() {
    // BIN2DEC / BIN2HEX / BIN2OCT
    assert_close(&eval_single("=BIN2DEC(1100100)"), 100.0, 1e-12, "BIN2DEC pos");
    assert_close(&eval_single("=BIN2DEC(\"1111111111\")"), -1.0, 1e-12, "BIN2DEC -1");
    assert_close(&eval_single("=BIN2DEC(\"1000000000\")"), -512.0, 1e-12, "BIN2DEC -512");
    assert_close(&eval_single("=BIN2DEC(\"0111111111\")"), 511.0, 1e-12, "BIN2DEC 511");
    assert_text(&eval_single("=BIN2HEX(\"11111011\", 4)"), "00FB", "BIN2HEX padded");
    assert_text(&eval_single("=BIN2HEX(\"1111111111\")"), "FFFFFFFFFF", "BIN2HEX -1");
    assert_text(&eval_single("=BIN2OCT(\"1001\", 3)"), "011", "BIN2OCT padded");
    assert_text(&eval_single("=BIN2OCT(\"1111111111\")"), "7777777777", "BIN2OCT -1");

    // DEC2BIN / DEC2HEX / DEC2OCT
    assert_text(&eval_single("=DEC2BIN(9, 4)"), "1001", "DEC2BIN 9");
    assert_text(&eval_single("=DEC2BIN(-100)"), "1110011100", "DEC2BIN -100");
    assert_text(&eval_single("=DEC2BIN(-1, 4)"), "1111111111", "DEC2BIN neg ignores places");
    assert_text(&eval_single("=DEC2HEX(100, 4)"), "0064", "DEC2HEX 100");
    assert_text(&eval_single("=DEC2HEX(-54)"), "FFFFFFFFCA", "DEC2HEX -54");
    assert_text(&eval_single("=DEC2OCT(58, 3)"), "072", "DEC2OCT 58");
    assert_text(&eval_single("=DEC2OCT(-100)"), "7777777634", "DEC2OCT -100");

    // HEX2BIN / HEX2DEC / HEX2OCT
    assert_text(&eval_single("=HEX2BIN(\"F\", 8)"), "00001111", "HEX2BIN F");
    assert_text(&eval_single("=HEX2BIN(\"FFFFFFFFFF\")"), "1111111111", "HEX2BIN -1");
    assert_close(&eval_single("=HEX2DEC(\"A5\")"), 165.0, 1e-12, "HEX2DEC A5");
    assert_close(&eval_single("=HEX2DEC(\"FFFFFFFF5B\")"), -165.0, 1e-12, "HEX2DEC -165");
    assert_text(&eval_single("=HEX2OCT(\"F\", 3)"), "017", "HEX2OCT F");
    assert_text(&eval_single("=HEX2OCT(\"FFFFFFFFFF\")"), "7777777777", "HEX2OCT -1");

    // OCT2BIN / OCT2DEC / OCT2HEX
    assert_text(&eval_single("=OCT2BIN(3, 3)"), "011", "OCT2BIN 3");
    assert_text(&eval_single("=OCT2BIN(\"7777777000\")"), "1000000000", "OCT2BIN -512");
    assert_close(&eval_single("=OCT2DEC(54)"), 44.0, 1e-12, "OCT2DEC 54");
    assert_close(&eval_single("=OCT2DEC(\"7777777533\")"), -165.0, 1e-12, "OCT2DEC -165");
    assert_text(&eval_single("=OCT2HEX(100, 4)"), "0040", "OCT2HEX 100");
    assert_text(&eval_single("=OCT2HEX(\"7777777533\")"), "FFFFFFFF5B", "OCT2HEX -165");

    // Boundary & error checks
    assert_eq!(eval_single("=DEC2BIN(512)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=DEC2BIN(-513)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=DEC2BIN(10, 2)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=DEC2BIN(10, 0)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=DEC2BIN(10, 11)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=BIN2DEC(\"102\")"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=BIN2DEC(\"10101010101\")"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=HEX2DEC(\"GG\")"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=HEX2DEC(TRUE)"), EvalScalar::Error(CellError::Value));
    assert_eq!(eval_single("=OCT2DEC(89)"), EvalScalar::Error(CellError::Num));
}

#[test]
fn engineering_complex_all_26_functions_and_suffix_rules() {
    // COMPLEX, IMREAL, IMAGINARY, IMABS, IMARGUMENT, IMCONJUGATE
    assert_text(&eval_single("=COMPLEX(3, 4)"), "3+4i", "COMPLEX default i");
    assert_text(&eval_single("=COMPLEX(3, -1, \"j\")"), "3-j", "COMPLEX j unit");
    assert_text(&eval_single("=COMPLEX(0, 1)"), "i", "COMPLEX pure i");
    assert_text(&eval_single("=COMPLEX(0, -1, \"j\")"), "-j", "COMPLEX pure -j");
    assert_text(&eval_single("=COMPLEX(0, 0)"), "0", "COMPLEX zero");
    assert_eq!(eval_single("=COMPLEX(1, 2, \"k\")"), EvalScalar::Error(CellError::Value));
    assert_eq!(eval_single("=COMPLEX(1, 2, \"I\")"), EvalScalar::Error(CellError::Value));

    assert_close(&eval_single("=IMREAL(\"6-9i\")"), 6.0, 1e-12, "IMREAL");
    assert_close(&eval_single("=IMAGINARY(\"6-9i\")"), -9.0, 1e-12, "IMAGINARY");
    assert_close(&eval_single("=IMABS(\"3+4i\")"), 5.0, 1e-12, "IMABS");
    assert_close(&eval_single("=IMARGUMENT(\"3+4i\")"), 4.0_f64.atan2(3.0), 1e-12, "IMARGUMENT");
    assert_eq!(eval_single("=IMARGUMENT(\"0\")"), EvalScalar::Error(CellError::Div0));
    assert_text(&eval_single("=IMCONJUGATE(\"3+4j\")"), "3-4j", "IMCONJUGATE j");

    // IMSUM, IMSUB, IMPRODUCT, IMDIV — including variadic, pure real + j, and range support
    assert_text(&eval_single("=IMSUM(\"3+4i\", \"5-3i\")"), "8+i", "IMSUM 2 args");
    assert_text(&eval_single("=IMSUM(\"1+2j\", \"3\", \"-1+j\")"), "3+3j", "IMSUM 3 args with real");
    assert_text(&eval_single("=IMSUB(\"13+4i\", \"5+3i\")"), "8+i", "IMSUB");
    assert_text(&eval_single("=IMPRODUCT(\"3+4i\", \"5-3i\")"), "27+11i", "IMPRODUCT 2 args");
    assert_text(&eval_single("=IMPRODUCT(\"1+j\", \"1-j\", 5)"), "10", "IMPRODUCT 3 args");
    assert_text(&eval_single("=IMDIV(\"-238+240i\", \"10+24i\")"), "5+12i", "IMDIV");
    assert_eq!(eval_single("=IMDIV(\"1+i\", \"0\")"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=IMSUM(\"1+i\", \"2+j\")"), EvalScalar::Error(CellError::Value));
    assert_eq!(eval_single("=IMSUB(\"1+i\", \"2+j\")"), EvalScalar::Error(CellError::Value));
    assert_eq!(eval_single("=IMPRODUCT(\"1+i\", \"2+j\")"), EvalScalar::Error(CellError::Value));
    assert_eq!(eval_single("=IMDIV(\"1+i\", \"2+j\")"), EvalScalar::Error(CellError::Value));

    // IMSUM & IMPRODUCT over cell range with empty cells skipped
    {
        let mut wb = Workbook::new();
        let sid = wb.active_sheet;
        let s1 = wb.strings.intern("1+2i");
        let s2 = wb.strings.intern("3-i");
        {
            let sh = wb.sheet_mut(sid).unwrap();
            sh.set_value_at(0, 0, CellValue::Text(s1)).unwrap();
            sh.set_value_at(2, 0, CellValue::Text(s2)).unwrap(); // row 1 blank
        }
        let mut graph = CalcGraph::new();
        let (r0, c1) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(0, 1).unwrap();
        let (r1, c1b) = wb.sheet_mut(sid).unwrap().ensure_cell_ids(1, 1).unwrap();
        graph.parse_and_bind(&wb, (sid, r0, c1), "=IMSUM(A1:A3)").unwrap();
        graph.parse_and_bind(&wb, (sid, r1, c1b), "=IMPRODUCT(A1:A3)").unwrap();
        graph.recalculate_dirty(&mut wb, &[(sid, r0, c1), (sid, r1, c1b)]);
        let sh = wb.sheet(sid).unwrap();
        assert_text(
            &EvalScalar::from_cell_value(&sh.get_cell(r0, c1).value, &wb.strings),
            "4+i",
            "IMSUM range",
        );
        assert_text(
            &EvalScalar::from_cell_value(&sh.get_cell(r1, c1b).value, &wb.strings),
            "5+5i",
            "IMPRODUCT range",
        );
    }

    // IMSQRT, IMPOWER, IMEXP, IMLN, IMLOG10, IMLOG2
    assert_text(&eval_single("=IMSQRT(\"1+i\")"), "1.09868411346781+0.455089860562227i", "IMSQRT");
    assert_text(&eval_single("=IMSQRT(\"-4\")"), "2i", "IMSQRT -4");
    assert_close(
        &eval_single("=IMREAL(IMPOWER(\"2+3i\", 3))"),
        -46.0,
        1e-11,
        "IMPOWER real",
    );
    assert_close(
        &eval_single("=IMAGINARY(IMPOWER(\"2+3i\", 3))"),
        9.0,
        1e-11,
        "IMPOWER imag",
    );
    assert_eq!(eval_single("=IMPOWER(\"0\", 0)"), EvalScalar::Error(CellError::Num));
    assert_close(
        &eval_single("=IMREAL(IMEXP(IMLN(\"3+4i\")))"),
        3.0,
        1e-12,
        "IMEXP(IMLN) real",
    );
    assert_close(
        &eval_single("=IMAGINARY(IMEXP(IMLN(\"3+4i\")))"),
        4.0,
        1e-12,
        "IMEXP(IMLN) imag",
    );
    assert_close(
        &eval_single("=IMREAL(IMLOG10(\"3+4i\"))"),
        5.0_f64.log10(),
        1e-12,
        "IMLOG10 real",
    );
    assert_close(
        &eval_single("=IMREAL(IMLOG2(\"3+4i\"))"),
        5.0_f64.log2(),
        1e-12,
        "IMLOG2 real",
    );
    assert_eq!(eval_single("=IMLN(\"0\")"), EvalScalar::Error(CellError::Num));

    // Complex trigonometry & hyperbolic identities (all 10 trig/hyp functions)
    // sin^2(z) + cos^2(z) == 1
    assert_close(
        &eval_single("=IMREAL(IMSUM(IMPOWER(IMSIN(\"1+2i\"),2), IMPOWER(IMCOS(\"1+2i\"),2)))"),
        1.0,
        1e-11,
        "sin^2+cos^2 real",
    );
    assert_close(
        &eval_single("=IMAGINARY(IMSUM(IMPOWER(IMSIN(\"1+2i\"),2), IMPOWER(IMCOS(\"1+2i\"),2)))"),
        0.0,
        1e-11,
        "sin^2+cos^2 imag",
    );
    // cosh^2(z) - sinh^2(z) == 1
    assert_close(
        &eval_single("=IMREAL(IMSUB(IMPOWER(IMCOSH(\"1+2i\"),2), IMPOWER(IMSINH(\"1+2i\"),2)))"),
        1.0,
        1e-11,
        "cosh^2-sinh^2 real",
    );
    // tan(z)*cot(z) == 1, sec(z)*cos(z) == 1, csc(z)*sin(z) == 1, sech*cosh == 1, csch*sinh == 1
    assert_close(
        &eval_single("=IMREAL(IMPRODUCT(IMTAN(\"1+2i\"), IMCOT(\"1+2i\")))"),
        1.0,
        1e-11,
        "tan*cot",
    );
    assert_close(
        &eval_single("=IMREAL(IMPRODUCT(IMSEC(\"1+2i\"), IMCOS(\"1+2i\")))"),
        1.0,
        1e-11,
        "sec*cos",
    );
    assert_close(
        &eval_single("=IMREAL(IMPRODUCT(IMCSC(\"1+2i\"), IMSIN(\"1+2i\")))"),
        1.0,
        1e-11,
        "csc*sin",
    );
    assert_close(
        &eval_single("=IMREAL(IMPRODUCT(IMSECH(\"1+2i\"), IMCOSH(\"1+2i\")))"),
        1.0,
        1e-11,
        "sech*cosh",
    );
    assert_close(
        &eval_single("=IMREAL(IMPRODUCT(IMCSCH(\"1+2i\"), IMSINH(\"1+2i\")))"),
        1.0,
        1e-11,
        "csch*sinh",
    );
    assert_eq!(eval_single("=IMCSC(\"0\")"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=IMCSCH(\"0\")"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=IMCOT(\"0\")"), EvalScalar::Error(CellError::Num));
}

#[test]
fn engineering_bessel_erf_delta_gestep_and_convert() {
    // Bessel reference values (14+ digits) & Wronskian checks
    assert_close(&eval_single("=BESSELI(1.5, 1)"), 0.981_666_428_577_907_6, 1e-13, "BESSELI(1.5,1)");
    assert_close(&eval_single("=BESSELI(-1.5, 1)"), -0.981_666_428_577_907_6, 1e-13, "BESSELI neg odd");
    assert_close(&eval_single("=BESSELI(5, 3)"), 10.331_150_169_151_135, 1e-12, "BESSELI(5,3)");
    assert_close(&eval_single("=BESSELJ(1.9, 2)"), 0.329_925_727_692_387_3, 1e-13, "BESSELJ(1.9,2)");
    assert_close(&eval_single("=BESSELJ(10, 0)"), -0.245_935_764_451_348_3, 1e-13, "BESSELJ(10,0)");
    assert_close(&eval_single("=BESSELK(1.5, 1)"), 0.277_387_800_456_843_8, 1e-13, "BESSELK(1.5,1)");
    assert_close(&eval_single("=BESSELK(5, 3)"), 0.008_291_768_415_230_933, 1e-13, "BESSELK(5,3)");
    assert_close(&eval_single("=BESSELY(2.5, 1)"), 0.145_918_137_966_785_85, 1e-13, "BESSELY(2.5,1)");
    assert_close(&eval_single("=BESSELY(100, 0)"), -0.077_244_313_365_083_24, 1e-13, "BESSELY(100,0)");
    // Wronskians across regimes (x <= 2, 2 < x < 50, x >= 50)
    for x in [0.5, 2.0, 7.5, 60.0] {
        let f_ik = format!("=BESSELI({x},0)*BESSELK({x},1) + BESSELI({x},1)*BESSELK({x},0)");
        assert_close(&eval_single(&f_ik), 1.0 / x, 1e-12 / x, "I/K Wronskian");
        let f_jy = format!("=BESSELJ({x},0)*BESSELY({x},1) - BESSELJ({x},1)*BESSELY({x},0)");
        assert_close(
            &eval_single(&f_jy),
            -2.0 / (std::f64::consts::PI * x),
            1e-12 / x,
            "J/Y Wronskian",
        );
    }
    assert_eq!(eval_single("=BESSELJ(1, -1)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=BESSELK(0, 1)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=BESSELY(-1, 0)"), EvalScalar::Error(CellError::Num));

    // ERF, ERF.PRECISE, ERFC, ERFC.PRECISE, DELTA, GESTEP
    assert_close(&eval_single("=ERF(0.745)"), 0.707_928_920_095_737_7, 1e-13, "ERF 1-arg");
    assert_close(&eval_single("=ERF(0, 1)"), 0.842_700_792_949_714_9, 1e-13, "ERF 2-arg");
    assert_close(&eval_single("=ERF.PRECISE(1)"), 0.842_700_792_949_714_9, 1e-13, "ERF.PRECISE");
    assert_close(&eval_single("=ERFC(1)"), 0.157_299_207_050_285_13, 1e-13, "ERFC");
    assert_close(&eval_single("=ERFC.PRECISE(1)"), 0.157_299_207_050_285_13, 1e-13, "ERFC.PRECISE");
    assert_close(&eval_single("=DELTA(5, 5)"), 1.0, 1e-12, "DELTA eq");
    assert_close(&eval_single("=DELTA(5, 4)"), 0.0, 1e-12, "DELTA ne");
    assert_close(&eval_single("=DELTA(0)"), 1.0, 1e-12, "DELTA default 0");
    assert_close(&eval_single("=GESTEP(5, 4)"), 1.0, 1e-12, "GESTEP >");
    assert_close(&eval_single("=GESTEP(5, 5)"), 1.0, 1e-12, "GESTEP ==");
    assert_close(&eval_single("=GESTEP(-1)"), 0.0, 1e-12, "GESTEP < 0");
    assert_eq!(eval_single("=DELTA(TRUE, 1)"), EvalScalar::Error(CellError::Value));
    assert_eq!(eval_single("=GESTEP(FALSE)"), EvalScalar::Error(CellError::Value));

    // CONVERT across categories, prefixes, area^2, volume^3, temperature & errors
    assert_close(&eval_single("=CONVERT(1, \"lbm\", \"kg\")"), 0.453_592_37, 1e-12, "weight");
    assert_close(&eval_single("=CONVERT(1, \"mi\", \"km\")"), 1.609_344, 1e-12, "distance");
    assert_close(&eval_single("=CONVERT(1, \"day\", \"hr\")"), 24.0, 1e-12, "time");
    assert_close(&eval_single("=CONVERT(1, \"atm\", \"kPa\")"), 101.325, 1e-12, "pressure");
    assert_close(&eval_single("=CONVERT(1, \"N\", \"dyn\")"), 100_000.0, 1e-9, "force");
    assert_close(&eval_single("=CONVERT(1, \"kWh\", \"MJ\")"), 3.6, 1e-12, "energy");
    assert_close(&eval_single("=CONVERT(1, \"kW\", \"W\")"), 1000.0, 1e-12, "power");
    assert_close(&eval_single("=CONVERT(1, \"T\", \"ga\")"), 10_000.0, 1e-9, "magnetism");
    assert_close(&eval_single("=CONVERT(100, \"C\", \"F\")"), 212.0, 1e-12, "temp C->F exact");
    assert_close(&eval_single("=CONVERT(0, \"C\", \"K\")"), 273.15, 1e-12, "temp C->K");
    assert_close(&eval_single("=CONVERT(1, \"km2\", \"m2\")"), 1_000_000.0, 1e-6, "area squared prefix");
    assert_close(&eval_single("=CONVERT(1, \"m3\", \"cm3\")"), 1_000_000.0, 1e-6, "vol cubed prefix");
    assert_close(&eval_single("=CONVERT(1, \"kibyte\", \"bit\")"), 8_192.0, 1e-12, "binary prefix");
    assert_close(&eval_single("=CONVERT(36, \"km/h\", \"m/s\")"), 10.0, 1e-11, "speed");
    assert_eq!(eval_single("=CONVERT(1, \"m\", \"kg\")"), EvalScalar::Error(CellError::NA));
    assert_eq!(eval_single("=CONVERT(1, \"invalid\", \"m\")"), EvalScalar::Error(CellError::NA));
    // Binary prefixes are restricted to Information units.
    assert_eq!(eval_single("=CONVERT(1, \"kim\", \"m\")"), EvalScalar::Error(CellError::NA));
    assert_eq!(eval_single("=CONVERT(1, \"Mig\", \"g\")"), EvalScalar::Error(CellError::NA));

    // Extreme Bessel orders terminate immediately with #NUM! (no overflow or long loop).
    assert_eq!(
        eval_single("=BESSELJ(2000000000, 2147483640)"),
        EvalScalar::Error(CellError::Num)
    );
    assert_eq!(eval_single("=BESSELJ(1E9, 1E9)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=BESSELY(1E9, 1E9)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=BESSELI(1E9, 1E9)"), EvalScalar::Error(CellError::Num));
    assert_eq!(eval_single("=BESSELK(1E9, 1E9)"), EvalScalar::Error(CellError::Num));

    // IMTAN / IMCOT retain exact small real component for 20 < |y| <= 355.
    assert_text(
        &eval_single("=IMTAN(\"1+20.1i\")"),
        "6.32554260545396E-18+i",
        "IMTAN large imaginary real part",
    );
    assert_text(
        &eval_single("=IMCOT(\"1+20.1i\")"),
        "6.32554260545396E-18-i",
        "IMCOT large imaginary real part",
    );
    assert_text(
        &eval_single("=IMTAN(\"1+100i\")"),
        "2.51674710150943E-87+i",
        "IMTAN y=100 real part",
    );
    // COMPLEX fixed-vs-scientific notation thresholds and explicit E+ exponent sign.
    assert_text(
        &eval_single("=COMPLEX(1E-11, 0)"),
        "0.00000000001",
        "COMPLEX fixed down to 1E-16",
    );
    assert_text(
        &eval_single("=COMPLEX(1E15, 0)"),
        "1000000000000000",
        "COMPLEX fixed up to 1E20",
    );
    assert_text(
        &eval_single("=COMPLEX(1E21, 0)"),
        "1E+21",
        "COMPLEX scientific includes E+",
    );
}
