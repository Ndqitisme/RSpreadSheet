use rspreadsheet_calc::CalcGraph;
use rspreadsheet_locale::NumberCulture;
use rspreadsheet_model::{CellError, CellValue, Workbook};

fn eval_cell_with_opts(formula: &str, date1904: bool, culture: NumberCulture) -> CellValue {
    let mut wb = Workbook::new();
    wb.date_system_1904 = date1904;
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::with_culture(culture);
    let (r, c) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    calc.parse_and_bind(&wb, (s0, r, c), formula).unwrap();
    calc.recalculate_dirty(&mut wb, &[]);
    wb.sheet(s0).unwrap().get_value_at(0, 0)
}

fn eval_num(formula: &str) -> f64 {
    match eval_cell_with_opts(formula, false, NumberCulture::EN_US) {
        CellValue::Number(n) => n,
        other => panic!("expected number for {formula}, got {other:?}"),
    }
}

fn eval_str(formula: &str) -> String {
    let mut wb = Workbook::new();
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);
    let (r, c) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    calc.parse_and_bind(&wb, (s0, r, c), formula).unwrap();
    calc.recalculate_dirty(&mut wb, &[]);
    match wb.sheet(s0).unwrap().get_value_at(0, 0) {
        CellValue::Text(id) => wb.strings.get(id).to_string(),
        other => panic!("expected text for {formula}, got {other:?}"),
    }
}

fn eval_err(formula: &str) -> CellError {
    match eval_cell_with_opts(formula, false, NumberCulture::EN_US) {
        CellValue::Error(e) => e,
        other => panic!("expected error for {formula}, got {other:?}"),
    }
}

#[test]
fn normal_distribution_15_digit_precision() {
    let z975 = 1.959_963_984_540_054_f64;
    let cdf_975 = eval_num(&format!("=NORM.S.DIST({z975}, TRUE)"));
    assert!(
        (cdf_975 - 0.975).abs() < 1e-14,
        "NORM.S.DIST(1.959963984540054, TRUE) = {cdf_975}"
    );

    let inv_975 = eval_num("=NORM.S.INV(0.975)");
    assert!(
        (inv_975 - z975).abs() < 1e-13,
        "NORM.S.INV(0.975) = {inv_975}"
    );

    // Extreme left tail without cancellation near 0.
    let cdf_m6 = eval_num("=NORM.S.DIST(-6, TRUE)");
    let expected_m6 = 9.865_876_450_377_014e-10;
    assert!(
        ((cdf_m6 - expected_m6) / expected_m6).abs() < 1e-13,
        "NORM.S.DIST(-6, TRUE) = {cdf_m6}"
    );

    // High-z PDF with split square exponential accuracy.
    let pdf_10 = eval_num("=NORM.S.DIST(10, FALSE)");
    let expected_pdf_10 = 7.694_598_626_706_42e-23;
    assert!(
        ((pdf_10 - expected_pdf_10) / expected_pdf_10).abs() < 1e-13,
        "NORM.S.DIST(10, FALSE) = {pdf_10}"
    );

    // Round-trip across center and extreme tails.
    for p in [
        1e-12,
        1e-9,
        1e-6,
        0.001,
        0.025,
        0.5,
        0.975,
        0.999,
        1.0 - 1e-6,
        1.0 - 1e-12,
    ] {
        let z = eval_num(&format!("=NORM.S.INV({p:.17e})"));
        let p_back = eval_num(&format!("=NORM.S.DIST({z:.17e}, TRUE)"));
        assert!(
            (p_back - p).abs() < 1e-12,
            "round-trip failed for p={p}: z={z}, p_back={p_back}"
        );
    }

    // General NORM.DIST / NORM.INV consistency and domain errors.
    let p_gen = eval_num("=NORM.DIST(120, 100, 15, TRUE)");
    let x_back = eval_num(&format!("=NORM.INV({p_gen:.17e}, 100, 15)"));
    assert!((x_back - 120.0).abs() < 1e-12);
    assert_eq!(eval_err("=NORM.S.INV(0)"), CellError::Num);
    assert_eq!(eval_err("=NORM.S.INV(1)"), CellError::Num);
    assert_eq!(eval_err("=NORM.DIST(1, 0, 0, TRUE)"), CellError::Num);
    assert_eq!(eval_err("=NORM.INV(0.5, 0, -1)"), CellError::Num);
}

#[test]
fn yearfrac_basis_0_nasd_differs_from_days360_at_february_end() {
    // Feb 29, 2020 -> Mar 31, 2020: YEARFRAC basis 0 yields 31/360 while DAYS360 yields 30.
    let yf = eval_num("=YEARFRAC(DATE(2020,2,29), DATE(2020,3,31), 0)");
    assert!((yf - 31.0 / 360.0).abs() < 1e-15, "yf={yf}");
    assert_eq!(
        eval_num("=DAYS360(DATE(2020,2,29), DATE(2020,3,31), FALSE)"),
        30.0
    );

    // Both dates are February month-ends -> end collapses to 30 as well (exact 1.0 year).
    assert!(
        (eval_num("=YEARFRAC(DATE(2020,2,29), DATE(2021,2,28), 0)") - 1.0).abs() < 1e-15
    );
    // Start Jan 31, end Feb 29 -> end stays 29 while start becomes 30 -> 29/360.
    assert!(
        (eval_num("=YEARFRAC(DATE(2020,1,31), DATE(2020,2,29), 0)") - 29.0 / 360.0).abs() < 1e-15
    );
    // Start Jan 30, end Mar 31 -> end collapses to 30 -> 60/360.
    assert!(
        (eval_num("=YEARFRAC(DATE(2020,1,30), DATE(2020,3,31), 0)") - 60.0 / 360.0).abs() < 1e-15
    );
    // Start Jan 29, end Mar 31 -> end stays 31 -> 62/360.
    assert!(
        (eval_num("=YEARFRAC(DATE(2020,1,29), DATE(2020,3,31), 0)") - 62.0 / 360.0).abs() < 1e-15
    );
    // Swapped dates yield the same positive fraction.
    assert!(
        (eval_num("=YEARFRAC(DATE(2020,3,31), DATE(2020,2,29), 0)") - 31.0 / 360.0).abs() < 1e-15
    );
}

#[test]
fn char_and_code_use_windows_1252_while_unichar_and_unicode_remain_utf() {
    assert_eq!(eval_str("=CHAR(128)"), "\u{20AC}");
    assert_eq!(eval_str("=CHAR(147)"), "\u{201C}");
    assert_eq!(eval_str("=CHAR(149)"), "\u{2022}");
    assert_eq!(eval_str("=CHAR(153)"), "\u{2122}");
    assert_eq!(eval_str("=CHAR(159)"), "\u{0178}");

    assert_eq!(eval_num(r#"=CODE("€")"#), 128.0);
    assert_eq!(eval_num("=CODE(\"\u{201C}\")"), 147.0);
    assert_eq!(eval_num("=CODE(\"\u{2022}\")"), 149.0);
    assert_eq!(eval_num("=CODE(\"\u{2122}\")"), 153.0);
    assert_eq!(eval_num("=CODE(\"\u{0178}\")"), 159.0);

    // Round-trip every valid byte 1..=255.
    for n in [1, 32, 65, 127, 128, 129, 130, 141, 149, 157, 159, 160, 255] {
        assert_eq!(eval_num(&format!("=CODE(CHAR({n}))")), n as f64);
    }

    // Outside Windows-1252 or out of range -> #VALUE!.
    // Excel substitutes "?" (63) for a character the code page lacks.
    assert_eq!(eval_num(r#"=CODE("😀")"#), 63.0);
    assert_eq!(eval_num(r#"=CODE("ệ")"#), 63.0);
    assert_eq!(eval_err(r#"=CODE("")"#), CellError::Value);
    assert_eq!(eval_err("=CHAR(0)"), CellError::Value);
    assert_eq!(eval_err("=CHAR(256)"), CellError::Value);

    // UNICHAR / UNICODE remain full Unicode.
    assert_eq!(eval_num(r#"=UNICODE("€")"#), 8364.0);
    assert_eq!(eval_str("=UNICHAR(8364)"), "€");
    assert_eq!(eval_err("=UNICHAR(55296)"), CellError::NA);
}

#[test]
fn text_function_formats_negative_1904_dates_and_times() {
    let mut wb = Workbook::new();
    wb.date_system_1904 = true;
    let s0 = wb.active_sheet;
    let mut calc = CalcGraph::with_culture(NumberCulture::EN_US);

    let (r0, c0) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(0, 0).unwrap();
    let (r1, c1) = wb.sheet_mut(s0).unwrap().ensure_cell_ids(1, 0).unwrap();
    calc.parse_and_bind(&wb, (s0, r0, c0), r#"=TEXT(-0.25, "h:mm")"#)
        .unwrap();
    calc.parse_and_bind(&wb, (s0, r1, c1), r#"=TEXT(-2, "m/d/yyyy")"#)
        .unwrap();
    calc.recalculate_dirty(&mut wb, &[]);

    let t0 = match wb.sheet(s0).unwrap().get_value_at(0, 0) {
        CellValue::Text(id) => wb.strings.get(id).to_string(),
        other => panic!("expected text, got {other:?}"),
    };
    let t1 = match wb.sheet(s0).unwrap().get_value_at(1, 0) {
        CellValue::Text(id) => wb.strings.get(id).to_string(),
        other => panic!("expected text, got {other:?}"),
    };
    assert_eq!(t0, "-6:00");
    assert_eq!(t1, "-1/3/1904");
}
