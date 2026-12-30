use std::cmp::Ordering;

use rspreadsheet_locale::{
    CellFormatKind, LocaleId, NumberCulture, builtin_num_fmt_code, builtin_num_fmt_code_for_locale,
    excel_float_cmp, excel_float_eq, excel_snap_add, excel_snap_sub, format_excel_text,
    format_excel_value, format_excel_value_for_locale, is_date_num_fmt, parse_date_input,
    parse_date_text, parse_time_text, round_15_significant, serial_to_ymdhms, ymd_to_serial,
    ymdhms_to_serial,
};

#[test]
fn excel_15_significant_digit_float_semantics() {
    // Classic IEEE 754 binary discrepancy: `0.1 + 0.2 == 0.30000000000000004 != 0.3` in raw f64,
    // but MUST equal `0.3` in Excel!
    assert_ne!(0.1_f64 + 0.2_f64, 0.3_f64);
    assert_eq!(round_15_significant(0.1_f64 + 0.2_f64), 0.3_f64);
    assert!(excel_float_eq(0.1_f64 + 0.2_f64, 0.3_f64));
    assert_eq!(excel_float_cmp(0.1_f64 + 0.2_f64, 0.3_f64), Ordering::Equal);
    assert!(excel_float_eq(1.0_f64 - 0.9_f64, 0.1_f64));

    // Exact 15-digit preservation vs 16th-digit rounding.
    assert_eq!(
        round_15_significant(123_456_789_012_345.0),
        123_456_789_012_345.0
    );
    assert_eq!(
        round_15_significant(1_234_567_890_123_456.0),
        1_234_567_890_123_460.0
    );

    // `-0.0` canonicalization & tiny non-zero scientific numbers (`1e-20 != 0`).
    assert_eq!(round_15_significant(-0.0).to_bits(), 0.0_f64.to_bits());
    assert!(excel_float_eq(-0.0, 0.0));
    assert!(!excel_float_eq(1e-20, 0.0));

    // Extreme IEEE 754 bounds (`±f64::MAX`, `next_down(±f64::MAX)`, `MIN_POSITIVE`, smallest subnormal, `NaN`, `±Infinity`).
    let near_pos_max = f64::from_bits(f64::MAX.to_bits() - 1);
    let near_neg_max = f64::from_bits((-f64::MAX).to_bits() - 1);
    assert_eq!(round_15_significant(f64::MAX), f64::MAX);
    assert_eq!(round_15_significant(-f64::MAX), -f64::MAX);
    assert_eq!(round_15_significant(near_pos_max), f64::MAX);
    assert_eq!(round_15_significant(near_neg_max), -f64::MAX);
    assert!(excel_float_eq(near_pos_max, f64::MAX));
    assert!(excel_float_eq(near_neg_max, -f64::MAX));
    assert_eq!(excel_float_cmp(near_pos_max, f64::MAX), Ordering::Equal);
    assert_eq!(excel_float_cmp(near_neg_max, -f64::MAX), Ordering::Equal);
    assert!(round_15_significant(f64::MIN_POSITIVE) > 0.0);
    assert!(round_15_significant(f64::from_bits(1)) > 0.0);
    assert!(!excel_float_eq(f64::NAN, f64::NAN));
    assert_eq!(excel_float_cmp(f64::NAN, f64::NAN), Ordering::Equal);
    assert_eq!(excel_float_cmp(1.0, f64::NAN), Ordering::Less);
}

#[test]
fn lotus_1900_leap_bug_and_1904_date_systems() {
    // 1900 date system (`date1904 = false`) — preserving Lotus 1-2-3 fake `1900-02-29 == 60`.
    assert_eq!(ymd_to_serial(1900, 1, 1, false), Some(1.0));
    assert_eq!(ymd_to_serial(1900, 1, 31, false), Some(31.0));
    assert_eq!(ymd_to_serial(1900, 2, 1, false), Some(32.0));
    assert_eq!(ymd_to_serial(1900, 2, 28, false), Some(59.0));
    assert_eq!(ymd_to_serial(1900, 2, 29, false), Some(60.0));
    assert_eq!(ymd_to_serial(1900, 3, 1, false), Some(61.0));

    assert_eq!(serial_to_ymdhms(1.0, false), Some((1900, 1, 1, 0, 0, 0)));
    assert_eq!(serial_to_ymdhms(59.0, false), Some((1900, 2, 28, 0, 0, 0)));
    assert_eq!(serial_to_ymdhms(60.0, false), Some((1900, 2, 29, 0, 0, 0)));
    assert_eq!(serial_to_ymdhms(61.0, false), Some((1900, 3, 1, 0, 0, 0)));

    // Other non-leap years MUST still reject Feb 29!
    assert_eq!(ymd_to_serial(1901, 2, 29, false), None);
    assert_eq!(ymd_to_serial(2100, 2, 29, false), None);
    assert_eq!(ymd_to_serial(2026, 2, 29, false), None);
    assert!(ymd_to_serial(2000, 2, 29, false).is_some());
    assert!(ymd_to_serial(2024, 2, 29, false).is_some());

    // Modern Excel reference serials.
    assert_eq!(ymd_to_serial(1970, 1, 1, false), Some(25_569.0));
    assert_eq!(ymd_to_serial(2000, 1, 1, false), Some(36_526.0));
    assert_eq!(ymd_to_serial(2026, 12, 25, false), Some(46_381.0));
    assert_eq!(ymd_to_serial(9999, 12, 31, false), Some(2_958_465.0));

    // 1904 date system (`date1904 = true`): `1904-01-01 == 0`, exact 1462-day delta from 1900 mode.
    assert_eq!(ymd_to_serial(1904, 1, 1, true), Some(0.0));
    assert_eq!(ymd_to_serial(1904, 1, 2, true), Some(1.0));
    assert_eq!(ymd_to_serial(1900, 2, 29, true), None);
    let s1900 = ymd_to_serial(2026, 12, 25, false).unwrap();
    let s1904 = ymd_to_serial(2026, 12, 25, true).unwrap();
    assert_eq!(s1900 - s1904, 1462.0);
    assert_eq!(
        serial_to_ymdhms(s1904, true),
        Some((2026, 12, 25, 0, 0, 0))
    );

    // Pure time (< 1.0) and midnight rounding rollover (`23:59:59.999` -> next day `00:00:00`, never `24:00:00`).
    assert_eq!(serial_to_ymdhms(0.5, false), Some((1900, 1, 0, 12, 0, 0)));
    assert_eq!(
        serial_to_ymdhms(60.999_999_9, false),
        Some((1900, 3, 1, 0, 0, 0))
    );
    let ts = ymdhms_to_serial(2026, 12, 25, 14, 30, 45, false).unwrap();
    assert_eq!(serial_to_ymdhms(ts, false), Some((2026, 12, 25, 14, 30, 45)));

    // `parse_date_input` for `dd/mm/yyyy` and ISO `yyyy-mm-dd`.
    assert_eq!(parse_date_input("25/12/2026", false), Some(46_381.0));
    assert_eq!(parse_date_input("2026-12-25", false), Some(46_381.0));
    assert_eq!(parse_date_input("29/02/1900", false), Some(60.0));
    assert_eq!(parse_date_input("1900-02-29", false), Some(60.0));
    assert_eq!(parse_date_input("5/3/2026", false), ymd_to_serial(2026, 3, 5, false));
    assert_eq!(
        parse_date_input("25/12/2026 12:00:00", false),
        Some(46_381.5)
    );
    assert_eq!(
        parse_date_input("2026-12-25T12:00", false),
        Some(46_381.5)
    );
    assert_eq!(parse_date_input("31/04/2026", false), None);
    assert_eq!(parse_date_input("12/25/2026", false), None); // `mm/dd/yyyy` rejected!
    assert_eq!(parse_date_input("=2026-12-25", false), None);
}

#[test]
#[allow(clippy::approx_constant)]
fn number_culture_100_percent_reogrid_parity() {
    // 1. Pinned vi-VN reading priority & fallback to dot-decimal.
    assert_eq!(NumberCulture::try_parse_number("1234,5"), Some(1234.5));
    assert_eq!(NumberCulture::try_parse_number("1.234,5"), Some(1234.5));
    assert_eq!(NumberCulture::try_parse_number("1.234"), Some(1234.0));
    assert_eq!(NumberCulture::try_parse_number("1,234"), Some(1.234));
    assert_eq!(NumberCulture::try_parse_number("-1.234.567,89"), Some(-1_234_567.89));

    // Fallback to dot-decimal ONLY when vi-VN rules reject it:
    // - `"1234.5"` & `"3.14"`: group after `.` is not 3 digits -> dot-decimal!
    // - `"0.123"` & `"01.234"`: first group starts with `'0'` -> rejected as vi-VN thousands -> dot-decimal!
    // - `"1,234.5"`: fraction after `,` has `.` -> rejected as vi-VN -> dot-decimal with `,` groups!
    assert_eq!(NumberCulture::try_parse_number("1234.5"), Some(1234.5));
    assert_eq!(NumberCulture::try_parse_number("3.14"), Some(3.14));
    assert_eq!(NumberCulture::try_parse_number("0.123"), Some(0.123));
    assert_eq!(NumberCulture::try_parse_number("01.234"), Some(1.234));
    assert_eq!(NumberCulture::try_parse_number("1,234.5"), Some(1234.5));
    assert_eq!(NumberCulture::try_parse_number("-1,5e3"), Some(-1500.0));
    assert_eq!(NumberCulture::try_parse_number("+2.5E-2"), Some(0.025));
    assert_eq!(NumberCulture::try_parse_number(",5"), Some(0.5));
    assert_eq!(NumberCulture::try_parse_number(".5"), Some(0.5));

    // Malformed strings rejected.
    for bad in ["", "   ", ".", ",", "-", "+", "1.23.456", "1,2,3", "1e", "1e+", "NaN", "Infinity"] {
        assert_eq!(NumberCulture::try_parse_number(bad), None, "should reject {bad:?}");
    }

    // 2. `try_parse_pinned_input` (formulas skipped, `%` scaled cleanly).
    assert_eq!(NumberCulture::try_parse_pinned_input("=1234,5"), None);
    assert_eq!(NumberCulture::try_parse_pinned_input("=SUM(A1:A5)"), None);
    assert_eq!(NumberCulture::try_parse_pinned_input("%"), None);
    assert_eq!(
        NumberCulture::try_parse_pinned_input("1.234,5"),
        Some((1234.5, false))
    );
    assert_eq!(
        NumberCulture::try_parse_pinned_input("12,5%"),
        Some((0.125, true))
    );
    assert_eq!(
        NumberCulture::try_parse_pinned_input("1,15 %"),
        Some((0.0115, true))
    );

    // 3. `detect_machine_conflict` (`"1,000"` on en-US -> `pinned = 1.0, machine = 1000.0`).
    assert_eq!(
        NumberCulture::detect_machine_conflict("1,000", '.', ','),
        Some((1.0, 1000.0))
    );
    assert_eq!(
        NumberCulture::detect_machine_conflict("1.000", '.', ','),
        Some((1000.0, 1.0))
    );
    assert_eq!(NumberCulture::detect_machine_conflict("3.14", '.', ','), None);
    assert_eq!(NumberCulture::detect_machine_conflict("1.234,5", ',', '.'), None);
    assert_eq!(NumberCulture::detect_machine_conflict("=1,000", '.', ','), None);

    // 4. `format_edit_text` & `to_machine_clipboard_text` & `copy_text`.
    assert_eq!(NumberCulture::format_edit_text(0.1 + 0.2), "0,3");
    assert_eq!(NumberCulture::format_edit_text(1234.5), "1234,5");
    assert_eq!(NumberCulture::format_edit_text(-0.0), "0");

    assert_eq!(
        NumberCulture::to_machine_clipboard_text("1.234,56", '.', ','),
        "1,234.56"
    );
    assert_eq!(
        NumberCulture::to_machine_clipboard_text("1.234,56", ',', '.'),
        "1.234,56"
    );
    assert_eq!(
        NumberCulture::copy_text("1.234,56%", '.', ','),
        "1,234.56%"
    );
    // Prose containing dots & commas must NOT be mangled by `copy_text`!
    assert_eq!(
        NumberCulture::copy_text("Mục 1.2, phần 3", '.', ','),
        "Mục 1.2, phần 3"
    );

    // 5. `normalize_input` rules.
    assert_eq!(
        NumberCulture::normalize_input("=1234.5+A1", CellFormatKind::General, ',', '.'),
        "=1234.5+A1"
    );
    assert_eq!(
        NumberCulture::normalize_input("0518431563", CellFormatKind::Text, ',', '.'),
        "0518431563"
    );
    assert_eq!(
        NumberCulture::normalize_input("1234.5", CellFormatKind::DateTime, ',', '.'),
        "1234.5"
    );
    // `"1234.5"` on a `vi-VN` machine is rewritten to `"1234,5"`.
    assert_eq!(
        NumberCulture::normalize_input("1234.5", CellFormatKind::General, ',', '.'),
        "1234,5"
    );
    // `"1,000"` on an `en-US` machine is rewritten to `"1"`.
    assert_eq!(
        NumberCulture::normalize_input("1,000", CellFormatKind::General, '.', ','),
        "1"
    );
    // `"%"` rewritten only on `General` or `Percent`, untouched on `Number` or `Currency`.
    assert_eq!(
        NumberCulture::normalize_input("12.5%", CellFormatKind::Percent, ',', '.'),
        "12,5%"
    );
    assert_eq!(
        NumberCulture::normalize_input("12.5%", CellFormatKind::Currency, ',', '.'),
        "12.5%"
    );
}

#[test]
fn ssf_excel_value_and_text_formatter() {
    let vi = &NumberCulture::VI_VN_PINNED;
    let us = &NumberCulture::EN_US;

    // General
    assert_eq!(
        format_excel_value(0.1 + 0.2, "General", vi, false).text,
        "0,3"
    );
    assert_eq!(format_excel_value(1234.5, "", vi, false).text, "1234,5");
    assert_eq!(
        format_excel_value(1.25e12, "General", vi, false).text,
        "1,25E+12"
    );

    // Number, round-half-away-from-zero (`1.005` -> `1,01`, `2.345` -> `2,35`), and large `1e20` clean zeros.
    assert_eq!(
        format_excel_value(1_234_567.89, "#,##0.00", vi, false).text,
        "1.234.567,89"
    );
    assert_eq!(
        format_excel_value(1_234_567.89, "#,##0.00", us, false).text,
        "1,234,567.89"
    );
    assert_eq!(format_excel_value(1.005, "0.00", vi, false).text, "1,01");
    assert_eq!(format_excel_value(2.345, "0.00", vi, false).text, "2,35");
    assert_eq!(format_excel_value(0.005, "0.00", vi, false).text, "0,01");
    assert_eq!(
        format_excel_value(1e20, "#,##0.00", vi, false).text,
        "100.000.000.000.000.000.000,00"
    );
    assert_eq!(
        format_excel_value(1_500_000.0, "#,##0, \"nghìn ₫\"", vi, false).text,
        "1.500 nghìn ₫"
    );

    // Percent & Currency (`₫`, `[$₫-42a]`, `$`)
    assert_eq!(
        format_excel_value(0.1234, "0.0%", vi, false).text,
        "12,3%"
    );
    assert_eq!(
        format_excel_value(250_000.0, "#,##0 ₫", vi, false).text,
        "250.000 ₫"
    );
    assert_eq!(
        format_excel_value(250_000.0, "#,##0\\ [$₫-42a]", vi, false).text,
        "250.000 ₫"
    );
    assert_eq!(
        format_excel_value(1234.5, "$#,##0.00", us, false).text,
        "$1,234.50"
    );

    // Date & Time (including Lotus `60 -> 29/02/1900` and month vs minute disambiguation!)
    assert_eq!(
        format_excel_value(60.0, "dd/mm/yyyy", vi, false).text,
        "29/02/1900"
    );
    let dt_serial = ymdhms_to_serial(2026, 12, 25, 8, 5, 9, false).unwrap();
    assert_eq!(
        format_excel_value(dt_serial, "yyyy-mm-dd hh:mm:ss", vi, false).text,
        "2026-12-25 08:05:09"
    );
    assert_eq!(
        format_excel_value(dt_serial, "dd/mm/yyyy", vi, false).text,
        "25/12/2026"
    );
    assert_eq!(
        format_excel_value(0.5 + 1.0, "[h]:mm:ss", vi, false).text,
        "36:00:00"
    );
    assert_eq!(
        format_excel_value(-1.0, "dd/mm/yyyy", vi, false).text,
        "########"
    );

    // 4 Sections (`pos;neg;zero;text`) + `[Red]` color + hidden zero section `0;-0;;@`.
    let fmt_4 = "#,##0.00;[Red](#,##0.00);\"-\";[Blue]\"Mã: \"@";
    let pos_res = format_excel_value(1500.0, fmt_4, vi, false);
    assert_eq!(pos_res.text, "1.500,00");
    assert_eq!(pos_res.color_argb, None);

    let neg_res = format_excel_value(-1500.5, fmt_4, vi, false);
    assert_eq!(neg_res.text, "(1.500,50)");
    assert_eq!(neg_res.color_argb, Some(0xFFFF_0000));

    let zero_neg = format_excel_value(-0.0, fmt_4, vi, false);
    assert_eq!(zero_neg.text, "-");
    assert_eq!(zero_neg.color_argb, None);

    let zero_snapped = format_excel_value(excel_snap_sub(0.1 + 0.2, 0.3), fmt_4, vi, false);
    assert_eq!(zero_snapped.text, "-");
    assert_eq!(excel_snap_add(0.1 + 0.2, -0.3), 0.0);

    // Genuine tiny positive value `5.55e-17 > 0` uses positive section `0,00` (matching Excel `1E-17 <> 0`).
    let tiny_pos = format_excel_value(5.55e-17, fmt_4, vi, false);
    assert_eq!(tiny_pos.text, "0,00");

    let hidden_zero = format_excel_value(0.0, "0;-0;;@", vi, false);
    assert_eq!(hidden_zero.text, "");

    let txt_res = format_excel_text("KH01", fmt_4);
    assert_eq!(txt_res.text, "Mã: KH01");
    assert_eq!(txt_res.color_argb, Some(0xFF00_00FF));

    // Built-in `numFmtId` lookup & date detection.
    assert_eq!(builtin_num_fmt_code(4), Some("#,##0.00"));
    assert_eq!(builtin_num_fmt_code(14), Some("dd/mm/yyyy"));
    assert!(is_date_num_fmt(14, None));
    assert!(is_date_num_fmt(165, Some("yyyy-mm-dd hh:mm")));
    assert!(!is_date_num_fmt(165, Some("#,##0.00 ₫")));

    // Additional SSF edge cases: scientific, conditional brackets, `#` vs `?` placeholders, lone minus guard.
    assert_eq!(
        format_excel_value(0.0, "0.00E+00", vi, false).text,
        "0,00E+00"
    );
    assert_eq!(
        format_excel_value(-12_345.0, "0.00E+00", vi, false).text,
        "-1,23E+04"
    );
    assert_eq!(
        format_excel_value(2500.0, "[>=1000]#,##0.0,\"K\";0", vi, false).text,
        "2,5K"
    );
    assert_eq!(
        format_excel_value(450.0, "[>=1000]#,##0.0,\"K\";0", vi, false).text,
        "450"
    );
    // Excel keeps the decimal separator: `TEXT(12,"#.#")` is `12.` (TEXT.xlsx, cell I3).
    assert_eq!(format_excel_value(5.0, "0.##", vi, false).text, "5,");
    assert_eq!(format_excel_value(5.2, "0.??", vi, false).text, "5,2 ");
    assert_eq!(format_excel_value(-0.1, "#", vi, false).text, "");
}

#[test]
fn ssf_subseconds_conditionals_infix_fractions_weekdays_and_engineering() {
    let vi = &NumberCulture::VI_VN_PINNED;
    let us = &NumberCulture::EN_US;

    // [N3] Sub-second rounding BEFORE splitting d/h/m/s/subsec (`1.6s`, `59.9996s`, built-in 47 `mm:ss.0`, midnight rollover).
    let s_1_6 = 1.6 / 86_400.0;
    assert_eq!(
        format_excel_value(s_1_6, "hh:mm:ss.000", vi, false).text,
        "00:00:01,600"
    );
    assert_eq!(
        format_excel_value(s_1_6, "hh:mm:ss.000", us, false).text,
        "00:00:01.600"
    );
    let fmt_47 = builtin_num_fmt_code(47).unwrap();
    assert_eq!(format_excel_value(s_1_6, fmt_47, vi, false).text, "00:01,6");
    assert_eq!(
        format_excel_value(59.9996 / 86_400.0, "hh:mm:ss.000", vi, false).text,
        "00:01:00,000"
    );
    assert_eq!(
        format_excel_value(59.94 / 86_400.0, fmt_47, vi, false).text,
        "00:59,9"
    );
    assert_eq!(
        format_excel_value(59.96 / 86_400.0, fmt_47, vi, false).text,
        "01:00,0"
    );
    assert_eq!(
        format_excel_value(1.6 / 86_400.0, "[s].00", vi, false).text,
        "1,60"
    );
    // Midnight subsecond rollover on Lotus leap day `60` -> `1900-03-01 00:00:00,000`.
    assert_eq!(
        format_excel_value(
            60.0 + 86_399.999_6 / 86_400.0,
            "yyyy-mm-dd hh:mm:ss.000",
            vi,
            false
        )
        .text,
        "1900-03-01 00:00:00,000"
    );

    // [V2] Conditional sections: negative sign handling & General fallback.
    let neg_cond = format_excel_value(-500.0, "[<0][Red](#,##0);#,##0", vi, false);
    assert_eq!(neg_cond.text, "(500)");
    assert_eq!(neg_cond.color_argb, Some(0xFFFF_0000));
    assert_eq!(
        format_excel_value(500.0, "[<0][Red](#,##0);#,##0", vi, false).text,
        "500"
    );
    assert_eq!(
        format_excel_value(-450.0, "[>=1000]#,##0.0,\"K\";0", vi, false).text,
        "-450"
    );
    assert_eq!(
        format_excel_value(450.0, "[>=1000]#,##0,\"K\"", vi, false).text,
        "450"
    );
    assert_eq!(
        format_excel_value(-450.5, "[>=1000]#,##0,\"K\"", vi, false).text,
        "-450,5"
    );
    assert_eq!(
        format_excel_value(450.0, "[>=1000]#,##0,\"K\";[<0](#,##0)", vi, false).text,
        "450"
    );
    assert_eq!(
        format_excel_value(-500.0, "[>=0]#,##0;(#,##0)", vi, false).text,
        "(500)"
    );

    // [V3] Infix literals between placeholders & built-in fractions 12 (`# ?/?`) and 13 (`# ??/??`).
    assert_eq!(
        format_excel_value(123_456_789.0, "000-000-0000", vi, false).text,
        "012-345-6789"
    );
    assert_eq!(
        format_excel_value(1_234_567_890.0, "(000) 000-0000", vi, false).text,
        "(123) 456-7890"
    );
    assert_eq!(
        format_excel_value(991_234_567_890.0, "000-000-0000", vi, false).text,
        "99123-456-7890"
    );
    // Non-fraction slash suffix must stay intact (`#,##0" / tháng"` or `#,##0 /ngày`).
    assert_eq!(
        format_excel_value(25_000.0, "#,##0 /ngày", vi, false).text,
        "25.000 /ngày"
    );

    // The blanks and the last convergent as Excel shows them in Apache POI's 54686_fraction_formats.xls.
    let fmt_12 = builtin_num_fmt_code(12).unwrap(); // `# ?/?`
    let fmt_13 = builtin_num_fmt_code(13).unwrap(); // `# ??/??`
    assert_eq!(format_excel_value(1.5, fmt_12, vi, false).text, "1 1/2");
    assert_eq!(format_excel_value(1.5, fmt_13, vi, false).text, "1  1/2 ");
    assert_eq!(format_excel_value(-1.5, fmt_12, vi, false).text, "-1 1/2");
    assert_eq!(format_excel_value(0.5, fmt_12, vi, false).text, " 1/2");
    assert_eq!(format_excel_value(2.0, fmt_12, vi, false).text, "2    ");
    assert_eq!(format_excel_value(0.0, fmt_12, vi, false).text, "0    ");
    assert_eq!(
        format_excel_value(std::f64::consts::PI, fmt_12, vi, false).text,
        "3 1/7"
    );
    assert_eq!(
        format_excel_value(std::f64::consts::PI, fmt_13, vi, false).text,
        "3  1/7 "
    );
    assert_eq!(format_excel_value(1.5, "?/?", vi, false).text, "3/2");
    assert_eq!(format_excel_value(1.5, "# ?/4", vi, false).text, "1 2/4");
    assert_eq!(
        format_excel_value(1e20, fmt_12, vi, false).text,
        "100000000000000000000    "
    );

    // [L4] `@` excluded from datetime detection, `ddd`/`dddd` weekdays (1900 & 1904), and engineering `##0.0E+0` (id 48).
    assert!(!is_date_num_fmt(165, Some("d@")));
    assert!(!is_date_num_fmt(165, Some("[Blue]m-@")));
    assert_eq!(format_excel_text("123", "d@").text, "d123");
    // A format with only a text section leaves a number in `General`, as LibreOffice shows it too.
    assert_eq!(format_excel_value(45.0, "d@", vi, false).text, "45");
    assert_eq!(format_excel_text("abc", "0;-0;@!").text, "abc!");
    assert_eq!(format_excel_value(-5.0, "0;-0;@!", vi, false).text, "-5");

    // 2026-12-25 is Friday in both 1900 and 1904 date systems.
    let s1900_fri = ymd_to_serial(2026, 12, 25, false).unwrap();
    let s1904_fri = ymd_to_serial(2026, 12, 25, true).unwrap();
    assert_eq!(
        format_excel_value(s1900_fri, "ddd, dd/mm/yyyy", vi, false).text,
        "Fri, 25/12/2026"
    );
    assert_eq!(
        format_excel_value(s1900_fri, "dddd", vi, false).text,
        "Friday"
    );
    assert_eq!(
        format_excel_value(s1904_fri, "dddd, yyyy-mm-dd", vi, true).text,
        "Friday, 2026-12-25"
    );
    // Excel 1900 Lotus weekday compatibility (`1 -> Sunday`, `60 -> Wednesday`, `61 -> Thursday`).
    assert_eq!(format_excel_value(1.0, "dddd", vi, false).text, "Sunday");
    assert_eq!(
        format_excel_value(60.0, "dddd", vi, false).text,
        "Wednesday"
    );
    assert_eq!(
        format_excel_value(61.0, "dddd", vi, false).text,
        "Thursday"
    );

    // Built-in 48 `##0.0E+0`: exponent locked to multiples of 3, including rounding carry across 10^3!
    let fmt_48 = builtin_num_fmt_code(48).unwrap();
    assert_eq!(format_excel_value(0.0, fmt_48, vi, false).text, "000,0E+0");
    assert_eq!(
        format_excel_value(12_345.0, fmt_48, vi, false).text,
        "12,3E+3"
    );
    assert_eq!(
        format_excel_value(-12_345.0, fmt_48, vi, false).text,
        "-12,3E+3"
    );
    assert_eq!(
        format_excel_value(1_234_567.0, fmt_48, vi, false).text,
        "1,2E+6"
    );
    assert_eq!(
        format_excel_value(0.01234, fmt_48, vi, false).text,
        "12,3E-3"
    );
    assert_eq!(
        format_excel_value(999.96, fmt_48, vi, false).text,
        "1,0E+3"
    );
}

#[test]
fn ssf_r2_1_quoted_and_escaped_slash_and_fraction_denominator() {
    let vi = &NumberCulture::VI_VN_PINNED;

    // Quoted or escaped `/` must NEVER trigger fraction formatting.
    assert_eq!(format_excel_value(7.0, "0\"/10\"", vi, false).text, "7/10");
    assert_eq!(
        format_excel_value(85.0, "0\"/100\"", vi, false).text,
        "85/100"
    );
    assert_eq!(
        format_excel_value(85.0, "0\\/1\\0\\0", vi, false).text,
        "85/100"
    );
    assert_eq!(
        format_excel_value(85.0, "0\\/12", vi, false).text,
        "85/12"
    );
    // ECMA-376: `\` escapes ONLY the single following `/`, so trailing `00` stay digit placeholders (`0` + `/1` + `00`),
    // never a fixed-denominator fraction `"8500/100"`.
    assert_eq!(
        format_excel_value(85.0, "0\\/100", vi, false).text,
        "0/185"
    );
    assert_eq!(
        format_excel_value(5.0, "#,##0 \"/ 12 tháng\"", vi, false).text,
        "5 / 12 tháng"
    );
    assert_eq!(
        format_excel_value(5.5, "#,##0 \"/ 12 tháng\"", vi, false).text,
        "6 / 12 tháng"
    );
    assert_eq!(
        format_excel_value(1226.0, "00\"/\"00", vi, false).text,
        "12/26"
    );
    assert_eq!(
        format_excel_value(1226.0, "00\\/00", vi, false).text,
        "12/26"
    );

    // Quoted or escaped digits after a real fraction denominator must NOT merge into the denominator.
    assert_eq!(
        format_excel_value(3.5, "# ?/4\"1\"", vi, false).text,
        "3 2/41"
    );
    assert_eq!(
        format_excel_value(3.5, "# ?/4\\1", vi, false).text,
        "3 2/41"
    );
    assert_eq!(
        format_excel_value(3.5, "# ?/4\"0\"", vi, false).text,
        "3 2/40"
    );
    assert_eq!(
        format_excel_value(7.0, "0/\"10\"", vi, false).text,
        "7/10"
    );
    assert_eq!(
        format_excel_value(7.0, "0/\\1\\0", vi, false).text,
        "7/10"
    );
    assert_eq!(
        format_excel_value(1.5, "# ?/105\" cm\"", vi, false).text,
        "1 53/105 cm"
    );
    assert_eq!(
        format_excel_value(1.5, "# ?/105 cm", vi, false).text,
        "1 53/105 cm"
    );
    assert_eq!(
        format_excel_value(3.5, "# ?/4 \"/ unit\"", vi, false).text,
        "3 2/4 / unit"
    );

    // Genuine fractions remain 100% intact.
    assert_eq!(format_excel_value(1.5, "# ?/?", vi, false).text, "1 1/2");
    assert_eq!(
        format_excel_value(std::f64::consts::PI, "# ??/??", vi, false).text,
        "3  1/7 "
    );
    assert_eq!(format_excel_value(1.5, "# ?/4", vi, false).text, "1 2/4");
    assert_eq!(
        format_excel_value(1.5, "# ? / ?", vi, false).text,
        "1 1 / 2"
    );
    assert_eq!(
        format_excel_value(1.5, "# ? / 4", vi, false).text,
        "1 2 / 4"
    );
    assert_eq!(
        format_excel_value(0.25, "# ?/100", vi, false).text,
        " 25/100"
    );
    assert_eq!(format_excel_value(0.7, "0/10", vi, false).text, "7/10");

    // Text and date formats still render unquoted `/` properly.
    assert_eq!(format_excel_text("AB", "@/CD").text, "AB/CD");
    assert_eq!(
        format_excel_value(60.0, "dd/mm/yyyy", vi, false).text,
        "29/02/1900"
    );
}

#[test]
fn ssf_r2_2_zero_placeholder_excluded_from_datetime() {
    let vi = &NumberCulture::VI_VN_PINNED;
    let us = &NumberCulture::EN_US;

    // Numeric `0` formats with unit words containing `y/m/d/h/s` MUST NOT be treated as DateTime.
    for code in [
        "0.00 VND",
        "0 VND",
        "0.00 USD",
        "0 /ngày",
        "0 tháng",
        "0 năm",
        "HĐ0000",
        "S000",
        "0.00 s",
        "0 a/p",
        "ss.00 0",
    ] {
        assert!(
            !is_date_num_fmt(165, Some(code)),
            "{code:?} must NOT be detected as datetime"
        );
    }

    assert_eq!(
        format_excel_value(25_000.0, "0.00 VND", vi, false).text,
        "25000,00 VND"
    );
    assert_eq!(
        format_excel_value(5_000_000.0, "0 VND", vi, false).text,
        "5000000 VND"
    );
    assert_eq!(
        format_excel_value(100.0, "0.00 USD", us, false).text,
        "100.00 USD"
    );
    assert_eq!(
        format_excel_value(25_000.0, "0 /ngày", vi, false).text,
        "25000 /ngày"
    );
    assert_eq!(
        format_excel_value(12.0, "0 tháng", vi, false).text,
        "12 tháng"
    );
    assert_eq!(
        format_excel_value(3.0, "0 năm", vi, false).text,
        "3 năm"
    );
    assert_eq!(
        format_excel_value(35.0, "HĐ0000", vi, false).text,
        "HĐ0035"
    );
    assert_eq!(format_excel_value(35.0, "S000", vi, false).text, "S035");
    assert_eq!(
        format_excel_value(1.5, "0.00 s", vi, false).text,
        "1,50 s"
    );
    assert_eq!(format_excel_value(5.0, "0 a/p", vi, false).text, "5 a/p");

    let neg_vnd = format_excel_value(-25_000.0, "0.00 VND;[Red](0.00 VND);\"-\"", vi, false);
    assert_eq!(neg_vnd.text, "(25000,00 VND)");
    assert_eq!(neg_vnd.color_argb, Some(0xFFFF_0000));

    // Genuine sub-second datetime formats MUST still be detected & formatted 100%.
    for code in [
        "hh:mm:ss.000",
        "mm:ss.0",
        "[s].00",
        "ss.00",
        "yyyy-mm-dd hh:mm:ss.000",
        "dd/mm/yyyy \"0\"",
    ] {
        assert!(
            is_date_num_fmt(165, Some(code)),
            "{code:?} MUST be detected as datetime"
        );
    }
    assert_eq!(
        format_excel_value(1.6 / 86_400.0, "hh:mm:ss.000", vi, false).text,
        "00:00:01,600"
    );
    assert_eq!(
        format_excel_value(1.6 / 86_400.0, "mm:ss.0", vi, false).text,
        "00:01,6"
    );
    assert_eq!(
        format_excel_value(1.6 / 86_400.0, "[s].00", vi, false).text,
        "1,60"
    );
    assert_eq!(
        format_excel_value(60.0, "dd/mm/yyyy \"0\"", vi, false).text,
        "29/02/1900 0"
    );
}

#[test]
fn zh_cn_locale_profile_dates_lcid_and_utf8_safety() {
    // Default locale remains `vi-VN`.
    assert_eq!(LocaleId::default(), LocaleId::ViVn);
    assert_eq!(LocaleId::ViVn.tag(), "vi-VN");
    assert_eq!(LocaleId::EnUs.tag(), "en-US");
    assert_eq!(LocaleId::ZhCn.tag(), "zh-CN");

    assert_eq!(LocaleId::from_locale_tag("zh-CN"), Some(LocaleId::ZhCn));
    assert_eq!(LocaleId::from_locale_tag("zh-Hans"), Some(LocaleId::ZhCn));
    assert_eq!(LocaleId::from_locale_tag("zh"), Some(LocaleId::ZhCn));
    assert_eq!(LocaleId::from_locale_tag("vi-VN"), Some(LocaleId::ViVn));
    assert_eq!(LocaleId::from_locale_tag("en-US"), Some(LocaleId::EnUs));
    assert_eq!(LocaleId::from_locale_tag("中文"), None);
    assert_eq!(LocaleId::from_locale_tag_lossy("zh-CN"), LocaleId::ZhCn);
    assert_eq!(LocaleId::from_locale_tag_lossy(""), LocaleId::ViVn);

    let zh = &NumberCulture::ZH_CN;
    assert_eq!(NumberCulture::from_locale_id("zh-CN"), *zh);
    assert_eq!(zh.decimal_sep, '.');
    assert_eq!(zh.group_sep, ',');
    assert_eq!(zh.list_sep, ',');
    assert_eq!(zh.locale, LocaleId::ZhCn);
    assert_eq!(LocaleId::ZhCn.currency_symbol(), "¥");
    assert_eq!(LocaleId::ZhCn.short_date_format(), "yyyy/m/d");
    assert_eq!(LocaleId::ZhCn.lcid(), 0x0804);
    assert_eq!(LocaleId::from_lcid(0x0804), Some(LocaleId::ZhCn));

    // Locale-aware built-in short dates & CJK built-in numFmtIds.
    assert_eq!(
        builtin_num_fmt_code_for_locale(14, LocaleId::ViVn),
        Some("dd/mm/yyyy")
    );
    assert_eq!(
        builtin_num_fmt_code_for_locale(14, LocaleId::EnUs),
        Some("m/d/yyyy")
    );
    assert_eq!(
        builtin_num_fmt_code_for_locale(14, LocaleId::ZhCn),
        Some("yyyy/m/d")
    );
    assert_eq!(
        builtin_num_fmt_code_for_locale(22, LocaleId::ZhCn),
        Some("yyyy/m/d h:mm")
    );
    assert_eq!(
        builtin_num_fmt_code(31),
        Some("yyyy\"年\"m\"月\"d\"日\"")
    );

    // 2026-12-25 14:05:09 is Friday.
    let dt = ymdhms_to_serial(2026, 12, 25, 14, 5, 9, false).unwrap();
    let may3 = ymdhms_to_serial(2026, 5, 3, 8, 5, 0, false).unwrap();

    // Quoted & unquoted Chinese date strings + `[$-804]` LCID works EVEN under `vi-VN` host culture!
    let vi = &NumberCulture::VI_VN_PINNED;
    assert_eq!(
        format_excel_value(dt, "yyyy\"年\"m\"月\"d\"日\"", vi, false).text,
        "2026年12月25日"
    );
    assert_eq!(
        format_excel_value(may3, "yyyy年m月d日", vi, false).text,
        "2026年5月3日"
    );
    assert_eq!(
        format_excel_value(may3, "[$-804]yyyy\"年\"m\"月\"d\"日\"", vi, false).text,
        "2026年5月3日"
    );
    assert_eq!(
        format_excel_value(may3, "[$-804]yyyy/m/d", vi, false).text,
        "2026/5/3"
    );
    assert_eq!(
        format_excel_value(dt, "[$-804]dddd", vi, false).text,
        "星期五"
    );
    assert_eq!(
        format_excel_value(dt, "[$-0804]ddd", vi, false).text,
        "周五"
    );
    assert_eq!(
        format_excel_value(dt, "[$-20804]aaaa", vi, false).text,
        "星期五"
    );
    assert_eq!(
        format_excel_value(dt, "[$-804]aaa", vi, false).text,
        "周五"
    );
    assert_eq!(
        format_excel_value(dt, "[$-804]mmm", vi, false).text,
        "12月"
    );
    assert_eq!(
        format_excel_value(dt, "[$-804]mmmm", vi, false).text,
        "十二月"
    );
    assert_eq!(
        format_excel_value(dt, "[$-804]h:mm AM/PM", vi, false).text,
        "2:05 下午"
    );
    assert_eq!(
        format_excel_value(may3, "[$-804]h:mm AM/PM", vi, false).text,
        "8:05 上午"
    );
    assert_eq!(
        format_excel_value(1234.5, "[$¥-804]#,##0.00", zh, false).text,
        "¥1,234.50"
    );
    // Formatting with `LocaleId::ZhCn` without explicit `[$-804]` uses Chinese month/weekday names.
    assert_eq!(
        format_excel_value_for_locale(dt, "yyyy\"年\"m\"月\"d\"日\" dddd", LocaleId::ZhCn, false)
            .text,
        "2026年12月25日 星期五"
    );
    assert_eq!(
        format_excel_value_for_locale(may3, "mmmm", LocaleId::ZhCn, false).text,
        "五月"
    );
    // Chinese date input parsing.
    assert_eq!(parse_date_input("2026年12月25日", false), Some(46_381.0));
    assert_eq!(
        parse_date_input("2026年12月25日 12:00:00", false),
        Some(46_381.5)
    );

    // Adversarial UTF-8 safety in `ssf.rs` (`parse_named_color` byte-slice regression around byte 5!).
    // Each of these brackets has byte length > 5 with a multi-byte char crossing byte index 5;
    // the old `t[..5].eq_ignore_ascii_case("Color")` panicked here!
    for fmt in [
        "[中文]0.00",
        "[中文颜色]#,##0",
        "[ĐỏĐậm]0",
        "[📊🚀]#,##0.00",
        "[a中文]0",
        "[ab中文]0",
        "[abc中文]0",
        "[abcd中文]0",
        "[Color3]#,##0",
        "[Color中文]0",
        "\\年[>=10]#,##0;0",
        "\"Đơn hàng 标签\" #,##0",
    ] {
        let out = format_excel_value(42.5, fmt, zh, false);
        assert!(
            !out.text.is_empty(),
            "format {fmt:?} must format cleanly without UTF-8 panic"
        );
    }
    assert_eq!(
        format_excel_value(12.0, "[Color3]0", zh, false).color_argb,
        Some(0xFFFF_0000)
    );
}

#[test]
fn indexed_colors_1_through_56_and_negative_1904_dates() {
    let en = NumberCulture::EN_US;

    // Every [Color1]..[Color56] resolves to ECMA-376 STANDARD_INDEXED_COLORS[7 + idx].
    for idx in 1u8..=56 {
        let fmt = format!("[Color{idx}]0");
        let out = format_excel_value(42.0, &fmt, &en, false);
        assert_eq!(out.text, "42");
        assert_eq!(
            out.color_argb,
            Some(rspreadsheet_locale::STANDARD_INDEXED_COLORS[7 + usize::from(idx)]),
            "mismatch for [Color{idx}]"
        );
    }
    assert_eq!(
        format_excel_value(42.0, "[Color11]0", &en, false).color_argb,
        Some(0xFF00_0080)
    );
    assert_eq!(
        format_excel_value(42.0, "[Color44]0", &en, false).color_argb,
        Some(0xFFFF_CC00)
    );
    assert_eq!(
        format_excel_value(42.0, "[Color56]0", &en, false).color_argb,
        Some(0xFF33_3333)
    );
    assert_eq!(
        format_excel_value(42.0, "[Color0]0", &en, false).color_argb,
        None
    );
    assert_eq!(
        format_excel_value(42.0, "[Color57]0", &en, false).color_argb,
        None
    );

    // Negative dates and times under the 1904 date system format with leading minus; 1900 yields `########`.
    assert_eq!(format_excel_value(-0.25, "h:mm", &en, true).text, "-6:00");
    assert_eq!(
        format_excel_value(-2.0, "m/d/yyyy", &en, true).text,
        "-1/3/1904"
    );
    assert_eq!(
        format_excel_value(-1.25, "[h]:mm", &en, true).text,
        "-30:00"
    );
    let two_sec = format_excel_value(-0.25, "h:mm;[Red](h:mm)", &en, true);
    assert_eq!(two_sec.text, "(6:00)");
    assert_eq!(two_sec.color_argb, Some(0xFFFF_0000));
    assert_eq!(
        format_excel_value(-3_000_000.0, "m/d/yyyy", &en, true).text,
        "########"
    );

    assert_eq!(
        format_excel_value(-0.25, "h:mm", &en, false).text,
        "########"
    );
    assert_eq!(
        format_excel_value(-2.0, "m/d/yyyy", &en, false).text,
        "########"
    );
}

#[test]
fn formula_date_text_follows_the_locale_and_excel_rules() {
    let day = |y, m, d| ymd_to_serial(y, m, d, false);
    let parse = |text: &str, locale| parse_date_text(text, locale, false, Some(2026));

    // All-number dates: the order depends on the locale unless a four-digit year leads.
    assert_eq!(parse("3/4/2026", LocaleId::EnUs), day(2026, 3, 4));
    assert_eq!(parse("3/4/2026", LocaleId::ViVn), day(2026, 4, 3));
    assert_eq!(parse("26/3/4", LocaleId::ZhCn), day(2026, 3, 4));
    for locale in [LocaleId::EnUs, LocaleId::ViVn, LocaleId::ZhCn] {
        assert_eq!(parse("2026-3-4", locale), day(2026, 3, 4));
        assert_eq!(parse("2026 - 03 - 04", locale), day(2026, 3, 4));
        assert_eq!(parse("4-Mar-2026", locale), day(2026, 3, 4));
        assert_eq!(parse("Mar 4, 2026", locale), day(2026, 3, 4));
        assert_eq!(parse("March 2026", locale), day(2026, 3, 1));
        assert_eq!(parse("4-MAR", locale), day(2026, 3, 4));
        assert_eq!(parse("2026-03-04 4:35 PM", locale), day(2026, 3, 4).map(|d| d + 995.0 / 1440.0));
        assert_eq!(parse("2026-03-04 25:00", locale), day(2026, 3, 5).map(|d| d + 1.0 / 24.0));
        for text in [
            "", "8", "10.0", "abc", "2026.01.01", "2026-01-01x", "-2026-01-01", "2026-13-01",
            "2026-02-29", "June 22 2000", "2000 June 22", "1/2-2026", "1/1/10000", "1/1/026",
            "May June", "1/2/", "ngày 4/3/2026",
        ] {
            assert_eq!(parse(text, locale), None, "{text:?}");
        }
    }
    assert_eq!(parse("22/6/2000", LocaleId::EnUs), None);
    assert_eq!(parse("6/22/2000", LocaleId::ViVn), None);

    // Two-digit years split at 30; without a clock a date needs its year.
    assert_eq!(parse("1/1/29", LocaleId::EnUs), day(2029, 1, 1));
    assert_eq!(parse("1/1/30", LocaleId::EnUs), day(1930, 1, 1));
    assert_eq!(parse_date_text("4-Mar", LocaleId::EnUs, false, None), None);
    assert_eq!(parse_date_text("1/2", LocaleId::EnUs, false, None), None);
}

#[test]
fn formula_time_text_follows_excel_rules() {
    let minutes = |text: &str| parse_time_text(text).map(|t| (t * 1440.0).round());
    assert_eq!(minutes("4:35"), Some(275.0));
    assert_eq!(minutes(" 4 : 35 PM "), Some(995.0));
    assert_eq!(minutes("4 pm"), Some(960.0));
    assert_eq!(minutes("12 AM"), Some(0.0));
    assert_eq!(minutes("12:00 pm"), Some(720.0));
    assert_eq!(minutes("23:59:60"), Some(1440.0));
    for text in ["8", "1600", "4.35", ":35", "4::35", "13:00 PM", "4:35 A.M.", "0:0:86400", "-4:35", "pm", "4:35:1e1"] {
        assert_eq!(parse_time_text(text), None, "{text:?}");
    }
}
