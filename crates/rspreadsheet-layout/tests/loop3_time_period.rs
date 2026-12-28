//! RED-FIRST regression tests for Loop 3 `L3-4`: `ConditionalFormatKind::TimePeriod`
//! evaluated natively in `rspreadsheet-layout` without linking `rspreadsheet-calc`.

#![forbid(unsafe_code)]

use rspreadsheet_layout::{
    CellLookProvider, RuleCache, RuleContext, RuleFormulas, RuleValue,
    SheetConditionalLookEvaluator,
};
use rspreadsheet_locale::ymd_to_serial;
use rspreadsheet_model::{
    CellError, CellValue, ConditionalFormatKind, ConditionalFormatRule, DxfStyle, RuleId, SheetId,
    StableRange, TimePeriod, Workbook,
};

struct NoCalcRuleFormulas;

impl RuleFormulas for NoCalcRuleFormulas {
    fn evaluate(
        &self,
        _sheet: SheetId,
        _formula: &str,
        _base: (u32, u32),
        _at: (u32, u32),
    ) -> RuleValue {
        RuleValue::Invalid
    }
}

fn utc_ymdhms_ms(year: i32, month: u32, day: u32, hour: u32, min: u32, sec: u32) -> f64 {
    let serial = ymd_to_serial(year, month, day, false).unwrap() as i64;
    let unix_days = serial - 25_569;
    let total_secs = unix_days * 86_400 + i64::from(hour * 3600 + min * 60 + sec);
    (total_secs as f64) * 1000.0
}

#[test]
fn l3_4_time_period_evaluates_without_formula_engine_across_timezones() {
    let mut wb = Workbook::new();
    let sheet = &mut wb.sheets[0];
    let _ = sheet.ensure_grid_size(10, 4);
    let dates = [
        (0u32, ymd_to_serial(2026, 12, 27, false).unwrap()),
        (1u32, ymd_to_serial(2026, 12, 28, false).unwrap() + 0.75),
        (2u32, ymd_to_serial(2026, 12, 29, false).unwrap()),
    ];
    for (r, ser) in dates {
        let (rid, cid) = sheet.ensure_cell_ids(r, 0).unwrap();
        sheet.set_value(rid, cid, CellValue::Number(ser));
    }
    // Non-numeric / empty / negative cells in range must never highlight:
    let (r3, c0) = sheet.ensure_cell_ids(3, 0).unwrap();
    let text_id = wb.strings.intern("2026-12-28");
    wb.sheets[0].set_value(r3, c0, CellValue::Text(text_id));
    let (r4, _) = wb.sheets[0].ensure_cell_ids(4, 0).unwrap();
    wb.sheets[0].set_value(r4, c0, CellValue::Bool(true));
    let (r5, _) = wb.sheets[0].ensure_cell_ids(5, 0).unwrap();
    wb.sheets[0].set_value(r5, c0, CellValue::Error(CellError::Value));
    let (r6, _) = wb.sheets[0].ensure_cell_ids(6, 0).unwrap();
    wb.sheets[0].set_value(r6, c0, CellValue::Number(-5.0));

    let (r0, _) = wb.sheets[0].cell_ids_at(0, 0).unwrap();
    let (r7, _) = wb.sheets[0].cell_ids_at(7, 0).unwrap();
    wb.sheets[0]
        .conditional_formats
        .push(ConditionalFormatRule {
            id: RuleId(1),
            ranges: vec![StableRange::new(r0, c0, r7, c0)],
            priority: 1,
            stop_if_true: false,
            kind: ConditionalFormatKind::TimePeriod {
                period: TimePeriod::Today,
                style: DxfStyle {
                    bg_argb: Some(0xFFFF_CC00),
                    ..Default::default()
                },
            },
        });

    let cache = RuleCache::default();
    let no_calc = NoCalcRuleFormulas;
    let check_matches = |clock_ms: f64, tz: i32| -> Vec<u32> {
        cache.invalidate_volatile();
        let ctx = RuleContext {
            formulas: &no_calc,
            cache: &cache,
            clock_unix_ms: Some(clock_ms),
            tz_offset_minutes: tz,
        };
        let eval = SheetConditionalLookEvaluator::new(&wb, &wb.sheets[0], Some(ctx));
        (0..=7)
            .filter(|&r| {
                eval.try_get_look(r, 0)
                    .is_some_and(|look| look.back_argb == 0xFFFF_CC00)
            })
            .collect()
    };

    // 2026-12-27T22:00:00Z:
    let t_dec27_22z = utc_ymdhms_ms(2026, 12, 27, 22, 0, 0);
    // Asia/Ho_Chi_Minh (+420) -> 2026-12-28 05:00 local -> row 1
    assert_eq!(check_matches(t_dec27_22z, 420), vec![1]);
    // Asia/Shanghai (+480) -> 2026-12-28 06:00 local -> row 1
    assert_eq!(check_matches(t_dec27_22z, 480), vec![1]);
    // UTC (0) -> 2026-12-27 22:00 -> row 0
    assert_eq!(check_matches(t_dec27_22z, 0), vec![0]);

    // 2026-12-29T02:00:00Z:
    let t_dec29_02z = utc_ymdhms_ms(2026, 12, 29, 2, 0, 0);
    // America/New_York EST (-300) -> 2026-12-28 21:00 local -> row 1
    assert_eq!(check_matches(t_dec29_02z, -300), vec![1]);
    // UTC (0) -> 2026-12-29 02:00 -> row 2
    assert_eq!(check_matches(t_dec29_02z, 0), vec![2]);
}

#[test]
fn l3_4_all_ten_time_periods_match_excel_1900_and_1904_calendars() {
    // Anchor local "today" at Wednesday 2027-01-06 12:00 UTC (tz = 0):
    //   2027-01-06 is Wednesday (Sunday of ThisWeek = 2027-01-03 .. Saturday = 2027-01-09):
    //   - Yesterday:  2027-01-05
    //   - Today:      2027-01-06
    //   - Tomorrow:   2027-01-07
    //   - Last7Days:  2026-12-31 ..= 2027-01-06
    //   - LastWeek:   2026-12-27 ..= 2027-01-02
    //   - ThisWeek:   2027-01-03 ..= 2027-01-09
    //   - NextWeek:   2027-01-10 ..= 2027-01-16
    //   - LastMonth:  2026-12-01 ..= 2026-12-31 (year rollover Jan -> Dec!)
    //   - ThisMonth:  2027-01-01 ..= 2027-01-31
    //   - NextMonth:  2027-02-01 ..= 2027-02-28
    let probe_dates: &[(i32, u32, u32)] = &[
        (2026, 11, 30), // 0: Nov 30
        (2026, 12, 1),  // 1: Dec 1 (start of LastMonth)
        (2026, 12, 26), // 2: Sat before LastWeek
        (2026, 12, 27), // 3: Sun start of LastWeek
        (2026, 12, 30), // 4: day before Last7Days
        (2026, 12, 31), // 5: start of Last7Days & end of LastMonth
        (2027, 1, 1),   // 6: start of ThisMonth
        (2027, 1, 2),   // 7: Sat end of LastWeek
        (2027, 1, 3),   // 8: Sun start of ThisWeek
        (2027, 1, 5),   // 9: Yesterday
        (2027, 1, 6),   // 10: Today
        (2027, 1, 7),   // 11: Tomorrow
        (2027, 1, 9),   // 12: Sat end of ThisWeek
        (2027, 1, 10),  // 13: Sun start of NextWeek
        (2027, 1, 16),  // 14: Sat end of NextWeek
        (2027, 1, 17),  // 15: Sun after NextWeek
        (2027, 1, 31),  // 16: end of ThisMonth
        (2027, 2, 1),   // 17: start of NextMonth
        (2027, 2, 28),  // 18: end of NextMonth
        (2027, 3, 1),   // 19: Mar 1
    ];

    let clock_ms = utc_ymdhms_ms(2027, 1, 6, 12, 0, 0);
    let expected: &[(TimePeriod, &[u32])] = &[
        (TimePeriod::Yesterday, &[9]),
        (TimePeriod::Today, &[10]),
        (TimePeriod::Tomorrow, &[11]),
        (TimePeriod::Last7Days, &[5, 6, 7, 8, 9, 10]),
        (TimePeriod::LastWeek, &[3, 4, 5, 6, 7]),
        (TimePeriod::ThisWeek, &[8, 9, 10, 11, 12]),
        (TimePeriod::NextWeek, &[13, 14]),
        (TimePeriod::LastMonth, &[1, 2, 3, 4, 5]),
        (
            TimePeriod::ThisMonth,
            &[6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16],
        ),
        (TimePeriod::NextMonth, &[17, 18]),
    ];

    for date1904 in [false, true] {
        for &(period, exp_rows) in expected {
            let mut wb = Workbook::new();
            wb.date_system_1904 = date1904;
            let sheet = &mut wb.sheets[0];
            let _ = sheet.ensure_grid_size(25, 2);
            for (idx, &(y, m, d)) in probe_dates.iter().enumerate() {
                let ser = ymd_to_serial(y, m, d, date1904).unwrap();
                let (rid, cid) = sheet.ensure_cell_ids(idx as u32, 0).unwrap();
                sheet.set_value(rid, cid, CellValue::Number(ser));
            }
            let (r_first, c0) = sheet.cell_ids_at(0, 0).unwrap();
            let (r_last, _) = sheet
                .cell_ids_at((probe_dates.len() - 1) as u32, 0)
                .unwrap();
            sheet.conditional_formats.push(ConditionalFormatRule {
                id: RuleId(1),
                ranges: vec![StableRange::new(r_first, c0, r_last, c0)],
                priority: 1,
                stop_if_true: false,
                kind: ConditionalFormatKind::TimePeriod {
                    period,
                    style: DxfStyle {
                        bg_argb: Some(0xFF33_CC66),
                        ..Default::default()
                    },
                },
            });

            let cache = RuleCache::default();
            let no_calc = NoCalcRuleFormulas;
            let ctx = RuleContext {
                formulas: &no_calc,
                cache: &cache,
                clock_unix_ms: Some(clock_ms),
                tz_offset_minutes: 0,
            };
            let eval = SheetConditionalLookEvaluator::new(&wb, &wb.sheets[0], Some(ctx));
            let matched: Vec<u32> = (0..probe_dates.len() as u32)
                .filter(|&r| {
                    eval.try_get_look(r, 0)
                        .is_some_and(|look| look.back_argb == 0xFF33_CC66)
                })
                .collect();
            assert_eq!(
                matched, exp_rows,
                "TimePeriod::{period:?} mismatch for date1904={date1904}"
            );
        }
    }
}
