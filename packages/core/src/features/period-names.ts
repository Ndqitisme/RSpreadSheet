/** Names of the periods that dates are compared with. Licensed under MIT OR Apache-2.0. */

import type { Localized } from './feature.js';

/** Periods that both conditional formats and filters know. */
export const NEAR_PERIODS = [
  ['yesterday', { vi: 'Hôm qua', en: 'Yesterday', zh: '昨天' }],
  ['today', { vi: 'Hôm nay', en: 'Today', zh: '今天' }],
  ['tomorrow', { vi: 'Ngày mai', en: 'Tomorrow', zh: '明天' }],
  ['lastWeek', { vi: 'Tuần trước', en: 'Last week', zh: '上周' }],
  ['thisWeek', { vi: 'Tuần này', en: 'This week', zh: '本周' }],
  ['nextWeek', { vi: 'Tuần sau', en: 'Next week', zh: '下周' }],
  ['lastMonth', { vi: 'Tháng trước', en: 'Last month', zh: '上月' }],
  ['thisMonth', { vi: 'Tháng này', en: 'This month', zh: '本月' }],
  ['nextMonth', { vi: 'Tháng sau', en: 'Next month', zh: '下月' }],
] as const satisfies readonly (readonly [string, Localized])[];

type OneToFour = 1 | 2 | 3 | 4;

/** Period of a date filter, named as in OpenXML; `Q1` to `Q4` and `M1` to `M12` are of any year. */
export type FilterPeriod =
  | (typeof NEAR_PERIODS)[number][0]
  | 'lastQuarter'
  | 'thisQuarter'
  | 'nextQuarter'
  | 'lastYear'
  | 'thisYear'
  | 'nextYear'
  | 'yearToDate'
  | `Q${OneToFour}`
  | `M${OneToFour | 5 | 6 | 7 | 8 | 9 | 10 | 11 | 12}`;

const ofAnyYear = (vi: string, en: string, zh: string): Localized => ({
  vi: `${vi} (mọi năm)`,
  en: `${en} (any year)`,
  zh: `${zh}（任何年份）`,
});
const upTo = (count: number): number[] => Array.from({ length: count }, (_, i) => i + 1);

export const FILTER_PERIODS: readonly (readonly [FilterPeriod, Localized])[] = [
  ...NEAR_PERIODS,
  ['lastQuarter', { vi: 'Quý trước', en: 'Last quarter', zh: '上季度' }],
  ['thisQuarter', { vi: 'Quý này', en: 'This quarter', zh: '本季度' }],
  ['nextQuarter', { vi: 'Quý sau', en: 'Next quarter', zh: '下季度' }],
  ['lastYear', { vi: 'Năm trước', en: 'Last year', zh: '去年' }],
  ['thisYear', { vi: 'Năm nay', en: 'This year', zh: '今年' }],
  ['nextYear', { vi: 'Năm sau', en: 'Next year', zh: '明年' }],
  ['yearToDate', { vi: 'Từ đầu năm đến nay', en: 'Year to date', zh: '本年度截至现在' }],
  ...upTo(4).map((n) => [`Q${n}` as FilterPeriod, ofAnyYear(`Quý ${n}`, `Quarter ${n}`, `第 ${n} 季度`)] as const),
  ...upTo(12).map((n) => {
    const name = new Date(2000, n - 1).toLocaleString('en-US', { month: 'long' });
    return [`M${n}` as FilterPeriod, ofAnyYear(`Tháng ${n}`, name, `${n} 月`)] as const;
  }),
];
