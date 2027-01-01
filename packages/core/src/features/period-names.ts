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

export const FILTER_PERIODS: readonly (readonly [FilterPeriod, Localized])[] = [
  ...NEAR_PERIODS,
  ['lastQuarter', { vi: 'Quý trước', en: 'Last quarter', zh: '上季度' }],
  ['thisQuarter', { vi: 'Quý này', en: 'This quarter', zh: '本季度' }],
  ['nextQuarter', { vi: 'Quý sau', en: 'Next quarter', zh: '下季度' }],
  ['lastYear', { vi: 'Năm trước', en: 'Last year', zh: '去年' }],
  ['thisYear', { vi: 'Năm nay', en: 'This year', zh: '今年' }],
  ['nextYear', { vi: 'Năm sau', en: 'Next year', zh: '明年' }],
  ['yearToDate', { vi: 'Từ đầu năm đến nay', en: 'Year to date', zh: '本年度截至现在' }],
  ['Q1', { vi: 'Quý 1 (mọi năm)', en: 'Quarter 1 (any year)', zh: '第 1 季度（任何年份）' }],
  ['Q2', { vi: 'Quý 2 (mọi năm)', en: 'Quarter 2 (any year)', zh: '第 2 季度（任何年份）' }],
  ['Q3', { vi: 'Quý 3 (mọi năm)', en: 'Quarter 3 (any year)', zh: '第 3 季度（任何年份）' }],
  ['Q4', { vi: 'Quý 4 (mọi năm)', en: 'Quarter 4 (any year)', zh: '第 4 季度（任何年份）' }],
  ['M1', { vi: 'Tháng 1 (mọi năm)', en: 'January (any year)', zh: '1 月（任何年份）' }],
  ['M2', { vi: 'Tháng 2 (mọi năm)', en: 'February (any year)', zh: '2 月（任何年份）' }],
  ['M3', { vi: 'Tháng 3 (mọi năm)', en: 'March (any year)', zh: '3 月（任何年份）' }],
  ['M4', { vi: 'Tháng 4 (mọi năm)', en: 'April (any year)', zh: '4 月（任何年份）' }],
  ['M5', { vi: 'Tháng 5 (mọi năm)', en: 'May (any year)', zh: '5 月（任何年份）' }],
  ['M6', { vi: 'Tháng 6 (mọi năm)', en: 'June (any year)', zh: '6 月（任何年份）' }],
  ['M7', { vi: 'Tháng 7 (mọi năm)', en: 'July (any year)', zh: '7 月（任何年份）' }],
  ['M8', { vi: 'Tháng 8 (mọi năm)', en: 'August (any year)', zh: '8 月（任何年份）' }],
  ['M9', { vi: 'Tháng 9 (mọi năm)', en: 'September (any year)', zh: '9 月（任何年份）' }],
  ['M10', { vi: 'Tháng 10 (mọi năm)', en: 'October (any year)', zh: '10 月（任何年份）' }],
  ['M11', { vi: 'Tháng 11 (mọi năm)', en: 'November (any year)', zh: '11 月（任何年份）' }],
  ['M12', { vi: 'Tháng 12 (mọi năm)', en: 'December (any year)', zh: '12 月（任何年份）' }],
];
