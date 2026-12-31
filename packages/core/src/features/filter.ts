/** Filter conditions, and the commands for all filters of the sheet. Licensed under MIT OR Apache-2.0. */

import type { ColumnKind, FilterOperator, FilterRule, SheetBackend } from '../backend.js';
import { withExtras } from '../lazy-extras.js';
import type { Feature, FeatureHost, Localized } from './feature.js';
import { FILTER_PERIODS } from './period-names.js';

/** What the user picks. All but the operators of the engine are written with these. */
export type Test =
  | FilterOperator
  | 'contains'
  | 'notContains'
  | 'begins'
  | 'notBegins'
  | 'ends'
  | 'notEnds'
  | 'blank'
  | 'notBlank'
  | 'between';

const EQUAL: Localized = { vi: 'bằng', en: 'equals', zh: '等于' };
const NOT_EQUAL: Localized = { vi: 'khác', en: 'does not equal', zh: '不等于' };
const BLANK = [
  ['blank', { vi: 'để trống', en: 'is blank', zh: '为空' }],
  ['notBlank', { vi: 'không để trống', en: 'is not blank', zh: '非空' }],
] as const;
const BETWEEN = ['between', { vi: 'nằm trong khoảng', en: 'is between', zh: '介于' }] as const;

export const TESTS: Record<ColumnKind, readonly (readonly [Test, Localized])[]> = {
  text: [
    ['equal', EQUAL],
    ['notEqual', NOT_EQUAL],
    ['contains', { vi: 'chứa', en: 'contains', zh: '包含' }],
    ['notContains', { vi: 'không chứa', en: 'does not contain', zh: '不包含' }],
    ['begins', { vi: 'bắt đầu bằng', en: 'begins with', zh: '开头是' }],
    ['notBegins', { vi: 'không bắt đầu bằng', en: 'does not begin with', zh: '开头不是' }],
    ['ends', { vi: 'kết thúc bằng', en: 'ends with', zh: '结尾是' }],
    ['notEnds', { vi: 'không kết thúc bằng', en: 'does not end with', zh: '结尾不是' }],
    ['greaterThan', { vi: 'đứng sau', en: 'is greater than', zh: '大于' }],
    ['greaterThanOrEqual', { vi: 'bằng hoặc đứng sau', en: 'is greater than or equal to', zh: '大于或等于' }],
    ['lessThan', { vi: 'đứng trước', en: 'is less than', zh: '小于' }],
    ['lessThanOrEqual', { vi: 'bằng hoặc đứng trước', en: 'is less than or equal to', zh: '小于或等于' }],
    ...BLANK,
  ],
  number: [
    ['equal', EQUAL],
    ['notEqual', NOT_EQUAL],
    ['greaterThan', { vi: 'lớn hơn', en: 'is greater than', zh: '大于' }],
    ['greaterThanOrEqual', { vi: 'lớn hơn hoặc bằng', en: 'is greater than or equal to', zh: '大于或等于' }],
    ['lessThan', { vi: 'nhỏ hơn', en: 'is less than', zh: '小于' }],
    ['lessThanOrEqual', { vi: 'nhỏ hơn hoặc bằng', en: 'is less than or equal to', zh: '小于或等于' }],
    BETWEEN,
    ['top', { vi: 'N giá trị lớn nhất', en: 'Top N items', zh: '前 N 项' }],
    ['bottom', { vi: 'N giá trị nhỏ nhất', en: 'Bottom N items', zh: '后 N 项' }],
    ['topPercent', { vi: 'N phần trăm lớn nhất', en: 'Top N percent', zh: '前 N%' }],
    ['bottomPercent', { vi: 'N phần trăm nhỏ nhất', en: 'Bottom N percent', zh: '后 N%' }],
    ['aboveAverage', { vi: 'trên trung bình', en: 'Above average', zh: '高于平均值' }],
    ['belowAverage', { vi: 'dưới trung bình', en: 'Below average', zh: '低于平均值' }],
    ...BLANK,
  ],
  date: [
    ['equal', EQUAL],
    ['notEqual', NOT_EQUAL],
    ['lessThan', { vi: 'trước ngày', en: 'is before', zh: '早于' }],
    ['lessThanOrEqual', { vi: 'đến hết ngày', en: 'is before or equal to', zh: '早于或等于' }],
    ['greaterThan', { vi: 'sau ngày', en: 'is after', zh: '晚于' }],
    ['greaterThanOrEqual', { vi: 'từ ngày', en: 'is after or equal to', zh: '晚于或等于' }],
    BETWEEN,
    ...FILTER_PERIODS,
    ...BLANK,
  ],
};

export const TITLES: Record<ColumnKind, Localized> = {
  text: { vi: 'Bộ lọc văn bản', en: 'Text Filters', zh: '文本筛选' },
  number: { vi: 'Bộ lọc số', en: 'Number Filters', zh: '数字筛选' },
  date: { vi: 'Bộ lọc ngày', en: 'Date Filters', zh: '日期筛选' },
};

/** What the user picked for a rule, and the value typed for it. */
export function fromRule({ op, value }: FilterRule): readonly [Test, string] {
  if (op !== 'equal' && op !== 'notEqual') return [op, value];
  const not = op === 'notEqual';
  if (value === '') return [not ? 'notBlank' : 'blank', ''];
  const [, before, text, after] = /^(\*?)(.*?)((?<!~)\*)?$/s.exec(value)!;
  if (!text) return [op, value];
  if (before && after) return [not ? 'notContains' : 'contains', text];
  if (after) return [not ? 'notBegins' : 'begins', text];
  if (before) return [not ? 'notEnds' : 'ends', text];
  return [op, value];
}

export const nameOf = (host: FeatureHost, kind: ColumnKind, test: Test): string => {
  const found = TESTS[kind].find(([id]) => id === test) ?? Object.values(TESTS).flat().find(([id]) => id === test)!;
  return host.say(found[1]);
};

/** The entry of the filter popup: its label, and the condition in force. */
export function conditionEntry(host: FeatureHost, col: number): { readonly label: string; readonly current: string } | null {
  const { backend, sheet } = host;
  if (!backend.setFilterCondition || !backend.getFilterColumnKind || !backend.getFilterCondition) return null;
  if (!backend.getAutoFilterRange(sheet)) return null;
  const kind = backend.getFilterColumnKind(sheet, col);
  const condition = backend.getFilterCondition(sheet, col);
  const join = host.say(
    condition?.any
      ? { vi: ' hoặc ', en: ' or ', zh: ' 或 ' }
      : { vi: ' và ', en: ' and ', zh: ' 且 ' },
  );
  const current = (condition?.rules ?? [])
    .map((rule) => {
      const [test, value] = fromRule(rule);
      return `${nameOf(host, kind, test)} ${value}`.trim();
    })
    .join(join);
  return { label: `${host.say(TITLES[kind])}…`, current };
}

/** Lets the user choose the condition of a column. */
export const openCondition = (host: FeatureHost, col: number): void =>
  withExtras(host, (extras) => extras.openFilterCondition(host, col));

const canFilter = (backend: SheetBackend): boolean => Boolean(backend.clearFilters && backend.reapplyFilters);
const hasFilter = (host: FeatureHost): boolean => host.backend.getAutoFilterRange(host.sheet) !== null;

export const clearFilters: Feature = {
  id: 'clear-filters',
  label: { vi: 'Xóa tất cả bộ lọc', en: 'Clear All Filters', zh: '清除所有筛选' },
  icon: 'x',
  menu: 'data',
  edits: true,
  isSupported: canFilter,
  isEnabled: hasFilter,
  run: (host) => host.edit((b) => b.clearFilters!(host.sheet)),
};

export const reapplyFilters: Feature = {
  id: 'reapply-filters',
  label: { vi: 'Áp dụng lại bộ lọc', en: 'Reapply Filters', zh: '重新应用筛选' },
  icon: 'filter',
  menu: 'data',
  edits: true,
  isSupported: canFilter,
  isEnabled: hasFilter,
  run: (host) => host.edit((b) => b.reapplyFilters!(host.sheet)),
};
