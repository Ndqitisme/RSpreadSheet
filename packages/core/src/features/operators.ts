/** Comparisons as every rule dialog offers them. Licensed under MIT OR Apache-2.0. */

import type { RuleOperator } from '../rules.js';
import type { Localized } from './feature.js';

export const OPERATORS: readonly (readonly [RuleOperator, Localized])[] = [
  ['between', { vi: 'giữa', en: 'between', zh: '介于' }],
  ['notBetween', { vi: 'không nằm giữa', en: 'not between', zh: '未介于' }],
  ['equal', { vi: 'bằng', en: 'equal to', zh: '等于' }],
  ['notEqual', { vi: 'không bằng', en: 'not equal to', zh: '不等于' }],
  ['greaterThan', { vi: 'lớn hơn', en: 'greater than', zh: '大于' }],
  ['lessThan', { vi: 'nhỏ hơn', en: 'less than', zh: '小于' }],
  ['greaterThanOrEqual', { vi: 'lớn hơn hoặc bằng', en: 'greater than or equal to', zh: '大于或等于' }],
  ['lessThanOrEqual', { vi: 'nhỏ hơn hoặc bằng', en: 'less than or equal to', zh: '小于或等于' }],
];

export function takesTwoValues(operator: string | undefined): boolean {
  return operator === 'between' || operator === 'notBetween';
}
