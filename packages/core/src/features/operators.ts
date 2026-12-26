/** Comparisons as every rule dialog offers them. Licensed under MIT OR Apache-2.0. */

import type { RuleOperator } from '../rules.js';
import type { Localized } from './feature.js';

export const OPERATORS: readonly (readonly [RuleOperator, Localized])[] = [
  ['between', { vi: 'giữa', en: 'between' }],
  ['notBetween', { vi: 'không nằm giữa', en: 'not between' }],
  ['equal', { vi: 'bằng', en: 'equal to' }],
  ['notEqual', { vi: 'không bằng', en: 'not equal to' }],
  ['greaterThan', { vi: 'lớn hơn', en: 'greater than' }],
  ['lessThan', { vi: 'nhỏ hơn', en: 'less than' }],
  ['greaterThanOrEqual', { vi: 'lớn hơn hoặc bằng', en: 'greater than or equal to' }],
  ['lessThanOrEqual', { vi: 'nhỏ hơn hoặc bằng', en: 'less than or equal to' }],
];

export function takesTwoValues(operator: string | undefined): boolean {
  return operator === 'between' || operator === 'notBetween';
}
