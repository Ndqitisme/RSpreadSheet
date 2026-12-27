/** Filter conditions, and the commands for all filters of the sheet. Licensed under MIT OR Apache-2.0. */

import type { ColumnKind, FilterCondition, FilterOperator, FilterRule, SheetBackend } from '../backend.js';
import { editFromDialog } from './data-range.js';
import type { Feature, FeatureHost, Localized } from './feature.js';

/** What the user picks. All but the operators of the engine are written with these. */
type Test =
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

const TESTS: Record<ColumnKind, readonly (readonly [Test, Localized])[]> = {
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
    ...BLANK,
  ],
};

const TITLES: Record<ColumnKind, Localized> = {
  text: { vi: 'Bộ lọc văn bản', en: 'Text Filters', zh: '文本筛选' },
  number: { vi: 'Bộ lọc số', en: 'Number Filters', zh: '数字筛选' },
  date: { vi: 'Bộ lọc ngày', en: 'Date Filters', zh: '日期筛选' },
};

const isRanking = (test: Test): boolean => /^(top|bottom)/.test(test);
const isWhole = (test: Test): boolean => isRanking(test) || test.endsWith('Average') || test === 'between';
const hasValue = (test: Test): boolean => !/^(blank|notBlank|aboveAverage|belowAverage)$/.test(test);

/** Text patterns are written as `*x*`, `x*` and `*x`, as Excel stores them. */
function toRule(test: Test, value: string): FilterRule {
  const op = test.startsWith('not') ? 'notEqual' : 'equal';
  switch (test) {
    case 'blank':
    case 'notBlank':
      return { op, value: '' };
    case 'contains':
    case 'notContains':
      return { op, value: `*${value}*` };
    case 'begins':
    case 'notBegins':
      return { op, value: `${value}*` };
    case 'ends':
    case 'notEnds':
      return { op, value: `*${value}` };
    case 'between':
      return { op: 'greaterThanOrEqual', value };
    default:
      return { op: test, value };
  }
}

function fromRule({ op, value }: FilterRule): readonly [Test, string] {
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

const isBetween = ({ any, rules }: FilterCondition): boolean =>
  !any && rules[0]?.op === 'greaterThanOrEqual' && rules[1]?.op === 'lessThanOrEqual';

const nameOf = (host: FeatureHost, kind: ColumnKind, test: Test): string => {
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

export function openCondition(host: FeatureHost, col: number): void {
  const { backend, sheet } = host;
  const range = backend.getAutoFilterRange(sheet);
  if (!range) {
    host.notify(
      host.say({
        vi: 'Bộ lọc tự động không còn bật trên trang tính này.',
        en: 'AutoFilter is no longer enabled on this sheet.',
        zh: '此工作表已关闭自动筛选。',
      }),
    );
    return;
  }
  const kind = backend.getFilterColumnKind!(sheet, col);
  const condition = backend.getFilterCondition!(sheet, col);
  const { startRow } = range;
  const between = condition !== null && isBetween(condition) && kind !== 'text';
  const [first = [kind === 'text' ? 'contains' : 'equal', ''] as const, second] = condition?.rules.map(fromRule) ?? [];

  const options = (tests: readonly Test[]): (readonly [string, string])[] => {
    const listed = TESTS[kind].map(([test]) => test);
    // A file can hold a test that this kind of column does not offer.
    const extra = tests.filter((test) => !listed.includes(test));
    return [...listed, ...extra].map((test) => [test, nameOf(host, kind, test)]);
  };
  const valueLabel = host.say({ vi: 'Giá trị', en: 'Value', zh: '值' });
  let read!: () => FilterCondition | string;

  host.openDialog({
    title: `${host.say(TITLES[kind])}: ${backend.getCellSnapshot(sheet, startRow, col).displayText || host.say({ vi: 'cột đang chọn', en: 'this column', zh: '当前列' })}`,
    literalTitle: true,
    widthPx: 480,
    build(form) {
      let test!: HTMLSelectElement;
      let value!: HTMLInputElement;
      form.row((row) => {
        test = row.select(host.say({ vi: 'Hiện các dòng có giá trị', en: 'Show rows where', zh: '显示满足以下条件的行' }), options([first[0]]), between ? 'between' : first[0]);
        value = row.text(valueLabel, first[1]);
      });
      const upperRow = form.group();
      const upper = upperRow.form.text(host.say({ vi: 'Đến', en: 'And', zh: '至' }), between ? second![1] : '');

      const more = form.group();
      const join = more.form.choice(
        host.say({ vi: 'Kết hợp với điều kiện thứ hai', en: 'Combine with a second condition', zh: '与第二个条件组合' }),
        [
          ['and', host.say({ vi: 'Và', en: 'And', zh: '与' })],
          ['or', host.say({ vi: 'Hoặc', en: 'Or', zh: '或' })],
        ],
        condition?.any ? 'or' : 'and',
      );
      let test2!: HTMLSelectElement;
      let value2!: HTMLInputElement;
      const another = between ? undefined : second;
      more.form.row((row) => {
        const rest = options(another ? [another[0]] : []).filter(([id]) => !isWhole(id as Test));
        test2 = row.select(host.say({ vi: 'Điều kiện thứ hai', en: 'Second condition', zh: '第二个条件' }), [['', host.say({ vi: '(không có)', en: '(none)', zh: '（无）' })], ...rest], another?.[0] ?? '');
        value2 = row.text(valueLabel, another?.[1] ?? '');
      });
      if (kind === 'text') {
        form.note(
          host.say({
            vi: 'Dùng ? thay cho một ký tự, * thay cho nhiều ký tự.',
            en: 'Use ? to represent any single character, * to represent any series of characters.',
            zh: '使用 ? 代表任意单个字符，使用 * 代表任意多个字符。',
          }),
        );
      }

      const show = (input: HTMLElement, visible: boolean): void => {
        input.parentElement!.hidden = !visible;
      };
      const sync = (): void => {
        const id = test.value as Test;
        show(value, hasValue(id));
        upperRow.element.hidden = id !== 'between';
        more.element.hidden = isWhole(id);
        show(value2, test2.value !== '' && hasValue(test2.value as Test));
      };
      test.addEventListener('change', () => {
        if (isRanking(test.value as Test) && !value.value) value.value = '10';
        sync();
      });
      test2.addEventListener('change', sync);
      sync();

      read = () => {
        const picked: [Test, string][] = [[test.value as Test, value.value.trim()]];
        if (test.value === 'between') picked.push(['lessThanOrEqual', upper.value.trim()]);
        else if (!isWhole(test.value as Test) && test2.value) picked.push([test2.value as Test, value2.value.trim()]);
        if (picked.some(([id, text]) => hasValue(id) && !text)) {
          return host.say({ vi: 'Nhập giá trị để so sánh.', en: 'Enter a value to compare with.', zh: '请输入要比较的值。' });
        }
        return { any: test.value !== 'between' && join.value === 'or', rules: picked.map(([id, text]) => toRule(id, text)) };
      };
    },
    submit() {
      if (!backend.getAutoFilterRange(sheet)) {
        host.notify(
          host.say({
            vi: 'Bộ lọc tự động không còn bật trên trang tính này.',
            en: 'AutoFilter is no longer enabled on this sheet.',
            zh: '此工作表已关闭自动筛选。',
          }),
        );
        return undefined;
      }
      const next = read();
      if (typeof next === 'string') return next;
      editFromDialog(host, (b) => b.setFilterCondition!(sheet, col, next));
    },
  });
}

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
