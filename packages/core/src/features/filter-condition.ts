/** Dialog for the filter condition of a column. Licensed under MIT OR Apache-2.0. */

import type { FilterCondition, FilterRule } from '../backend.js';
import { editFromDialog } from './data-range.js';
import type { FeatureHost } from './feature.js';
import { TESTS, TITLES, fromRule, nameOf, type Test } from './filter.js';
import { FILTER_PERIODS } from './period-names.js';

const isPeriod = (test: Test): boolean => FILTER_PERIODS.some(([period]) => period === test);
const isRanking = (test: Test): boolean => /^(top|bottom)/.test(test);
/** Conditions that no second one can be combined with. */
const isWhole = (test: Test): boolean => isRanking(test) || isPeriod(test) || test.endsWith('Average') || test === 'between';
const hasValue = (test: Test): boolean =>
  !isPeriod(test) && !/^(blank|notBlank|aboveAverage|belowAverage)$/.test(test);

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

const isBetween = ({ any, rules }: FilterCondition): boolean =>
  !any && rules[0]?.op === 'greaterThanOrEqual' && rules[1]?.op === 'lessThanOrEqual';

export function openFilterCondition(host: FeatureHost, col: number): void {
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
