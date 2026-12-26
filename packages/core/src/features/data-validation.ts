/** Data validation: what may be typed into cells. Licensed under MIT OR Apache-2.0. */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import { getNumberCulture, rangesIntersect } from '../clipboard.js';
import type { DataValidationRule, RuleOperator } from '../rules.js';
import { editOrThrow, type Feature, type FeatureHost, type Localized } from './feature.js';
import { OPERATORS, takesTwoValues } from './operators.js';
import { selectedRanges } from './ranges.js';

const KINDS: readonly (readonly [DataValidationRule['kind'], Localized])[] = [
  ['any', { vi: 'Bất kỳ giá trị nào', en: 'Any value' }],
  ['whole', { vi: 'Số nguyên', en: 'Whole number' }],
  ['decimal', { vi: 'Số thập phân', en: 'Decimal' }],
  ['list', { vi: 'Danh sách', en: 'List' }],
  ['date', { vi: 'Ngày', en: 'Date' }],
  ['time', { vi: 'Thời gian', en: 'Time' }],
  ['textLength', { vi: 'Độ dài văn bản', en: 'Text length' }],
  ['custom', { vi: 'Công thức tùy chỉnh', en: 'Custom formula' }],
];

const ERROR_STYLES: readonly (readonly [DataValidationRule['errorStyle'], Localized])[] = [
  ['stop', { vi: 'Dừng: không nhận giá trị sai', en: 'Stop: refuse the value' }],
  ['warning', { vi: 'Cảnh báo: hỏi trước khi nhận', en: 'Warning: ask before accepting' }],
  ['information', { vi: 'Thông tin: báo và cho phép nhận', en: 'Information: inform, then accept' }],
];

/** Longest title and message Excel keeps. */
const MAX_TITLE = 32;
const MAX_INPUT_MESSAGE = 255;
const MAX_ERROR_MESSAGE = 225;

const NEW_RULE: DataValidationRule = {
  kind: 'any',
  operator: 'between',
  dropdown: true,
  allowBlank: true,
  showInput: true,
  inputTitle: '',
  inputMessage: '',
  showError: true,
  errorStyle: 'stop',
  errorTitle: '',
  errorMessage: '',
};

function openValidationDialog(host: FeatureHost): void {
  const { sheet, activeCell: at, backend } = host;
  const selection = selectedRanges(host);
  const rules = backend
    .listDataValidations!(sheet, at)
    .filter((rule) => rule.ranges.some((a) => selection.some((b) => rangesIntersect(a, b))));
  const current = backend.getDataValidationAt!(sheet, at.row, at.col);
  const old = rules.find((rule) => rule.id === current?.id);
  const rule: DataValidationRule = old ?? NEW_RULE;
  const listSep = getNumberCulture(host.locale).listSep;
  const options = <T extends string>(entries: readonly (readonly [T, Localized])[]) =>
    entries.map(([id, text]) => [id, host.say(text)] as const);

  let kind: HTMLSelectElement;
  let operator: HTMLSelectElement | undefined;
  let formula1: HTMLInputElement | undefined;
  let formula2: HTMLInputElement | undefined;
  let allowBlank: HTMLInputElement;
  let dropdown: HTMLInputElement | undefined;
  let sameRule: HTMLInputElement | undefined;
  let showInput: HTMLInputElement;
  let inputTitle: HTMLInputElement;
  let inputMessage: HTMLTextAreaElement;
  let showError: HTMLInputElement;
  let errorStyle: HTMLSelectElement;
  let errorTitle: HTMLInputElement;
  let errorMessage: HTMLTextAreaElement;

  const targets = () => (sameRule?.checked ? [...selection, ...old!.ranges] : selection);

  host.openDialog({
    title: host.say(dataValidation.label),
    widthPx: 460,
    build: (form) => {
      if (rules.length > 1) {
        form.note(
          host.say({
            vi: 'Vùng chọn có nhiều quy tắc. Bấm OK để thay tất cả bằng quy tắc dưới đây.',
            en: 'The selection has several rules. Click OK to replace them with the one below.',
          }),
        );
      }
      kind = form.select(host.say({ vi: 'Cho phép', en: 'Allow' }), options(KINDS), rule.kind);
      const redrawLimits = form.section((limits) => {
        operator = formula1 = formula2 = dropdown = undefined;
        const text = (label: Localized, value = '') => limits.text(host.say(label), value);
        // Limits of another kind mean nothing for this one, except between numbers.
        const [value1, value2] = kind.value === rule.kind ? [rule.formula1, rule.formula2] : [];
        if (kind.value === 'any') return;
        if (kind.value === 'list') {
          formula1 = text({ vi: 'Nguồn', en: 'Source' }, value1);
          limits.note(
            host.say({
              vi: `Nhập các mục cách nhau bằng dấu "${listSep}", hoặc nhập vùng ô chứa danh sách, ví dụ =$A$1:$A$10.`,
              en: `Enter the items separated by "${listSep}", or the range that holds the list, such as =$A$1:$A$10.`,
            }),
          );
          dropdown = limits.check(
            host.say({ vi: 'Hiện danh sách thả xuống trong ô', en: 'In-cell dropdown' }),
            rule.dropdown ?? true,
          );
          return;
        }
        if (kind.value === 'custom') {
          formula1 = text({ vi: 'Công thức', en: 'Formula' }, value1);
          limits.note(
            host.say({
              vi: 'Giá trị được nhận khi công thức trả về TRUE. Viết công thức cho ô hiện hành, ví dụ =A1>0.',
              en: 'A value is accepted when the formula returns TRUE. Write it for the active cell, such as =A1>0.',
            }),
          );
          return;
        }
        operator = limits.select(
          host.say({ vi: 'Điều kiện', en: 'Data' }), options(OPERATORS), rule.operator,
        );
        const redrawValues = limits.section((values) => {
          values.row((row) => {
            const two = takesTwoValues(operator!.value);
            const label = two ? { vi: 'Tối thiểu', en: 'Minimum' } : { vi: 'Giá trị', en: 'Value' };
            formula1 = row.text(host.say(label), formula1?.value ?? value1);
            const last = formula2?.value ?? value2;
            formula2 = two ? row.text(host.say({ vi: 'Tối đa', en: 'Maximum' }), last) : undefined;
          });
        });
        operator.addEventListener('change', redrawValues);
      });
      kind.addEventListener('change', redrawLimits);
      allowBlank = form.check(host.say({ vi: 'Bỏ qua ô trống', en: 'Ignore blank' }), rule.allowBlank);
      if (old && !old.ranges.every((r) => selection.some((s) => containsRange(s, r)))) {
        sameRule = form.check(
          host.say({
            vi: 'Áp dụng cho tất cả ô khác có cùng thiết đặt',
            en: 'Apply these changes to all other cells with the same settings',
          }),
        );
      }

      const show = { vi: 'Hiện thông báo này', en: 'Show this message' };
      const title = host.say({ vi: 'Tiêu đề', en: 'Title' });
      const message = host.say({ vi: 'Nội dung', en: 'Message' });
      form.fold(
        host.say({ vi: 'Thông báo khi chọn ô', en: 'Input message' }),
        Boolean(rule.inputTitle || rule.inputMessage),
        (fields) => {
          showInput = fields.check(host.say(show), rule.showInput);
          inputTitle = fields.text(title, rule.inputTitle, MAX_TITLE);
          inputMessage = fields.multiline(message, rule.inputMessage, 2);
          inputMessage.maxLength = MAX_INPUT_MESSAGE;
        },
      );
      form.fold(
        host.say({ vi: 'Cảnh báo khi nhập sai', en: 'Error alert' }),
        Boolean(rule.errorTitle || rule.errorMessage) || rule.errorStyle !== 'stop' || !rule.showError,
        (fields) => {
          showError = fields.check(host.say(show), rule.showError);
          errorStyle = fields.select(
            host.say({ vi: 'Kiểu', en: 'Style' }), options(ERROR_STYLES), rule.errorStyle,
          );
          errorTitle = fields.text(title, rule.errorTitle, MAX_TITLE);
          errorMessage = fields.multiline(message, rule.errorMessage, 2);
          errorMessage.maxLength = MAX_ERROR_MESSAGE;
        },
      );
    },
    submit: () => {
      if (formula1?.value.trim() === '' || formula2?.value.trim() === '') {
        return host.say({
          vi: 'Nhập đủ giá trị cho điều kiện, sau đó bấm OK.',
          en: 'Fill in every value of the condition, then click OK.',
        });
      }
      const next: DataValidationRule = {
        kind: kind.value as DataValidationRule['kind'],
        operator: operator?.value as RuleOperator | undefined,
        formula1: formula1?.value,
        formula2: formula2?.value,
        dropdown: dropdown?.checked,
        allowBlank: allowBlank.checked,
        showInput: showInput.checked,
        inputTitle: inputTitle.value,
        inputMessage: inputMessage.value,
        showError: showError.checked,
        errorStyle: errorStyle.value as DataValidationRule['errorStyle'],
        errorTitle: errorTitle.value,
        errorMessage: errorMessage.value,
      };
      const restrictsNothing = next.kind === 'any' && !next.inputTitle && !next.inputMessage;
      editOrThrow(host, (b) => b.setDataValidation!(sheet, targets(), restrictsNothing ? null : next, at));
      return undefined;
    },
    ...(rules.length > 0 && {
      secondary: {
        label: host.say({ vi: 'Xóa tất cả', en: 'Clear all' }),
        run: () => host.edit((b) => b.setDataValidation!(sheet, targets(), null, at)),
      },
    }),
  });
}

function containsRange(outer: CellRange, inner: CellRange): boolean {
  return (
    outer.startRow <= inner.startRow &&
    outer.startCol <= inner.startCol &&
    outer.endRow >= inner.endRow &&
    outer.endCol >= inner.endCol
  );
}

export const dataValidation: Feature = {
  id: 'data-validation',
  label: { vi: 'Xác thực dữ liệu…', en: 'Data Validation…' },
  icon: 'list-check',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.setDataValidation),
  isEnabled: (host) => host.selections.length > 0,
  run: openValidationDialog,
};
