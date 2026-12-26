/** Defined names: a word for a range or a value, used in formulas. Licensed under MIT OR Apache-2.0. */

import { formatRangeAddress } from '../clipboard.js';
import type { DefinedName } from '../rules.js';
import { editOrThrow, type Feature, type FeatureHost } from './feature.js';
import { quoteSheet } from './links.js';

const NEW = '';
const WORKBOOK = '';

function openNames(host: FeatureHost): void {
  const { backend, sheet, selection } = host;
  const sheets = backend.listSheets();
  const names = backend.listDefinedNames!().filter((name) => !name.hidden);
  const scopeOf = (name: DefinedName): string =>
    name.sheet === null ? host.say({ vi: 'cả bảng tính', en: 'workbook' }) : (sheets[name.sheet]?.name ?? '');
  const absolute = formatRangeAddress(selection).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
  let chosen!: HTMLSelectElement;
  let name!: HTMLInputElement;
  let scope!: HTMLSelectElement;
  let formula!: HTMLInputElement;
  let comment!: HTMLInputElement;
  const current = (): DefinedName | undefined => (chosen.value === NEW ? undefined : names[Number(chosen.value)]);

  host.openDialog({
    title: host.say({ vi: 'Quản lý tên', en: 'Name Manager' }),
    okLabel: host.say({ vi: 'Lưu', en: 'Save' }),
    build(form) {
      chosen = form.select(host.say({ vi: 'Tên trong bảng tính', en: 'Names in this workbook' }), [
        [NEW, host.say({ vi: '(Thêm tên mới)', en: '(New name)' })],
        ...names.map((n, i): [string, string] => [String(i), `${n.name}  (${scopeOf(n)})`]),
      ]);
      form.row((row) => {
        name = row.text(host.say({ vi: 'Tên', en: 'Name' }), '', 255);
        scope = row.select(host.say({ vi: 'Dùng trong', en: 'Scope' }), [
          [WORKBOOK, host.say({ vi: 'Cả bảng tính', en: 'Workbook' })],
          ...sheets.map((s): [string, string] => [String(s.index), s.name]),
        ]);
      });
      name.placeholder = host.say({ vi: 'Doanh_thu', en: 'Sales' });
      formula = form.text(host.say({ vi: 'Tham chiếu tới', en: 'Refers to' }));
      comment = form.text(host.say({ vi: 'Ghi chú', en: 'Comment' }), '', 255);
      const remove = form.button(host.say({ vi: 'Xóa tên này', en: 'Delete this name' }), () => {
        const gone = current();
        if (!gone) return;
        host.edit((b) => b.setDefinedName!(gone.sheet, gone.name, ''));
        openNames(host);
      });
      const fill = (): void => {
        const at = current();
        name.value = at?.name ?? '';
        scope.value = at?.sheet == null ? WORKBOOK : String(at.sheet);
        // Formulas know a name by its text and its scope.
        name.disabled = scope.disabled = remove.disabled = at !== undefined;
        remove.disabled = at === undefined;
        formula.value = at?.formula ?? `=${quoteSheet(sheets[sheet]!.name)}!${absolute}`;
        comment.value = at?.comment ?? '';
      };
      chosen.addEventListener('change', fill);
      fill();
      queueMicrotask(() => name.focus());
    },
    submit() {
      const word = name.value.trim();
      if (!word) return host.say({ vi: 'Nhập tên.', en: 'Enter a name.' });
      if (!formula.value.trim()) {
        return host.say({ vi: 'Nhập vùng hoặc công thức cho tên này.', en: 'Enter a range or formula for this name.' });
      }
      const where = scope.value === WORKBOOK ? null : Number(scope.value);
      if (!current() && names.some((n) => n.sheet === where && n.name.toLowerCase() === word.toLowerCase())) {
        return host.say({
          vi: `Tên "${word}" đã có. Chọn tên này trong danh sách để sửa, hoặc nhập tên khác.`,
          en: `The name "${word}" is taken. Choose it from the list to change it, or enter another name.`,
        });
      }
      const text = formula.value.trim();
      editOrThrow(host, (b) => b.setDefinedName!(where, word, text.startsWith('=') ? text : `=${text}`, comment.value.trim()));
    },
  });
}

export const nameManager: Feature = {
  id: 'names',
  label: { vi: 'Quản lý tên…', en: 'Name Manager…' },
  icon: 'tag',
  menu: 'insert',
  shortcut: 'Ctrl+F3',
  edits: true,
  isSupported: (backend) => Boolean(backend.listDefinedNames && backend.setDefinedName),
  run: openNames,
};
