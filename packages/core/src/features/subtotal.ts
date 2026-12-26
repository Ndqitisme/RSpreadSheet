/** Subtotals below each group of rows. Licensed under MIT OR Apache-2.0. */

import { editFromDialog, requireTable, tableFields } from './data-range.js';
import type { Feature, FeatureHost, Localized } from './feature.js';

/** First argument of `SUBTOTAL`, name, and the labels of the group and the grand total. */
const FUNCTIONS: readonly (readonly [fn: number, name: Localized, group: Localized, grand: Localized])[] = [
  [9, { vi: 'Tổng', en: 'Sum' }, { vi: 'Tổng {}', en: '{} Total' }, { vi: 'Tổng cộng', en: 'Grand Total' }],
  [3, { vi: 'Đếm', en: 'Count' }, { vi: 'Số lượng {}', en: '{} Count' }, { vi: 'Số lượng chung', en: 'Grand Count' }],
  [1, { vi: 'Trung bình', en: 'Average' }, { vi: 'Trung bình {}', en: '{} Average' }, { vi: 'Trung bình chung', en: 'Grand Average' }],
  [4, { vi: 'Lớn nhất', en: 'Max' }, { vi: 'Lớn nhất {}', en: '{} Max' }, { vi: 'Lớn nhất chung', en: 'Grand Max' }],
  [5, { vi: 'Nhỏ nhất', en: 'Min' }, { vi: 'Nhỏ nhất {}', en: '{} Min' }, { vi: 'Nhỏ nhất chung', en: 'Grand Min' }],
];

function openSubtotal(host: FeatureHost): void {
  const table = requireTable(host);
  if (!table) return;
  let fields!: ReturnType<typeof tableFields>;
  let group!: HTMLSelectElement;
  let fn!: HTMLSelectElement;
  let replace!: HTMLInputElement;
  let checks: HTMLInputElement[] = [];

  const apply = (cols: readonly number[], replaceExisting: boolean): void => {
    const [code, , groupLabel, grandLabel] = FUNCTIONS[fn.selectedIndex]!;
    editFromDialog(host, (b) =>
      b.addSubtotals!(host.sheet, fields().rows, {
        groupCol: Number(group.value),
        function: code,
        cols,
        replace: replaceExisting,
        groupLabel: host.say(groupLabel),
        grandLabel: host.say(grandLabel),
      }),
    );
  };

  host.openDialog({
    title: host.say({ vi: 'Tổng phụ', en: 'Subtotal' }),
    build(form) {
      const list = (): void => {
        const { columns } = fields();
        const [chosen, kept] = [group.value, checks.map((check) => check.checked)];
        group.replaceChildren(...columns.map((c) => new Option(c.title, String(c.col))));
        group.value = columns.some((c) => String(c.col) === chosen) ? chosen : String(columns[0]!.col);
        section.clear();
        const last = columns.map((c) => c.kind).lastIndexOf('number');
        checks = columns.map((c, i) =>
          section.form.check(c.title, kept.length === columns.length ? kept[i] : i === last),
        );
      };
      fields = tableFields(form, host, table, () => list());
      form.row((row) => {
        group = row.select(host.say({ vi: 'Mỗi khi đổi giá trị ở cột', en: 'At each change in' }), []);
        fn = row.select(
          host.say({ vi: 'Dùng hàm', en: 'Use function' }),
          FUNCTIONS.map(([code, name]) => [String(code), host.say(name)]),
        );
      });
      form.note(
        host.say({
          vi: 'Sắp xếp dữ liệu theo cột này trước để mỗi nhóm chỉ có một tổng phụ.',
          en: 'Sort the data by this column first so that each group gets one subtotal.',
        }),
      );
      form.note(host.say({ vi: 'Thêm tổng phụ vào cột:', en: 'Add subtotal to:' }));
      const section = form.group();
      section.element.classList.add('rs-check-list');
      list();
      replace = form.check(host.say({ vi: 'Thay thế tổng phụ hiện có', en: 'Replace current subtotals' }), true);
    },
    submit() {
      const cols = fields()
        .columns.filter((_, i) => checks[i]!.checked)
        .map((c) => c.col);
      if (cols.length === 0) {
        return host.say({ vi: 'Chọn ít nhất một cột để tính.', en: 'Select at least one column to total.' });
      }
      if (cols.includes(Number(group.value))) {
        return host.say({
          vi: 'Cột nhóm chứa nhãn tổng phụ. Chọn cột khác để tính.',
          en: 'The grouping column holds the subtotal labels. Select other columns to total.',
        });
      }
      apply(cols, replace.checked);
    },
    secondary: {
      label: host.say({ vi: 'Xóa tất cả tổng phụ', en: 'Remove All' }),
      run: () => apply([], true),
    },
  });
}

export const subtotal: Feature = {
  id: 'subtotal',
  label: { vi: 'Tổng phụ…', en: 'Subtotal…' },
  icon: 'sum',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.addSubtotals && backend.describeData),
  run: openSubtotal,
};
