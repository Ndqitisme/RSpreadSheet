/** Subtotals below each group of rows. Licensed under MIT OR Apache-2.0. */

import { editFromDialog, requireTable, tableFields } from './data-range.js';
import type { Feature, FeatureHost, Localized } from './feature.js';

/** First argument of `SUBTOTAL`, name, and the labels of the group and the grand total. */
const FUNCTIONS: readonly (readonly [fn: number, name: Localized, group: Localized, grand: Localized])[] = [
  [9, { vi: 'Tổng', en: 'Sum', zh: '求和' }, { vi: 'Tổng {}', en: '{} Total', zh: '{} 汇总' }, { vi: 'Tổng cộng', en: 'Grand Total', zh: '总计' }],
  [3, { vi: 'Đếm', en: 'Count', zh: '计数' }, { vi: 'Số lượng {}', en: '{} Count', zh: '{} 计数' }, { vi: 'Số lượng chung', en: 'Grand Count', zh: '总计数' }],
  [1, { vi: 'Trung bình', en: 'Average', zh: '平均值' }, { vi: 'Trung bình {}', en: '{} Average', zh: '{} 平均值' }, { vi: 'Trung bình chung', en: 'Grand Average', zh: '总平均值' }],
  [4, { vi: 'Lớn nhất', en: 'Max', zh: '最大值' }, { vi: 'Lớn nhất {}', en: '{} Max', zh: '{} 最大值' }, { vi: 'Lớn nhất chung', en: 'Grand Max', zh: '总最大值' }],
  [5, { vi: 'Nhỏ nhất', en: 'Min', zh: '最小值' }, { vi: 'Nhỏ nhất {}', en: '{} Min', zh: '{} 最小值' }, { vi: 'Nhỏ nhất chung', en: 'Grand Min', zh: '总最小值' }],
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
    title: host.say({ vi: 'Tổng phụ', en: 'Subtotal', zh: '分类汇总' }),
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
        group = row.select(host.say({ vi: 'Mỗi khi đổi giá trị ở cột', en: 'At each change in', zh: '分类字段' }), []);
        fn = row.select(
          host.say({ vi: 'Dùng hàm', en: 'Use function', zh: '汇总方式' }),
          FUNCTIONS.map(([code, name]) => [String(code), host.say(name)]),
        );
      });
      form.note(
        host.say({
          vi: 'Sắp xếp dữ liệu theo cột này trước để mỗi nhóm chỉ có một tổng phụ.',
          en: 'Sort the data by this column first so that each group gets one subtotal.',
          zh: '请先按此列排序，以确保每组仅生成一个分类汇总。',
        }),
      );
      form.note(host.say({ vi: 'Thêm tổng phụ vào cột:', en: 'Add subtotal to:', zh: '选定汇总项：' }));
      const section = form.group();
      section.element.classList.add('rs-check-list');
      list();
      replace = form.check(host.say({ vi: 'Thay thế tổng phụ hiện có', en: 'Replace current subtotals', zh: '替换当前分类汇总' }), true);
    },
    submit() {
      const cols = fields()
        .columns.filter((_, i) => checks[i]!.checked)
        .map((c) => c.col);
      if (cols.length === 0) {
        return host.say({ vi: 'Chọn ít nhất một cột để tính.', en: 'Select at least one column to total.', zh: '请至少选择一列进行汇总。' });
      }
      if (cols.includes(Number(group.value))) {
        return host.say({
          vi: 'Cột nhóm chứa nhãn tổng phụ. Chọn cột khác để tính.',
          en: 'The grouping column holds the subtotal labels. Select other columns to total.',
          zh: '分类列用于放置汇总标签，请选择其他列进行汇总。',
        });
      }
      apply(cols, replace.checked);
    },
    secondary: {
      label: host.say({ vi: 'Xóa tất cả tổng phụ', en: 'Remove All', zh: '全部删除' }),
      run: () => apply([], true),
    },
  });
}

export const subtotal: Feature = {
  id: 'subtotal',
  label: { vi: 'Tổng phụ…', en: 'Subtotal…', zh: '分类汇总…' },
  icon: 'sum',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.addSubtotals && backend.describeData),
  run: openSubtotal,
};
