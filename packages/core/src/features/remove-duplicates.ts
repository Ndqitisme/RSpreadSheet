/** Removes the rows that repeat an earlier one. Licensed under MIT OR Apache-2.0. */

import { editFromDialog, requireTable, tableFields } from './data-range.js';
import type { Feature, FeatureHost } from './feature.js';

function openRemoveDuplicates(host: FeatureHost): void {
  const table = requireTable(host);
  if (!table) return;
  let fields!: ReturnType<typeof tableFields>;
  let checks: HTMLInputElement[] = [];

  host.openDialog({
    title: host.say({ vi: 'Xóa dòng trùng lặp', en: 'Remove Duplicates', zh: '删除重复值' }),
    okLabel: host.say({ vi: 'Xóa trùng lặp', en: 'Remove Duplicates', zh: '删除重复项' }),
    build(form) {
      const list = (): void => {
        const kept = checks.map((check) => check.checked);
        section.clear();
        const { columns } = fields();
        checks = columns.map(({ title }, i) => section.form.check(title, kept.length !== columns.length || kept[i]));
      };
      fields = tableFields(form, host, table, () => list());
      form.note(
        host.say({
          vi: 'Các dòng giống nhau ở mọi cột được chọn chỉ giữ lại dòng đầu tiên.',
          en: 'Of the rows that match in every selected column, only the first is kept.',
          zh: '所选各列均相同的行仅保留首行。',
        }),
      );
      form.row((row) => {
        const all = (checked: boolean) => () => checks.forEach((check) => (check.checked = checked));
        row.button(host.say({ vi: 'Chọn tất cả', en: 'Select All', zh: '全选' }), all(true));
        row.button(host.say({ vi: 'Bỏ chọn tất cả', en: 'Unselect All', zh: '取消全选' }), all(false));
      });
      const section = form.group();
      section.element.classList.add('rs-check-list');
      list();
    },
    submit() {
      const { rows, columns } = fields();
      const cols = columns.filter((_, i) => checks[i]!.checked).map((c) => c.col);
      if (cols.length === 0) {
        return host.say({ vi: 'Chọn ít nhất một cột.', en: 'Select at least one column.', zh: '请至少选择一列。' });
      }
      const removed = editFromDialog(host, (b) => b.removeDuplicates!(host.sheet, rows, cols));
      if (removed === undefined) return;
      const left = rows.endRow - rows.startRow + 1 - removed;
      host.notify(
        removed === 0
          ? host.say({ vi: 'Không có dòng trùng lặp.', en: 'No duplicate rows found.', zh: '未发现重复行。' })
          : host.say({
              vi: 'Đã xóa {0} dòng trùng lặp, còn lại {1} dòng.',
              en: '{0} duplicate rows removed, {1} rows remain.',
              zh: '已删除 {0} 个重复行，保留 {1} 行。',
              values: [removed, left],
            }),
      );
    },
  });
}

export const removeDuplicates: Feature = {
  id: 'remove-duplicates',
  label: { vi: 'Xóa dòng trùng lặp…', en: 'Remove Duplicates…', zh: '删除重复值…' },
  icon: 'delete',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.removeDuplicates && backend.describeData),
  run: openRemoveDuplicates,
};
