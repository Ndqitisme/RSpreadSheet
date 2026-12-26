/** Sorting: the quick buttons and the dialog with several levels. Licensed under MIT OR Apache-2.0. */

import type { SortLevel } from '../backend.js';
import { editFromDialog, isHeaderRow, requireTable, selectedTable, tableFields, type TableColumn } from './data-range.js';
import type { DialogForm } from './dialog.js';
import type { Feature, FeatureHost, Localized } from './feature.js';

const MAX_LEVELS = 64;

const ORDERS: Record<TableColumn['kind'], readonly [ascending: Localized, descending: Localized]> = {
  text: [
    { vi: 'A đến Z', en: 'A to Z' },
    { vi: 'Z đến A', en: 'Z to A' },
  ],
  number: [
    { vi: 'Nhỏ đến lớn', en: 'Smallest to Largest' },
    { vi: 'Lớn đến nhỏ', en: 'Largest to Smallest' },
  ],
  date: [
    { vi: 'Cũ đến mới', en: 'Oldest to Newest' },
    { vi: 'Mới đến cũ', en: 'Newest to Oldest' },
  ],
};
const ON_TOP: Localized = { vi: 'Lên đầu', en: 'On Top' };
const ON_BOTTOM: Localized = { vi: 'Xuống cuối', en: 'On Bottom' };

/** Sorts the table around the active cell by its column. */
export function quickSort(host: FeatureHost, descending: boolean): void {
  const { backend, sheet, activeCell } = host;
  if (!backend.sortRange || !backend.describeData) {
    host.edit((b) => b.sortColumn(sheet, activeCell.col, descending ? 'desc' : 'asc'));
    return;
  }
  const table = selectedTable(host);
  const range = table.range.startCol === table.range.endCol ? (table.wider ?? table.range) : table.range;
  const header = isHeaderRow(host, range, backend.describeData(sheet, range).hasHeader);
  const rows = { ...range, startRow: range.startRow + Number(header) };
  if (rows.startRow >= rows.endRow) return;
  host.edit((b) => b.sortRange!(sheet, rows, [{ col: activeCell.col, by: 'value', descending }]));
}

function openSort(host: FeatureHost): void {
  const table = requireTable(host);
  if (!table) return;
  const { sheet } = host;
  let levels: SortLevel[] = [{ col: host.activeCell.col, by: 'value', descending: false }];
  let fields!: ReturnType<typeof tableFields>;
  let matchCase!: HTMLInputElement;

  const addLevel = (form: DialogForm, index: number, redraw: () => void): void => {
    const level = levels[index]!;
    const { columns } = fields();
    const column = columns.find((c) => c.col === level.col) ?? columns[0]!;
    const change = (patch: Partial<SortLevel>): void => {
      levels[index] = { ...level, ...patch };
      redraw();
    };
    form.row((row) => {
      const col = row.select(
        host.say(index === 0 ? { vi: 'Sắp xếp theo', en: 'Sort by' } : { vi: 'Sau đó theo', en: 'Then by' }),
        columns.map((c) => [String(c.col), c.title]),
        String(column.col),
      );
      col.addEventListener('change', () => change({ col: Number(col.value), by: 'value', color: undefined }));

      const colors = { fill: column.fills, font: column.fonts };
      const by = row.select(
        host.say({ vi: 'Theo', en: 'Sort on' }),
        [
          ['value', host.say({ vi: 'Giá trị ô', en: 'Cell Values' })],
          ...(column.fills.length ? [['fill', host.say({ vi: 'Màu ô', en: 'Cell Color' })] as const] : []),
          ...(column.fonts.length ? [['font', host.say({ vi: 'Màu chữ', en: 'Font Color' })] as const] : []),
        ],
        level.by,
      );
      by.addEventListener('change', () => {
        const next = by.value as SortLevel['by'];
        change({ by: next, color: next === 'value' ? undefined : colors[next][0] });
      });

      if (level.by !== 'value') {
        const color = row.select(
          host.say({ vi: 'Màu', en: 'Color' }),
          colors[level.by].map((c) => [c, c]),
          level.color,
        );
        const paint = (): void => {
          color.style.borderLeft = `16px solid ${color.value}`;
        };
        for (const option of Array.from(color.options)) option.style.backgroundColor = option.value;
        paint();
        color.addEventListener('change', () => change({ color: color.value }));
      }
      const [ascending, descending] = level.by === 'value' ? ORDERS[column.kind] : [ON_TOP, ON_BOTTOM];
      const order = row.select(
        host.say({ vi: 'Thứ tự', en: 'Order' }),
        [
          ['asc', host.say(ascending)],
          ['desc', host.say(descending)],
        ],
        level.descending ? 'desc' : 'asc',
      );
      order.addEventListener('change', () => change({ descending: order.value === 'desc' }));

      const remove = row.button('×', () => {
        levels = levels.filter((_, i) => i !== index);
        redraw();
      });
      remove.classList.add('rs-row-remove');
      remove.disabled = levels.length === 1;
      remove.title = host.say({ vi: 'Xóa mức này', en: 'Delete Level' });
      remove.setAttribute('aria-label', remove.title);
    });
  };

  host.openDialog({
    title: host.say({ vi: 'Sắp xếp', en: 'Sort' }),
    okLabel: host.say({ vi: 'Sắp xếp', en: 'Sort' }),
    widthPx: 600,
    build(form) {
      const redraw = (): void => {
        const { columns } = fields();
        levels = levels.map((l) => (columns.some((c) => c.col === l.col) ? l : { ...l, col: columns[0]!.col }));
        // Rebuilding the rows takes the focus away from the field that was used.
        const root = section.element.getRootNode() as ShadowRoot;
        const at = Array.from(section.element.querySelectorAll('select, button')).indexOf(root.activeElement!);
        section.clear();
        levels.forEach((_, i) => addLevel(section.form, i, redraw));
        const add = section.form.button(host.say({ vi: 'Thêm mức', en: 'Add Level' }), () => {
          const unused = columns.find((c) => levels.every((l) => l.col !== c.col)) ?? columns[0]!;
          levels.push({ col: unused.col, by: 'value', descending: false });
          redraw();
        });
        add.disabled = levels.length === MAX_LEVELS;
        if (at >= 0) section.element.querySelectorAll<HTMLElement>('select, button')[at]?.focus();
      };
      fields = tableFields(form, host, table, () => redraw());
      const section = form.group();
      redraw();
      matchCase = form.check(host.say({ vi: 'Phân biệt chữ hoa, chữ thường', en: 'Case sensitive' }));
    },
    submit() {
      editFromDialog(host, (b) => b.sortRange!(sheet, fields().rows, levels, matchCase.checked));
    },
  });
}

export const customSort: Feature = {
  id: 'custom-sort',
  label: { vi: 'Sắp xếp tùy chỉnh…', en: 'Custom Sort…' },
  icon: 'sort-asc',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.sortRange && backend.describeData),
  run: openSort,
};
