/** Fill Down, Fill Right and the Fill Series dialog. Licensed under MIT OR Apache-2.0. */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { FillMode, FillSteps, SheetBackend } from '../backend.js';
import { normalizeRange } from '../clipboard.js';
import { editOrThrow, type Feature, type FeatureHost, type Localized } from './feature.js';

/** Clamps whole-column / whole-row / whole-sheet selections to used bounds so Ctrl+Space -> Ctrl+D/R never OOMs. */
function clampFullAxisFillRange(backend: SheetBackend, sheet: number, range: CellRange): CellRange {
  const norm = normalizeRange(range);
  const metrics = backend.getSheetMetrics(sheet);
  const isWholeCol = norm.endRow >= metrics.rowCount - 1;
  const isWholeRow = norm.endCol >= metrics.colCount - 1;
  if (!isWholeCol && !isWholeRow) return norm;
  const last = backend.getLastUsedCell(sheet);
  return {
    startRow: norm.startRow,
    startCol: norm.startCol,
    endRow: isWholeCol ? Math.max(norm.startRow, last.row) : norm.endRow,
    endCol: isWholeRow ? Math.max(norm.startCol, last.col) : norm.endCol,
  };
}

/** What the button beside a finished fill offers. */
export const FILL_OPTIONS: readonly (readonly [FillMode, Localized])[] = [
  ['copy', { vi: 'Sao chép ô', en: 'Copy Cells', zh: '复制单元格' }],
  ['series', { vi: 'Điền chuỗi', en: 'Fill Series', zh: '填充序列' }],
  ['formats', { vi: 'Chỉ điền định dạng', en: 'Fill Formatting Only', zh: '仅填充格式' }],
  ['values', { vi: 'Điền không kèm định dạng', en: 'Fill Without Formatting', zh: '不带格式填充' }],
];

/** Copies the first row or column over the selection; a single one is filled from its neighbour. */
function fillFromEdge(host: FeatureHost, start: 'startRow' | 'startCol', end: 'endRow' | 'endCol'): void {
  const isDown = start === 'startRow';
  host.edit((b) => {
    for (const rawRange of host.selections) {
      const range = clampFullAxisFillRange(b, host.sheet, rawRange);
      const target: CellRange =
        range[start] === range[end] ? { ...range, [start]: Math.max(0, range[start] - 1) } : range;
      if (target[start] === target[end]) continue;
      if (isDown && typeof b.fillDown === 'function') {
        b.fillDown(host.sheet, target);
      } else if (!isDown && typeof b.fillRight === 'function') {
        b.fillRight(host.sheet, target);
      } else {
        b.fillRange(host.sheet, { ...target, [end]: target[start] }, target);
      }
    }
  });
}

const fillSeries: Feature = {
  id: 'fill-series',
  label: { vi: 'Điền chuỗi…', en: 'Fill Series…', zh: '填充序列…' },
  icon: 'sort-asc',
  menu: 'insert',
  edits: true,
  isSupported: (backend) => backend.fillSteps !== undefined,
  run(host) {
    const t = (vi: string, en: string, zh: string): string => host.say({ vi, en, zh });
    const { startRow, startCol, endRow, endCol } = host.selection;
    let read: () => FillSteps;
    host.openDialog({
      title: t('Điền chuỗi', 'Fill Series', '填充序列'),
      build(form) {
        const direction = form.choice(
          t('Chuỗi theo', 'Series in', '序列产生在'),
          [
            ['cols', t('Cột', 'Columns', '列')],
            ['rows', t('Dòng', 'Rows', '行')],
          ],
          endCol - startCol > endRow - startRow ? 'rows' : 'cols',
        );
        const type = form.choice(
          t('Loại', 'Type', '类型'),
          [
            ['linear', t('Cộng dần', 'Linear', '等差序列')],
            ['growth', t('Nhân dần', 'Growth', '等比序列')],
            ['date', t('Ngày', 'Date', '日期')],
          ],
          'linear',
        );
        const unit = form.select(t('Đơn vị ngày', 'Date unit', '日期单位'), [
          ['day', t('Ngày', 'Day', '日')],
          ['weekday', t('Ngày làm việc', 'Weekday', '工作日')],
          ['month', t('Tháng', 'Month', '月')],
          ['year', t('Năm', 'Year', '年')],
        ]);
        unit.disabled = true;
        type.onChange(() => (unit.disabled = type.value !== 'date'));
        let step!: HTMLInputElement;
        let stop!: HTMLInputElement;
        form.row((row) => {
          step = row.text(t('Bước nhảy', 'Step value', '步长值'), '1');
          stop = row.text(t('Giá trị dừng', 'Stop value', '终止值'));
        });
        form.note(
          t(
            'Chuỗi bắt đầu từ ô đầu tiên của vùng chọn. Khi chỉ chọn một ô, nhập giá trị dừng để điền tới giá trị đó.',
            'The series starts from the first cell of the selection. With a single cell selected, enter a stop value to fill up to it.',
            '序列从选区的第一个单元格开始。仅选中单个单元格时，输入终止值以填充至该值。',
          ),
        );
        read = () => ({
          alongRows: direction.value === 'rows',
          kind: (type.value === 'date' ? unit.value : type.value) as FillSteps['kind'],
          step: step.value,
          stop: stop.value,
        });
      },
      submit() {
        const filled = editOrThrow(host, (b) => b.fillSteps!(host.sheet, host.selection, read()));
        if (filled) host.select(filled);
      },
    });
  },
};

export const fillFeatures: readonly Feature[] = [
  {
    id: 'fill-down',
    label: { vi: 'Điền xuống dưới', en: 'Fill Down', zh: '向下填充' },
    icon: 'insert-row',
    menu: 'insert',
    shortcut: 'Ctrl+D',
    edits: true,
    run: (host) => fillFromEdge(host, 'startRow', 'endRow'),
  },
  {
    id: 'fill-right',
    label: { vi: 'Điền sang phải', en: 'Fill Right', zh: '向右填充' },
    icon: 'insert-col',
    menu: 'insert',
    shortcut: 'Ctrl+R',
    edits: true,
    run: (host) => fillFromEdge(host, 'startCol', 'endCol'),
  },
  fillSeries,
];
