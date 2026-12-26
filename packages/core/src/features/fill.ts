/** Fill Down, Fill Right and the Fill Series dialog. Licensed under MIT OR Apache-2.0. */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { FillMode, FillSteps } from '../backend.js';
import { editOrThrow, type Feature, type FeatureHost, type Localized } from './feature.js';

/** What the button beside a finished fill offers. */
export const FILL_OPTIONS: readonly (readonly [FillMode, Localized])[] = [
  ['copy', { vi: 'Sao chép ô', en: 'Copy Cells' }],
  ['series', { vi: 'Điền chuỗi', en: 'Fill Series' }],
  ['formats', { vi: 'Chỉ điền định dạng', en: 'Fill Formatting Only' }],
  ['values', { vi: 'Điền không kèm định dạng', en: 'Fill Without Formatting' }],
];

/** Copies the first row or column over the selection; a single one is filled from its neighbour. */
function fillFromEdge(host: FeatureHost, start: 'startRow' | 'startCol', end: 'endRow' | 'endCol'): void {
  host.edit((b) => {
    for (const range of host.selections) {
      const target: CellRange =
        range[start] === range[end] ? { ...range, [start]: Math.max(0, range[start] - 1) } : range;
      b.fillRange(host.sheet, { ...target, [end]: target[start] }, target);
    }
  });
}

const fillSeries: Feature = {
  id: 'fill-series',
  label: { vi: 'Điền chuỗi…', en: 'Fill Series…' },
  icon: 'sort-asc',
  menu: 'insert',
  edits: true,
  isSupported: (backend) => backend.fillSteps !== undefined,
  run(host) {
    const t = (vi: string, en: string): string => host.say({ vi, en });
    const { startRow, startCol, endRow, endCol } = host.selection;
    let read: () => FillSteps;
    host.openDialog({
      title: t('Điền chuỗi', 'Fill Series'),
      build(form) {
        const direction = form.choice(
          t('Chuỗi theo', 'Series in'),
          [
            ['cols', t('Cột', 'Columns')],
            ['rows', t('Dòng', 'Rows')],
          ],
          endCol - startCol > endRow - startRow ? 'rows' : 'cols',
        );
        const type = form.choice(
          t('Loại', 'Type'),
          [
            ['linear', t('Cộng dần', 'Linear')],
            ['growth', t('Nhân dần', 'Growth')],
            ['date', t('Ngày', 'Date')],
          ],
          'linear',
        );
        const unit = form.select(t('Đơn vị ngày', 'Date unit'), [
          ['day', t('Ngày', 'Day')],
          ['weekday', t('Ngày làm việc', 'Weekday')],
          ['month', t('Tháng', 'Month')],
          ['year', t('Năm', 'Year')],
        ]);
        unit.disabled = true;
        type.onChange(() => (unit.disabled = type.value !== 'date'));
        let step!: HTMLInputElement;
        let stop!: HTMLInputElement;
        form.row((row) => {
          step = row.text(t('Bước nhảy', 'Step value'), '1');
          stop = row.text(t('Giá trị dừng', 'Stop value'));
        });
        form.note(
          t(
            'Chuỗi bắt đầu từ ô đầu tiên của vùng chọn. Khi chỉ chọn một ô, nhập giá trị dừng để điền tới giá trị đó.',
            'The series starts from the first cell of the selection. With a single cell selected, enter a stop value to fill up to it.',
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
    label: { vi: 'Điền xuống dưới', en: 'Fill Down' },
    icon: 'insert-row',
    menu: 'insert',
    shortcut: 'Ctrl+D',
    edits: true,
    run: (host) => fillFromEdge(host, 'startRow', 'endRow'),
  },
  {
    id: 'fill-right',
    label: { vi: 'Điền sang phải', en: 'Fill Right' },
    icon: 'insert-col',
    menu: 'insert',
    shortcut: 'Ctrl+R',
    edits: true,
    run: (host) => fillFromEdge(host, 'startCol', 'endCol'),
  },
  fillSeries,
];
