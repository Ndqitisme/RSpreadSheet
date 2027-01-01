/** Hiding and sizing rows and columns. Licensed under MIT OR Apache-2.0. */

import type { IconName } from '@rspreadsheet/theme';
import type { Axis, AxisSpan } from '../backend.js';
import type { Feature, FeatureHost, Localized } from './feature.js';

const spansOf = (host: FeatureHost, axis: Axis): AxisSpan[] =>
  host.selections.map((r) => (axis === 'row' ? [r.startRow, r.endRow] : [r.startCol, r.endCol]));

/** Excel's units: points for heights, characters of the default font for widths. */
const UNITS = {
  row: {
    max: 409,
    fromPx: (px: number) => (px * 72) / 96,
    toPx: (points: number) => (points * 96) / 72,
    title: { vi: 'Chiều cao dòng', en: 'Row Height', zh: '行高' },
    label: { vi: 'Chiều cao (điểm, 0–409)', en: 'Height (points, 0–409)', zh: '行高（磅，0–409）' },
  },
  col: {
    max: 255,
    fromPx: (px: number) => Math.max(0, px - 5) / 7,
    toPx: (chars: number) => chars * 7 + 5,
    title: { vi: 'Độ rộng cột', en: 'Column Width', zh: '列宽' },
    label: { vi: 'Độ rộng (số ký tự, 0–255)', en: 'Width (characters, 0–255)', zh: '列宽（字符数，0–255）' },
  },
} as const;

function openSizeDialog(host: FeatureHost, axis: Axis): void {
  const unit = UNITS[axis];
  const { backend, sheet, activeCell } = host;
  const px =
    axis === 'row' ? backend.getRowHeightPx(sheet, activeCell.row) : backend.getColWidthPx(sheet, activeCell.col);
  const comma = host.locale.startsWith('vi');
  const shown = String(Math.round(unit.fromPx(px) * 100) / 100);
  let input!: HTMLInputElement;
  host.openDialog({
    title: host.say(unit.title),
    widthPx: 320,
    build(form) {
      input = form.text(host.say(unit.label), comma ? shown.replace('.', ',') : shown);
      input.select();
    },
    submit() {
      const text = input.value.trim().replace(comma ? ',' : '', comma ? '.' : '');
      const size = text === '' ? NaN : Number(text);
      if (!(size >= 0 && size <= unit.max)) {
        return host.say({
          vi: 'Nhập số từ 0 đến {0}.',
          en: 'Enter a number from 0 to {0}.',
          zh: '请输入 0 到 {0} 之间的数值。',
          values: [unit.max],
        });
      }
      const spans = spansOf(host, axis);
      host.edit((b) => {
        if (size === 0) b.setHidden!(sheet, axis, spans, true);
        else b.setAxisSize!(sheet, axis, spans, unit.toPx(size));
      });
    },
  });
}

const command = (
  id: string,
  axis: Axis,
  icon: IconName,
  label: Localized,
  run: (host: FeatureHost) => void,
  shortcut?: string,
): Feature => ({
  id,
  label,
  icon,
  menu: 'format',
  contexts: [axis === 'row' ? 'row-header' : 'col-header'],
  ...(shortcut ? { shortcut } : {}),
  edits: true,
  isSupported: (backend) => backend.setHidden !== undefined,
  run,
});

const hide =
  (axis: Axis, hidden: boolean) =>
  (host: FeatureHost): void =>
    void host.edit((b) => b.setHidden!(host.sheet, axis, spansOf(host, axis), hidden));
const autoFit =
  (axis: Axis) =>
  (host: FeatureHost): void =>
    void host.edit((b) => b.autoFit!(host.sheet, axis, spansOf(host, axis)));

export const rowFeatures: readonly Feature[] = [
  command('row-height', 'row', 'insert-row', { vi: 'Chiều cao dòng…', en: 'Row Height…', zh: '行高…' }, (host) =>
    openSizeDialog(host, 'row'),
  ),
  command('fit-rows', 'row', 'wrap', { vi: 'Tự khớp chiều cao dòng', en: 'AutoFit Row Height', zh: '自动调整行高' }, autoFit('row')),
  command('hide-rows', 'row', 'eye-off', { vi: 'Ẩn dòng', en: 'Hide Rows', zh: '隐藏行' }, hide('row', true), 'Ctrl+9'),
  command(
    'unhide-rows',
    'row',
    'eye',
    { vi: 'Hiện dòng ẩn', en: 'Unhide Rows', zh: '取消隐藏行' },
    hide('row', false),
    'Ctrl+Shift+9',
  ),
];

export const columnFeatures: readonly Feature[] = [
  command('col-width', 'col', 'insert-col', { vi: 'Độ rộng cột…', en: 'Column Width…', zh: '列宽…' }, (host) =>
    openSizeDialog(host, 'col'),
  ),
  command('fit-cols', 'col', 'wrap', { vi: 'Tự khớp độ rộng cột', en: 'AutoFit Column Width', zh: '自动调整列宽' }, autoFit('col')),
  command('hide-cols', 'col', 'eye-off', { vi: 'Ẩn cột', en: 'Hide Columns', zh: '隐藏列' }, hide('col', true), 'Ctrl+0'),
  command(
    'unhide-cols',
    'col',
    'eye',
    { vi: 'Hiện cột ẩn', en: 'Unhide Columns', zh: '取消隐藏列' },
    hide('col', false),
    'Ctrl+Shift+0',
  ),
];
