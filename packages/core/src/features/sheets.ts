/** Copying, ordering, hiding and colouring sheets, from the menu of their tabs. Licensed under MIT OR Apache-2.0. */

import type { IconName } from '@rspreadsheet/theme';
import type { SheetBackend } from '../backend.js';
import { neighbourSheet } from '../input-controller.js';
import { editOrThrow, type Feature, type FeatureHost, type Localized } from './feature.js';

const command = (
  id: string,
  icon: IconName,
  label: Localized,
  run: (host: FeatureHost, sheet: number) => void,
  isEnabled?: (backend: SheetBackend, sheet: number) => boolean,
): Feature => ({
  id,
  label,
  icon,
  contexts: ['sheet-tab'],
  edits: true,
  isSupported: (backend) => backend.moveSheet !== undefined,
  ...(isEnabled ? { isEnabled: (host, tab) => isEnabled(host.backend, tab ?? host.sheet) } : {}),
  run: (host, tab) => run(host, tab ?? host.sheet),
});

function moveBy(step: 1 | -1) {
  return [
    (host: FeatureHost, sheet: number): void => {
      const to = neighbourSheet(host.backend, step, sheet);
      if (to === null) return;
      host.edit((b) => {
        b.setActiveSheetIndex(sheet);
        b.moveSheet!(sheet, to);
      });
    },
    (backend: SheetBackend, sheet: number): boolean => neighbourSheet(backend, step, sheet) !== null,
  ] as const;
}

function openUnhideDialog(host: FeatureHost): void {
  const hidden = host.backend.listSheets().filter((sheet) => sheet.hidden);
  let choice!: { readonly value: string };
  host.openDialog({
    title: host.say({ vi: 'Hiện trang tính', en: 'Unhide Sheet' }),
    okLabel: host.say({ vi: 'Hiện', en: 'Unhide' }),
    build(form) {
      choice = form.choice(
        host.say({ vi: 'Trang tính đang ẩn', en: 'Hidden sheets' }),
        hidden.map((sheet) => [String(sheet.id), sheet.name]),
        String(hidden[0]?.id),
      );
    },
    submit() {
      editOrThrow(host, (b) => {
        const index = b.listSheets().findIndex((sheet) => String(sheet.id) === choice.value);
        if (index < 0) return;
        b.setSheetHidden!(index, false);
        b.setActiveSheetIndex(index);
      });
    },
  });
}

function openColorDialog(host: FeatureHost, sheet: number): void {
  const setColor = (color: string | null): void => void host.edit((b) => b.setSheetTabColor!(sheet, color));
  let color!: HTMLInputElement;
  host.openDialog({
    title: host.say({ vi: 'Màu thẻ trang tính', en: 'Tab Color' }),
    widthPx: 320,
    build(form) {
      const current = host.backend.listSheets()[sheet]?.tabColor;
      color = form.color(host.say({ vi: 'Màu', en: 'Color' }), current ?? '#1d6ad0');
    },
    submit: () => setColor(color.value),
    secondary: { label: host.say({ vi: 'Không màu', en: 'No Color' }), run: () => setColor(null) },
  });
}

const hasOtherVisible = (backend: SheetBackend): boolean =>
  backend.listSheets().filter((sheet) => !sheet.hidden).length > 1;

export const sheetFeatures: readonly Feature[] = [
  command('duplicate-sheet', 'copy', { vi: 'Nhân bản trang tính', en: 'Duplicate Sheet' }, (host, sheet) =>
    host.edit((b) => b.duplicateSheet!(sheet)),
  ),
  command('move-sheet-left', 'arrow-left', { vi: 'Chuyển sang trái', en: 'Move Left' }, ...moveBy(-1)),
  command('move-sheet-right', 'arrow-right', { vi: 'Chuyển sang phải', en: 'Move Right' }, ...moveBy(1)),
  command('sheet-color', 'fill-color', { vi: 'Màu thẻ…', en: 'Tab Color…' }, openColorDialog),
  command(
    'hide-sheet',
    'eye-off',
    { vi: 'Ẩn trang tính', en: 'Hide Sheet' },
    (host, sheet) => host.edit((b) => b.setSheetHidden!(sheet, true)),
    hasOtherVisible,
  ),
  command('unhide-sheet', 'eye', { vi: 'Hiện trang tính ẩn…', en: 'Unhide Sheet…' }, openUnhideDialog, (backend) =>
    backend.listSheets().some((sheet) => sheet.hidden),
  ),
];
