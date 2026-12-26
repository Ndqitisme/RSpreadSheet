/** Paste Special: which parts of the copied cells to paste, and how. Licensed under MIT OR Apache-2.0. */

import type { PasteOptions } from '../backend.js';
import type { Feature } from './feature.js';

export const pasteSpecial: Feature = {
  id: 'paste-special',
  label: { vi: 'Dán đặc biệt…', en: 'Paste Special…' },
  icon: 'paste',
  menu: 'insert',
  contexts: ['cell', 'row-header', 'col-header'],
  shortcut: 'Ctrl+Alt+V',
  edits: true,
  isSupported: (backend) => backend.paste !== undefined,
  run(host) {
    const t = (vi: string, en: string): string => host.say({ vi, en });
    let read: () => PasteOptions;
    host.openDialog({
      title: t('Dán đặc biệt', 'Paste Special'),
      widthPx: 460,
      build(form) {
        const what = form.choice(
          t('Dán', 'Paste'),
          [
            ['all', t('Tất cả', 'All')],
            ['formulas', t('Công thức', 'Formulas')],
            ['values', t('Giá trị', 'Values')],
            ['formats', t('Định dạng', 'Formats')],
            ['comments', t('Ghi chú', 'Notes')],
            ['validation', t('Quy tắc kiểm tra dữ liệu', 'Validation')],
            ['widths', t('Độ rộng cột', 'Column widths')],
            ['values-number-formats', t('Giá trị và định dạng số', 'Values and number formats')],
            ['all-but-borders', t('Tất cả trừ viền', 'All except borders')],
          ],
          'all',
        );
        const operation = form.choice(
          t('Phép tính với giá trị trong ô đích', 'Operation with the values in the destination'),
          [
            ['none', t('Không', 'None')],
            ['add', t('Cộng', 'Add')],
            ['subtract', t('Trừ', 'Subtract')],
            ['multiply', t('Nhân', 'Multiply')],
            ['divide', t('Chia', 'Divide')],
          ],
          'none',
        );
        let skipBlanks!: HTMLInputElement;
        let transpose!: HTMLInputElement;
        form.row((row) => {
          skipBlanks = row.check(t('Bỏ qua ô trống', 'Skip blanks'));
          transpose = row.check(t('Chuyển dòng thành cột', 'Transpose'));
        });
        read = () => ({
          what: what.value as PasteOptions['what'],
          operation: operation.value as PasteOptions['operation'],
          skipBlanks: skipBlanks.checked,
          transpose: transpose.checked,
        });
      },
      async submit() {
        if (await host.paste(read())) return;
        return t(
          'Bộ nhớ tạm trống. Sao chép vùng ô, sau đó chọn "Dán đặc biệt".',
          'The clipboard is empty. Copy cells, then choose "Paste Special".',
        );
      },
    });
  },
};
