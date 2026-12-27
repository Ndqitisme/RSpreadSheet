/** Paste Special: which parts of the copied cells to paste, and how. Licensed under MIT OR Apache-2.0. */

import type { PasteOptions } from '../backend.js';
import type { Feature } from './feature.js';

export const pasteSpecial: Feature = {
  id: 'paste-special',
  label: { vi: 'Dán đặc biệt…', en: 'Paste Special…', zh: '选择性粘贴…' },
  icon: 'paste',
  menu: 'insert',
  contexts: ['cell', 'row-header', 'col-header'],
  shortcut: 'Ctrl+Alt+V',
  edits: true,
  isSupported: (backend) => backend.paste !== undefined,
  run(host) {
    const t = (vi: string, en: string, zh: string): string => host.say({ vi, en, zh });
    let read: () => PasteOptions;
    host.openDialog({
      title: t('Dán đặc biệt', 'Paste Special', '选择性粘贴'),
      widthPx: 460,
      build(form) {
        const what = form.choice(
          t('Dán', 'Paste', '粘贴'),
          [
            ['all', t('Tất cả', 'All', '全部')],
            ['formulas', t('Công thức', 'Formulas', '公式')],
            ['values', t('Giá trị', 'Values', '数值')],
            ['formats', t('Định dạng', 'Formats', '格式')],
            ['comments', t('Ghi chú', 'Notes', '批注')],
            ['validation', t('Quy tắc kiểm tra dữ liệu', 'Validation', '数据验证')],
            ['widths', t('Độ rộng cột', 'Column widths', '列宽')],
            ['values-number-formats', t('Giá trị và định dạng số', 'Values and number formats', '值和数字格式')],
            ['all-but-borders', t('Tất cả trừ viền', 'All except borders', '边框除外')],
          ],
          'all',
        );
        const operation = form.choice(
          t('Phép tính với giá trị trong ô đích', 'Operation with the values in the destination', '运算'),
          [
            ['none', t('Không', 'None', '无')],
            ['add', t('Cộng', 'Add', '加')],
            ['subtract', t('Trừ', 'Subtract', '减')],
            ['multiply', t('Nhân', 'Multiply', '乘')],
            ['divide', t('Chia', 'Divide', '除')],
          ],
          'none',
        );
        let skipBlanks!: HTMLInputElement;
        let transpose!: HTMLInputElement;
        form.row((row) => {
          skipBlanks = row.check(t('Bỏ qua ô trống', 'Skip blanks', '跳过空单元'));
          transpose = row.check(t('Chuyển dòng thành cột', 'Transpose', '转置'));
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
          '剪贴板为空。请先复制单元格区域，再选择“选择性粘贴”。',
        );
      },
    });
  },
};
