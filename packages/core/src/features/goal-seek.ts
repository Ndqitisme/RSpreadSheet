/** Goal Seek: finds the input that gives a formula a wanted result. Licensed under MIT OR Apache-2.0. */

import type { CellCoord } from '@rspreadsheet/plugin-sdk';
import { formatCellAddress, parseCellAddress } from '../clipboard.js';
import type { Feature, FeatureHost } from './feature.js';

function openGoalSeek(host: FeatureHost): void {
  const { backend, sheet, activeCell } = host;
  const isFormula = ({ row, col }: CellCoord): boolean => backend.getCellSnapshot(sheet, row, col).formula !== undefined;
  let formula!: HTMLInputElement;
  let goal!: HTMLInputElement;
  let input!: HTMLInputElement;

  host.openDialog({
    title: host.say({ vi: 'Tìm mục tiêu', en: 'Goal Seek', zh: '单变量求解' }),
    build(form) {
      const start = isFormula(activeCell) ? formatCellAddress(activeCell.row, activeCell.col) : '';
      formula = form.range(host.say({ vi: 'Ô công thức', en: 'Set cell', zh: '目标单元格' }), start, {
        mode: 'cell',
      });
      goal = form.text(host.say({ vi: 'Kết quả cần đạt', en: 'To value', zh: '目标值' }));
      input = form.range(
        host.say({ vi: 'Bằng cách thay đổi ô', en: 'By changing cell', zh: '可变单元格' }),
        '',
        { mode: 'cell' },
      );
      formula.placeholder = 'C10';
      input.placeholder = 'B4';
      goal.inputMode = 'decimal';
    },
    submit() {
      const from = parseCellAddress(formula.value.replace(/\$/g, ''));
      if (!from || !isFormula(from)) {
        return host.say({
          vi: 'Nhập địa chỉ một ô có công thức, ví dụ B4.',
          en: 'Enter the address of a cell with a formula, such as B4.',
          zh: '请输入包含公式的单元格地址，例如 B4。',
        });
      }
      const wanted = backend.parseNumber!(goal.value);
      if (wanted === null) {
        return host.say({
          vi: 'Nhập kết quả cần đạt bằng số.',
          en: 'Enter the wanted result as a number.',
          zh: '请以数字形式输入目标值。',
        });
      }
      const change = parseCellAddress(input.value.replace(/\$/g, ''));
      if (!change || isFormula(change)) {
        return host.say({
          vi: 'Nhập địa chỉ một ô chứa số, không có công thức.',
          en: 'Enter the address of a cell with a number, not a formula.',
          zh: '请输入不含公式的数值单元格地址。',
        });
      }
      const found = host.edit((b) => b.goalSeek!(sheet, from, wanted, change));
      if (found === undefined) return;
      if (found === null) {
        return host.say({
          vi: 'Không tìm được giá trị phù hợp. Kiểm tra công thức có dùng ô thay đổi, hoặc nhập giá trị ban đầu gần kết quả hơn.',
          en: 'No solution was found. Check that the formula uses the changing cell, or start from a value closer to the result.',
          zh: '未找到合适解。请检查公式是否引用可变单元格，或输入更接近结果的初始值。',
        });
      }
      host.select({ startRow: change.row, startCol: change.col, endRow: change.row, endCol: change.col });
      const shown = backend.getCellSnapshot(sheet, change.row, change.col).displayText;
      const name = formatCellAddress(change.row, change.col);
      host.notify(
        host.say({
          vi: `Đã đổi ${name} thành ${shown}.`,
          en: `${name} was changed to ${shown}.`,
          zh: `已将 ${name} 更改为 ${shown}。`,
        }),
      );
    },
  });
}

export const goalSeek: Feature = {
  id: 'goal-seek',
  label: { vi: 'Tìm mục tiêu…', en: 'Goal Seek…', zh: '单变量求解…' },
  icon: 'search',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.goalSeek),
  run: openGoalSeek,
};
