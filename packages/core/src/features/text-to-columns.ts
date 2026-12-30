/** Splits the texts of one column into several columns. Licensed under MIT OR Apache-2.0. */

import type { SplitFormat, TextSplit } from '../backend.js';
import { formatRangeAddress, parseRangeAddress } from '../clipboard.js';
import { editFromDialog, selectedTable } from './data-range.js';
import type { DialogForm } from './dialog.js';
import type { Feature, FeatureHost, Localized } from './feature.js';

const PREVIEW_ROWS = 8;

const DELIMITERS: readonly (readonly [char: string, name: Localized])[] = [
  ['\t', { vi: 'Tab', en: 'Tab', zh: '制表符' }],
  [';', { vi: 'Dấu chấm phẩy', en: 'Semicolon', zh: '分号' }],
  [',', { vi: 'Dấu phẩy', en: 'Comma', zh: '逗号' }],
  [' ', { vi: 'Khoảng trắng', en: 'Space', zh: '空格' }],
];

const FORMATS: readonly (readonly [SplitFormat, Localized])[] = [
  ['general', { vi: 'Chung', en: 'General', zh: '常规' }],
  ['text', { vi: 'Văn bản', en: 'Text', zh: '文本' }],
  ['dmy', { vi: 'Ngày: ngày/tháng/năm', en: 'Date: DMY', zh: '日期：日/月/年' }],
  ['mdy', { vi: 'Ngày: tháng/ngày/năm', en: 'Date: MDY', zh: '日期：月/日/年' }],
  ['ymd', { vi: 'Ngày: năm/tháng/ngày', en: 'Date: YMD', zh: '日期：年/月/日' }],
  ['skip', { vi: 'Bỏ qua cột', en: 'Skip column', zh: '忽略此列' }],
];

/**
 * The first rows in a fixed-pitch font. A click between two characters adds a column break there or
 * removes it.
 */
function drawRuler(form: DialogForm, lines: readonly string[], breaks: readonly number[], toggle: (at: number) => void): void {
  const ruler = document.createElement('div');
  ruler.className = 'rs-split-ruler';
  const text = document.createElement('pre');
  text.textContent = lines.join('\n');
  ruler.append(text);
  for (const at of breaks) {
    const line = document.createElement('i');
    line.style.left = `${at}ch`;
    text.append(line);
  }
  text.addEventListener('click', (event) => {
    const probe = document.createElement('span');
    probe.textContent = '0'.repeat(20);
    text.append(probe);
    const width = probe.getBoundingClientRect().width / 20;
    probe.remove();
    const at = Math.round((event.clientX - text.getBoundingClientRect().left) / width);
    if (at > 0) toggle(at);
  });
  form.body.append(ruler);
}

function openTextToColumns(host: FeatureHost): void {
  const { backend, sheet, selection, activeCell } = host;
  const { range } = selectedTable(host);
  const merged = backend
    .listMergedRegions(sheet)
    .some((m) => m.startRow === selection.startRow && m.startCol === selection.startCol && m.endCol === selection.endCol);
  if (selection.startCol !== selection.endCol && !merged) {
    host.notify(
      host.say({
        vi: 'Chỉ tách được một cột mỗi lần. Chọn các ô trong một cột, sau đó chạy lại lệnh.',
        en: 'Only one column can be split at a time. Select cells in one column, then run the command again.',
        zh: '每次只能拆分一列。请选择单列中的单元格，然后重新执行该命令。',
      }),
    );
    return;
  }
  const source = { ...range, startCol: activeCell.col, endCol: activeCell.col };
  const preview = (split: TextSplit, target = { row: source.startRow, col: source.startCol }) =>
    backend.previewTextSplit!(sheet, source, split, target, PREVIEW_ROWS);
  const whole: TextSplit = { delimiters: '', mergeDelimiters: false, quote: '', breaks: [], formats: [] };
  const lines = preview(whole).rows.map((row) => row[0] ?? '');
  if (lines.every((line) => line === '')) {
    host.notify(
      host.say({
        vi: 'Chọn các ô có nội dung cần tách, sau đó chạy lại lệnh.',
        en: 'Select the cells to split, then run the command again.',
        zh: '请选择包含待拆分内容的单元格，然后重新执行该命令。',
      }),
    );
    return;
  }

  const guess = DELIMITERS.find(([char]) => lines.some((line) => line.includes(char)))?.[0];
  let maxDataLen = Math.max(1, ...lines.map((line) => Array.from(line).length));
  const scanEnd = Math.min(source.endRow, source.startRow + 200);
  for (let r = source.startRow; r <= scanEnd; r++) {
    const len = Array.from(backend.getCellSnapshot(sheet, r, source.startCol).displayText).length;
    if (len > maxDataLen) maxDataLen = len;
  }
  const maxBreak = Math.min(1024, Math.max(1, maxDataLen));
  const normalizeBreaks = (raw: readonly number[]): number[] => {
    const unique = new Set<number>();
    for (const at of raw) {
      if (Number.isFinite(at) && at > 0) {
        unique.add(Math.min(maxBreak, Math.trunc(at)));
      }
    }
    return Array.from(unique).sort((a, b) => a - b);
  };
  let formats: SplitFormat[] = [];
  let breaks: number[] = [];
  let read!: () => { readonly split: TextSplit; readonly target: ReturnType<typeof parseRangeAddress> };

  host.openDialog({
    title: host.say({ vi: 'Tách văn bản thành cột', en: 'Text to Columns', zh: '分列' }),
    widthPx: 640,
    build(form) {
      const kind = form.choice(
        `${host.say({ vi: 'Cách tách', en: 'Split', zh: '拆分方式' })} ${formatRangeAddress(source)}`,
        [
          ['delimited', host.say({ vi: 'Theo ký tự phân tách', en: 'Delimited', zh: '分隔符号' })],
          ['fixed', host.say({ vi: 'Theo độ rộng cố định', en: 'Fixed width', zh: '固定宽度' })],
        ],
        'delimited',
      );
      const delimited = form.group();
      let checks!: HTMLInputElement[];
      let other!: HTMLInputElement;
      delimited.form.row((row) => {
        checks = DELIMITERS.map(([char, name]) => row.check(host.say(name), char === guess));
      }).classList.add('rs-field-wrap');
      let quote!: HTMLSelectElement;
      delimited.form.row((row) => {
        other = row.text(host.say({ vi: 'Ký tự khác', en: 'Other', zh: '其他字符' }), '', 1);
        quote = row.select(host.say({ vi: 'Dấu bao văn bản', en: 'Text qualifier', zh: '文本识别符号' }), [
          ['"', '"'],
          ["'", "'"],
          ['', host.say({ vi: '(không có)', en: '{none}', zh: '（无）' })],
        ]);
      });
      const merge = delimited.form.check(
        host.say({ vi: 'Coi các dấu phân tách liền nhau là một', en: 'Treat consecutive delimiters as one', zh: '连续分隔符号视为单个处理' }),
        guess === ' ',
      );

      const fixed = form.group();
      const positions = fixed.form.text(
        host.say({
          vi: 'Vị trí cắt, tính theo số ký tự (ví dụ: 4, 10). Bấm vào dữ liệu bên dưới để thêm hoặc xóa vị trí',
          en: 'Break positions in characters (for example 4, 10). Click in the data below to add or remove a position',
          zh: '分列位置（按字符数，例如 4, 10）。点击下方数据可添加或删除分列线',
        }),
      );
      const ruler = fixed.form.group();
      const drawRulerAgain = (): void => {
        ruler.clear();
        drawRuler(ruler.form, lines, breaks, (at) => {
          const clamped = Math.min(maxBreak, Math.max(1, Math.trunc(at)));
          breaks = breaks.includes(clamped)
            ? breaks.filter((b) => b !== clamped)
            : normalizeBreaks([...breaks, clamped]);
          positions.value = breaks.join(', ');
          redraw();
        });
      };

      const target = form.range(
        host.say({ vi: 'Ô đích', en: 'Destination', zh: '目标区域' }),
        formatRangeAddress({ ...source, endRow: source.startRow }),
        { mode: 'cell' },
      );
      const warning = form.note('');
      warning.classList.add('rs-dialog-warning');
      warning.setAttribute('role', 'status');
      const table = form.group();

      read = () => ({
        split: {
          delimiters: DELIMITERS.map(([char], i) => (checks[i]!.checked ? char : '')).join('') + other.value,
          mergeDelimiters: merge.checked,
          quote: quote.value,
          breaks: kind.value === 'fixed' ? breaks : null,
          formats,
        },
        target: parseRangeAddress(target.value.replace(/\$/g, '')),
      });

      const warn = (replaced: number): void => {
        warning.hidden = replaced === 0;
        warning.textContent = host.say({
          vi: `${replaced} ô đang có dữ liệu sẽ bị ghi đè. Đổi ô đích để giữ lại dữ liệu này.`,
          en: `${replaced} cells that hold data will be replaced. Change the destination to keep them.`,
          zh: `将覆盖 ${replaced} 个已有数据的单元格。请更改目标区域以保留原数据。`,
        });
      };
      const count = (): ReturnType<typeof preview> => {
        const { split, target: to } = read();
        const result = preview(split, to ? { row: to.startRow, col: to.startCol } : undefined);
        warn(result.replaced);
        return result;
      };
      const redraw = (): void => {
        delimited.element.hidden = kind.value === 'fixed';
        fixed.element.hidden = !delimited.element.hidden;
        if (!fixed.element.hidden) drawRulerAgain();
        const { rows, columns } = count();
        formats = Array.from({ length: columns }, (_, i) => formats[i] ?? 'general');
        const heads = formats.map((format, i) => {
          const select = document.createElement('select');
          select.className = 'rs-select';
          select.setAttribute('aria-label', host.say({ vi: `Định dạng cột ${i + 1}`, en: `Format of column ${i + 1}`, zh: `第 ${i + 1} 列格式` }));
          for (const [id, name] of FORMATS) select.append(new Option(host.say(name), id, false, id === format));
          select.addEventListener('change', () => {
            formats[i] = select.value as SplitFormat;
            count();
          });
          return select;
        });
        table.clear();
        table.form.table(heads, rows);
      };
      kind.onChange(redraw);
      for (const input of [...checks, merge, quote]) input.addEventListener('change', redraw);
      other.addEventListener('input', redraw);
      positions.addEventListener('input', () => {
        breaks = normalizeBreaks((positions.value.match(/\d+/g) ?? []).map(Number));
        redraw();
      });
      target.addEventListener('input', () => count());
      redraw();
    },
    submit() {
      const { split, target } = read();
      if (!target) {
        return host.say({
          vi: 'Nhập địa chỉ ô đích, ví dụ: C2.',
          en: 'Enter the destination cell, for example C2.',
          zh: '请输入目标单元格地址，例如 C2。',
        });
      }
      const fmts = split.formats ?? [];
      if (fmts.length > 0 && fmts.every((format) => format === 'skip')) {
        return host.say({ vi: 'Giữ lại ít nhất một cột.', en: 'Keep at least one column.', zh: '请至少保留一列。' });
      }
      editFromDialog(host, (b) => b.splitText!(sheet, source, split, { row: target.startRow, col: target.startCol }));
    },
  });
}

export const textToColumns: Feature = {
  id: 'text-to-columns',
  label: { vi: 'Tách văn bản thành cột…', en: 'Text to Columns…', zh: '分列…' },
  icon: 'table',
  menu: 'data',
  edits: true,
  isSupported: (backend) => Boolean(backend.splitText && backend.previewTextSplit),
  run: openTextToColumns,
};
