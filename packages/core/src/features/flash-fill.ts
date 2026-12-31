/** Flash Fill (Ctrl+E): infers pattern from adjacent examples and fills the target column. Licensed under MIT OR Apache-2.0. */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { FlashFillResult } from '../backend.js';
import { colIndexToLetters, normalizeRange } from '../clipboard.js';
import type { Feature, FeatureHost } from './feature.js';

/** Maps engine/fallback pattern identifiers to clean bilingual human labels (never leaks raw DSL). */
export function localizeFlashFillPattern(pattern: string | undefined, host: FeatureHost): string | null {
  const raw = (pattern ?? '').trim();
  if (!raw) return null;
  const lower = raw.toLowerCase();

  if (lower === 'conditional') {
    return host.say({ vi: 'theo điều kiện', en: 'by condition', zh: '按条件' });
  }
  if (lower === 'email-domain' || lower.includes('domain')) {
    return host.say({ vi: 'tách tên miền', en: 'email domain', zh: '提取邮箱域名' });
  }
  if (lower === 'extract-email-user' || (lower.includes('email') && lower.includes('user'))) {
    return host.say({ vi: 'tách tên đăng nhập', en: 'email username', zh: '提取邮箱用户名' });
  }
  if (lower === 'split' || lower.startsWith('split') || lower.startsWith('token(')) {
    return host.say({ vi: 'tách từ', en: 'split text', zh: '拆分文本' });
  }
  if (lower === 'combine' || lower.startsWith('combine') || lower.startsWith('template(')) {
    return host.say({ vi: 'ghép cột', en: 'combine columns', zh: '合并列' });
  }
  if (lower === 'initials' || lower.includes('initial')) {
    return host.say({ vi: 'chữ cái đầu', en: 'initials', zh: '提取首字母' });
  }
  if (
    lower === 'case' ||
    lower === 'upper' ||
    lower === 'lower' ||
    lower === 'title' ||
    lower === 'sentence' ||
    lower === 'uppercase' ||
    lower === 'lowercase' ||
    lower === 'title case' ||
    lower === 'sentence case'
  ) {
    return host.say({ vi: 'đổi kiểu chữ', en: 'change case', zh: '更改大小写' });
  }
  if (lower === 'trim' || lower.startsWith('trim')) {
    return host.say({ vi: 'cắt khoảng trắng', en: 'trim text', zh: '清除空格' });
  }
  if (lower === 'digits' || lower.includes('digit')) {
    return host.say({ vi: 'trích chữ số', en: 'extract digits', zh: '提取数字' });
  }
  if (lower === 'date-reformat' || lower.includes('date')) {
    return host.say({ vi: 'định dạng ngày', en: 'reformat date', zh: '重排日期格式' });
  }
  if (lower === 'number-format' || lower === 'pad' || lower === 'unpad') {
    return host.say({ vi: 'định dạng số', en: 'format number', zh: '格式化数字' });
  }
  if (lower === 'between' || lower.includes('bracket')) {
    return host.say({ vi: 'trích trong ngoặc', en: 'extract delimited', zh: '提取括号内容' });
  }
  if (lower === 'letters' || lower === 'alpha') {
    return host.say({ vi: 'trích chữ cái', en: 'extract letters', zh: '提取字母' });
  }
  if (lower === 'wrap' || lower.startsWith('wrap(')) {
    return host.say({ vi: 'thêm tiền tố/hậu tố', en: 'add prefix/suffix', zh: '添加前后缀' });
  }
  if (
    lower === 'extract' ||
    lower.startsWith('left(') ||
    lower.startsWith('right(') ||
    lower.startsWith('substr') ||
    lower.startsWith('slice')
  ) {
    return host.say({ vi: 'trích xuất mẫu', en: 'extract pattern', zh: '提取模式' });
  }
  // Never leak raw DSL / debug expressions containing parentheses, quotes, or `col N`
  if (/[()"']|\bcol\s*\d/i.test(raw)) {
    return null;
  }
  return host.say({ vi: 'nhận diện mẫu', en: 'pattern detected', zh: '已识别模式' });
}

function clampFlashFillSelection(host: FeatureHost): CellRange {
  const norm = normalizeRange(host.selection);
  const last = host.backend.getLastUsedCell(host.sheet);
  return {
    startRow: norm.startRow,
    startCol: norm.startCol,
    endRow: Math.min(norm.endRow, Math.max(norm.startRow, last.row)),
    endCol: Math.min(norm.endCol, Math.max(norm.startCol, last.col)),
  };
}

/** Up to this many uncertain cells are named one by one. */
const MAX_NAMED_CELLS = 6;

/** Tells which filled cells to check and how many rows were left, when there are any. */
function describeDoubts(result: FlashFillResult, host: FeatureHost): string {
  const { uncertain = 0, uncertainRows = [], skipped = 0, checkRow, appliedRange } = result;
  let text = '';
  if (uncertain > 0 && appliedRange && checkRow !== undefined && checkRow !== null) {
    const column = colIndexToLetters(appliedRange.startCol);
    const cell = `${column}${checkRow + 1}`;
    const isShort = uncertain > 1 && uncertain <= MAX_NAMED_CELLS && uncertainRows.length === uncertain;
    const cells = uncertainRows.slice(0, MAX_NAMED_CELLS).map((row) => `${column}${row + 1}`).join(', ');
    text += isShort ? host.say({
      vi: ` ${uncertain} ô chưa chắc (${cells}): nếu sai, sửa một ô rồi nhấn Ctrl+E để điền lại.`,
      en: ` ${uncertain} cells are uncertain (${cells}): if one is wrong, correct it and press Ctrl+E to fill again.`,
      zh: ` ${uncertain} 个单元格不确定（${cells}）：如有错误，请改正其中一个，再按 Ctrl+E 重新填充。`,
    }) : host.say({
      vi: ` ${uncertain} ô chưa chắc, bắt đầu từ ${cell}: nếu sai, sửa một ô rồi nhấn Ctrl+E để điền lại.`,
      en: ` ${uncertain} cells are uncertain, starting at ${cell}: if one is wrong, correct it and press Ctrl+E to fill again.`,
      zh: ` ${uncertain} 个单元格不确定，从 ${cell} 开始：如有错误，请改正其中一个，再按 Ctrl+E 重新填充。`,
    });
  }
  if (skipped > 0) {
    text += host.say({
      vi: ` Bỏ qua ${skipped} dòng không khớp mẫu.`,
      en: ` Skipped ${skipped} rows that do not fit the pattern.`,
      zh: ` 已跳过 ${skipped} 行不符合模式的数据。`,
    });
  }
  return text;
}

export function runFlashFill(host: FeatureHost): void {
  const targetRange = clampFlashFillSelection(host);
  const result = host.edit((b) => b.flashFill!(host.sheet, targetRange));
  if (!result) return;
  if (result.filled > 0) {
    if (result.appliedRange) {
      host.select(result.appliedRange);
    }
    const label = localizeFlashFillPattern(result.pattern, host);
    const suffix = label ? ` (${label})` : '';
    host.notify(
      host.say({
        vi: `Đã điền tự động ${result.filled} ô${suffix}.`,
        en: `Flash Fill filled ${result.filled} cells${suffix}.`,
        zh: `快速填充已完成 ${result.filled} 个单元格${suffix}。`,
      }) + describeDoubts(result, host),
    );
  } else {
    host.notify(
      host.say({
        vi: 'Chưa nhận diện được mẫu điền. Nhập 1–2 ví dụ mẫu cạnh dữ liệu nguồn, sau đó nhấn Ctrl+E.',
        en: 'No pattern detected. Enter 1–2 examples next to the source column, then press Ctrl+E.',
        zh: '未检测到填充模式。请在源数据列旁输入 1–2 个示例，然后按 Ctrl+E。',
      }),
    );
  }
}

export const flashFill: Feature = {
  id: 'flash-fill',
  label: { vi: 'Điền nhanh', en: 'Flash Fill', zh: '快速填充' },
  icon: 'sort-asc',
  menu: 'data',
  shortcut: 'Ctrl+E',
  edits: true,
  isSupported: (backend) => typeof backend.flashFill === 'function',
  run: runFlashFill,
};
