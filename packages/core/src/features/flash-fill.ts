/** Flash Fill (Ctrl+E): infers pattern from adjacent examples and fills the target column. Licensed under MIT OR Apache-2.0. */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import { normalizeRange } from '../clipboard.js';
import type { Feature, FeatureHost } from './feature.js';

/** Maps engine/fallback pattern identifiers to clean bilingual human labels (never leaks raw DSL). */
export function localizeFlashFillPattern(pattern: string | undefined, host: FeatureHost): string | null {
  const raw = (pattern ?? '').trim();
  if (!raw) return null;
  const lower = raw.toLowerCase();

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
      }),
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
  label: { vi: 'Điền tự động', en: 'Flash Fill', zh: '快速填充' },
  icon: 'sort-asc',
  menu: 'data',
  shortcut: 'Ctrl+E',
  edits: true,
  isSupported: (backend) => typeof backend.flashFill === 'function',
  run: runFlashFill,
};
