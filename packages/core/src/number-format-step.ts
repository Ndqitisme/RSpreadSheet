/**
 * Excel-standard Font Size Stepping (`8..72` + `10pt` steps above `72`) and
 * Number Format Decimal Stepping (`decimal-inc` / `decimal-dec`) preserving Date/Time
 * (safe no-op), Currency symbols, Accounting parentheses, colors, and grouping.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { ClipboardCellStyle } from './clipboard.js';

export const EXCEL_FONT_SIZE_STEPS = [
  8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72,
] as const;

const EXCEL_MIN_FONT_PT = 1;
const EXCEL_MAX_FONT_PT = 409;

/**
 * Steps a cell's font size up (`+1`) or down (`-1`) following Microsoft Excel's Ribbon `A↑` / `A↓`:
 * - Standard table: `8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72`.
 * - Non-standard intermediate sizes snap to the next higher/lower table entry (`13 -> 14` / `12`, `50 -> 72` / `48`).
 * - Above `72pt`, steps by `10pt` multiples up to `409pt`, and shrinks back through `72pt`.
 */
export function stepExcelFontSizePt(
  currentPt: number,
  deltaSteps: 1 | -1,
  steps: readonly number[] = EXCEL_FONT_SIZE_STEPS,
): number {
  const cur = Number.isFinite(currentPt) && currentPt > 0 ? currentPt : 11;
  const maxStep = steps[steps.length - 1] ?? 72;
  const minStep = steps[0] ?? 8;

  if (deltaSteps > 0) {
    for (const s of steps) {
      if (s > cur + 1e-6) return s;
    }
    const nextTen = (Math.floor((cur + 1e-6) / 10) + 1) * 10;
    return Math.min(EXCEL_MAX_FONT_PT, Math.max(maxStep, nextTen));
  }

  if (cur > maxStep + 1e-6) {
    const prevTen = (Math.ceil((cur - 1e-6) / 10) - 1) * 10;
    return Math.max(maxStep, prevTen);
  }
  for (let i = steps.length - 1; i >= 0; i--) {
    const s = steps[i]!;
    if (s < cur - 1e-6) return s;
  }
  return Math.max(EXCEL_MIN_FONT_PT, Math.min(minStep, cur));
}

interface UnquotedCharSpan {
  readonly index: number;
  readonly ch: string;
}

/** Extracts characters outside `"..."`, `\x` escapes, `*x` / `_x` layout pairs, and `[...]` brackets. */
function scanUnquotedFormatChars(
  section: string,
): { readonly chars: readonly UnquotedCharSpan[]; readonly hasElapsedTime: boolean } {
  const chars: UnquotedCharSpan[] = [];
  let hasElapsedTime = false;
  let i = 0;
  while (i < section.length) {
    const ch = section[i]!;
    if (ch === '"') {
      i++;
      while (i < section.length && section[i] !== '"') i++;
      i++;
      continue;
    }
    if ((ch === '\\' || ch === '_' || ch === '*') && i + 1 < section.length) {
      i += 2;
      continue;
    }
    if (ch === '[') {
      const end = section.indexOf(']', i + 1);
      if (end < 0) break;
      const inner = section.slice(i + 1, end).trim();
      if (/^(h+|m+|s+)$/i.test(inner)) {
        hasElapsedTime = true;
      }
      i = end + 1;
      continue;
    }
    chars.push({ index: i, ch });
    i++;
  }
  return { chars, hasElapsedTime };
}

/** Splits an Excel `numFmt` string on top-level `;` section delimiters. */
export function splitExcelFormatSections(code: string): string[] {
  const out: string[] = [];
  let start = 0;
  let i = 0;
  while (i < code.length) {
    const ch = code[i]!;
    if (ch === '"') {
      i++;
      while (i < code.length && code[i] !== '"') i++;
      i++;
      continue;
    }
    if ((ch === '\\' || ch === '_' || ch === '*') && i + 1 < code.length) {
      i += 2;
      continue;
    }
    if (ch === '[') {
      const end = code.indexOf(']', i + 1);
      i = end < 0 ? code.length : end + 1;
      continue;
    }
    if (ch === ';') {
      out.push(code.slice(start, i));
      start = i + 1;
    }
    i++;
  }
  out.push(code.slice(start));
  return out;
}

/** Returns `true` when an Excel `numFmt` code represents a Date, Time, or Text (`@`) format. */
export function isDateOrTimeOrTextFormatCode(code: string): boolean {
  const trimmed = code.trim();
  if (!trimmed) return false;
  const firstSection = splitExcelFormatSections(trimmed)[0] ?? '';
  const { chars, hasElapsedTime } = scanUnquotedFormatChars(firstSection);
  if (hasElapsedTime) return true;
  const raw = chars.map((c) => c.ch).join('').trim();
  if (!raw) return false;
  if (raw === '@') return true;
  const hasDigitPlaceholder = /[0#?]/.test(raw);
  if (hasDigitPlaceholder) return false;
  return /(?:am\/pm|a\/p|[ydhs]|m)/i.test(raw);
}

function countSectionDecimals(section: string): {
  readonly hasNumericPlaceholder: boolean;
  readonly decimals: number;
} {
  const { chars } = scanUnquotedFormatChars(section);
  let hasNumeric = false;
  let dotPos = -1;
  for (let i = 0; i < chars.length; i++) {
    const ch = chars[i]!.ch;
    if (ch === '0' || ch === '#' || ch === '?') {
      hasNumeric = true;
    } else if (ch === '.' && dotPos < 0) {
      dotPos = i;
    }
  }
  if (!hasNumeric || dotPos < 0) {
    return { hasNumericPlaceholder: hasNumeric, decimals: 0 };
  }
  let decimals = 0;
  for (let i = dotPos + 1; i < chars.length; i++) {
    const ch = chars[i]!.ch;
    if (ch === '0' || ch === '#' || ch === '?') decimals++;
    else break;
  }
  return { hasNumericPlaceholder: true, decimals };
}

function updateNumericSectionDecimals(section: string, nextDecimals: number): string {
  const { chars } = scanUnquotedFormatChars(section);
  const placeholders = chars.filter((c) => c.ch === '0' || c.ch === '#' || c.ch === '?');
  if (placeholders.length === 0) return section;

  const dotIdxInChars = chars.findIndex((c) => c.ch === '.');
  const fracZeros = nextDecimals > 0 ? `.${'0'.repeat(nextDecimals)}` : '';

  if (dotIdxInChars >= 0) {
    const dotSrcIdx = chars[dotIdxInChars]!.index;
    let endSrcIdx = dotSrcIdx + 1;
    for (let i = dotIdxInChars + 1; i < chars.length; i++) {
      const item = chars[i]!;
      if (item.ch === '0' || item.ch === '#' || item.ch === '?') {
        endSrcIdx = item.index + 1;
      } else {
        break;
      }
    }
    const hasIntBeforeDot = chars
      .slice(0, dotIdxInChars)
      .some((c) => c.ch === '0' || c.ch === '#' || c.ch === '?');
    const replacement = !hasIntBeforeDot && nextDecimals === 0 ? '0' : fracZeros;
    return `${section.slice(0, dotSrcIdx)}${replacement}${section.slice(endSrcIdx)}`;
  }

  if (nextDecimals === 0) return section;
  const lastPlaceholder = placeholders[placeholders.length - 1]!;
  const insertAt = lastPlaceholder.index + 1;
  return `${section.slice(0, insertAt)}${fracZeros}${section.slice(insertAt)}`;
}

function inferGeneralDecimals(rawValue: string | number | boolean | null, displayText: string): number {
  if (typeof rawValue === 'number' && Number.isFinite(rawValue)) {
    const s = String(rawValue);
    if (!/[eE]/.test(s)) {
      const dot = s.indexOf('.');
      return dot >= 0 ? Math.min(10, s.length - dot - 1) : 0;
    }
  }
  const m = /[.,](\d+)/.exec(displayText.trim());
  return m ? Math.min(10, m[1]!.length) : 0;
}

function resolveDefaultFormatCode(
  style: ClipboardCellStyle & { readonly checkbox?: boolean },
  rawValue: string | number | boolean | null,
  displayText: string,
  localeId: string,
): string {
  const code = style.numberFormatCode?.trim() ?? '';
  if (code && code.toLowerCase() !== 'general') return code;
  const lc = localeId.toLowerCase();
  switch (style.numberFormat) {
    case 'currency':
      if (lc.startsWith('vi')) return '#,##0\\ "₫"';
      if (lc.startsWith('zh')) return '"¥"#,##0.00';
      return '"$"#,##0.00';
    case 'percent':
      return '0.00%';
    case 'number':
      return '#,##0.00';
    default: {
      const dec = inferGeneralDecimals(rawValue, displayText);
      return dec > 0 ? `0.${'0'.repeat(dec)}` : '0';
    }
  }
}

export interface StepDecimalsInput {
  readonly style: ClipboardCellStyle & { readonly checkbox?: boolean };
  readonly rawValue: string | number | boolean | null;
  readonly displayText: string;
  readonly localeId: string;
  readonly delta: 1 | -1;
}

/**
 * Computes the next Excel `numberFormatCode` when clicking Increase/Decrease Decimal,
 * or returns `null` when the operation must be a safe no-op (Date/Time, Text `@`, Checkbox, or already 0 decimals).
 */
export function stepExcelNumberFormatDecimals(input: StepDecimalsInput): string | null {
  const { style, rawValue, displayText, localeId, delta } = input;
  if (style.checkbox) return null;
  if (style.numberFormat === 'date' || style.numberFormat === 'text') return null;
  if (style.numberFormatCode && isDateOrTimeOrTextFormatCode(style.numberFormatCode)) {
    return null;
  }

  const baseCode = resolveDefaultFormatCode(style, rawValue, displayText, localeId);
  if (isDateOrTimeOrTextFormatCode(baseCode)) return null;

  const sections = splitExcelFormatSections(baseCode);
  const firstInfo = countSectionDecimals(sections[0] ?? '');
  if (!firstInfo.hasNumericPlaceholder) return null;

  const nextDecimals = Math.max(0, Math.min(30, firstInfo.decimals + delta));
  if (nextDecimals === firstInfo.decimals && style.numberFormatCode) {
    return null;
  }

  const updated = sections.map((sec, idx) => {
    if (idx >= 3) return sec;
    if (idx === 2) {
      const zeroInfo = countSectionDecimals(sec);
      return zeroInfo.hasNumericPlaceholder ? updateNumericSectionDecimals(sec, nextDecimals) : sec;
    }
    return updateNumericSectionDecimals(sec, nextDecimals);
  });

  const nextCode = updated.join(';');
  return nextCode === style.numberFormatCode ? null : nextCode;
}
