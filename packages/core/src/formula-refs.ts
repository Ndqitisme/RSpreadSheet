/**
 * @rspreadsheet/core — Formula Reference Parser, Colored Reference Palette & Point Mode Insertion
 *
 * Parses A1, range (`A1:C10`), and sheet-qualified (`Sheet2!A1`, `'Kho hàng'!$B$2:$D$8`) references
 * inside active formula drafts (`=...`), assigning deterministic accessible highlight colors for
 * Canvas overlays and Formula Bar indicators, and provides Point Mode caret/selection insertion.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import type { ThemeMode } from '@rspreadsheet/theme';
import {
  EXCEL_MAX_ROWS,
  formatCellAddress,
  formatRangeAddress,
  lettersToColIndex,
  normalizeRange,
  type SupportedLocaleId,
} from './clipboard.js';

export interface FormulaRefColor {
  readonly lightStroke: string;
  readonly lightFill: string;
  readonly darkStroke: string;
  readonly darkFill: string;
}

/** 8 high-contrast, colorblind-conscious accents for formula reference highlights. */
export const FORMULA_REF_PALETTE: readonly FormulaRefColor[] = Object.freeze([
  { lightStroke: '#1D6AD0', lightFill: 'rgba(29, 106, 208, 0.12)', darkStroke: '#6EB0F8', darkFill: 'rgba(110, 176, 248, 0.16)' },
  { lightStroke: '#C2410C', lightFill: 'rgba(194, 65, 12, 0.12)', darkStroke: '#F69D72', darkFill: 'rgba(246, 157, 114, 0.16)' },
  { lightStroke: '#157A45', lightFill: 'rgba(21, 122, 69, 0.12)', darkStroke: '#6CD49B', darkFill: 'rgba(108, 212, 155, 0.16)' },
  { lightStroke: '#7C3AED', lightFill: 'rgba(124, 58, 237, 0.12)', darkStroke: '#C4A5FD', darkFill: 'rgba(196, 165, 253, 0.16)' },
  { lightStroke: '#B45309', lightFill: 'rgba(180, 83, 9, 0.12)', darkStroke: '#F5BE5B', darkFill: 'rgba(245, 190, 91, 0.16)' },
  { lightStroke: '#BE123C', lightFill: 'rgba(190, 18, 60, 0.12)', darkStroke: '#F98DA7', darkFill: 'rgba(249, 141, 167, 0.16)' },
  { lightStroke: '#0F766E', lightFill: 'rgba(15, 118, 110, 0.12)', darkStroke: '#5FD5CC', darkFill: 'rgba(95, 213, 204, 0.16)' },
  { lightStroke: '#4338CA', lightFill: 'rgba(67, 56, 202, 0.12)', darkStroke: '#9DA2F9', darkFill: 'rgba(157, 162, 249, 0.16)' },
]);

export function getFormulaRefColor(
  colorIndex: number,
  mode: ThemeMode,
): { readonly stroke: string; readonly fill: string } {
  const slot = FORMULA_REF_PALETTE[((colorIndex % FORMULA_REF_PALETTE.length) + FORMULA_REF_PALETTE.length) % FORMULA_REF_PALETTE.length]!;
  return mode === 'dark'
    ? { stroke: slot.darkStroke, fill: slot.darkFill }
    : { stroke: slot.lightStroke, fill: slot.lightFill };
}

export interface FormulaRefToken {
  readonly text: string;
  readonly start: number;
  readonly end: number;
  /** Unquoted sheet name if sheet-qualified, or `null` when referencing the active sheet. */
  readonly sheetName: string | null;
  readonly range: CellRange;
  readonly colorIndex: number;
}

export interface FormulaRefHighlight {
  readonly sheetIdx: number;
  readonly range: CellRange;
  readonly colorIndex: number;
  readonly active?: boolean;
}

const REF_TOKEN_RE =
  /((?:'(?:[^']|'')+'|[A-Za-z0-9_.\u00C0-\u1EF9]+)!)?(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})(?::(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6}))?/g;

/** Builds a byte mask marking positions inside double-quoted string literals (`"..."`). */
function buildStringLiteralMask(text: string): Uint8Array {
  const mask = new Uint8Array(text.length);
  let inside = false;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === '"') {
      mask[i] = 1;
      inside = !inside;
    } else if (inside) {
      mask[i] = 1;
    }
  }
  return mask;
}

function unquoteSheetPrefix(prefix: string): string {
  const raw = prefix.slice(0, -1); // strip trailing `!`
  if (raw.startsWith("'") && raw.endsWith("'") && raw.length >= 2) {
    return raw.slice(1, -1).replace(/''/g, "'");
  }
  return raw;
}

/**
 * Extracts all valid A1 / range / sheet-qualified cell references from an active formula draft.
 * Repeated identical references receive the same `colorIndex` so their highlights stay coherent.
 */
export function parseFormulaReferences(formulaText: string): readonly FormulaRefToken[] {
  if (!formulaText.trimStart().startsWith('=')) {
    return [];
  }

  const inString = buildStringLiteralMask(formulaText);
  const colorByKey = new Map<string, number>();
  let nextColor = 0;
  const out: FormulaRefToken[] = [];

  REF_TOKEN_RE.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = REF_TOKEN_RE.exec(formulaText)) !== null) {
    const start = match.index;
    const end = start + match[0].length;
    if (inString[start] === 1) continue;

    // Exclude function calls like `LOG10(` or `ATAN2(` and trailing identifier characters
    const nextChar = formulaText[end] ?? '';
    if (nextChar === '(' || /[A-Za-z0-9_.]/.test(nextChar)) continue;

    // Exclude identifier tails like `MY_A1` when no sheet prefix `!` precedes the token
    if (!match[1] && start > 0) {
      const prevChar = formulaText[start - 1] ?? '';
      if (/[A-Za-z0-9_.]/.test(prevChar)) continue;
    }

    const c1 = lettersToColIndex(match[3]!);
    const r1 = Number(match[5]!) - 1;
    if (c1 === null || r1 < 0 || r1 >= EXCEL_MAX_ROWS) continue;

    let c2 = c1;
    let r2 = r1;
    if (match[7] !== undefined && match[9] !== undefined) {
      const parsedC2 = lettersToColIndex(match[7]);
      const parsedR2 = Number(match[9]) - 1;
      if (parsedC2 === null || parsedR2 < 0 || parsedR2 >= EXCEL_MAX_ROWS) continue;
      c2 = parsedC2;
      r2 = parsedR2;
    }

    const sheetName = match[1] ? unquoteSheetPrefix(match[1]) : null;
    const range = normalizeRange({ startRow: r1, startCol: c1, endRow: r2, endCol: c2 });
    // hygiene-ignore: HYG-COPY-EXCLAMATION -- dấu chấm than là toán tử phân tách tên trang tính trong cú pháp địa chỉ Excel A1
    const canonicalKey = `${(sheetName ?? '').toLowerCase()}!${range.startRow}:${range.startCol}:${range.endRow}:${range.endCol}`;
    let colorIndex = colorByKey.get(canonicalKey);
    if (colorIndex === undefined) {
      colorIndex = nextColor++ % FORMULA_REF_PALETTE.length;
      colorByKey.set(canonicalKey, colorIndex);
    }

    out.push({
      text: match[0],
      start,
      end,
      sheetName,
      range,
      colorIndex,
    });
  }

  return out;
}

const POINT_MODE_TRIGGER_CHARS = new Set([
  '=',
  '(',
  ',',
  ';',
  '+',
  '-',
  '*',
  '/',
  '&',
  ':',
  '<',
  '>',
  '^',
  '%',
]);

/**
 * Returns `true` when clicking or dragging a grid cell at `caretPos` inside `formulaText` should
 * enter Point Mode and insert a cell/range reference instead of committing the active edit.
 */
export function canInsertFormulaReferenceAt(formulaText: string, caretPos: number): boolean {
  if (!formulaText.trimStart().startsWith('=')) return false;
  const clamped = Math.max(0, Math.min(formulaText.length, caretPos));
  const head = formulaText.slice(0, clamped);

  // Do not trigger Point Mode inside a double-quoted string literal
  let quoteCount = 0;
  for (let i = 0; i < head.length; i++) {
    if (head[i] === '"') quoteCount++;
  }
  if (quoteCount % 2 === 1) return false;

  const trimmed = head.trimEnd();
  if (trimmed.length === 0) return false;
  const lastChar = trimmed[trimmed.length - 1]!;
  return POINT_MODE_TRIGGER_CHARS.has(lastChar);
}

/** Formats a sheet name for Excel formula syntax, quoting when it contains spaces or special chars. */
export function formatSheetPrefixForFormula(sheetName: string): string {
  const needsQuotes = !/^[A-Za-z_][A-Za-z0-9_]*$/.test(sheetName);
  if (needsQuotes) {
    // hygiene-ignore: HYG-COPY-EXCLAMATION -- dấu chấm than là toán tử phân tách tên trang tính trong cú pháp địa chỉ Excel A1
    return `'${sheetName.replace(/'/g, "''")}'!`;
  }
  return `${sheetName}!`;
}

export interface PointModeInsertResult {
  readonly text: string;
  readonly tokenStart: number;
  readonly tokenEnd: number;
  readonly caretPos: number;
  readonly refText: string;
}

/**
 * Inserts or updates a cell/range reference in `formulaText` replacing `[replaceStart, replaceEnd)`.
 */
export function insertOrReplaceFormulaReference(
  formulaText: string,
  replaceStart: number,
  replaceEnd: number,
  range: CellRange,
  locale: SupportedLocaleId = 'vi-VN',
  targetSheetName?: string | null,
): PointModeInsertResult {
  const norm = normalizeRange(range);
  const start = Math.max(0, Math.min(formulaText.length, replaceStart));
  const end = Math.max(start, Math.min(formulaText.length, replaceEnd));

  const addr =
    norm.startRow === norm.endRow && norm.startCol === norm.endCol
      ? formatCellAddress(norm.startRow, norm.startCol, false, false, locale)
      : formatRangeAddress(norm, locale);
  const refText = targetSheetName ? `${formatSheetPrefixForFormula(targetSheetName)}${addr}` : addr;

  const text = formulaText.slice(0, start) + refText + formulaText.slice(end);
  const tokenEnd = start + refText.length;
  return {
    text,
    tokenStart: start,
    tokenEnd,
    caretPos: tokenEnd,
    refText,
  };
}

export interface FormulaParenAutoCloseResult {
  readonly text: string;
  readonly addedCount: number;
}

const DANGLING_FORMULA_TAIL_CHARS = new Set([
  '=',
  '+',
  '-',
  '*',
  '/',
  '^',
  '&',
  '<',
  '>',
  ':',
  ',',
  ';',
]);

/**
 * Skips a quoted string (`"..."` with `""`), quoted sheet prefix (`'...'` with `''`), or balanced
 * structured/external bracket (`[...]`) starting at `index`. Returns `-1` when unclosed.
 */
export function skipFormulaQuotedOrBracketed(src: string, index: number): number {
  const len = src.length;
  const open = src[index];
  if (open === '"' || open === "'") {
    let i = index + 1;
    while (i < len) {
      if (src[i] !== open) {
        i += 1;
        continue;
      }
      if (src[i + 1] === open) {
        i += 2;
        continue;
      }
      return i + 1;
    }
    return -1;
  }
  if (open === '[') {
    let i = index + 1;
    let depth = 1;
    while (i < len && depth > 0) {
      const cur = src[i]!;
      if (cur === "'") {
        const nxt = src[i + 1];
        i += nxt !== undefined && "'[]#@".includes(nxt) ? 2 : 1;
        continue;
      }
      if (cur === '[') depth += 1;
      else if (cur === ']') depth -= 1;
      i += 1;
    }
    return depth === 0 ? i : -1;
  }
  return index + 1;
}

/**
 * Excel-compatible lexical parenthesis auto-closer for user-entered formulas (`=...`).
 * Skips `(` and `)` inside double-quoted strings (`"..."` with `""`), single-quoted sheet prefixes
 * (`'...'` with `''`), and structured/external brackets (`[...]`). Refuses to append `)` when
 * quotes/brackets are unclosed, when `)` ever exceeded `(` (`depth < 0`), or when the formula ends
 * with a dangling operator or argument separator.
 */
export function autoCloseFormulaParentheses(rawInput: string): FormulaParenAutoCloseResult {
  if (!rawInput.startsWith('=')) {
    return { text: rawInput, addedCount: 0 };
  }

  let depth = 0;
  let lastNonWs = '=';
  let i = 1;
  const len = rawInput.length;

  while (i < len) {
    const ch = rawInput[i]!;
    if (ch === '"' || ch === "'" || ch === '[') {
      const nextIdx = skipFormulaQuotedOrBracketed(rawInput, i);
      if (nextIdx < 0) return { text: rawInput, addedCount: 0 };
      lastNonWs = ch === '[' ? ']' : ch;
      i = nextIdx;
      continue;
    }
    if (/\s/.test(ch)) {
      i += 1;
      continue;
    }
    if (ch === '(') {
      depth += 1;
    } else if (ch === ')') {
      depth -= 1;
      if (depth < 0) return { text: rawInput, addedCount: 0 };
    }
    lastNonWs = ch;
    i += 1;
  }

  if (depth <= 0 || DANGLING_FORMULA_TAIL_CHARS.has(lastNonWs)) {
    return { text: rawInput, addedCount: 0 };
  }

  return {
    text: `${rawInput.trimEnd()}${')'.repeat(depth)}`,
    addedCount: depth,
  };
}
