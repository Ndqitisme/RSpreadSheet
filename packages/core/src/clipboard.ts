/**
 * @rspreadsheet/core — Two-Way Excel-Compatible Clipboard (HTML + TSV),
 * A1 Address Helpers, and Pinned vi-VN / Machine Locale NumberCulture.
 *
 * - Writes `text/html` (preserving cell styles, merges via rowspan/colspan, borders,
 *   colors, and leading zeros via `mso-number-format:'\@'`) alongside `text/plain` (TSV
 *   converting decimal/group separators to match the target machine locale).
 * - Parses incoming `text/html` (Excel Desktop & Web tables, 0 DOMParser required,
 *   strictly inert XSS-safe data parsing) and `text/plain` (RFC-quoted multiline TSV),
 *   preserving leading zeros (`"0518431563"`) and converting numbers between `vi-VN` and `en-US`.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { argbToHex, cssColorToArgb } from '@rspreadsheet/theme';
import type { CellCoord, CellRange } from '@rspreadsheet/plugin-sdk';

/* ============================================================================
 * 1. Excel Bounds & A1 Coordinate Utilities
 * ============================================================================ */

export const EXCEL_MAX_ROWS = 1_048_576;
export const EXCEL_MAX_COLS = 16_384; // XFD

export function colIndexToLetters(col: number): string {
  if (!Number.isInteger(col) || col < 0) {
    return `C${col}`;
  }
  let n = col + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.trunc((n - 1) / 26);
  }
  return out;
}

export function lettersToColIndex(letters: string): number | null {
  const clean = letters.trim().toUpperCase();
  if (!/^[A-Z]{1,3}$/.test(clean)) {
    return null;
  }
  let n = 0;
  for (let i = 0; i < clean.length; i++) {
    n = n * 26 + (clean.charCodeAt(i) - 64);
  }
  const idx = n - 1;
  return idx >= 0 && idx < EXCEL_MAX_COLS ? idx : null;
}

export function formatCellAddress(
  row: number,
  col: number,
  absRow = false,
  absCol = false,
): string {
  if (row < 0 || col < 0) {
    return 'Empty';
  }
  return `${absCol ? '$' : ''}${colIndexToLetters(col)}${absRow ? '$' : ''}${row + 1}`;
}

export interface ParsedCellAddress extends CellCoord {
  readonly absRow: boolean;
  readonly absCol: boolean;
}

/**
 * Text in quotes and quoted sheet names are matched first so references inside them stay as they
 * are. The last alternative covers whole columns (`A:C`) and rows (`1:3`).
 */
const FORMULA_REF_RE =
  /"(?:[^"]|"")*"|'(?:[^']|'')*'|(?<![\p{L}\p{N}_.$])(?:(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})(?![\p{L}\p{N}_.(!])|(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![\p{L}\p{N}_.(!:])|(\$?)([1-9]\d{0,6}):(\$?)([1-9]\d{0,6})(?![\p{L}\p{N}_.:]))/gu;

/** Moves the relative references of a formula; one that leaves the sheet becomes `#REF!`. */
export function shiftFormula(formula: string, rows: number, cols: number): string {
  const row = (abs: string, digits: string): string | null => {
    if (abs) return abs + digits;
    const next = Number(digits) + rows;
    return next >= 1 && next <= EXCEL_MAX_ROWS ? String(next) : null;
  };
  const col = (abs: string, letters: string): string | null => {
    if (abs) return abs + letters;
    const next = (lettersToColIndex(letters) ?? 0) + cols;
    return next >= 0 && next < EXCEL_MAX_COLS ? colIndexToLetters(next) : null;
  };
  return formula.replace(FORMULA_REF_RE, (text: string, ...g: (string | undefined)[]) => {
    let parts: (string | null)[];
    if (g[1]) parts = [col(g[0]!, g[1]), row(g[2]!, g[3]!)];
    else if (g[5]) parts = [col(g[4]!, g[5]), ':', col(g[6]!, g[7]!)];
    else if (g[9]) parts = [row(g[8]!, g[9]), ':', row(g[10]!, g[11]!)];
    else return text;
    return parts.includes(null) ? '#REF!' : parts.join('');
  });
}

const CELL_REF_RE = /^(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})$/;

export function parseCellAddress(addr: string): ParsedCellAddress | null {
  const m = CELL_REF_RE.exec(addr.trim());
  if (!m) {
    return null;
  }
  const col = lettersToColIndex(m[2]!);
  const row = Number(m[4]!) - 1;
  if (col === null || !Number.isInteger(row) || row < 0 || row >= EXCEL_MAX_ROWS) {
    return null;
  }
  return {
    row,
    col,
    absCol: m[1] === '$',
    absRow: m[3] === '$',
  };
}

export function normalizeRange(range: CellRange): CellRange {
  return {
    startRow: Math.min(range.startRow, range.endRow),
    startCol: Math.min(range.startCol, range.endCol),
    endRow: Math.max(range.startRow, range.endRow),
    endCol: Math.max(range.startCol, range.endCol),
  };
}

export function formatRangeAddress(range: CellRange): string {
  const norm = normalizeRange(range);
  if (norm.startRow < 0 || norm.startCol < 0) {
    return 'Empty';
  }
  if (norm.startRow === norm.endRow && norm.startCol === norm.endCol) {
    return formatCellAddress(norm.startRow, norm.startCol);
  }
  return `${formatCellAddress(norm.startRow, norm.startCol)}:${formatCellAddress(norm.endRow, norm.endCol)}`;
}

export function parseRangeAddress(text: string): CellRange | null {
  const trimmed = text.trim();
  const parts = trimmed.split(':');
  if (parts.length === 1) {
    const c = parseCellAddress(parts[0]!);
    return c ? { startRow: c.row, startCol: c.col, endRow: c.row, endCol: c.col } : null;
  }
  if (parts.length === 2) {
    const a = parseCellAddress(parts[0]!);
    const b = parseCellAddress(parts[1]!);
    if (!a || !b) return null;
    return normalizeRange({
      startRow: a.row,
      startCol: a.col,
      endRow: b.row,
      endCol: b.col,
    });
  }
  return null;
}

export function cellInRange(row: number, col: number, range: CellRange): boolean {
  const r = normalizeRange(range);
  return row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol;
}

export function rangesIntersect(a: CellRange, b: CellRange): boolean {
  const ra = normalizeRange(a);
  const rb = normalizeRange(b);
  return (
    ra.startRow <= rb.endRow &&
    ra.endRow >= rb.startRow &&
    ra.startCol <= rb.endCol &&
    ra.endCol >= rb.startCol
  );
}

/* ============================================================================
 * 2. NumberCulture (1:1 Port of ReoGrid NumberCulture.cs & rspreadsheet-locale)
 * ============================================================================ */

export type SupportedLocaleId = 'vi-VN' | 'en-US' | (string & {});

export interface NumberCultureSpec {
  readonly localeId: string;
  readonly decimalSep: '.' | ',';
  readonly groupSep: ',' | '.';
  readonly listSep: ',' | ';';
}

export const VI_VN_NUMBER_CULTURE: NumberCultureSpec = Object.freeze({
  localeId: 'vi-VN',
  decimalSep: ',',
  groupSep: '.',
  listSep: ';',
});

export const EN_US_NUMBER_CULTURE: NumberCultureSpec = Object.freeze({
  localeId: 'en-US',
  decimalSep: '.',
  groupSep: ',',
  listSep: ',',
});

export function getNumberCulture(localeId: string): NumberCultureSpec {
  return localeId.toLowerCase().startsWith('vi') ? VI_VN_NUMBER_CULTURE : EN_US_NUMBER_CULTURE;
}

/** Rounds an IEEE 754 float to 15 significant digits matching Excel arithmetic. */
export function round15Significant(value: number): number {
  if (!Number.isFinite(value) || value === 0) {
    return value === 0 ? 0 : value;
  }
  return Number(value.toPrecision(15));
}

/**
 * Returns true if `text` is an all-digit string with a significant leading zero
 * (e.g. `"0518431563"`, `"00123"`, `"00"`), which MUST remain text rather than coerced to number.
 */
export function hasSignificantLeadingZero(text: string): boolean {
  const trimmed = text.trim();
  return /^0\d+$/.test(trimmed);
}

function allAsciiDigits(s: string): boolean {
  for (let i = 0; i < s.length; i++) {
    const code = s.charCodeAt(i);
    if (code < 48 || code > 57) return false;
  }
  return true;
}

function isExponentPart(exp: string): boolean {
  if (exp.length === 0) return false;
  const start = exp[0] === '+' || exp[0] === '-' ? 1 : 0;
  const digits = exp.slice(start);
  return digits.length > 0 && allAsciiDigits(digits);
}

function tryReadMantissa(m: string, dec: string, grp: string): string | null {
  if (m.length === 0) return null;
  const dPos = m.indexOf(dec);
  if (dPos >= 0 && m.indexOf(dec, dPos + 1) >= 0) {
    return null;
  }
  const wholeRaw = dPos < 0 ? m : m.slice(0, dPos);
  const frac = dPos < 0 ? '' : m.slice(dPos + 1);
  if (!allAsciiDigits(frac)) {
    return null;
  }

  let wholeClean: string;
  if (wholeRaw.includes(grp)) {
    const groups = wholeRaw.split(grp);
    const first = groups[0] ?? '';
    if (first.length < 1 || first.length > 3 || first[0] === '0' || !allAsciiDigits(first)) {
      return null;
    }
    if (groups.length < 2) {
      return null;
    }
    for (let i = 1; i < groups.length; i++) {
      const g = groups[i]!;
      if (g.length !== 3 || !allAsciiDigits(g)) {
        return null;
      }
    }
    wholeClean = groups.join('');
  } else {
    if (!allAsciiDigits(wholeRaw)) {
      return null;
    }
    wholeClean = wholeRaw;
  }

  if (wholeClean.length === 0 && frac.length === 0) {
    return null;
  }
  return `${wholeClean.length === 0 ? '0' : wholeClean}${frac.length === 0 ? '' : `.${frac}`}`;
}

/** Strict number parser for a specific `(decimalSep, groupSep)` pair. */
export function tryReadStrictNumber(
  raw: string,
  dec: '.' | ',',
  grp: ',' | '.',
): number | null {
  const s = raw.trim();
  if (s.length === 0 || dec === grp) return null;
  const negative = s[0] === '-';
  const start = s[0] === '-' || s[0] === '+' ? 1 : 0;
  if (start >= s.length) return null;

  const rest = s.slice(start);
  const eIdx = rest.search(/[eE]/);
  let mantissa = rest;
  let exp: string | null = null;
  if (eIdx >= 0) {
    exp = rest.slice(eIdx + 1);
    if (!isExponentPart(exp)) return null;
    mantissa = rest.slice(0, eIdx);
  }

  const invariant = tryReadMantissa(mantissa, dec, grp);
  if (invariant === null) return null;

  const canonical = `${negative ? '-' : ''}${invariant}${exp === null ? '' : `E${exp}`}`;
  const val = Number(canonical);
  if (!Number.isFinite(val)) return null;
  return val === 0 ? 0 : val;
}

/**
 * Parses a number strictly according to `locale`:
 * - When `locale` is `vi-*`: uses `vi-VN` `(, / .)` as primary and falls back to `en-US` `(. / ,)`
 *   when `pinnedViVnFallback` is true (interactive typing per ReoGrid B64) or unambiguous.
 * - When `locale` is non-`vi` (e.g. `en-US`): strictly uses `getNumberCulture(locale)` `(. / ,)`
 *   without forcing `vi-VN` separators, so `"1,234"` parses as `1234` instead of `1.234` (TD6).
 */
export function tryParseLocaleNumber(
  text: string,
  locale: SupportedLocaleId = 'vi-VN',
  pinnedViVnFallback = true,
): { readonly value: number; readonly isPercent: boolean } | null {
  const trimmed = text.trim();
  if (trimmed.length === 0 || trimmed.startsWith('=') || hasSignificantLeadingZero(trimmed)) {
    return null;
  }
  const isPercent = trimmed.length > 1 && trimmed.endsWith('%');
  const core = isPercent ? trimmed.slice(0, -1).trimEnd() : trimmed;
  if (core.length === 0 || hasSignificantLeadingZero(core)) {
    return null;
  }

  const isViLocale = locale.toLowerCase().startsWith('vi');
  const primary = isViLocale && pinnedViVnFallback ? VI_VN_NUMBER_CULTURE : getNumberCulture(locale);
  let rawVal = tryReadStrictNumber(core, primary.decimalSep, primary.groupSep);

  if (rawVal === null && primary.decimalSep === ',') {
    // Allow invariant dot-decimal numbers (e.g. "12.5", "1234.56") inside vi-VN cells/pastes
    // when unambiguous (tryReadStrictNumber with ',' decimal already handled valid 3-digit '.000' grouping).
    rawVal = tryReadStrictNumber(core, EN_US_NUMBER_CULTURE.decimalSep, EN_US_NUMBER_CULTURE.groupSep);
  }

  if (rawVal === null) {
    return null;
  }
  return {
    value: isPercent ? round15Significant(rawVal / 100) : round15Significant(rawVal),
    isPercent,
  };
}

export function detectMachineNumberConflict(
  text: string,
  machineLocale: SupportedLocaleId,
): { readonly pinned: number; readonly machine: number } | null {
  const trimmed = text.trim();
  if (trimmed.length === 0 || trimmed.startsWith('=')) return null;
  const isPercent = trimmed.length > 1 && trimmed.endsWith('%');
  const core = isPercent ? trimmed.slice(0, -1).trimEnd() : trimmed;
  if (core.length === 0) return null;

  const pinned =
    tryReadStrictNumber(core, ',', '.') ?? tryReadStrictNumber(core, '.', ',');
  if (pinned === null) return null;

  const mc = getNumberCulture(machineLocale);
  const machine = tryReadStrictNumber(core, mc.decimalSep, mc.groupSep);
  if (machine !== null && machine !== pinned) {
    return { pinned, machine };
  }
  return null;
}

export function formatNumberForLocale(
  value: number,
  locale: SupportedLocaleId,
  options: {
    readonly useGrouping?: boolean;
    readonly minFractionDigits?: number;
    readonly maxFractionDigits?: number;
    readonly isPercent?: boolean;
    readonly currencySymbol?: string;
  } = {},
): string {
  if (!Number.isFinite(value)) {
    return String(value);
  }
  const culture = getNumberCulture(locale);
  const scaled = options.isPercent ? round15Significant(value * 100) : round15Significant(value);
  const abs = Math.abs(scaled);
  const sign = scaled < 0 ? '-' : '';

  const maxFrac = options.maxFractionDigits ?? 10;
  const minFrac = options.minFractionDigits ?? 0;

  let fixed: string;
  if (abs !== 0 && (abs >= 1e15 || abs < 1e-9)) {
    fixed = abs.toExponential().toUpperCase();
    return `${sign}${fixed.replace('.', culture.decimalSep)}${options.isPercent ? '%' : ''}`;
  }

  if (options.maxFractionDigits !== undefined) {
    const factor = 10 ** maxFrac;
    const rounded = Math.round((abs + Number.EPSILON) * factor) / factor;
    fixed = rounded.toFixed(maxFrac);
    if (maxFrac > minFrac) {
      fixed = fixed.replace(/0+$/, '');
      if (fixed.endsWith('.')) {
        fixed = fixed.slice(0, -1);
      }
      const dotPos = fixed.indexOf('.');
      const curFrac = dotPos < 0 ? 0 : fixed.length - dotPos - 1;
      if (curFrac < minFrac) {
        fixed = dotPos < 0 ? `${fixed}.${'0'.repeat(minFrac)}` : `${fixed}${'0'.repeat(minFrac - curFrac)}`;
      }
    }
  } else {
    fixed = String(abs);
  }

  const [intPartRaw = '0', fracPart = ''] = fixed.split('.');
  let intPart = intPartRaw;
  if (options.useGrouping) {
    intPart = intPartRaw.replace(/\B(?=(\d{3})+(?!\d))/g, culture.groupSep);
  }

  const core =
    fracPart.length > 0 ? `${sign}${intPart}${culture.decimalSep}${fracPart}` : `${sign}${intPart}`;
  if (options.isPercent) {
    return `${core}%`;
  }
  if (options.currencySymbol) {
    return culture.localeId === 'vi-VN'
      ? `${core} ${options.currencySymbol}`
      : `${options.currencySymbol}${core}`;
  }
  return core;
}

/** Converts formatted number text from `sourceLocale` separators to `targetLocale` separators if and only if it is a valid number. */
export function convertFormattedNumberSeparators(
  shown: string,
  sourceLocale: SupportedLocaleId,
  targetLocale: SupportedLocaleId,
): string {
  const src = getNumberCulture(sourceLocale);
  const dst = getNumberCulture(targetLocale);
  if (shown.length === 0 || (src.decimalSep === dst.decimalSep && src.groupSep === dst.groupSep)) {
    return shown;
  }
  if (hasSignificantLeadingZero(shown)) {
    return shown;
  }

  const trimmed = shown.trim();
  const hasPercent = trimmed.length > 1 && trimmed.endsWith('%');
  const hasVnd = trimmed.endsWith('₫');
  let core = trimmed;
  if (hasPercent) core = core.slice(0, -1).trim();
  else if (hasVnd) core = core.slice(0, -1).trim();

  if (tryReadStrictNumber(core, src.decimalSep, src.groupSep) === null) {
    return shown;
  }

  let out = '';
  for (let i = 0; i < shown.length; i++) {
    const ch = shown[i]!;
    if (ch === src.decimalSep) out += dst.decimalSep;
    else if (ch === src.groupSep) out += dst.groupSep;
    else out += ch;
  }
  return out;
}

/* ============================================================================
 * 3. Clipboard Cell & Merge Data Contracts
 * ============================================================================ */

export interface ClipboardBorderEdge {
  readonly style: 'none' | 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double';
  readonly color?: string;
}

export interface ClipboardCellStyle {
  readonly fontFamily?: string;
  readonly fontSizePt?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  /** Stored background fill hex/css color (never Dark Mode CellInkMap color). */
  readonly bgColor?: string;
  /** Stored foreground text hex/css color (never Dark Mode CellInkMap color). */
  readonly fgColor?: string;
  readonly hAlign?: 'general' | 'left' | 'center' | 'right';
  readonly vAlign?: 'top' | 'middle' | 'bottom';
  readonly wrap?: boolean;
  readonly numberFormat?: string;
  /** Exact Excel format code behind `numberFormat`, such as `#,##0.00`. */
  readonly numberFormatCode?: string;
  readonly borders?: {
    readonly top?: ClipboardBorderEdge;
    readonly right?: ClipboardBorderEdge;
    readonly bottom?: ClipboardBorderEdge;
    readonly left?: ClipboardBorderEdge;
  };
}

export type ClipboardValueKind = 'empty' | 'number' | 'text' | 'boolean' | 'error';

export interface ClipboardCellData {
  readonly kind: ClipboardValueKind;
  /** Raw numeric/boolean/string value. */
  readonly rawValue: string | number | boolean | null;
  /** Display string formatted in `sheetLocale`. */
  readonly displayText: string;
  /** Optional formula (e.g. `"=SUM(A1:A3)"`). */
  readonly formula?: string;
  readonly style?: ClipboardCellStyle;
}

export interface ClipboardMergeSpan {
  /** 0-based row offset relative to copied block origin. */
  readonly rowOffset: number;
  /** 0-based col offset relative to copied block origin. */
  readonly colOffset: number;
  readonly rowSpan: number;
  readonly colSpan: number;
}

export interface ClipboardGridBlock {
  readonly rowCount: number;
  readonly colCount: number;
  readonly cells: readonly (readonly ClipboardCellData[])[];
  readonly merges?: readonly ClipboardMergeSpan[];
  /** Cell the block was copied from. Lets a paste shift relative formula references. */
  readonly origin?: CellCoord;
}

export interface ClipboardSerializeOptions {
  /** Locale used by the spreadsheet's `displayText` (default: `'vi-VN'`). */
  readonly sheetLocale?: SupportedLocaleId;
  /** Host OS / target Excel clipboard locale for TSV decimal conversion (default: same as `sheetLocale`). */
  readonly machineLocale?: SupportedLocaleId;
  /** Line ending for TSV output (default: `'\r\n'` for Windows/Excel compatibility). */
  readonly lineEnding?: '\r\n' | '\n';
}

export interface ClipboardSerializedPayload {
  readonly html: string;
  readonly plainText: string;
}

export interface ClipboardParseOptions {
  /** Source locale of external TSV/HTML numbers (default: `'vi-VN'`). */
  readonly sourceLocale?: SupportedLocaleId;
  /** Target spreadsheet locale for normalized input text (default: `'vi-VN'`). */
  readonly targetLocale?: SupportedLocaleId;
}

export interface ParsedClipboardCell {
  readonly kind: ClipboardValueKind;
  readonly value: string | number | boolean | null;
  /** Input string safe to pass into `SheetBackend.setCellInput`. */
  readonly inputText: string;
  /** The input for its value when `inputText` is a formula. */
  readonly shownInput?: string;
  /** True when cell carries leading zeros or explicit text format (`@`). */
  readonly forceText: boolean;
  readonly style?: ClipboardCellStyle;
}

export interface ParsedClipboardGrid {
  readonly rowCount: number;
  readonly colCount: number;
  readonly cells: readonly (readonly ParsedClipboardCell[])[];
  readonly merges: readonly ClipboardMergeSpan[];
  readonly sourceFormat: 'html' | 'tsv' | 'empty';
  /** Cell the block was copied from, when it comes from RSpreadsheet. */
  readonly sourceOrigin?: CellCoord;
}

/* ============================================================================
 * 4. Clipboard Serializer (RSpreadsheet -> Excel HTML + Locale-Aware TSV)
 * ============================================================================ */

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

/** Escapes double-quoted HTML attribute values while keeping single quotes literal (required by Excel `mso-number-format:'\@'`). */
function escapeDoubleQuotedAttr(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function escapeTsvField(field: string): string {
  if (field.includes('\t') || field.includes('\n') || field.includes('\r') || field.includes('"')) {
    return `"${field.replace(/"/g, '""')}"`;
  }
  return field;
}

function normalizeColorHex(color: string | undefined): string | undefined {
  if (!color) return undefined;
  try {
    const argb = cssColorToArgb(color);
    if (((argb >>> 24) & 0xff) === 0) return undefined;
    return argbToHex(argb, false);
  } catch {
    return undefined;
  }
}

function borderEdgeToCss(edge: ClipboardBorderEdge | undefined): string | undefined {
  if (!edge || edge.style === 'none') return undefined;
  const color = normalizeColorHex(edge.color) ?? '#22252A';
  switch (edge.style) {
    case 'thin':
      return `1px solid ${color}`;
    case 'medium':
      return `2px solid ${color}`;
    case 'thick':
      return `3px solid ${color}`;
    case 'dashed':
      return `1px dashed ${color}`;
    case 'dotted':
      return `1px dotted ${color}`;
    case 'double':
      return `3px double ${color}`;
  }
}

function buildInlineCellCss(cell: ClipboardCellData, isTextWithLeadingZero: boolean): string {
  const parts: string[] = [];
  const s = cell.style;
  if (isTextWithLeadingZero || cell.kind === 'text' || s?.numberFormat === '@') {
    if (isTextWithLeadingZero || s?.numberFormat === '@') {
      parts.push("mso-number-format:'\\@'");
    }
  }
  if (s) {
    if (s.fontFamily) {
      const safeFamily = s.fontFamily.replace(/[";<>]/g, '').trim();
      if (safeFamily) parts.push(`font-family:'${safeFamily}'`);
    }
    if (typeof s.fontSizePt === 'number' && Number.isFinite(s.fontSizePt) && s.fontSizePt > 0) {
      parts.push(`font-size:${s.fontSizePt}pt`);
    }
    if (s.bold) parts.push('font-weight:700');
    if (s.italic) parts.push('font-style:italic');
    const decorations: string[] = [];
    if (s.underline) decorations.push('underline');
    if (s.strike) decorations.push('line-through');
    if (decorations.length > 0) parts.push(`text-decoration:${decorations.join(' ')}`);

    const bg = normalizeColorHex(s.bgColor);
    if (bg) parts.push(`background-color:${bg}`);
    const fg = normalizeColorHex(s.fgColor);
    if (fg) parts.push(`color:${fg}`);

    if (s.hAlign && s.hAlign !== 'general') parts.push(`text-align:${s.hAlign}`);
    if (s.vAlign) parts.push(`vertical-align:${s.vAlign}`);
    if (s.wrap) parts.push('white-space:pre-wrap');

    if (s.borders) {
      const bt = borderEdgeToCss(s.borders.top);
      const br = borderEdgeToCss(s.borders.right);
      const bb = borderEdgeToCss(s.borders.bottom);
      const bl = borderEdgeToCss(s.borders.left);
      if (bt) parts.push(`border-top:${bt}`);
      if (br) parts.push(`border-right:${br}`);
      if (bb) parts.push(`border-bottom:${bb}`);
      if (bl) parts.push(`border-left:${bl}`);
    }
  }
  return parts.join(';');
}

function cellToTsvString(
  cell: ClipboardCellData,
  sheetLocale: SupportedLocaleId,
  machineLocale: SupportedLocaleId,
): string {
  if (cell.kind === 'empty' || cell.rawValue === null) {
    return '';
  }
  if (cell.kind === 'text') {
    return typeof cell.rawValue === 'string' ? cell.rawValue : cell.displayText;
  }
  if (cell.kind === 'boolean') {
    return cell.rawValue ? 'TRUE' : 'FALSE';
  }
  if (cell.kind === 'number' && typeof cell.rawValue === 'number') {
    // If displayText is a clean formatted number in sheetLocale, convert separators to machineLocale;
    // otherwise emit exact 15-digit number in machineLocale so Excel never shifts by 1000x.
    if (cell.displayText.length > 0) {
      const converted = convertFormattedNumberSeparators(
        cell.displayText,
        sheetLocale,
        machineLocale,
      );
      const mc = getNumberCulture(machineLocale);
      const probe = converted.endsWith('%') ? converted.slice(0, -1).trim() : converted.trim();
      if (tryReadStrictNumber(probe, mc.decimalSep, mc.groupSep) !== null) {
        return converted;
      }
    }
    return formatNumberForLocale(cell.rawValue, machineLocale);
  }
  return cell.displayText;
}

export function serializeClipboardData(
  block: ClipboardGridBlock,
  options: ClipboardSerializeOptions = {},
): ClipboardSerializedPayload {
  const sheetLocale = options.sheetLocale ?? 'vi-VN';
  const machineLocale = options.machineLocale ?? sheetLocale;
  const eol = options.lineEnding ?? '\r\n';

  if (block.rowCount <= 0 || block.colCount <= 0) {
    return { html: '', plainText: '' };
  }

  // Build merge anchor lookup & covered slave mask
  const anchorMap = new Map<string, ClipboardMergeSpan>();
  const coveredSet = new Set<string>();
  for (const m of block.merges ?? []) {
    if (m.rowSpan <= 1 && m.colSpan <= 1) continue;
    if (
      m.rowOffset < 0 ||
      m.colOffset < 0 ||
      m.rowOffset + m.rowSpan > block.rowCount ||
      m.colOffset + m.colSpan > block.colCount
    ) {
      continue;
    }
    anchorMap.set(`${m.rowOffset}:${m.colOffset}`, m);
    for (let r = m.rowOffset; r < m.rowOffset + m.rowSpan; r++) {
      for (let c = m.colOffset; c < m.colOffset + m.colSpan; c++) {
        if (r !== m.rowOffset || c !== m.colOffset) {
          coveredSet.add(`${r}:${c}`);
        }
      }
    }
  }

  const tsvRows: string[] = [];
  const htmlRows: string[] = [];

  for (let r = 0; r < block.rowCount; r++) {
    const rowCells = block.cells[r] ?? [];
    const tsvCols: string[] = [];
    const htmlCols: string[] = [];

    for (let c = 0; c < block.colCount; c++) {
      const cell: ClipboardCellData = rowCells[c] ?? {
        kind: 'empty',
        rawValue: null,
        displayText: '',
      };
      const key = `${r}:${c}`;
      const isCovered = coveredSet.has(key);

      // TSV always maintains exact rectangular tab grid (covered merge cells emit empty tab slot).
      const tsvVal = isCovered ? '' : cellToTsvString(cell, sheetLocale, machineLocale);
      tsvCols.push(escapeTsvField(tsvVal));

      if (isCovered) {
        continue;
      }

      const merge = anchorMap.get(key);
      const spanAttrs =
        (merge && merge.rowSpan > 1 ? ` rowspan="${merge.rowSpan}"` : '') +
        (merge && merge.colSpan > 1 ? ` colspan="${merge.colSpan}"` : '');

      const rawText =
        cell.kind === 'text' && typeof cell.rawValue === 'string'
          ? cell.rawValue
          : tsvVal;
      const isLeadingZeroText =
        cell.kind === 'text' && hasSignificantLeadingZero(rawText);
      const typeAttr =
        cell.kind === 'text'
          ? ' data-rs-type="text"'
          : cell.kind === 'number' && typeof cell.rawValue === 'number'
            ? ` data-rs-type="number" data-rs-num="${cell.rawValue}"`
            : cell.kind === 'boolean'
              ? ' data-rs-type="boolean"'
              : cell.kind === 'error'
                ? ' data-rs-type="error"'
                : '';
      const formulaAttr = cell.formula
        ? ` data-rs-formula="${escapeDoubleQuotedAttr(cell.formula)}"`
        : '';
      const format = cell.style?.numberFormatCode ?? cell.style?.numberFormat;
      const formatAttr =
        format && format !== 'general' ? ` data-rs-fmt="${escapeDoubleQuotedAttr(format)}"` : '';
      const css = buildInlineCellCss(cell, isLeadingZeroText);
      const styleAttr = css.length > 0 ? ` style="${escapeDoubleQuotedAttr(css)}"` : '';

      const innerHtml = escapeHtml(rawText).replace(/\r\n|\n/g, '<br>');
      htmlCols.push(`<td${spanAttrs}${typeAttr}${formulaAttr}${formatAttr}${styleAttr}>${innerHtml}</td>`);
    }

    tsvRows.push(tsvCols.join('\t'));
    htmlRows.push(`<tr>${htmlCols.join('')}</tr>`);
  }

  const plainText = tsvRows.join(eol);
  const originAttr = block.origin
    ? ` data-rs-origin="${block.origin.row},${block.origin.col}"`
    : '';
  const html =
    '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body>' +
    '<!--StartFragment-->' +
    `<table data-rs-clipboard="1"${originAttr} style="border-collapse:collapse;">${htmlRows.join('')}</table>` +
    '<!--EndFragment-->' +
    '</body></html>';

  return { html, plainText };
}

/* ============================================================================
 * 5. Clipboard Parser (Excel / Web HTML + RFC-Quoted TSV -> Normalized Grid)
 * ============================================================================ */

const HTML_ENTITY_MAP: Readonly<Record<string, string>> = Object.freeze({
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' ',
});

function decodeHtmlEntities(raw: string): string {
  return raw.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (full, entity: string) => {
    if (entity.startsWith('#x') || entity.startsWith('#X')) {
      const cp = parseInt(entity.slice(2), 16);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : full;
    }
    if (entity.startsWith('#')) {
      const cp = parseInt(entity.slice(1), 10);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : full;
    }
    return Object.hasOwn(HTML_ENTITY_MAP, entity) ? HTML_ENTITY_MAP[entity]! : full;
  });
}

function parseAttributes(attrText: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const attrRe = /([a-zA-Z_:][a-zA-Z0-9_.:-]*)\s*(?:=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g;
  let m: RegExpExecArray | null;
  while ((m = attrRe.exec(attrText)) !== null) {
    const name = m[1]!.toLowerCase();
    // TD3 security: drop any event handler attributes completely
    if (name.startsWith('on')) continue;
    const val = m[2] ?? m[3] ?? m[4] ?? '';
    attrs[name] = decodeHtmlEntities(val);
  }
  return attrs;
}

function parseCssBorderShorthand(val: string): ClipboardBorderEdge | undefined {
  const clean = val.trim().toLowerCase();
  if (!clean || clean === 'none' || clean.startsWith('0')) return undefined;
  let style: ClipboardBorderEdge['style'] = 'thin';
  if (clean.includes('double')) style = 'double';
  else if (clean.includes('dashed')) style = 'dashed';
  else if (clean.includes('dotted')) style = 'dotted';
  else if (/\b3px\b|\b2\.[5-9]pt\b|\bthick\b/.test(clean)) style = 'thick';
  else if (/\b2px\b|\b1\.5pt\b|\bmedium\b/.test(clean)) style = 'medium';

  const colorMatch = /(#[0-9a-f]{3,8}|rgba?\([^)]+\))/i.exec(val);
  const color = colorMatch ? normalizeColorHex(colorMatch[1]) : undefined;
  return color ? { style, color } : { style };
}

function parseInlineStyle(
  cssText: string | undefined,
): { readonly style?: ClipboardCellStyle; readonly forceMsoText: boolean } {
  if (!cssText || cssText.trim().length === 0) {
    return { forceMsoText: false };
  }
  let fontFamily: string | undefined;
  let fontSizePt: number | undefined;
  let bold: boolean | undefined;
  let italic: boolean | undefined;
  let underline: boolean | undefined;
  let strike: boolean | undefined;
  let bgColor: string | undefined;
  let fgColor: string | undefined;
  let hAlign: ClipboardCellStyle['hAlign'];
  let vAlign: ClipboardCellStyle['vAlign'];
  let wrap: boolean | undefined;
  let numberFormat: string | undefined;
  let forceMsoText = false;

  let bTop: ClipboardBorderEdge | undefined;
  let bRight: ClipboardBorderEdge | undefined;
  let bBottom: ClipboardBorderEdge | undefined;
  let bLeft: ClipboardBorderEdge | undefined;

  for (const decl of cssText.split(';')) {
    const colon = decl.indexOf(':');
    if (colon <= 0) continue;
    const prop = decl.slice(0, colon).trim().toLowerCase();
    const val = decl.slice(colon + 1).trim();
    if (!val) continue;

    switch (prop) {
      case 'mso-number-format': {
        const unquoted = val.replace(/^['"]|['"]$/g, '');
        if (unquoted === '\\@' || unquoted === '@') {
          forceMsoText = true;
          numberFormat = '@';
        }
        break;
      }
      case 'font-family': {
        const firstFont = val.split(',')[0]?.replace(/^['"]|['"]$/g, '').trim();
        if (firstFont) fontFamily = firstFont;
        break;
      }
      case 'font-size': {
        const num = parseFloat(val);
        if (Number.isFinite(num) && num > 0) {
          fontSizePt = val.toLowerCase().endsWith('px') ? Math.round((num * 72) / 96 * 10) / 10 : num;
        }
        break;
      }
      case 'font-weight': {
        const lw = val.toLowerCase();
        if (lw === 'bold' || lw === 'bolder' || Number(lw) >= 600) bold = true;
        break;
      }
      case 'font-style': {
        if (val.toLowerCase().includes('italic') || val.toLowerCase().includes('oblique')) {
          italic = true;
        }
        break;
      }
      case 'text-decoration':
      case 'text-decoration-line': {
        const lw = val.toLowerCase();
        if (lw.includes('underline')) underline = true;
        if (lw.includes('line-through')) strike = true;
        break;
      }
      case 'background':
      case 'background-color': {
        const colorMatch = /(#[0-9a-f]{3,8}|rgba?\([^)]+\))/i.exec(val);
        const hex = normalizeColorHex(colorMatch ? colorMatch[1] : val);
        if (hex) bgColor = hex;
        break;
      }
      case 'color': {
        const hex = normalizeColorHex(val);
        if (hex) fgColor = hex;
        break;
      }
      case 'text-align': {
        const lw = val.toLowerCase();
        if (lw === 'left' || lw === 'center' || lw === 'right') hAlign = lw;
        break;
      }
      case 'vertical-align': {
        const lw = val.toLowerCase();
        if (lw === 'top' || lw === 'middle' || lw === 'bottom') vAlign = lw;
        break;
      }
      case 'white-space': {
        const lw = val.toLowerCase();
        if (lw === 'normal' || lw === 'pre-wrap' || lw === 'pre-line') wrap = true;
        break;
      }
      case 'border': {
        const edge = parseCssBorderShorthand(val);
        if (edge) {
          bTop = edge;
          bRight = edge;
          bBottom = edge;
          bLeft = edge;
        }
        break;
      }
      case 'border-top':
        bTop = parseCssBorderShorthand(val) ?? bTop;
        break;
      case 'border-right':
        bRight = parseCssBorderShorthand(val) ?? bRight;
        break;
      case 'border-bottom':
        bBottom = parseCssBorderShorthand(val) ?? bBottom;
        break;
      case 'border-left':
        bLeft = parseCssBorderShorthand(val) ?? bLeft;
        break;
    }
  }

  const hasBorders = Boolean(bTop || bRight || bBottom || bLeft);
  const hasAny =
    fontFamily !== undefined ||
    fontSizePt !== undefined ||
    bold !== undefined ||
    italic !== undefined ||
    underline !== undefined ||
    strike !== undefined ||
    bgColor !== undefined ||
    fgColor !== undefined ||
    hAlign !== undefined ||
    vAlign !== undefined ||
    wrap !== undefined ||
    numberFormat !== undefined ||
    hasBorders;

  if (!hasAny) {
    return { forceMsoText };
  }

  const style: ClipboardCellStyle = {
    ...(fontFamily !== undefined ? { fontFamily } : {}),
    ...(fontSizePt !== undefined ? { fontSizePt } : {}),
    ...(bold !== undefined ? { bold } : {}),
    ...(italic !== undefined ? { italic } : {}),
    ...(underline !== undefined ? { underline } : {}),
    ...(strike !== undefined ? { strike } : {}),
    ...(bgColor !== undefined ? { bgColor } : {}),
    ...(fgColor !== undefined ? { fgColor } : {}),
    ...(hAlign !== undefined ? { hAlign } : {}),
    ...(vAlign !== undefined ? { vAlign } : {}),
    ...(wrap !== undefined ? { wrap } : {}),
    ...(numberFormat !== undefined ? { numberFormat } : {}),
    ...(hasBorders
      ? {
          borders: {
            ...(bTop ? { top: bTop } : {}),
            ...(bRight ? { right: bRight } : {}),
            ...(bBottom ? { bottom: bBottom } : {}),
            ...(bLeft ? { left: bLeft } : {}),
          },
        }
      : {}),
  };

  return { style, forceMsoText };
}

function classifyParsedCell(
  rawText: string,
  options: {
    readonly explicitType?: string;
    readonly explicitNum?: string;
    readonly explicitFormula?: string;
    readonly forceMsoText: boolean;
    readonly style?: ClipboardCellStyle;
    readonly sourceLocale: SupportedLocaleId;
    readonly targetLocale: SupportedLocaleId;
  },
): ParsedClipboardCell {
  const withStyle = (cell: Omit<ParsedClipboardCell, 'style'>): ParsedClipboardCell =>
    options.style ? { ...cell, style: options.style } : cell;

  if (options.explicitFormula && options.explicitFormula.startsWith('=')) {
    return withStyle({
      kind: 'text',
      value: options.explicitFormula,
      inputText: options.explicitFormula,
      shownInput: classifyParsedCell(rawText, { ...options, explicitFormula: undefined }).inputText,
      forceText: false,
    });
  }

  if (rawText.length === 0 && options.explicitType !== 'number') {
    return withStyle({
      kind: 'empty',
      value: null,
      inputText: '',
      forceText: false,
    });
  }

  if (
    options.forceMsoText ||
    options.explicitType === 'text' ||
    hasSignificantLeadingZero(rawText) ||
    // A number keeps 15 digits, so longer codes would be rounded.
    /^\d{16,}$/.test(rawText.trim())
  ) {
    return withStyle({
      kind: 'text',
      value: rawText,
      inputText: `'${rawText}`,
      forceText: true,
    });
  }

  if (options.explicitType === 'number' && options.explicitNum !== undefined) {
    const num = Number(options.explicitNum);
    if (Number.isFinite(num)) {
      return withStyle({
        kind: 'number',
        value: num,
        inputText: formatNumberForLocale(num, options.targetLocale),
        forceText: false,
      });
    }
  }

  const upper = rawText.trim().toUpperCase();
  if (upper === 'TRUE' || upper === 'FALSE') {
    const b = upper === 'TRUE';
    return withStyle({
      kind: 'boolean',
      value: b,
      inputText: upper,
      forceText: false,
    });
  }

  if (/^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|SPILL!|CALC!)$/.test(upper)) {
    return withStyle({
      kind: 'error',
      value: upper,
      inputText: upper,
      forceText: false,
    });
  }

  // Parse number according to sourceLocale first (non-pinned so en-US "1,234.56" & "1,000" parse as 1234.56 & 1000!)
  const parsedNum = tryParseLocaleNumber(rawText, options.sourceLocale, false);
  if (parsedNum !== null) {
    const formattedTarget = parsedNum.isPercent
      ? formatNumberForLocale(parsedNum.value, options.targetLocale, { isPercent: true })
      : formatNumberForLocale(parsedNum.value, options.targetLocale);
    return withStyle({
      kind: 'number',
      value: parsedNum.value,
      inputText: formattedTarget,
      forceText: false,
    });
  }

  return withStyle({
    kind: 'text',
    value: rawText,
    inputText: rawText,
    forceText: false,
  });
}

interface ScannedHtmlTag {
  readonly tagName: string;
  readonly isClosing: boolean;
  readonly isSelfClosing: boolean;
  readonly attrText: string;
  readonly startIndex: number;
  readonly endIndex: number;
}

/**
 * Finds the closing `>` of an HTML tag starting at `ltIndex`, ignoring `>` characters
 * inside single-quoted (`'...'`) or double-quoted (`"..."`) attribute values (e.g.
 * `style="mso-number-format:'[>1000]#,##0'"`). Returns `-1` if unclosed at EOF.
 */
function findHtmlTagCloseAngle(src: string, ltIndex: number): number {
  let quote: '"' | "'" | null = null;
  for (let i = ltIndex + 1; i < src.length; i++) {
    const ch = src[i]!;
    if (quote !== null) {
      if (ch === quote) {
        quote = null;
      }
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      return i;
    }
  }
  return -1;
}

/** Parses one HTML tag token at `ltIndex` (`<tag ...>`, `<tag .../>`, or `</tag >`) if valid. */
function readHtmlTagAt(src: string, ltIndex: number): ScannedHtmlTag | null {
  const len = src.length;
  if (ltIndex + 1 >= len || src[ltIndex] !== '<') return null;

  let cursor = ltIndex + 1;
  let isClosing = false;
  if (src[cursor] === '/') {
    isClosing = true;
    cursor++;
  }

  const nameStart = cursor;
  while (cursor < len) {
    const code = src.charCodeAt(cursor);
    const isAlphaNum =
      (code >= 65 && code <= 90) ||
      (code >= 97 && code <= 122) ||
      (code >= 48 && code <= 57) ||
      code === 45 ||
      code === 58 ||
      code === 95;
    if (!isAlphaNum) break;
    cursor++;
  }
  if (cursor === nameStart) return null;
  const firstCode = src.charCodeAt(nameStart);
  const startsAlpha = (firstCode >= 65 && firstCode <= 90) || (firstCode >= 97 && firstCode <= 122);
  if (!startsAlpha) return null;

  // Next char after tag name must be whitespace, `/`, or `>`
  const boundaryCh = src[cursor];
  if (
    boundaryCh !== undefined &&
    boundaryCh !== '>' &&
    boundaryCh !== '/' &&
    !/\s/.test(boundaryCh)
  ) {
    return null;
  }

  const gtIndex = findHtmlTagCloseAngle(src, cursor - 1);
  if (gtIndex < 0) return null;

  const rawTail = src.slice(cursor, gtIndex);
  let isSelfClosing = false;
  let attrText = rawTail;
  if (!isClosing) {
    const trimmedTail = rawTail.trimEnd();
    if (trimmedTail.endsWith('/')) {
      isSelfClosing = true;
      attrText = trimmedTail.slice(0, -1);
    }
  }

  return {
    tagName: src.slice(nameStart, cursor).toLowerCase(),
    isClosing,
    isSelfClosing,
    attrText,
    startIndex: ltIndex,
    endIndex: gtIndex + 1,
  };
}

const INERT_BLOCK_TAGS = new Set([
  'script',
  'style',
  'head',
  'xml',
  'noscript',
  'template',
  'iframe',
  'object',
  'svg',
]);

const INERT_VOID_TAGS = new Set(['meta', 'link', 'base']);

/**
 * Strips comments and dangerous/metadata HTML blocks (`<script>...</script >`, `<style>...</style >`,
 * `<head>`, `<xml>`, `<meta>`, `<link>`) using quote-aware tag scanning (TD3).
 */
function sanitizeClipboardHtml(html: string): string {
  let out = '';
  let i = 0;
  const len = html.length;

  while (i < len) {
    const lt = html.indexOf('<', i);
    if (lt < 0) {
      out += html.slice(i);
      break;
    }
    if (lt > i) {
      out += html.slice(i, lt);
    }

    if (html.startsWith('<!--', lt)) {
      const closeComment = html.indexOf('-->', lt + 4);
      if (closeComment < 0) break;
      i = closeComment + 3;
      continue;
    }

    const tag = readHtmlTagAt(html, lt);
    if (!tag) {
      out += '<';
      i = lt + 1;
      continue;
    }

    if (!tag.isClosing && INERT_VOID_TAGS.has(tag.tagName)) {
      i = tag.endIndex;
      continue;
    }

    if (!tag.isClosing && INERT_BLOCK_TAGS.has(tag.tagName)) {
      if (tag.isSelfClosing) {
        i = tag.endIndex;
        continue;
      }
      // Scan forward for matching closing tag `</tagName` (even with trailing spaces like `</script >`)
      let searchPos = tag.endIndex;
      let closedAt = -1;
      while (searchPos < len) {
        const nextLt = html.indexOf('<', searchPos);
        if (nextLt < 0) break;
        const cand = readHtmlTagAt(html, nextLt);
        if (cand && cand.isClosing && cand.tagName === tag.tagName) {
          closedAt = cand.endIndex;
          break;
        }
        searchPos = nextLt + 1;
      }
      // If unclosed `<script>`/`<style>`, drop remainder to EOF so injected `<table>` never leaks!
      if (closedAt < 0) break;
      i = closedAt;
      continue;
    }

    out += html.slice(lt, tag.endIndex);
    i = tag.endIndex;
  }

  return out;
}

function stripCellHtmlToText(inner: string): string {
  let out = '';
  let i = 0;
  const len = inner.length;

  while (i < len) {
    const lt = inner.indexOf('<', i);
    if (lt < 0) {
      out += inner.slice(i);
      break;
    }
    if (lt > i) {
      out += inner.slice(i, lt);
    }
    const tag = readHtmlTagAt(inner, lt);
    if (!tag) {
      out += '<';
      i = lt + 1;
      continue;
    }
    if (!tag.isClosing && tag.tagName === 'br') {
      out += '\n';
    }
    i = tag.endIndex;
  }

  return decodeHtmlEntities(out);
}

interface ExtractedHtmlCell {
  readonly tagName: 'td' | 'th';
  readonly attrText: string;
  readonly innerHtml: string;
}

interface ExtractedHtmlTable {
  readonly attrText: string;
  readonly rows: ExtractedHtmlCell[][];
}

function extractFirstHtmlTable(cleanedHtml: string): ExtractedHtmlTable | null {
  const len = cleanedHtml.length;
  let i = 0;
  let tableContentStart = -1;
  let tableContentEnd = -1;
  let tableDepth = 0;
  let tableAttrs = '';

  while (i < len) {
    const lt = cleanedHtml.indexOf('<', i);
    if (lt < 0) break;
    const tag = readHtmlTagAt(cleanedHtml, lt);
    if (!tag) {
      i = lt + 1;
      continue;
    }
    if (tag.tagName === 'table') {
      if (!tag.isClosing && !tag.isSelfClosing) {
        tableDepth++;
        if (tableDepth === 1) {
          tableContentStart = tag.endIndex;
          tableAttrs = tag.attrText;
        }
      } else if (tag.isClosing && tableDepth > 0) {
        tableDepth--;
        if (tableDepth === 0) {
          tableContentEnd = tag.startIndex;
          break;
        }
      }
    }
    i = tag.endIndex;
  }

  if (tableContentStart < 0) {
    return null;
  }
  const tableBody = cleanedHtml.slice(
    tableContentStart,
    tableContentEnd >= tableContentStart ? tableContentEnd : len,
  );

  const rows: ExtractedHtmlCell[][] = [];
  let curRow: ExtractedHtmlCell[] | null = null;
  let openCell: { tagName: 'td' | 'th'; attrText: string; innerStart: number } | null = null;
  let nestedTableDepth = 0;
  let pos = 0;

  const flushOpenCell = (endIdx: number): void => {
    if (openCell && curRow) {
      curRow.push({
        tagName: openCell.tagName,
        attrText: openCell.attrText,
        innerHtml: tableBody.slice(openCell.innerStart, endIdx),
      });
    }
    openCell = null;
  };

  while (pos < tableBody.length) {
    const lt = tableBody.indexOf('<', pos);
    if (lt < 0) break;
    const tag = readHtmlTagAt(tableBody, lt);
    if (!tag) {
      pos = lt + 1;
      continue;
    }

    if (tag.tagName === 'table') {
      if (!tag.isClosing && !tag.isSelfClosing) nestedTableDepth++;
      else if (tag.isClosing && nestedTableDepth > 0) nestedTableDepth--;
      pos = tag.endIndex;
      continue;
    }

    if (nestedTableDepth === 0) {
      if (tag.tagName === 'tr') {
        flushOpenCell(tag.startIndex);
        if (!tag.isClosing) {
          if (curRow !== null) {
            rows.push(curRow);
          }
          curRow = tag.isSelfClosing ? null : [];
          if (tag.isSelfClosing) {
            rows.push([]);
          }
        } else if (curRow !== null) {
          rows.push(curRow);
          curRow = null;
        }
      } else if (tag.tagName === 'td' || tag.tagName === 'th') {
        if (!tag.isClosing) {
          if (curRow === null) {
            curRow = [];
          }
          flushOpenCell(tag.startIndex);
          if (tag.isSelfClosing) {
            curRow.push({
              tagName: tag.tagName,
              attrText: tag.attrText,
              innerHtml: '',
            });
          } else {
            openCell = {
              tagName: tag.tagName,
              attrText: tag.attrText,
              innerStart: tag.endIndex,
            };
          }
        } else if (openCell && openCell.tagName === tag.tagName) {
          flushOpenCell(tag.startIndex);
        }
      }
    }

    pos = tag.endIndex;
  }

  flushOpenCell(tableBody.length);
  if (curRow !== null) {
    rows.push(curRow);
  }

  return { attrText: tableAttrs, rows };
}

/** Parses an HTML `<table>` fragment safely without executing scripts or requiring browser DOMParser. */
export function parseHtmlClipboard(
  html: string,
  options: ClipboardParseOptions = {},
): ParsedClipboardGrid | null {
  const sourceLocale = options.sourceLocale ?? 'vi-VN';
  const targetLocale = options.targetLocale ?? 'vi-VN';

  const cleaned = sanitizeClipboardHtml(html);
  const table = extractFirstHtmlTable(cleaned);
  if (!table) {
    return null;
  }
  const originMatch = /^(\d+),(\d+)$/.exec(parseAttributes(table.attrText)['data-rs-origin'] ?? '');

  const grid: (ParsedClipboardCell | undefined)[][] = [];
  const occupied: boolean[][] = [];
  const merges: ClipboardMergeSpan[] = [];

  let rowIdx = 0;
  let maxCols = 0;

  for (const extractedCells of table.rows) {
    if (!grid[rowIdx]) grid[rowIdx] = [];
    if (!occupied[rowIdx]) occupied[rowIdx] = [];

    let colCursor = 0;

    for (const rawCell of extractedCells) {
      while (occupied[rowIdx]![colCursor]) {
        colCursor++;
      }

      const tagName = rawCell.tagName;
      const attrs = parseAttributes(rawCell.attrText);
      const innerRaw = rawCell.innerHtml;
      const rowSpan = Math.min(10_000, Math.max(1, parseInt(attrs['rowspan'] ?? '1', 10) || 1));
      const colSpan = Math.min(1_000, Math.max(1, parseInt(attrs['colspan'] ?? '1', 10) || 1));

      const parsedStyleInfo = parseInlineStyle(attrs['style']);
      const numberFormat = attrs['data-rs-fmt'];
      const extraStyle: ClipboardCellStyle = {
        ...(tagName === 'th' && parsedStyleInfo.style?.bold === undefined ? { bold: true } : {}),
        ...(numberFormat ? { numberFormat } : {}),
      };
      const style =
        Object.keys(extraStyle).length > 0
          ? { ...parsedStyleInfo.style, ...extraStyle }
          : parsedStyleInfo.style;
      const forceMsoText = parsedStyleInfo.forceMsoText;
      const text = stripCellHtmlToText(innerRaw);

      const parsedCell = classifyParsedCell(text, {
        ...(attrs['data-rs-type'] !== undefined ? { explicitType: attrs['data-rs-type'] } : {}),
        ...(attrs['data-rs-num'] !== undefined ? { explicitNum: attrs['data-rs-num'] } : {}),
        ...(attrs['data-rs-formula'] !== undefined
          ? { explicitFormula: attrs['data-rs-formula'] }
          : {}),
        forceMsoText,
        ...(style !== undefined ? { style } : {}),
        sourceLocale,
        targetLocale,
      });

      if (rowSpan > 1 || colSpan > 1) {
        merges.push({
          rowOffset: rowIdx,
          colOffset: colCursor,
          rowSpan,
          colSpan,
        });
      }

      for (let dr = 0; dr < rowSpan; dr++) {
        const rr = rowIdx + dr;
        if (!grid[rr]) grid[rr] = [];
        if (!occupied[rr]) occupied[rr] = [];
        for (let dc = 0; dc < colSpan; dc++) {
          const cc = colCursor + dc;
          occupied[rr]![cc] = true;
          grid[rr]![cc] =
            dr === 0 && dc === 0
              ? parsedCell
              : {
                  kind: 'empty',
                  value: null,
                  inputText: '',
                  forceText: false,
                };
        }
      }

      colCursor += colSpan;
      if (colCursor > maxCols) {
        maxCols = colCursor;
      }
    }

    while (occupied[rowIdx]![colCursor]) {
      colCursor++;
    }
    if (colCursor > maxCols) {
      maxCols = colCursor;
    }
    rowIdx++;
  }

  const totalRows = grid.length;
  if (totalRows === 0 || maxCols === 0) {
    return {
      rowCount: 0,
      colCount: 0,
      cells: [],
      merges: [],
      sourceFormat: 'html',
    };
  }

  const emptyCell: ParsedClipboardCell = {
    kind: 'empty',
    value: null,
    inputText: '',
    forceText: false,
  };

  const normalizedRows: ParsedClipboardCell[][] = [];
  for (let r = 0; r < totalRows; r++) {
    const srcRow = grid[r] ?? [];
    const outRow: ParsedClipboardCell[] = new Array(maxCols);
    for (let c = 0; c < maxCols; c++) {
      outRow[c] = srcRow[c] ?? emptyCell;
    }
    normalizedRows.push(outRow);
  }

  return {
    rowCount: totalRows,
    colCount: maxCols,
    cells: normalizedRows,
    merges,
    sourceFormat: 'html',
    ...(originMatch
      ? { sourceOrigin: { row: Number(originMatch[1]), col: Number(originMatch[2]) } }
      : {}),
  };
}

/** RFC 4180 / Excel TSV parser supporting quoted cells with embedded tabs, newlines, and `""` escapes. */
export function parseTsvRows(tsv: string): string[][] {
  if (tsv.length === 0) {
    return [];
  }
  const rows: string[][] = [];
  let curRow: string[] = [];
  let curField = '';
  let inQuotes = false;
  let fieldStart = true;

  let i = 0;
  const len = tsv.length;

  while (i < len) {
    const ch = tsv[i]!;
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < len && tsv[i + 1] === '"') {
          curField += '"';
          i += 2;
          continue;
        }
        inQuotes = false;
        i++;
        continue;
      }
      curField += ch;
      i++;
      continue;
    }

    if (fieldStart && ch === '"') {
      inQuotes = true;
      fieldStart = false;
      i++;
      continue;
    }

    if (ch === '\t') {
      curRow.push(curField);
      curField = '';
      fieldStart = true;
      i++;
      continue;
    }

    if (ch === '\r' || ch === '\n') {
      curRow.push(curField);
      rows.push(curRow);
      curRow = [];
      curField = '';
      fieldStart = true;
      if (ch === '\r' && i + 1 < len && tsv[i + 1] === '\n') {
        i += 2;
      } else {
        i++;
      }
      continue;
    }

    curField += ch;
    fieldStart = false;
    i++;
  }

  // Excel Desktop always appends a trailing \r\n to copied TSV; don't emit a spurious blank row at EOF.
  if (curField.length > 0 || curRow.length > 0) {
    curRow.push(curField);
    rows.push(curRow);
  }

  return rows;
}

export function parseTsvClipboard(
  plainText: string,
  options: ClipboardParseOptions = {},
): ParsedClipboardGrid {
  const sourceLocale = options.sourceLocale ?? 'vi-VN';
  const targetLocale = options.targetLocale ?? 'vi-VN';

  const rawRows = parseTsvRows(plainText);
  if (rawRows.length === 0) {
    return {
      rowCount: 0,
      colCount: 0,
      cells: [],
      merges: [],
      sourceFormat: 'empty',
    };
  }

  let maxCols = 0;
  for (const r of rawRows) {
    if (r.length > maxCols) maxCols = r.length;
  }

  const cells: ParsedClipboardCell[][] = rawRows.map((row) => {
    const out: ParsedClipboardCell[] = new Array(maxCols);
    for (let c = 0; c < maxCols; c++) {
      const raw = row[c] ?? '';
      out[c] = classifyParsedCell(raw, {
        forceMsoText: false,
        sourceLocale,
        targetLocale,
      });
    }
    return out;
  });

  return {
    rowCount: cells.length,
    colCount: maxCols,
    cells,
    merges: [],
    sourceFormat: 'tsv',
  };
}

/**
 * Unified two-way clipboard parser: prefers rich `text/html` when a valid `<table>`
 * is present, falling back seamlessly to `text/plain` TSV.
 */
export function parseClipboardData(
  input: { readonly html?: string; readonly plainText?: string },
  options: ClipboardParseOptions = {},
): ParsedClipboardGrid {
  if (input.html && input.html.trim().length > 0) {
    const parsedHtml = parseHtmlClipboard(input.html, options);
    if (parsedHtml && parsedHtml.rowCount > 0 && parsedHtml.colCount > 0) {
      return parsedHtml;
    }
  }
  if (input.plainText && input.plainText.length > 0) {
    return parseTsvClipboard(input.plainText, options);
  }
  return {
    rowCount: 0,
    colCount: 0,
    cells: [],
    merges: [],
    sourceFormat: 'empty',
  };
}
