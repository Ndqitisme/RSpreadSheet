/**
 * @rspreadsheet/core — Pure-JS Fallback Algorithms for Smart Data Operations
 *
 * Used by `StandaloneLightBackend` and as graceful fallback in `WasmBackendAdapter` whenever a
 * WASM stub or older binary does not expose the native Rust FFI method.
 *
 * Licensed under MIT OR Apache-2.0.
 */

import type { CellRange } from '@rspreadsheet/plugin-sdk';
import {
  normalizeRange,
  round15Significant,
  shiftFormula,
  tryParseLocaleNumber,
  type SupportedLocaleId,
} from './clipboard.js';
import type {
  CellSnapshot,
  CellStylePatch,
  ChangeCaseMode,
  ChangeCaseResult,
  CleanupSuggestions,
  ColumnStatsResult,
  ColumnStatsTopValue,
  ConvertTextToNumbersResult,
  FlashFillResult,
  RandomizeRangeResult,
  RemoveBlankRowsResult,
  SheetBackend,
  TrimWhitespaceResult,
} from './backend.js';

/** Clips an arbitrarily large selection (e.g. Ctrl+Space / Ctrl+A) to the sheet's used bounds. */
function clampRangeToUsedBounds(
  backend: SheetBackend,
  sheet: number,
  range: CellRange,
): CellRange {
  const norm = normalizeRange(range);
  const last = backend.getLastUsedCell(sheet);
  return {
    startRow: norm.startRow,
    startCol: norm.startCol,
    endRow: Math.min(norm.endRow, Math.max(norm.startRow, last.row)),
    endCol: Math.min(norm.endCol, Math.max(norm.startCol, last.col)),
  };
}

/** Converts a cell's full style snapshot into an explicit replacement patch (clearing stale keys). */
function styleToFullPatch(style: CellSnapshot['style']): CellStylePatch {
  return {
    fontFamily: style.fontFamily ?? null,
    fontSizePt: style.fontSizePt ?? 11,
    bold: Boolean(style.bold),
    italic: Boolean(style.italic),
    underline: Boolean(style.underline),
    strike: Boolean(style.strike),
    fgColor: style.fgColor ?? null,
    bgColor: style.bgColor ?? null,
    hAlign: style.hAlign ?? 'general',
    vAlign: style.vAlign ?? 'middle',
    wrap: Boolean(style.wrap),
    indent: style.indent ?? 0,
    numberFormat: (style.numberFormat ?? 'general') as NonNullable<CellStylePatch['numberFormat']>,
    checkbox: Boolean(style.checkbox),
    borders: {
      top: style.borders?.top ?? null,
      right: style.borders?.right ?? null,
      bottom: style.borders?.bottom ?? null,
      left: style.borders?.left ?? null,
    },
  };
}

/** Deterministic Mulberry32 PRNG for reproducible `randomizeRange(..., seed)`. */
function mulberry32(seed: number): () => number {
  let a = (seed >>> 0) || 0x9e3779b9;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/** Transforms string case cleanly with full Vietnamese Unicode support (`đ` <-> `Đ`, `ệ` <-> `Ệ`). */
export function applyCaseTransform(
  text: string,
  mode: ChangeCaseMode,
  locale: SupportedLocaleId = 'vi-VN',
): string {
  switch (mode) {
    case 'upper':
      return text.toLocaleUpperCase(locale);
    case 'lower':
      return text.toLocaleLowerCase(locale);
    case 'title': {
      const lower = text.toLocaleLowerCase(locale);
      let out = '';
      let startOfWord = true;
      for (const ch of lower) {
        const isWordChar = /[\p{L}\p{N}]/u.test(ch);
        if (isWordChar) {
          out += startOfWord ? ch.toLocaleUpperCase(locale) : ch;
          startOfWord = false;
        } else {
          out += ch;
          startOfWord = true;
        }
      }
      return out;
    }
    case 'sentence': {
      const lower = text.toLocaleLowerCase(locale);
      let out = '';
      let capitalizeNext = true;
      for (const ch of lower) {
        if (capitalizeNext && /\p{L}/u.test(ch)) {
          out += ch.toLocaleUpperCase(locale);
          capitalizeNext = false;
        } else {
          out += ch;
          if (ch === '.' || ch === '!' || ch === '?' || ch === '\n') {
            capitalizeNext = true;
          }
        }
      }
      return out;
    }
  }
}

export function fallbackTrimWhitespace(
  backend: SheetBackend,
  sheet: number,
  range: CellRange,
): TrimWhitespaceResult {
  const norm = clampRangeToUsedBounds(backend, sheet, range);
  let trimmedCells = 0;
  backend.batch(() => {
    for (let r = norm.startRow; r <= norm.endRow; r++) {
      for (let c = norm.startCol; c <= norm.endCol; c++) {
        const snap = backend.getCellSnapshot(sheet, r, c);
        if (snap.formula || snap.valueKind !== 'text') continue;
        const original = String(snap.rawValue ?? '');
        const cleaned = original
          .split(/\r?\n/)
          .map((line) => line.replace(/[ \t\u00A0]+/g, ' ').trim())
          .join('\n');
        if (cleaned !== original) {
          const nextInput = snap.rawInput.startsWith("'") ? `'${cleaned}` : cleaned;
          backend.setCellInput(sheet, r, c, nextInput, Date.now());
          trimmedCells++;
        }
      }
    }
  });
  return { trimmedCells };
}

export function fallbackChangeCase(
  backend: SheetBackend,
  sheet: number,
  range: CellRange,
  mode: ChangeCaseMode,
): ChangeCaseResult {
  const norm = clampRangeToUsedBounds(backend, sheet, range);
  const locale = backend.getLocale();
  let changedCells = 0;
  backend.batch(() => {
    for (let r = norm.startRow; r <= norm.endRow; r++) {
      for (let c = norm.startCol; c <= norm.endCol; c++) {
        const snap = backend.getCellSnapshot(sheet, r, c);
        if (snap.formula || snap.valueKind !== 'text') continue;
        const original = String(snap.rawValue ?? '');
        if (!original) continue;
        const next = applyCaseTransform(original, mode, locale);
        if (next !== original) {
          const nextInput = snap.rawInput.startsWith("'") ? `'${next}` : next;
          backend.setCellInput(sheet, r, c, nextInput, Date.now());
          changedCells++;
        }
      }
    }
  });
  return { changedCells };
}

export function fallbackConvertTextToNumbers(
  backend: SheetBackend,
  sheet: number,
  range: CellRange,
): ConvertTextToNumbersResult {
  const norm = clampRangeToUsedBounds(backend, sheet, range);
  const locale = backend.getLocale();
  const isVi = locale.toLowerCase().startsWith('vi');
  let convertedCells = 0;
  backend.batch(() => {
    for (let r = norm.startRow; r <= norm.endRow; r++) {
      for (let c = norm.startCol; c <= norm.endCol; c++) {
        const snap = backend.getCellSnapshot(sheet, r, c);
        if (snap.formula || snap.valueKind !== 'text') continue;
        const text = String(snap.rawValue ?? '').trim();
        if (!text) continue;
        const parsed = tryParseLocaleNumber(text, locale, isVi);
        if (parsed === null) continue;
        if (snap.style.numberFormat === 'text') {
          backend.setRangeStyle(
            sheet,
            { startRow: r, startCol: c, endRow: r, endCol: c },
            { numberFormat: parsed.isPercent ? 'percent' : 'general' },
            Date.now(),
          );
        }
        const canonical = parsed.isPercent ? `${parsed.value * 100}%` : String(parsed.value);
        backend.setCellInput(sheet, r, c, isVi ? canonical.replace('.', ',') : canonical, Date.now());
        convertedCells++;
      }
    }
  });
  return { convertedCells };
}

export function fallbackRemoveBlankRows(
  backend: SheetBackend,
  sheet: number,
  range: CellRange,
): RemoveBlankRowsResult {
  const norm = clampRangeToUsedBounds(backend, sheet, range);
  const keptRows: { readonly srcRow: number; readonly snaps: readonly CellSnapshot[] }[] = [];
  let removedRows = 0;
  for (let r = norm.startRow; r <= norm.endRow; r++) {
    const rowSnaps: CellSnapshot[] = [];
    let isBlank = true;
    for (let c = norm.startCol; c <= norm.endCol; c++) {
      const snap = backend.getCellSnapshot(sheet, r, c);
      rowSnaps.push(snap);
      if (snap.valueKind !== 'empty' && snap.displayText.trim() !== '') {
        isBlank = false;
      }
    }
    if (isBlank) removedRows++;
    else keptRows.push({ srcRow: r, snaps: rowSnaps });
  }
  if (removedRows === 0) return { removedRows: 0 };

  const now = Date.now();
  backend.batch(() => {
    const totalRows = norm.endRow - norm.startRow + 1;
    for (let i = 0; i < totalRows; i++) {
      const targetRow = norm.startRow + i;
      const entry = keptRows[i];
      const dr = entry ? targetRow - entry.srcRow : 0;
      for (let c = norm.startCol; c <= norm.endCol; c++) {
        const snap = entry?.snaps[c - norm.startCol];
        const cellRect: CellRange = { startRow: targetRow, startCol: c, endRow: targetRow, endCol: c };
        if (snap) {
          const nextInput = snap.formula
            ? (dr !== 0 ? shiftFormula(snap.formula, dr, 0) : snap.formula)
            : snap.rawInput;
          backend.setRangeStyle(sheet, cellRect, styleToFullPatch(snap.style), now);
          backend.setCellInput(sheet, targetRow, c, nextInput, now);
        } else {
          backend.setCellInput(sheet, targetRow, c, '', now);
          backend.setRangeStyle(sheet, cellRect, styleToFullPatch({}), now);
        }
      }
    }
  });
  return { removedRows };
}

export function fallbackRandomizeRange(
  backend: SheetBackend,
  sheet: number,
  range: CellRange,
  seed?: number,
): RandomizeRangeResult {
  const clamped = clampRangeToUsedBounds(backend, sheet, range);
  let effectiveEndRow = clamped.endRow;
  while (effectiveEndRow >= clamped.startRow) {
    let rowHasValue = false;
    for (let c = clamped.startCol; c <= clamped.endCol; c++) {
      const snap = backend.getCellSnapshot(sheet, effectiveEndRow, c);
      if (snap.valueKind !== 'empty' && snap.displayText.trim() !== '') {
        rowHasValue = true;
        break;
      }
    }
    if (rowHasValue) break;
    effectiveEndRow--;
  }
  const norm: CellRange = { ...clamped, endRow: effectiveEndRow };
  const rowCount = norm.endRow - norm.startRow + 1;
  if (rowCount < 2) return { shuffledRows: 0 };

  const rows: {
    readonly srcRow: number;
    readonly inputs: string[];
    readonly isFormula: boolean[];
    readonly styles: CellSnapshot['style'][];
  }[] = [];
  for (let r = norm.startRow; r <= norm.endRow; r++) {
    const inputs: string[] = [];
    const isFormula: boolean[] = [];
    const styles: CellSnapshot['style'][] = [];
    for (let c = norm.startCol; c <= norm.endCol; c++) {
      const snap = backend.getCellSnapshot(sheet, r, c);
      inputs.push(snap.formula ?? snap.rawInput);
      isFormula.push(Boolean(snap.formula));
      styles.push(snap.style);
    }
    rows.push({ srcRow: r, inputs, isFormula, styles });
  }

  const rng = mulberry32(seed !== undefined ? seed : (Date.now() ^ 0x5f3759df) >>> 0);
  for (let i = rows.length - 1; i > 0; i--) {
    const j = Math.floor(rng() * (i + 1));
    const tmp = rows[i]!;
    rows[i] = rows[j]!;
    rows[j] = tmp;
  }

  const now = Date.now();
  backend.batch(() => {
    for (let i = 0; i < rows.length; i++) {
      const targetRow = norm.startRow + i;
      const rowData = rows[i]!;
      const dr = targetRow - rowData.srcRow;
      for (let c = norm.startCol; c <= norm.endCol; c++) {
        const idx = c - norm.startCol;
        const rawInput = rowData.inputs[idx] ?? '';
        const shiftedInput =
          rowData.isFormula[idx] && dr !== 0 ? shiftFormula(rawInput, dr, 0) : rawInput;
        const cellRect: CellRange = { startRow: targetRow, startCol: c, endRow: targetRow, endCol: c };
        backend.setRangeStyle(sheet, cellRect, styleToFullPatch(rowData.styles[idx] ?? {}), now);
        backend.setCellInput(sheet, targetRow, c, shiftedInput, now);
      }
    }
  });
  return { shuffledRows: rowCount };
}

export function fallbackInspectCleanupSuggestions(
  backend: SheetBackend,
  sheet: number,
  range: CellRange,
): CleanupSuggestions {
  const norm = clampRangeToUsedBounds(backend, sheet, range);
  const locale = backend.getLocale();
  const isVi = locale.toLowerCase().startsWith('vi');
  const scannedRows = norm.endRow - norm.startRow + 1;
  const scannedCols = norm.endCol - norm.startCol + 1;

  const seenRows = new Set<string>();
  let duplicateRows = 0;
  let whitespaceCells = 0;
  let textNumberCells = 0;
  let blankRows = 0;
  const colCaseMap = new Map<number, Map<string, Set<string>>>();
  const colCaseStyles = new Map<number, number>();

  for (let r = norm.startRow; r <= norm.endRow; r++) {
    let rowBlank = true;
    const rowParts: string[] = [];
    for (let c = norm.startCol; c <= norm.endCol; c++) {
      const snap = backend.getCellSnapshot(sheet, r, c);
      rowParts.push(snap.displayText);
      if (snap.valueKind !== 'empty' && snap.displayText.trim() !== '') {
        rowBlank = false;
      }
      if (!snap.formula && snap.valueKind === 'text') {
        const raw = String(snap.rawValue ?? '');
        const trimmed = raw
          .split(/\r?\n/)
          .map((line) => line.replace(/[ \t\u00A0]+/g, ' ').trim())
          .join('\n');
        if (trimmed !== raw) whitespaceCells++;

        const stripped = raw.trim();
        if (stripped.length > 0 && tryParseLocaleNumber(stripped, locale, isVi) !== null) {
          textNumberCells++;
        }

        if (stripped.length > 0 && /\p{L}/u.test(stripped)) {
          let byLower = colCaseMap.get(c);
          if (!byLower) {
            byLower = new Map();
            colCaseMap.set(c, byLower);
          }
          const lowerKey = stripped.toLocaleLowerCase(locale);
          let variants = byLower.get(lowerKey);
          if (!variants) {
            variants = new Set();
            byLower.set(lowerKey, variants);
          }
          variants.add(stripped);

          // Also classify alphabetic case style (skipping row 0 header & numeric codes like SP01)
          const isProbableHeader = r === norm.startRow && scannedRows >= 2;
          if (!isProbableHeader && !/\d/.test(stripped)) {
            const letters = stripped.match(/\p{L}/gu);
            if (letters && letters.length >= 2) {
              const allLower = stripped === lowerKey;
              const allUpper = stripped === stripped.toLocaleUpperCase(locale);
              const firstUpper = letters[0] === letters[0]!.toLocaleUpperCase(locale);
              const bit = allLower ? 1 : allUpper ? 2 : firstUpper ? 4 : 0;
              if (bit !== 0) {
                colCaseStyles.set(c, (colCaseStyles.get(c) ?? 0) | bit);
              }
            }
          }
        }
      }
    }
    if (rowBlank) {
      blankRows++;
    } else {
      const key = rowParts.join('\u0000');
      if (seenRows.has(key)) duplicateRows++;
      else seenRows.add(key);
    }
  }

  const inconsistentCols = new Set<number>();
  for (const [col, byLower] of colCaseMap.entries()) {
    for (const variants of byLower.values()) {
      if (variants.size > 1) {
        inconsistentCols.add(col);
        break;
      }
    }
  }
  for (const [col, mask] of colCaseStyles.entries()) {
    // At least 2 distinct case styles (e.g., all-lower + ALL-UPPER) in the same column
    if ((mask & (mask - 1)) !== 0) {
      inconsistentCols.add(col);
    }
  }
  const inconsistentCaseColIndices = Array.from(inconsistentCols).sort((a, b) => a - b);
  const inconsistentCaseCols = inconsistentCaseColIndices.length;

  return {
    duplicateRows,
    whitespaceCells,
    textNumberCells,
    blankRows,
    inconsistentCaseCols,
    inconsistentCaseColIndices,
    scannedRows,
    scannedCols,
  };
}

export function fallbackColumnStats(
  backend: SheetBackend,
  sheet: number,
  col: number,
  r1: number,
  r2: number,
): ColumnStatsResult {
  const rawStartRow = Math.min(r1, r2);
  const rawEndRow = Math.max(r1, r2);
  const metrics = backend.getSheetMetrics(sheet);
  const lastUsed = backend.getLastUsedCell(sheet);
  const startRow = rawStartRow;
  const endRow =
    rawEndRow >= metrics.rowCount - 1
      ? Math.max(startRow, lastUsed.row)
      : rawEndRow;
  const totalRows = endRow - startRow + 1;
  const scanEnd = Math.min(endRow, lastUsed.row);

  let nonEmpty = 0;
  let empty = Math.max(0, endRow - Math.max(startRow - 1, scanEnd));
  let numericCount = 0;
  let textCount = 0;
  let boolCount = 0;
  let errorCount = 0;

  const nums: number[] = [];
  const freq = new Map<string, number>();

  for (let r = startRow; r <= scanEnd; r++) {
    const snap = backend.getCellSnapshot(sheet, r, col);
    if (snap.valueKind === 'empty') {
      empty++;
      continue;
    }
    nonEmpty++;
    if (snap.valueKind === 'number' && typeof snap.rawValue === 'number' && Number.isFinite(snap.rawValue)) {
      numericCount++;
      nums.push(snap.rawValue);
    } else if (snap.valueKind === 'text') {
      textCount++;
    } else if (snap.valueKind === 'boolean') {
      boolCount++;
    } else if (snap.valueKind === 'error') {
      errorCount++;
    }
    const label = snap.displayText;
    freq.set(label, (freq.get(label) ?? 0) + 1);
  }

  let sum: number | null = null;
  let average: number | null = null;
  let median: number | null = null;
  let min: number | null = null;
  let max: number | null = null;

  if (nums.length > 0) {
    nums.sort((a, b) => a - b);
    let acc = 0;
    for (const n of nums) acc += n;
    sum = round15Significant(acc);
    average = round15Significant(acc / nums.length);
    const mid = nums.length >>> 1;
    median =
      nums.length % 2 === 1
        ? nums[mid]!
        : round15Significant((nums[mid - 1]! + nums[mid]!) / 2);
    min = nums[0]!;
    max = nums[nums.length - 1]!;
  }

  const denom = Math.max(1, nonEmpty);
  const topValues: ColumnStatsTopValue[] = Array.from(freq.entries())
    .sort((a, b) => b[1] - a[1] || (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0))
    .slice(0, 10)
    .map(([value, count]) => ({
      value,
      count,
      pct: Math.round((count / denom) * 1000) / 10,
    }));

  return {
    totalRows,
    nonEmpty,
    empty,
    uniqueCount: freq.size,
    numericCount,
    textCount,
    boolCount,
    errorCount,
    sum,
    average,
    median,
    min,
    max,
    topValues,
  };
}

interface FlashFillRule {
  readonly name: string;
  readonly apply: (sources: readonly string[]) => string;
}

/** Infers a clean deterministic transformation from example rows `(sources -> target)`. */
function inferFlashFillRule(
  examples: readonly { readonly sources: readonly string[]; readonly target: string }[],
  locale: SupportedLocaleId,
): FlashFillRule | null {
  if (examples.length === 0) return null;
  const ex0 = examples[0]!;
  const matchesAll = (fn: (s: readonly string[]) => string): boolean =>
    examples.every((ex) => fn(ex.sources) === ex.target);

  const candidates: FlashFillRule[] = [];

  // 1. Single-column transformations on each source column
  for (let colIdx = 0; colIdx < ex0.sources.length; colIdx++) {
    const src0 = ex0.sources[colIdx]!;
    if (!src0) continue;

    // Exact case transforms
    for (const [mode, label] of [
      ['upper', 'case'],
      ['lower', 'case'],
      ['title', 'case'],
      ['sentence', 'case'],
    ] as const) {
      candidates.push({
        name: label,
        apply: (s) => applyCaseTransform(s[colIdx] ?? '', mode, locale),
      });
    }

    // Delimiter split (space, comma, dash, underscore, @, /, .)
    for (const delim of [' ', '-', '_', ',', '@', '.', '/', ':']) {
      const parts = src0.split(delim).filter((p) => p.length > 0);
      for (let pIdx = 0; pIdx < parts.length; pIdx++) {
        const splitKind = delim === '@' && pIdx === 1 ? 'email-domain' : 'split';
        candidates.push({
          name: splitKind,
          apply: (s) => {
            const segs = (s[colIdx] ?? '').split(delim).filter((p) => p.length > 0);
            return segs[pIdx] ?? '';
          },
        });
        // Negative index from end (last word / domain / surname)
        const neg = parts.length - pIdx;
        candidates.push({
          name: delim === '@' && neg === 1 ? 'email-domain' : 'split',
          apply: (s) => {
            const segs = (s[colIdx] ?? '').split(delim).filter((p) => p.length > 0);
            return segs[segs.length - neg] ?? '';
          },
        });
      }
    }

    // Prefix / Suffix around source value
    const idxInTarget = ex0.target.indexOf(src0);
    if (idxInTarget >= 0) {
      const prefix = ex0.target.slice(0, idxInTarget);
      const suffix = ex0.target.slice(idxInTarget + src0.length);
      candidates.push({
        name: 'wrap',
        apply: (s) => `${prefix}${s[colIdx] ?? ''}${suffix}`,
      });
    }

    // Initials (e.g. "Nguyễn Đức Quý" -> "NĐQ" or "N.Đ.Q")
    candidates.push({
      name: 'initials',
      apply: (s) =>
        (s[colIdx] ?? '')
          .trim()
          .split(/\s+/)
          .filter(Boolean)
          .map((w) => Array.from(w)[0] ?? '')
          .join('')
          .toLocaleUpperCase(locale),
    });

    // Digits extraction
    candidates.push({
      name: 'digits',
      apply: (s) => (s[colIdx] ?? '').replace(/\D+/g, ''),
    });

    // Fixed substring left/right length
    if (ex0.target.length > 0 && src0.startsWith(ex0.target)) {
      const len = ex0.target.length;
      candidates.push({
        name: 'extract',
        apply: (s) => Array.from(s[colIdx] ?? '').slice(0, len).join(''),
      });
    }
    if (ex0.target.length > 0 && src0.endsWith(ex0.target)) {
      const len = ex0.target.length;
      candidates.push({
        name: 'extract',
        apply: (s) => {
          const chars = Array.from(s[colIdx] ?? '');
          return chars.slice(Math.max(0, chars.length - len)).join('');
        },
      });
    }
  }

  // 2. Two-column join with inferred separator (e.g. First + " " + Last, or "A - B")
  if (ex0.sources.length >= 2) {
    for (let a = 0; a < ex0.sources.length; a++) {
      for (let b = 0; b < ex0.sources.length; b++) {
        if (a === b) continue;
        const sa = ex0.sources[a]!;
        const sb = ex0.sources[b]!;
        if (!sa || !sb) continue;
        const ia = ex0.target.indexOf(sa);
        if (ia < 0) continue;
        const ib = ex0.target.indexOf(sb, ia + sa.length);
        if (ib < 0) continue;
        const pre = ex0.target.slice(0, ia);
        const sep = ex0.target.slice(ia + sa.length, ib);
        const post = ex0.target.slice(ib + sb.length);
        candidates.push({
          name: 'combine',
          apply: (s) => `${pre}${s[a] ?? ''}${sep}${s[b] ?? ''}${post}`,
        });
      }
    }
  }

  for (const cand of candidates) {
    if (matchesAll(cand.apply)) {
      return cand;
    }
  }
  return null;
}

export function fallbackFlashFill(
  backend: SheetBackend,
  sheet: number,
  range: CellRange,
): FlashFillResult {
  const norm = clampRangeToUsedBounds(backend, sheet, range);
  const lastUsed = backend.getLastUsedCell(sheet);
  const locale = backend.getLocale();
  const scanTop = norm.startRow;
  const scanBot = Math.min(Math.max(norm.endRow, lastUsed.row), Math.max(norm.startRow, lastUsed.row));

  const countNonEmptyInCol = (col: number, r1: number, r2: number): number => {
    let n = 0;
    for (let r = r1; r <= r2; r++) {
      if (backend.getCellSnapshot(sheet, r, col).displayText.trim().length > 0) n++;
    }
    return n;
  };

  let targetCol = norm.startCol;
  const sourceCols: number[] = [];

  if (norm.endCol > norm.startCol) {
    // Match Rust `flash_fill` sparser-column target detection across multi-column selection (e.g. A1:B5 -> B is target)
    const probeBot = norm.endRow > norm.startRow ? norm.endRow : scanBot;
    const counts: { readonly col: number; readonly count: number }[] = [];
    let maxCount = 0;
    for (let c = norm.startCol; c <= norm.endCol; c++) {
      const cnt = countNonEmptyInCol(c, scanTop, probeBot);
      counts.push({ col: c, count: cnt });
      if (cnt > maxCount) maxCount = cnt;
    }
    // Prefer the rightmost column that has examples (> 0) and unfilled cells (< maxCount)
    let chosenTarget: number | null = null;
    for (let i = counts.length - 1; i >= 0; i--) {
      const entry = counts[i]!;
      if (entry.count > 0 && entry.count < maxCount) {
        chosenTarget = entry.col;
        break;
      }
    }
    targetCol = chosenTarget ?? norm.endCol;
    for (const entry of counts) {
      if (entry.col !== targetCol && entry.count > 0) {
        sourceCols.push(entry.col);
      }
    }
  }

  // Discover contiguous source columns immediately left of targetCol (or right if none on left)
  if (sourceCols.length === 0 && targetCol > 0) {
    for (let c = targetCol - 1; c >= Math.max(0, targetCol - 4); c--) {
      if (countNonEmptyInCol(c, scanTop, scanBot) > 0) sourceCols.unshift(c);
      else break;
    }
  }
  if (sourceCols.length === 0) {
    for (let c = targetCol + 1; c <= Math.min(lastUsed.col, targetCol + 4); c++) {
      if (countNonEmptyInCol(c, scanTop, scanBot) > 0) sourceCols.push(c);
      else break;
    }
  }
  if (sourceCols.length === 0) {
    return { filled: 0, pattern: '', appliedRange: null };
  }

  // Expand row window around selection along contiguous non-empty source rows
  const rowHasSource = (r: number): boolean =>
    sourceCols.some((c) => backend.getCellSnapshot(sheet, r, c).displayText.trim().length > 0);

  let topRow = norm.startRow;
  let botRow = Math.max(norm.endRow, norm.startRow);
  if (norm.startRow === norm.endRow) {
    while (topRow > 0 && rowHasSource(topRow - 1)) topRow--;
    while (botRow < lastUsed.row && rowHasSource(botRow + 1)) botRow++;
  }

  const examples: { readonly sources: string[]; readonly target: string }[] = [];
  const fillRows: { readonly row: number; readonly sources: string[] }[] = [];

  for (let r = topRow; r <= botRow; r++) {
    const sources = sourceCols.map((c) => backend.getCellSnapshot(sheet, r, c).displayText);
    if (!sources.some((s) => s.trim().length > 0)) continue;
    const targetSnap = backend.getCellSnapshot(sheet, r, targetCol);
    if (targetSnap.valueKind !== 'empty' && targetSnap.displayText.length > 0) {
      examples.push({ sources, target: targetSnap.displayText });
    } else {
      fillRows.push({ row: r, sources });
    }
  }

  if (examples.length === 0 || fillRows.length === 0) {
    return { filled: 0, pattern: '', appliedRange: null };
  }

  // If the top row looks like a header (first row has non-empty target AND at least 2 examples),
  // try inferring from all examples first, then skipping row 0 header if needed.
  let rule = inferFlashFillRule(examples, locale);
  if (!rule && examples.length >= 2) {
    rule = inferFlashFillRule(examples.slice(1), locale);
  }
  if (!rule) {
    return { filled: 0, pattern: '', appliedRange: null };
  }

  let filled = 0;
  let minRow = Number.POSITIVE_INFINITY;
  let maxRow = -1;
  backend.batch(() => {
    for (const item of fillRows) {
      const value = rule!.apply(item.sources);
      backend.setCellInput(sheet, item.row, targetCol, value, Date.now());
      filled++;
      if (item.row < minRow) minRow = item.row;
      if (item.row > maxRow) maxRow = item.row;
    }
  });

  return {
    filled,
    pattern: rule.name,
    appliedRange:
      filled > 0
        ? { startRow: minRow, startCol: targetCol, endRow: maxRow, endCol: targetCol }
        : null,
  };
}
