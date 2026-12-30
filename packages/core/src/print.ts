/**
 * @rspreadsheet/core — Pagination Engine, Print Preview & Vector HTML/SVG Print Generator
 *
 * Implements docs/DESIGN.md §3.4(5):
 * - Page Setup (`A4` / `Letter` / `A3` / `Legal`, `Portrait` / `Landscape`,
 *   `Fit All Columns on One Page`, `Fit Sheet on One Page`, Repeat Header Rows/Cols, Gridlines, Headings)
 * - Strict Whole-Cell & Merge-Aware Pagination (NEVER slices a cell or fitable merged region across pages)
 * - Vector HTML/SVG Print Document Generator that ALWAYS bypasses Dark Mode (`CellInkMap`),
 *   forcing crisp white paper (`#FFFFFF`) and dark ink (`#22252A`) with `@page` rules and
 *   Vietnamese-safe self-hosted font stack (`Inter`, `Be Vietnam Pro`, `JetBrains Mono`, `line-height >= 1.45`).
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { LIGHT_CANVAS_TOKENS, argbToHex, cssColorToArgb, relativeLuminance } from '@rspreadsheet/theme';
import type { CellRange } from '@rspreadsheet/plugin-sdk';
import { isAxisFitted } from './page-breaks.js';
import { colIndexToLetters, normalizeRange } from './clipboard.js';
import { escapeHtml } from './html-escape.js';
import type {
  MediaAsset,
  PrintCellSnapshot,
  PrintSheetSnapshot,
  SheetDrawingCrop,
  SheetDrawingItem,
  SheetDrawingShape,
} from './backend.js';
import {
  computeRotatedAabb,
  isBrowserSupportedImageMime,
  isExplicitlyUnsupportedMime,
  isSupportedShapeGeometry,
  resolvePlaceholderBadge,
  sniffImageMime,
  sortDrawingsByZOrder,
} from './drawing-layer.js';

export type PrintPaperSize = 'A4' | 'A5' | 'B5' | 'Letter' | 'A3' | 'Legal' | 'Custom';
export type PrintOrientation = 'portrait' | 'landscape';
export type PrintFitMode = 'actual' | 'fit-columns' | 'fit-rows' | 'fit-sheet' | 'fit-custom';
export type PrintScope = 'active-sheet' | 'selection' | 'workbook';
export type PrintPageOrder = 'down-then-over' | 'over-then-down';
export type PrintMarginPreset = 'normal' | 'narrow' | 'wide' | 'custom';

export interface PrintMarginsMm {
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly left: number;
  readonly header: number;
  readonly footer: number;
}

export interface PrintPageSetup {
  readonly paperSize: PrintPaperSize;
  /** Optional custom paper width in millimeters when `paperSize === 'Custom'`. */
  readonly customPaperWidthMm?: number;
  /** Optional custom paper height in millimeters when `paperSize === 'Custom'`. */
  readonly customPaperHeightMm?: number;
  /** Alias for `customPaperWidthMm` when `paperSize === 'Custom'`. */
  readonly customWidthMm?: number;
  /** Alias for `customPaperHeightMm` when `paperSize === 'Custom'`. */
  readonly customHeightMm?: number;
  readonly orientation: PrintOrientation;
  readonly fitMode: PrintFitMode;
  /** Zoom percentage `10..400` used when `fitMode === 'actual'`. Default: `100`. */
  readonly scalePercent: number;
  /** Target horizontal page count (`0` = unbounded) when `fitMode === 'fit-custom'`. */
  readonly fitToWidth?: number;
  /** Target vertical page count (`0` = unbounded) when `fitMode === 'fit-custom'`. */
  readonly fitToHeight?: number;
  readonly marginsMm: PrintMarginsMm;
  readonly centerHorizontally?: boolean;
  readonly centerVertically?: boolean;
  readonly pageOrder?: PrintPageOrder;
  /** Number of top rows (`0..N`) repeated at the top of every vertical printed page. */
  readonly repeatHeaderRows: number;
  /** Number of left columns (`0..N`) repeated at the left of every horizontal printed page. */
  readonly repeatHeaderCols: number;
  /** Explicit repeated row span `[startRow, endRow]` (0-based inclusive), if loaded from `.xlsx`. */
  readonly titleRows?: readonly [number, number] | null;
  /** Explicit repeated column span `[startCol, endCol]` (0-based inclusive), if loaded from `.xlsx`. */
  readonly titleCols?: readonly [number, number] | null;
  /** Rows (0-based) a new page starts at because the user said so. */
  readonly manualRowBreaks?: readonly number[];
  /** Columns (0-based) a new page starts at because the user said so. */
  readonly manualColBreaks?: readonly number[];
  readonly showGridlines: boolean;
  readonly showHeadings: boolean;
  readonly blackAndWhite?: boolean;
  readonly printArea?: CellRange | null;
  readonly hasExplicitHeader?: boolean;
  readonly hasExplicitFooter?: boolean;
  /** Optional header template supporting Excel dynamic tokens (`&P`, `&N`, `&D`, `&F`, `&A`). */
  readonly headerTemplate?: string;
  /** Optional footer template supporting Excel dynamic tokens (`&P`, `&N`, `&D`, `&F`, `&A`). */
  readonly footerTemplate?: string;
}

export interface PrintRenderOverride extends Partial<PrintPageSetup> {
  readonly scope?: PrintScope;
  readonly selectionRange?: CellRange | null;
  readonly ignorePrintArea?: boolean;
  readonly locale?: string;
  readonly printDateText?: string;
}

export interface PrintPlanSummary {
  readonly totalPages: number;
  readonly rawTotalPages: number;
  readonly scale: number;
  readonly paperWidthMm: number;
  readonly paperHeightMm: number;
  readonly printableWidthPx: number;
  readonly printableHeightPx: number;
  readonly printArea: CellRange | null;
  readonly explicitPrintArea: CellRange | null;
  readonly rowBreaks: readonly number[];
  readonly colBreaks: readonly number[];
  /** Manual breaks as they fall on the sheet, off hidden rows, inside the area or not. */
  readonly manualRowBreaks: readonly number[];
  readonly manualColBreaks: readonly number[];
}

export const EMPTY_PRINT_PLAN_SUMMARY: PrintPlanSummary = Object.freeze({
  totalPages: 1,
  rawTotalPages: 0,
  scale: 1,
  paperWidthMm: 210,
  paperHeightMm: 297,
  printableWidthPx: 659.3,
  printableHeightPx: 978.5,
  printArea: null,
  explicitPrintArea: null,
  rowBreaks: Object.freeze([]),
  colBreaks: Object.freeze([]),
  manualRowBreaks: Object.freeze([]),
  manualColBreaks: Object.freeze([]),
});

export const PAPER_DIMENSIONS_MM: Readonly<
  Record<PrintPaperSize, { readonly widthMm: number; readonly heightMm: number }>
> = Object.freeze({
  A4: Object.freeze({ widthMm: 210, heightMm: 297 }),
  A5: Object.freeze({ widthMm: 148, heightMm: 210 }),
  B5: Object.freeze({ widthMm: 182, heightMm: 257 }),
  Letter: Object.freeze({ widthMm: 215.9, heightMm: 279.4 }),
  A3: Object.freeze({ widthMm: 297, heightMm: 420 }),
  Legal: Object.freeze({ widthMm: 215.9, heightMm: 355.6 }),
  Custom: Object.freeze({ widthMm: 210, heightMm: 297 }),
});

export const PRINT_PAPER_SIZE_OPTIONS: readonly (readonly [PrintPaperSize, string])[] = Object.freeze([
  ['A4', 'A4 (210 × 297 mm)'],
  ['A5', 'A5 (148 × 210 mm)'],
  ['B5', 'B5 (182 × 257 mm)'],
  ['Letter', 'Letter (8.5 × 11 in)'],
  ['A3', 'A3 (297 × 420 mm)'],
  ['Legal', 'Legal (8.5 × 14 in)'],
]);

export const DEFAULT_PRINT_MARGINS_MM: PrintMarginsMm = Object.freeze({
  top: 19.05,
  right: 17.78,
  bottom: 19.05,
  left: 17.78,
  header: 7.62,
  footer: 7.62,
});

export const EXCEL_MARGIN_PRESETS_MM: Readonly<
  Record<Exclude<PrintMarginPreset, 'custom'>, PrintMarginsMm>
> = Object.freeze({
  normal: DEFAULT_PRINT_MARGINS_MM,
  narrow: Object.freeze({
    top: 19.05,
    right: 6.35,
    bottom: 19.05,
    left: 6.35,
    header: 7.62,
    footer: 7.62,
  }),
  wide: Object.freeze({
    top: 25.4,
    right: 25.4,
    bottom: 25.4,
    left: 25.4,
    header: 12.7,
    footer: 12.7,
  }),
});

export function detectPrintMarginPreset(margins: PrintMarginsMm): PrintMarginPreset {
  const close = (a: number, b: number): boolean => Math.abs(a - b) <= 0.2;
  for (const key of ['normal', 'narrow', 'wide'] as const) {
    const p = EXCEL_MARGIN_PRESETS_MM[key];
    if (
      close(margins.top, p.top) &&
      close(margins.right, p.right) &&
      close(margins.bottom, p.bottom) &&
      close(margins.left, p.left)
    ) {
      return key;
    }
  }
  return 'custom';
}

export function formatPrintAreaA1(range: CellRange | null | undefined): string {
  if (!range) return '';
  const r = normalizeRange(range);
  const start = `${colIndexToLetters(r.startCol)}${r.startRow + 1}`;
  const end = `${colIndexToLetters(r.endCol)}${r.endRow + 1}`;
  return start === end ? start : `${start}:${end}`;
}

export function parseTupleRange(raw: unknown): CellRange | null {
  if (Array.isArray(raw) && raw.length >= 4) {
    const r1 = Number(raw[0]);
    const c1 = Number(raw[1]);
    const r2 = Number(raw[2]);
    const c2 = Number(raw[3]);
    if ([r1, c1, r2, c2].every(Number.isFinite)) {
      return normalizeRange({ startRow: r1, startCol: c1, endRow: r2, endCol: c2 });
    }
  } else if (raw && typeof raw === 'object') {
    const obj = raw as Partial<CellRange>;
    if (
      typeof obj.startRow === 'number' &&
      typeof obj.startCol === 'number' &&
      typeof obj.endRow === 'number' &&
      typeof obj.endCol === 'number'
    ) {
      return normalizeRange(obj as CellRange);
    }
  }
  return null;
}

/** Repeated rows and columns are held as a span and as a count from the first one: a patch sets both. */
function repeatedTitles(patch: Partial<PrintPageSetup>): Partial<PrintPageSetup> {
  const both = (
    span: readonly [number, number] | null | undefined,
    count: number | undefined,
  ): readonly [readonly [number, number] | null, number] | null => {
    if (span !== undefined) return [span, span?.[0] === 0 ? span[1] + 1 : 0];
    if (count !== undefined) return [count > 0 ? [0, count - 1] : null, count];
    return null;
  };
  const rows = both(patch.titleRows, patch.repeatHeaderRows);
  const cols = both(patch.titleCols, patch.repeatHeaderCols);
  return {
    ...(rows && { titleRows: rows[0], repeatHeaderRows: rows[1] }),
    ...(cols && { titleCols: cols[0], repeatHeaderCols: cols[1] }),
  };
}

/** The rows repeated on every page as the ribbon lists them: `4` for rows 1–4, `5-6` for rows 5–6. */
export function repeatedRowsChoice(setup: PrintPageSetup): { readonly value: string; readonly label: string } {
  const [first, last] = setup.titleRows ?? [0, Math.trunc(setup.repeatHeaderRows) - 1];
  if (last < first) return { value: '0', label: '0' };
  const label = first === last ? String(first + 1) : `${first + 1}–${last + 1}`;
  return { value: first === 0 ? String(last + 1) : `${first + 1}-${last + 1}`, label };
}

export function mergePrintPageSetup(
  base: PrintPageSetup,
  patch: Partial<PrintPageSetup>,
): PrintPageSetup {
  return {
    ...base,
    ...patch,
    ...repeatedTitles(patch),
    marginsMm: patch.marginsMm ? { ...base.marginsMm, ...patch.marginsMm } : base.marginsMm,
  };
}

export function defaultPrintFooterTemplate(locale?: string): string {
  const lc = String(locale ?? '').trim().toLowerCase();
  if (lc.startsWith('zh')) return '第 &P / &N 页';
  if (lc.startsWith('en')) return 'Page &P / &N';
  return 'Trang &P / &N';
}

export const DEFAULT_PRINT_PAGE_SETUP: PrintPageSetup = Object.freeze({
  paperSize: 'A4',
  orientation: 'portrait',
  fitMode: 'fit-columns',
  scalePercent: 100,
  fitToWidth: 1,
  fitToHeight: 0,
  marginsMm: DEFAULT_PRINT_MARGINS_MM,
  centerHorizontally: false,
  centerVertically: false,
  pageOrder: 'down-then-over',
  repeatHeaderRows: 0,
  repeatHeaderCols: 0,
  titleRows: null,
  titleCols: null,
  showGridlines: true,
  showHeadings: false,
  blackAndWhite: false,
  printArea: null,
  headerTemplate: '',
  footerTemplate: '',
});

const PX_PER_MM_96DPI = 96 / 25.4;
const PRINT_ROW_HEADING_WIDTH_PX = 40;
const PRINT_COL_HEADING_HEIGHT_PX = 24;

export interface PrintPageSlice {
  readonly pageNumber: number;
  readonly totalPages: number;
  /** Repeated title rows prepended to this page (`0..repeatHeaderRows-1`). */
  readonly repeatedRows: readonly number[];
  /** Non-hidden body rows included exclusively on this page. */
  readonly bodyRows: readonly number[];
  /** Repeated title columns prepended to this page (`0..repeatHeaderCols-1`). */
  readonly repeatedCols: readonly number[];
  /** Non-hidden body columns included exclusively on this page. */
  readonly bodyCols: readonly number[];
  /** Effective uniform scale factor (`0.1 .. 4.0`) applied to cell dimensions & font sizes. */
  readonly scale: number;
  readonly paperWidthMm: number;
  readonly paperHeightMm: number;
  readonly contentWidthPx: number;
  readonly contentHeightPx: number;
}

export interface PrintPaginationResult {
  readonly pages: readonly PrintPageSlice[];
  readonly scale: number;
  readonly paperWidthMm: number;
  readonly paperHeightMm: number;
  readonly printableWidthPx: number;
  readonly printableHeightPx: number;
}

export function resolvePaperDimensionsMm(
  paperSize: PrintPaperSize,
  orientation: PrintOrientation,
  customWidthMm?: number,
  customHeightMm?: number,
): { readonly widthMm: number; readonly heightMm: number } {
  const base =
    paperSize === 'Custom'
      ? {
          widthMm:
            typeof customWidthMm === 'number' && Number.isFinite(customWidthMm) && customWidthMm >= 40
              ? customWidthMm
              : PAPER_DIMENSIONS_MM.A4.widthMm,
          heightMm:
            typeof customHeightMm === 'number' && Number.isFinite(customHeightMm) && customHeightMm >= 40
              ? customHeightMm
              : PAPER_DIMENSIONS_MM.A4.heightMm,
        }
      : (PAPER_DIMENSIONS_MM[paperSize] ?? PAPER_DIMENSIONS_MM.A4);
  return orientation === 'landscape'
    ? { widthMm: base.heightMm, heightMm: base.widthMm }
    : { widthMm: base.widthMm, heightMm: base.heightMm };
}

/**
 * Splits an ordered list of visible row/column indices into whole-cell pages without ever
 * slicing an individual cell or tearing an in-bounds merged span across a page boundary.
 */
function sliceAxisWholeCells(
  indices: readonly number[],
  sizeOf: (idx: number) => number,
  maxBudgetPx: number,
  mergedSpans: readonly { readonly start: number; readonly end: number }[],
  manualBreaks: readonly number[],
): number[][] {
  if (indices.length === 0) {
    return [[]];
  }
  const budget = Math.max(1, maxBudgetPx);
  const pages: number[][] = [];
  let i = 0;

  while (i < indices.length) {
    const page: number[] = [];
    let usedPx = 0;

    while (i < indices.length) {
      const idx = indices[i]!;
      if (page.length > 0 && manualBreaks.includes(idx)) break;
      const itemSize = Math.max(1, sizeOf(idx));

      // Check if `idx` starts a merged span along this axis; if so, prefer keeping the entire merge together!
      let mergeEnd = idx;
      for (const span of mergedSpans) {
        if (span.start <= idx && span.end > mergeEnd) {
          mergeEnd = span.end;
        }
      }
      // A manual break cuts through merged cells: the user put it there.
      for (const b of manualBreaks) {
        if (b > idx && b <= mergeEnd) mergeEnd = b - 1;
      }

      if (mergeEnd > idx) {
        // Sum total size of all visible items up through mergeEnd
        let groupSize = 0;
        let endCursor = i;
        while (endCursor < indices.length && indices[endCursor]! <= mergeEnd) {
          groupSize += Math.max(1, sizeOf(indices[endCursor]!));
          endCursor++;
        }

        if (usedPx + groupSize <= budget + 0.01) {
          while (i < endCursor) {
            page.push(indices[i]!);
            i++;
          }
          usedPx += groupSize;
          continue;
        }
        // Merge doesn't fit in remaining space on current page: if current page already has rows/cols, break BEFORE the merge!
        if (page.length > 0 && groupSize <= budget + 0.01) {
          break;
        }
      }

      if (page.length > 0 && usedPx + itemSize > budget + 0.01) {
        break;
      }

      // Always advance at least 1 whole cell per page even if a single giant cell exceeds page budget (prevents infinite loop).
      page.push(idx);
      usedPx += itemSize;
      i++;
    }

    pages.push(page);
  }

  return pages;
}

/**
 * Paginates a worksheet snapshot into non-splitting `PrintPageSlice` pages.
 */
export function paginateSheetForPrint(
  snapshot: PrintSheetSnapshot,
  setup: PrintPageSetup = DEFAULT_PRINT_PAGE_SETUP,
): PrintPaginationResult {
  const { widthMm: paperWidthMm, heightMm: paperHeightMm } = resolvePaperDimensionsMm(
    setup.paperSize,
    setup.orientation,
    setup.customWidthMm ?? setup.customPaperWidthMm,
    setup.customHeightMm ?? setup.customPaperHeightMm,
  );

  const printableWidthMm = Math.max(
    30,
    paperWidthMm - setup.marginsMm.left - setup.marginsMm.right,
  );
  const hasHeader = Boolean(setup.headerTemplate && setup.headerTemplate.trim().length > 0);
  const hasFooter = Boolean(setup.footerTemplate && setup.footerTemplate.trim().length > 0);
  const effectiveTopMm = hasHeader
    ? Math.max(setup.marginsMm.top, setup.marginsMm.header + 4)
    : setup.marginsMm.top;
  const effectiveBottomMm = hasFooter
    ? Math.max(setup.marginsMm.bottom, setup.marginsMm.footer + 4)
    : setup.marginsMm.bottom;
  const printableHeightMm = Math.max(30, paperHeightMm - effectiveTopMm - effectiveBottomMm);

  const printableWidthPx = printableWidthMm * PX_PER_MM_96DPI;
  const printableHeightPx = printableHeightMm * PX_PER_MM_96DPI;

  let defaultEndRow = Math.max(0, snapshot.usedEndRow);
  let defaultEndCol = Math.max(0, snapshot.usedEndCol);
  if (!setup.printArea && snapshot.drawings && snapshot.drawings.length > 0) {
    for (const d of snapshot.drawings) {
      if (d.hidden) continue;
      const dr = d.toRow ?? d.fromRow;
      const dc = d.toCol ?? d.fromCol;
      if (Number.isFinite(dr) && dr > defaultEndRow) defaultEndRow = dr;
      if (Number.isFinite(dc) && dc > defaultEndCol) defaultEndCol = dc;
    }
  }

  const area = setup.printArea
    ? normalizeRange(setup.printArea)
    : {
        startRow: 0,
        startCol: 0,
        endRow: defaultEndRow,
        endCol: defaultEndCol,
      };

  const repeatRowEnd = Math.max(0, Math.trunc(setup.repeatHeaderRows)) - 1;
  const repeatColEnd = Math.max(0, Math.trunc(setup.repeatHeaderCols)) - 1;

  const repeatedRows: number[] = [];
  for (let r = 0; r <= repeatRowEnd && r <= area.endRow; r++) {
    if (!snapshot.hiddenRows.has(r)) repeatedRows.push(r);
  }

  const bodyRowCandidates: number[] = [];
  for (let r = Math.max(area.startRow, repeatRowEnd + 1); r <= area.endRow; r++) {
    if (!snapshot.hiddenRows.has(r)) bodyRowCandidates.push(r);
  }

  const repeatedCols: number[] = [];
  for (let c = 0; c <= repeatColEnd && c <= area.endCol; c++) {
    if (!snapshot.hiddenCols.has(c)) repeatedCols.push(c);
  }

  const bodyColCandidates: number[] = [];
  for (let c = Math.max(area.startCol, repeatColEnd + 1); c <= area.endCol; c++) {
    if (!snapshot.hiddenCols.has(c)) bodyColCandidates.push(c);
  }

  const colSize = (c: number): number => snapshot.colWidthsPx[c] ?? 120;
  const rowSize = (r: number): number => snapshot.rowHeightsPx[r] ?? 30;

  const headingW = setup.showHeadings ? PRINT_ROW_HEADING_WIDTH_PX : 0;
  const headingH = setup.showHeadings ? PRINT_COL_HEADING_HEIGHT_PX : 0;

  const repeatedColsWidth = repeatedCols.reduce((acc, c) => acc + colSize(c), 0);
  const bodyColsWidth = bodyColCandidates.reduce((acc, c) => acc + colSize(c), 0);
  const totalUnscaledWidth = headingW + repeatedColsWidth + bodyColsWidth;

  const repeatedRowsHeight = repeatedRows.reduce((acc, r) => acc + rowSize(r), 0);
  const bodyRowsHeight = bodyRowCandidates.reduce((acc, r) => acc + rowSize(r), 0);
  const totalUnscaledHeight = headingH + repeatedRowsHeight + bodyRowsHeight;

  let scale = Math.min(4, Math.max(0.1, setup.scalePercent / 100));
  const fitW = Math.max(0, Math.trunc(setup.fitToWidth ?? 1));
  const fitH = Math.max(0, Math.trunc(setup.fitToHeight ?? 1));
  if (setup.fitMode === 'fit-columns') {
    scale =
      totalUnscaledWidth > printableWidthPx
        ? Math.max(0.1, printableWidthPx / totalUnscaledWidth)
        : 1.0;
  } else if (setup.fitMode === 'fit-rows') {
    scale =
      totalUnscaledHeight > printableHeightPx
        ? Math.max(0.1, printableHeightPx / totalUnscaledHeight)
        : 1.0;
  } else if (setup.fitMode === 'fit-sheet') {
    const sx = totalUnscaledWidth > 0 ? printableWidthPx / totalUnscaledWidth : 1;
    const sy = totalUnscaledHeight > 0 ? printableHeightPx / totalUnscaledHeight : 1;
    scale = Math.max(0.1, Math.min(1.0, sx, sy));
  } else if (setup.fitMode === 'fit-custom') {
    const sx =
      fitW > 0 && totalUnscaledWidth > 0
        ? (printableWidthPx * fitW) / totalUnscaledWidth
        : 1.0;
    const sy =
      fitH > 0 && totalUnscaledHeight > 0
        ? (printableHeightPx * fitH) / totalUnscaledHeight
        : 1.0;
    scale = Math.max(0.1, Math.min(1.0, sx, sy));
  }

  const unscaledColBudget =
    setup.fitMode === 'fit-columns' ||
    setup.fitMode === 'fit-sheet' ||
    (setup.fitMode === 'fit-custom' && fitW === 1)
      ? Number.POSITIVE_INFINITY
      : Math.max(40, printableWidthPx / scale - headingW - repeatedColsWidth);

  const unscaledRowBudget =
    setup.fitMode === 'fit-rows' ||
    setup.fitMode === 'fit-sheet' ||
    (setup.fitMode === 'fit-custom' && fitH === 1)
      ? Number.POSITIVE_INFINITY
      : Math.max(24, printableHeightPx / scale - headingH - repeatedRowsHeight);

  const rowMergeSpans = snapshot.merges.map((m) => {
    const nm = normalizeRange(m);
    return { start: nm.startRow, end: nm.endRow };
  });
  const colMergeSpans = snapshot.merges.map((m) => {
    const nm = normalizeRange(m);
    return { start: nm.startCol, end: nm.endCol };
  });

  const manualOn = (axis: 'row' | 'col', breaks: readonly number[] | undefined): readonly number[] =>
    isAxisFitted(setup, axis) ? [] : (breaks ?? []);
  const colPages =
    bodyColCandidates.length === 0
      ? [[]]
      : sliceAxisWholeCells(bodyColCandidates, colSize, unscaledColBudget, colMergeSpans, manualOn('col', setup.manualColBreaks));
  const rowPages =
    bodyRowCandidates.length === 0
      ? [[]]
      : sliceAxisWholeCells(bodyRowCandidates, rowSize, unscaledRowBudget, rowMergeSpans, manualOn('row', setup.manualRowBreaks));

  const rawSlices: Omit<PrintPageSlice, 'pageNumber' | 'totalPages'>[] = [];
  const pushBandPair = (colGroup: number[], rowGroup: number[]): void => {
    const colsOnPage = [...repeatedCols, ...colGroup];
    const rowsOnPage = [...repeatedRows, ...rowGroup];
    if (colsOnPage.length === 0 && rowsOnPage.length === 0) return;
    const contentW =
      (headingW + colsOnPage.reduce((sum, c) => sum + colSize(c), 0)) * scale;
    const contentH =
      (headingH + rowsOnPage.reduce((sum, r) => sum + rowSize(r), 0)) * scale;
    rawSlices.push({
      repeatedRows,
      bodyRows: rowGroup,
      repeatedCols,
      bodyCols: colGroup,
      scale,
      paperWidthMm,
      paperHeightMm,
      contentWidthPx: contentW,
      contentHeightPx: contentH,
    });
  };

  if (setup.pageOrder === 'over-then-down') {
    for (const rowGroup of rowPages) {
      for (const colGroup of colPages) {
        pushBandPair(colGroup, rowGroup);
      }
    }
  } else {
    for (const colGroup of colPages) {
      for (const rowGroup of rowPages) {
        pushBandPair(colGroup, rowGroup);
      }
    }
  }

  if (rawSlices.length === 0) {
    rawSlices.push({
      repeatedRows: [],
      bodyRows: [0],
      repeatedCols: [],
      bodyCols: [0],
      scale,
      paperWidthMm,
      paperHeightMm,
      contentWidthPx: 120 * scale,
      contentHeightPx: 30 * scale,
    });
  }

  const totalPages = rawSlices.length;
  const pages: PrintPageSlice[] = rawSlices.map((s, idx) => ({
    ...s,
    pageNumber: idx + 1,
    totalPages,
  }));

  return {
    pages,
    scale,
    paperWidthMm,
    paperHeightMm,
    printableWidthPx,
    printableHeightPx,
  };
}


export interface GeneratePrintHtmlOptions {
  /** Ambient UI theme passed in to verify that Dark Mode is ALWAYS ignored for printing. */
  readonly activeUiTheme?: 'light' | 'dark';
  /** Fixed print date string for deterministic unit tests (defaults to localized today). */
  readonly printDateText?: string;
  /** Locale used for `<html lang="...">` and fallback default page footer when `footerTemplate` is omitted. */
  readonly locale?: string;
  /** Optional 1-based start page (`1..totalPages`). */
  readonly startPage?: number;
  /** Optional 1-based inclusive end page (`0` or omitted = all pages). */
  readonly endPage?: number;
}

export function computePrintPlanFromSnapshot(
  snapshot: PrintSheetSnapshot,
  setup: PrintPageSetup = DEFAULT_PRINT_PAGE_SETUP,
  override?: PrintRenderOverride,
): PrintPlanSummary {
  const effectiveSetup = resolveEffectiveSetupForOverride(setup, override);
  const pagination = paginateSheetForPrint(snapshot, effectiveSetup);
  const explicitArea =
    override?.ignorePrintArea || override?.scope === 'selection'
      ? null
      : setup.printArea
        ? normalizeRange(setup.printArea)
        : null;
  const printArea = effectiveSetup.printArea
    ? normalizeRange(effectiveSetup.printArea)
    : {
        startRow: 0,
        startCol: 0,
        endRow: Math.max(0, snapshot.usedEndRow),
        endCol: Math.max(0, snapshot.usedEndCol),
      };
  const rowBreakSet = new Set<number>();
  const colBreakSet = new Set<number>();
  for (let i = 1; i < pagination.pages.length; i++) {
    const prev = pagination.pages[i - 1]!;
    const cur = pagination.pages[i]!;
    if (cur.bodyRows.length > 0 && prev.bodyRows.length > 0 && cur.bodyRows[0]! > prev.bodyRows[0]!) {
      rowBreakSet.add(cur.bodyRows[0]!);
    }
    if (cur.bodyCols.length > 0 && prev.bodyCols.length > 0 && cur.bodyCols[0]! > prev.bodyCols[0]!) {
      colBreakSet.add(cur.bodyCols[0]!);
    }
  }
  return {
    totalPages: Math.max(1, pagination.pages.length),
    rawTotalPages: pagination.pages.length,
    scale: pagination.scale,
    paperWidthMm: pagination.paperWidthMm,
    paperHeightMm: pagination.paperHeightMm,
    printableWidthPx: pagination.printableWidthPx,
    printableHeightPx: pagination.printableHeightPx,
    printArea,
    explicitPrintArea: explicitArea,
    rowBreaks: [...rowBreakSet].sort((a, b) => a - b),
    colBreaks: [...colBreakSet].sort((a, b) => a - b),
    manualRowBreaks: effectiveSetup.manualRowBreaks ?? [],
    manualColBreaks: effectiveSetup.manualColBreaks ?? [],
  };
}

export function resolveEffectiveSetupForOverride(
  base: PrintPageSetup,
  override?: PrintRenderOverride,
): PrintPageSetup {
  if (!override) return base;
  const merged = mergePrintPageSetup(base, override);
  if (override.scope === 'selection' && override.selectionRange) {
    return { ...merged, printArea: normalizeRange(override.selectionRange) };
  }
  if (override.ignorePrintArea) {
    return { ...merged, printArea: null };
  }
  return merged;
}

function expandHeaderFooterTokens(
  template: string | undefined,
  ctx: {
    readonly pageNumber: number;
    readonly totalPages: number;
    readonly dateText: string;
    readonly workbookTitle: string;
    readonly sheetName: string;
  },
): string {
  if (!template) return '';
  return template
    .replace(/&P/g, String(ctx.pageNumber))
    .replace(/&N/g, String(ctx.totalPages))
    .replace(/&D/g, ctx.dateText)
    .replace(/&F/g, ctx.workbookTitle)
    .replace(/&A/g, ctx.sheetName);
}

function normalizePrintHex(color: string | undefined | null): string | undefined {
  if (!color) return undefined;
  try {
    const argb = cssColorToArgb(color);
    if (((argb >>> 24) & 0xff) === 0) return undefined;
    return argbToHex(argb, false);
  } catch {
    return undefined;
  }
}

function bytesToBase64(bytes: Uint8Array): string {
  const globalBuf = (globalThis as { Buffer?: { from(input: Uint8Array): { toString(enc: string): string } } }).Buffer;
  if (globalBuf && typeof globalBuf.from === 'function') {
    return globalBuf.from(bytes).toString('base64');
  }
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.byteLength; i += chunkSize) {
    const slice = bytes.subarray(i, Math.min(bytes.byteLength, i + chunkSize));
    let part = '';
    for (let j = 0; j < slice.length; j++) {
      part += String.fromCharCode(slice[j]!);
    }
    binary += part;
  }
  return btoa(binary);
}

interface PrintDrawingBand {
  readonly leftPx: number;
  readonly topPx: number;
  readonly widthPx: number;
  readonly heightPx: number;
  readonly contentX1: number;
  readonly contentY1: number;
  readonly contentX2: number;
  readonly contentY2: number;
  readonly isRepeatedX: boolean;
  readonly isRepeatedY: boolean;
  readonly maxRepeatedCol: number;
  readonly maxRepeatedRow: number;
}

function buildAxisContentOffsetLookup(
  sizes: readonly number[],
  hidden: ReadonlySet<number>,
  maxIdx: number,
  defaultSize: number,
): { readonly offsets: number[]; readonly sizesOut: number[] } {
  const len = Math.max(1, maxIdx + 1);
  const offsets = new Array<number>(len);
  const sizesOut = new Array<number>(len);
  let cursor = 0;
  for (let i = 0; i < len; i++) {
    offsets[i] = cursor;
    const sz = hidden.has(i) ? 0 : (sizes[i] ?? defaultSize);
    sizesOut[i] = sz;
    cursor += sz;
  }
  return { offsets, sizesOut };
}

function buildPrintTransformCss(
  rotDeg: number,
  flipH: boolean,
  flipV: boolean,
): string {
  const parts: string[] = [];
  if ((rotDeg % 360) !== 0) {
    parts.push(`rotate(${Number(rotDeg.toFixed(3))}deg)`);
  }
  if (flipH) parts.push('scaleX(-1)');
  if (flipV) parts.push('scaleY(-1)');
  return parts.length > 0
    ? `transform:${parts.join(' ')};transform-origin:center center;`
    : '';
}

function buildPrintPictureImgStyle(crop: SheetDrawingCrop | null | undefined): string {
  if (!crop) {
    return 'position:absolute;left:0;top:0;width:100%;height:100%;display:block;object-fit:fill;';
  }
  const left = Number.isFinite(crop.left) ? crop.left : 0;
  const top = Number.isFinite(crop.top) ? crop.top : 0;
  const right = Number.isFinite(crop.right) ? crop.right : 0;
  const bottom = Number.isFinite(crop.bottom) ? crop.bottom : 0;
  if (left === 0 && top === 0 && right === 0 && bottom === 0) {
    return 'position:absolute;left:0;top:0;width:100%;height:100%;display:block;object-fit:fill;';
  }
  const visW = 1 - left - right;
  const visH = 1 - top - bottom;
  if (visW <= 0.001 || visH <= 0.001) {
    return 'display:none;';
  }
  const wPct = (100 / visW).toFixed(4);
  const hPct = (100 / visH).toFixed(4);
  const lPct = ((-left / visW) * 100).toFixed(4);
  const tPct = ((-top / visH) * 100).toFixed(4);
  return `position:absolute;max-width:none;width:${wPct}%;height:${hPct}%;left:${lPct}%;top:${tPct}%;display:block;`;
}

function renderPrintPlaceholderHtml(
  item: SheetDrawingItem,
  leftPx: number,
  topPx: number,
  widthPx: number,
  heightPx: number,
  zIndex: number,
  mime: string | undefined | null,
  label: string | undefined | null,
  scale: number,
): string {
  const { badge, title } = resolvePlaceholderBadge(mime, label);
  const rotCss = buildPrintTransformCss(item.rotDeg ?? 0, false, false);
  const compact = widthPx < 56 || heightPx < 30;
  const badgeFontPx = Math.max(7, Math.round((compact ? 8 : 10) * scale * 10) / 10);
  const titleFontPx = Math.max(7, Math.round(9.5 * scale * 10) / 10);
  const showTitle = Boolean(title && !compact && heightPx >= 42 && widthPx >= 56);
  return (
    `<div class="rs-print-drawing rs-print-placeholder" data-drawing-id="${item.id}" data-drawing-kind="${escapeHtml(item.kind)}" ` +
    `style="position:absolute;left:${leftPx.toFixed(2)}px;top:${topPx.toFixed(2)}px;width:${widthPx.toFixed(2)}px;height:${heightPx.toFixed(2)}px;z-index:${zIndex};` +
    `background:#F6F3EF;border:1px dashed #8F8980;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;overflow:hidden;padding:2px;${rotCss}">` +
    `<span class="rs-print-badge" style="display:inline-block;padding:${compact ? '1px 4px' : '2px 7px'};background:#FFFFFF;border:0.75px solid #D8D2C9;border-radius:4px;font-size:${badgeFontPx}px;font-weight:600;color:#4A4F56;line-height:1.2;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(badge)}</span>` +
    (showTitle && title
      ? `<span style="font-size:${titleFontPx}px;color:#565B62;line-height:1.25;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(title)}</span>`
      : '') +
    `</div>`
  );
}

function buildPrintShapeSvgPrimitive(
  geom: string,
  w: number,
  h: number,
  fill: string,
  stroke: string,
  strokeWidth: number,
): string {
  const swAttr = stroke !== 'none' && strokeWidth > 0 ? ` stroke="${stroke}" stroke-width="${strokeWidth.toFixed(2)}" stroke-linejoin="round"` : '';
  const attrs = `fill="${fill}"${swAttr}`;
  switch (geom) {
    case 'roundrect':
    case 'round1rect':
    case 'round2samerect':
    case 'round2diagrect':
    case 'wedgeroundrectcallout': {
      const r = Math.min(Math.min(w, h) * 0.16, 18);
      return `<rect x="0" y="0" width="${w.toFixed(2)}" height="${h.toFixed(2)}" rx="${r.toFixed(2)}" ry="${r.toFixed(2)}" ${attrs}/>`;
    }
    case 'ellipse':
    case 'oval':
    case 'circle':
      return `<ellipse cx="${(w / 2).toFixed(2)}" cy="${(h / 2).toFixed(2)}" rx="${(w / 2).toFixed(2)}" ry="${(h / 2).toFixed(2)}" ${attrs}/>`;
    case 'diamond':
    case 'flowchartdecision':
      return `<polygon points="${(w / 2).toFixed(2)},0 ${w.toFixed(2)},${(h / 2).toFixed(2)} ${(w / 2).toFixed(2)},${h.toFixed(2)} 0,${(h / 2).toFixed(2)}" ${attrs}/>`;
    case 'triangle':
    case 'isoscelestriangle':
      return `<polygon points="${(w / 2).toFixed(2)},0 ${w.toFixed(2)},${h.toFixed(2)} 0,${h.toFixed(2)}" ${attrs}/>`;
    case 'rttriangle':
      return `<polygon points="0,0 ${w.toFixed(2)},${h.toFixed(2)} 0,${h.toFixed(2)}" ${attrs}/>`;
    case 'parallelogram':
    case 'flowchartinputoutput': {
      const sk = Math.min(w * 0.2, h * 0.35);
      return `<polygon points="${sk.toFixed(2)},0 ${w.toFixed(2)},0 ${(w - sk).toFixed(2)},${h.toFixed(2)} 0,${h.toFixed(2)}" ${attrs}/>`;
    }
    case 'trapezoid': {
      const ins = Math.min(w * 0.2, h * 0.35);
      return `<polygon points="${ins.toFixed(2)},0 ${(w - ins).toFixed(2)},0 ${w.toFixed(2)},${h.toFixed(2)} 0,${h.toFixed(2)}" ${attrs}/>`;
    }
    case 'pentagon':
    case 'homeplate': {
      const tip = Math.min(w * 0.25, h * 0.5);
      return `<polygon points="0,0 ${(w - tip).toFixed(2)},0 ${w.toFixed(2)},${(h / 2).toFixed(2)} ${(w - tip).toFixed(2)},${h.toFixed(2)} 0,${h.toFixed(2)}" ${attrs}/>`;
    }
    case 'chevron': {
      const tip = Math.min(w * 0.25, h * 0.5);
      return `<polygon points="0,0 ${(w - tip).toFixed(2)},0 ${w.toFixed(2)},${(h / 2).toFixed(2)} ${(w - tip).toFixed(2)},${h.toFixed(2)} 0,${h.toFixed(2)} ${tip.toFixed(2)},${(h / 2).toFixed(2)}" ${attrs}/>`;
    }
    case 'hexagon': {
      const d = w * 0.25;
      return `<polygon points="${d.toFixed(2)},0 ${(w - d).toFixed(2)},0 ${w.toFixed(2)},${(h / 2).toFixed(2)} ${(w - d).toFixed(2)},${h.toFixed(2)} ${d.toFixed(2)},${h.toFixed(2)} 0,${(h / 2).toFixed(2)}" ${attrs}/>`;
    }
    case 'octagon': {
      const d = Math.min(w, h) * 0.29;
      return `<polygon points="${d.toFixed(2)},0 ${(w - d).toFixed(2)},0 ${w.toFixed(2)},${d.toFixed(2)} ${w.toFixed(2)},${(h - d).toFixed(2)} ${(w - d).toFixed(2)},${h.toFixed(2)} ${d.toFixed(2)},${h.toFixed(2)} 0,${(h - d).toFixed(2)} 0,${d.toFixed(2)}" ${attrs}/>`;
    }
    case 'rightarrow': {
      const hw = Math.min(w * 0.42, h * 0.65);
      const si = h * 0.25;
      return `<polygon points="0,${si.toFixed(2)} ${(w - hw).toFixed(2)},${si.toFixed(2)} ${(w - hw).toFixed(2)},0 ${w.toFixed(2)},${(h / 2).toFixed(2)} ${(w - hw).toFixed(2)},${h.toFixed(2)} ${(w - hw).toFixed(2)},${(h - si).toFixed(2)} 0,${(h - si).toFixed(2)}" ${attrs}/>`;
    }
    case 'leftarrow': {
      const hw = Math.min(w * 0.42, h * 0.65);
      const si = h * 0.25;
      return `<polygon points="0,${(h / 2).toFixed(2)} ${hw.toFixed(2)},0 ${hw.toFixed(2)},${si.toFixed(2)} ${w.toFixed(2)},${si.toFixed(2)} ${w.toFixed(2)},${(h - si).toFixed(2)} ${hw.toFixed(2)},${(h - si).toFixed(2)} ${hw.toFixed(2)},${h.toFixed(2)}" ${attrs}/>`;
    }
    case 'uparrow': {
      const hh = Math.min(h * 0.42, w * 0.65);
      const si = w * 0.25;
      return `<polygon points="${(w / 2).toFixed(2)},0 ${w.toFixed(2)},${hh.toFixed(2)} ${(w - si).toFixed(2)},${hh.toFixed(2)} ${(w - si).toFixed(2)},${h.toFixed(2)} ${si.toFixed(2)},${h.toFixed(2)} ${si.toFixed(2)},${hh.toFixed(2)} 0,${hh.toFixed(2)}" ${attrs}/>`;
    }
    case 'downarrow': {
      const hh = Math.min(h * 0.42, w * 0.65);
      const si = w * 0.25;
      return `<polygon points="${si.toFixed(2)},0 ${(w - si).toFixed(2)},0 ${(w - si).toFixed(2)},${(h - hh).toFixed(2)} ${w.toFixed(2)},${(h - hh).toFixed(2)} ${(w / 2).toFixed(2)},${h.toFixed(2)} 0,${(h - hh).toFixed(2)} ${si.toFixed(2)},${(h - hh).toFixed(2)}" ${attrs}/>`;
    }
    case 'leftrightarrow': {
      const hw = Math.min(w * 0.3, h * 0.55);
      const si = h * 0.25;
      return `<polygon points="0,${(h / 2).toFixed(2)} ${hw.toFixed(2)},0 ${hw.toFixed(2)},${si.toFixed(2)} ${(w - hw).toFixed(2)},${si.toFixed(2)} ${(w - hw).toFixed(2)},0 ${w.toFixed(2)},${(h / 2).toFixed(2)} ${(w - hw).toFixed(2)},${h.toFixed(2)} ${(w - hw).toFixed(2)},${(h - si).toFixed(2)} ${hw.toFixed(2)},${(h - si).toFixed(2)} ${hw.toFixed(2)},${h.toFixed(2)}" ${attrs}/>`;
    }
    case 'updownarrow': {
      const hh = Math.min(h * 0.3, w * 0.55);
      const si = w * 0.25;
      return `<polygon points="${(w / 2).toFixed(2)},0 ${w.toFixed(2)},${hh.toFixed(2)} ${(w - si).toFixed(2)},${hh.toFixed(2)} ${(w - si).toFixed(2)},${(h - hh).toFixed(2)} ${w.toFixed(2)},${(h - hh).toFixed(2)} ${(w / 2).toFixed(2)},${h.toFixed(2)} 0,${(h - hh).toFixed(2)} ${si.toFixed(2)},${(h - hh).toFixed(2)} ${si.toFixed(2)},${hh.toFixed(2)} 0,${hh.toFixed(2)}" ${attrs}/>`;
    }
    default:
      return `<rect x="0" y="0" width="${w.toFixed(2)}" height="${h.toFixed(2)}" ${attrs}/>`;
  }
}

function renderPrintConnectorHtml(
  item: SheetDrawingItem,
  leftPx: number,
  topPx: number,
  widthPx: number,
  heightPx: number,
  zIndex: number,
  scale: number,
): string {
  const geom = (item.shape?.prstGeom || 'straightConnector1').trim().toLowerCase();
  const strokeHex = normalizePrintHex(item.shape?.strokeCss) ?? '#22252A';
  const strokeW = Math.max(0.75, (item.shape?.strokeWidthPx ?? 1.5) * scale);
  const pad = Math.max(4, strokeW * 2);
  const svgW = Math.max(pad * 2, widthPx + pad * 2);
  const svgH = Math.max(pad * 2, heightPx + pad * 2);
  const transformCss = buildPrintTransformCss(
    item.rotDeg ?? 0,
    Boolean(item.flipH),
    Boolean(item.flipV),
  );

  const x1 = pad;
  const y1 = pad;
  const x2 = pad + widthPx;
  const y2 = pad + heightPx;

  let shapeSvg: string;
  if (geom === 'bentconnector2') {
    shapeSvg = `<polyline points="${x1.toFixed(2)},${y1.toFixed(2)} ${x2.toFixed(2)},${y1.toFixed(2)} ${x2.toFixed(2)},${y2.toFixed(2)}" fill="none" stroke="${strokeHex}" stroke-width="${strokeW.toFixed(2)}" stroke-linecap="round" stroke-linejoin="round"/>`;
  } else if (geom.startsWith('bentconnector')) {
    if (widthPx >= heightPx) {
      const mx = (x1 + x2) / 2;
      shapeSvg = `<polyline points="${x1.toFixed(2)},${y1.toFixed(2)} ${mx.toFixed(2)},${y1.toFixed(2)} ${mx.toFixed(2)},${y2.toFixed(2)} ${x2.toFixed(2)},${y2.toFixed(2)}" fill="none" stroke="${strokeHex}" stroke-width="${strokeW.toFixed(2)}" stroke-linecap="round" stroke-linejoin="round"/>`;
    } else {
      const my = (y1 + y2) / 2;
      shapeSvg = `<polyline points="${x1.toFixed(2)},${y1.toFixed(2)} ${x1.toFixed(2)},${my.toFixed(2)} ${x2.toFixed(2)},${my.toFixed(2)} ${x2.toFixed(2)},${y2.toFixed(2)}" fill="none" stroke="${strokeHex}" stroke-width="${strokeW.toFixed(2)}" stroke-linecap="round" stroke-linejoin="round"/>`;
    }
  } else if (geom.startsWith('curvedconnector')) {
    const mx = (x1 + x2) / 2;
    const my = (y1 + y2) / 2;
    shapeSvg = `<path d="M ${x1.toFixed(2)} ${y1.toFixed(2)} Q ${mx.toFixed(2)} ${y1.toFixed(2)} ${mx.toFixed(2)} ${my.toFixed(2)} Q ${mx.toFixed(2)} ${y2.toFixed(2)} ${x2.toFixed(2)} ${y2.toFixed(2)}" fill="none" stroke="${strokeHex}" stroke-width="${strokeW.toFixed(2)}" stroke-linecap="round" stroke-linejoin="round"/>`;
  } else {
    shapeSvg = `<line x1="${x1.toFixed(2)}" y1="${y1.toFixed(2)}" x2="${x2.toFixed(2)}" y2="${y2.toFixed(2)}" stroke="${strokeHex}" stroke-width="${strokeW.toFixed(2)}" stroke-linecap="round"/>`;
  }

  return (
    `<div class="rs-print-drawing rs-print-connector" data-drawing-id="${item.id}" ` +
    `style="position:absolute;left:${(leftPx - pad).toFixed(2)}px;top:${(topPx - pad).toFixed(2)}px;width:${svgW.toFixed(2)}px;height:${svgH.toFixed(2)}px;z-index:${zIndex};${transformCss}">` +
    `<svg xmlns="http://www.w3.org/2000/svg" width="${svgW.toFixed(2)}" height="${svgH.toFixed(2)}" viewBox="0 0 ${svgW.toFixed(2)} ${svgH.toFixed(2)}" style="display:block;overflow:visible;">${shapeSvg}</svg>` +
    `</div>`
  );
}

function renderPrintShapeHtml(
  item: SheetDrawingItem,
  shape: SheetDrawingShape,
  leftPx: number,
  topPx: number,
  widthPx: number,
  heightPx: number,
  zIndex: number,
  scale: number,
): string {
  const geom = (shape.prstGeom || 'rect').trim().toLowerCase();
  if (geom === 'line' || geom === 'straightconnector1') {
    return renderPrintConnectorHtml(item, leftPx, topPx, widthPx, heightPx, zIndex, scale);
  }
  const hasText = Boolean(shape.text && shape.text.length > 0);
  if (!isSupportedShapeGeometry(geom) && !hasText && !shape.fillCss && !shape.strokeCss) {
    return renderPrintPlaceholderHtml(
      item,
      leftPx,
      topPx,
      widthPx,
      heightPx,
      zIndex,
      null,
      item.label ?? shape.prstGeom,
      scale,
    );
  }

  const fillHex = normalizePrintHex(shape.fillCss) ?? 'none';
  const strokeHex = normalizePrintHex(shape.strokeCss) ?? 'none';
  const strokeW = strokeHex !== 'none' ? Math.max(0.75, (shape.strokeWidthPx ?? 1) * scale) : 0;

  let textColor = normalizePrintHex(shape.fontCss);
  if (!textColor) {
    if (fillHex !== 'none') {
      try {
        textColor = relativeLuminance(cssColorToArgb(fillHex)) > 0.36 ? '#22252A' : '#FFFFFF';
      } catch {
        textColor = '#22252A';
      }
    } else {
      textColor = '#22252A';
    }
  }

  const rotCss = buildPrintTransformCss(item.rotDeg ?? 0, false, false);
  const flipParts: string[] = [];
  if (item.flipH || item.flipV) {
    flipParts.push(
      `translate(${(widthPx / 2).toFixed(2)} ${(heightPx / 2).toFixed(2)}) scale(${item.flipH ? -1 : 1} ${item.flipV ? -1 : 1}) translate(${(-widthPx / 2).toFixed(2)} ${(-heightPx / 2).toFixed(2)})`,
    );
  }
  const primitive = buildPrintShapeSvgPrimitive(geom, widthPx, heightPx, fillHex, strokeHex, strokeW);
  const svgBody =
    flipParts.length > 0 ? `<g transform="${flipParts.join(' ')}">${primitive}</g>` : primitive;

  let textHtml = '';
  if (hasText) {
    const isTextBox = geom === 'textbox';
    const hAlign = shape.hAlign ?? (isTextBox ? 'left' : 'center');
    const vAlign = shape.vAlign ?? (isTextBox ? 'top' : 'middle');
    const justify =
      hAlign === 'center' ? 'center' : hAlign === 'right' ? 'flex-end' : 'flex-start';
    const alignItems =
      vAlign === 'top' ? 'flex-start' : vAlign === 'bottom' ? 'flex-end' : 'center';
    const fontPt = (shape.fontSizePt ?? 11) * scale;
    const fontPx = Math.max(7, Math.round(((fontPt * 96) / 72) * 100) / 100);
    const padX = Math.max(2, Math.min(6 * scale, widthPx * 0.08));
    const padY = Math.max(1, Math.min(4 * scale, heightPx * 0.08));
    textHtml =
      `<div class="rs-print-shape-text" style="position:absolute;inset:0;display:flex;justify-content:${justify};align-items:${alignItems};` +
      `padding:${padY.toFixed(1)}px ${padX.toFixed(1)}px;color:${textColor};font-size:${fontPx}px;font-weight:${shape.bold ? 700 : 400};` +
      `line-height:1.45;text-align:${hAlign};white-space:pre-wrap;overflow-wrap:break-word;overflow:hidden;">` +
      `<span>${escapeHtml(shape.text)}</span></div>`;
  }

  return (
    `<div class="rs-print-drawing rs-print-shape" data-drawing-id="${item.id}" data-shape-geom="${escapeHtml(geom)}" ` +
    `style="position:absolute;left:${leftPx.toFixed(2)}px;top:${topPx.toFixed(2)}px;width:${widthPx.toFixed(2)}px;height:${heightPx.toFixed(2)}px;z-index:${zIndex};${rotCss}">` +
    `<svg xmlns="http://www.w3.org/2000/svg" width="${widthPx.toFixed(2)}" height="${heightPx.toFixed(2)}" viewBox="0 0 ${widthPx.toFixed(2)} ${heightPx.toFixed(2)}" style="position:absolute;inset:0;display:block;overflow:visible;">${svgBody}</svg>` +
    textHtml +
    `</div>`
  );
}

function renderPrintDrawingItemHtml(
  item: SheetDrawingItem,
  band: PrintDrawingBand,
  scale: number,
  zIndex: number,
  getMediaAsset: ((mediaId: number) => MediaAsset | null) | undefined,
  mediaUriCache: Map<number, { readonly dataUri: string | null; readonly mime: string }>,
): string {
  const leftPx = (item.xPx - band.contentX1) * scale;
  const topPx = (item.yPx - band.contentY1) * scale;
  const widthPx = item.wPx * scale;
  const heightPx = item.hPx * scale;

  if (item.kind === 'connector') {
    return renderPrintConnectorHtml(item, leftPx, topPx, widthPx, heightPx, zIndex, scale);
  }
  if (item.kind === 'placeholder') {
    return renderPrintPlaceholderHtml(
      item,
      leftPx,
      topPx,
      widthPx,
      heightPx,
      zIndex,
      item.mime,
      item.label,
      scale,
    );
  }
  if (item.kind === 'shape') {
    if (!item.shape) {
      return renderPrintPlaceholderHtml(
        item,
        leftPx,
        topPx,
        widthPx,
        heightPx,
        zIndex,
        null,
        item.label ?? 'Shape',
        scale,
      );
    }
    return renderPrintShapeHtml(item, item.shape, leftPx, topPx, widthPx, heightPx, zIndex, scale);
  }

  // kind === 'picture'
  if (isExplicitlyUnsupportedMime(item.mime) || item.mediaId === undefined) {
    return renderPrintPlaceholderHtml(
      item,
      leftPx,
      topPx,
      widthPx,
      heightPx,
      zIndex,
      item.mime,
      item.label,
      scale,
    );
  }

  let cached = mediaUriCache.get(item.mediaId);
  if (!cached) {
    const asset = getMediaAsset?.(item.mediaId) ?? null;
    if (!asset || asset.bytes.byteLength === 0) {
      cached = { dataUri: null, mime: item.mime ?? 'image/unknown' };
    } else {
      const rawMime = asset.mime?.trim() || item.mime?.trim() || '';
      const effectiveMime =
        rawMime && rawMime !== 'application/octet-stream' ? rawMime : sniffImageMime(asset.bytes);
      if (isBrowserSupportedImageMime(effectiveMime)) {
        cached = {
          dataUri: `data:${effectiveMime};base64,${bytesToBase64(asset.bytes)}`,
          mime: effectiveMime,
        };
      } else {
        cached = { dataUri: null, mime: effectiveMime };
      }
    }
    mediaUriCache.set(item.mediaId, cached);
  }

  if (!cached.dataUri) {
    return renderPrintPlaceholderHtml(
      item,
      leftPx,
      topPx,
      widthPx,
      heightPx,
      zIndex,
      cached.mime,
      item.label,
      scale,
    );
  }

  const transformCss = buildPrintTransformCss(
    item.rotDeg ?? 0,
    Boolean(item.flipH),
    Boolean(item.flipV),
  );
  const imgStyle = buildPrintPictureImgStyle(item.crop);
  return (
    `<div class="rs-print-drawing rs-print-picture" data-drawing-id="${item.id}" data-media-id="${item.mediaId}" ` +
    `style="position:absolute;left:${leftPx.toFixed(2)}px;top:${topPx.toFixed(2)}px;width:${widthPx.toFixed(2)}px;height:${heightPx.toFixed(2)}px;z-index:${zIndex};overflow:hidden;${transformCss}">` +
    `<img src="${cached.dataUri}" alt="${escapeHtml(item.label ?? '')}" style="${imgStyle}"/>` +
    `</div>`
  );
}

function renderPageDrawingsOverlayHtml(
  drawings: readonly SheetDrawingItem[],
  page: PrintPageSlice,
  showHeadings: boolean,
  rowOffsets: readonly number[],
  rowSizes: readonly number[],
  colOffsets: readonly number[],
  colSizes: readonly number[],
  getMediaAsset: ((mediaId: number) => MediaAsset | null) | undefined,
  mediaUriCache: Map<number, { readonly dataUri: string | null; readonly mime: string }>,
): string {
  if (drawings.length === 0) return '';

  const spanOf = (
    indices: readonly number[],
    offsets: readonly number[],
    sizes: readonly number[],
  ): { readonly start: number; readonly end: number; readonly total: number } | null => {
    if (indices.length === 0) return null;
    const first = indices[0]!;
    const last = indices[indices.length - 1]!;
    const start = offsets[first] ?? 0;
    const end = (offsets[last] ?? 0) + (sizes[last] ?? 0);
    let total = 0;
    for (const idx of indices) total += sizes[idx] ?? 0;
    return { start, end, total };
  };

  const repX = spanOf(page.repeatedCols, colOffsets, colSizes);
  const bodyX = spanOf(page.bodyCols, colOffsets, colSizes);
  const repY = spanOf(page.repeatedRows, rowOffsets, rowSizes);
  const bodyY = spanOf(page.bodyRows, rowOffsets, rowSizes);

  const headW = showHeadings ? PRINT_ROW_HEADING_WIDTH_PX * page.scale : 0;
  const headH = showHeadings ? PRINT_COL_HEADING_HEIGHT_PX * page.scale : 0;
  const repW = repX ? repX.total * page.scale : 0;
  const repH = repY ? repY.total * page.scale : 0;

  const maxRepCol =
    page.repeatedCols.length > 0 ? page.repeatedCols[page.repeatedCols.length - 1]! : -1;
  const maxRepRow =
    page.repeatedRows.length > 0 ? page.repeatedRows[page.repeatedRows.length - 1]! : -1;

  const bands: PrintDrawingBand[] = [];
  if (repX && repY) {
    bands.push({
      leftPx: headW,
      topPx: headH,
      widthPx: repW,
      heightPx: repH,
      contentX1: repX.start,
      contentY1: repY.start,
      contentX2: repX.end,
      contentY2: repY.end,
      isRepeatedX: true,
      isRepeatedY: true,
      maxRepeatedCol: maxRepCol,
      maxRepeatedRow: maxRepRow,
    });
  }
  if (bodyX && repY) {
    bands.push({
      leftPx: headW + repW,
      topPx: headH,
      widthPx: bodyX.total * page.scale,
      heightPx: repH,
      contentX1: bodyX.start,
      contentY1: repY.start,
      contentX2: bodyX.end,
      contentY2: repY.end,
      isRepeatedX: false,
      isRepeatedY: true,
      maxRepeatedCol: maxRepCol,
      maxRepeatedRow: maxRepRow,
    });
  }
  if (repX && bodyY) {
    bands.push({
      leftPx: headW,
      topPx: headH + repH,
      widthPx: repW,
      heightPx: bodyY.total * page.scale,
      contentX1: repX.start,
      contentY1: bodyY.start,
      contentX2: repX.end,
      contentY2: bodyY.end,
      isRepeatedX: true,
      isRepeatedY: false,
      maxRepeatedCol: maxRepCol,
      maxRepeatedRow: maxRepRow,
    });
  }
  if (bodyX && bodyY) {
    bands.push({
      leftPx: headW + repW,
      topPx: headH + repH,
      widthPx: bodyX.total * page.scale,
      heightPx: bodyY.total * page.scale,
      contentX1: bodyX.start,
      contentY1: bodyY.start,
      contentX2: bodyX.end,
      contentY2: bodyY.end,
      isRepeatedX: false,
      isRepeatedY: false,
      maxRepeatedCol: maxRepCol,
      maxRepeatedRow: maxRepRow,
    });
  }

  const bandBlocks: string[] = [];
  for (const band of bands) {
    if (band.widthPx <= 0 || band.heightPx <= 0) continue;
    const itemBlocks: string[] = [];
    for (let i = 0; i < drawings.length; i++) {
      const item = drawings[i]!;
      if (item.hidden) continue;
      if (
        band.isRepeatedY &&
        item.yPx >= band.contentY2 &&
        item.fromRow > band.maxRepeatedRow
      ) {
        continue;
      }
      if (
        !band.isRepeatedY &&
        band.maxRepeatedRow >= 0 &&
        item.yPx + item.hPx <= band.contentY1 &&
        (item.toRow ?? item.fromRow) <= band.maxRepeatedRow
      ) {
        continue;
      }
      if (
        band.isRepeatedX &&
        item.xPx >= band.contentX2 &&
        item.fromCol > band.maxRepeatedCol
      ) {
        continue;
      }
      if (
        !band.isRepeatedX &&
        band.maxRepeatedCol >= 0 &&
        item.xPx + item.wPx <= band.contentX1 &&
        (item.toCol ?? item.fromCol) <= band.maxRepeatedCol
      ) {
        continue;
      }
      if (item.kind === 'connector') {
        if (item.wPx <= 0 && item.hPx <= 0) continue;
      } else if (item.wPx <= 0 || item.hPx <= 0) {
        continue;
      }
      const pad = item.kind === 'connector' ? Math.max(4, (item.shape?.strokeWidthPx ?? 2) * 2) : 0;
      const aabb = computeRotatedAabb(item.xPx, item.yPx, item.wPx, item.hPx, item.rotDeg ?? 0);
      if (
        aabb.x2 + pad <= band.contentX1 ||
        aabb.x1 - pad >= band.contentX2 ||
        aabb.y2 + pad <= band.contentY1 ||
        aabb.y1 - pad >= band.contentY2
      ) {
        continue;
      }
      itemBlocks.push(
        renderPrintDrawingItemHtml(item, band, page.scale, i + 1, getMediaAsset, mediaUriCache),
      );
    }
    if (itemBlocks.length > 0) {
      bandBlocks.push(
        `<div class="rs-print-drawings" style="position:absolute;left:${band.leftPx.toFixed(2)}px;top:${band.topPx.toFixed(2)}px;width:${band.widthPx.toFixed(2)}px;height:${band.heightPx.toFixed(2)}px;overflow:hidden;pointer-events:none;">` +
          itemBlocks.join('') +
          `</div>`,
      );
    }
  }
  return bandBlocks.join('');
}

function renderVectorCheckboxSvg(checked: boolean, scale: number): string {
  const box = Math.max(10, Math.round(14 * scale));
  if (checked) {
    return (
      `<svg xmlns="http://www.w3.org/2000/svg" width="${box}" height="${box}" viewBox="0 0 16 16" aria-label="TRUE">` +
      `<rect x="1" y="1" width="14" height="14" rx="3" fill="#1D6AD0" stroke="#1D6AD0" stroke-width="1"/>` +
      `<path d="M4.2 8.3 6.8 11 11.8 5.2" fill="none" stroke="#FFFFFF" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>` +
      `</svg>`
    );
  }
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${box}" height="${box}" viewBox="0 0 16 16" aria-label="FALSE">` +
    `<rect x="1" y="1" width="14" height="14" rx="3" fill="#FFFFFF" stroke="#8F8980" stroke-width="1.2"/>` +
    `</svg>`
  );
}

function buildPrintCellStyle(
  cell: PrintCellSnapshot,
  wPx: number,
  hPx: number,
  scale: number,
  showGridlines: boolean,
  blackAndWhite = false,
): string {
  // CRITICAL RULE (docs/DESIGN.md §3.4(5)):
  // Print output ALWAYS uses raw stored workbook colors on pure white paper (#FFFFFF) with
  // InkOnLightFill (#22252A) default ink — completely ignoring Dark Mode CellInkMap!
  const defaultInk = LIGHT_CANVAS_TOKENS.inkOnLightFill; // #22252A
  const bgHex = blackAndWhite ? '#FFFFFF' : (normalizePrintHex(cell.style.bgColor) ?? '#FFFFFF');
  const fgHex = blackAndWhite
    ? defaultInk
    : (normalizePrintHex(cell.style.fgColor) ??
      (cell.valueKind === 'error' ? LIGHT_CANVAS_TOKENS.error : defaultInk));

  const fontPt = (cell.style.fontSizePt ?? 10) * scale;
  const fontPx = Math.max(7, Math.round(((fontPt * 96) / 72) * 100) / 100);
  const padX = Math.max(2, Math.round(6 * scale * 10) / 10);
  const indentPx = (cell.style.indent ?? 0) * 10 * scale;

  let hAlign: string = cell.style.hAlign ?? 'general';
  if (hAlign === 'general') {
    hAlign =
      cell.valueKind === 'number'
        ? 'right'
        : cell.valueKind === 'boolean' || cell.valueKind === 'error' || cell.checkbox
          ? 'center'
          : 'left';
  }
  const vAlign = cell.style.vAlign ?? 'middle';

  const rules: string[] = [
    `width:${wPx.toFixed(2)}px`,
    `height:${hPx.toFixed(2)}px`,
    `max-width:${wPx.toFixed(2)}px`,
    `background-color:${bgHex}`,
    `color:${fgHex}`,
    `font-size:${fontPx}px`,
    `line-height:1.45`,
    `padding:0 ${padX}px 0 ${(padX + indentPx).toFixed(1)}px`,
    `text-align:${hAlign}`,
    `vertical-align:${vAlign}`,
    cell.style.wrap
      ? 'white-space:pre-wrap;overflow-wrap:anywhere'
      : 'white-space:nowrap;overflow:hidden;text-overflow:clip',
  ];

  if (cell.style.fontFamily) {
    const cleanFont = cell.style.fontFamily.replace(/['";<>\\]/g, '').trim();
    if (cleanFont) rules.push(`font-family:'${cleanFont}',var(--rs-print-font)`);
  }
  if (cell.style.bold) rules.push('font-weight:700');
  if (cell.style.italic) rules.push('font-style:italic');
  const decos: string[] = [];
  if (cell.style.underline) decos.push('underline');
  if (cell.style.strike) decos.push('line-through');
  if (decos.length > 0) rules.push(`text-decoration:${decos.join(' ')}`);

  const gridBorder = showGridlines ? '0.75px solid #D8D2C9' : 'none';
  const mapEdge = (
    edge: NonNullable<PrintCellSnapshot['style']['borders']>['top'],
  ): string => {
    if (!edge || edge.style === 'none') return gridBorder;
    const c = blackAndWhite ? '#22252A' : (normalizePrintHex(edge.color) ?? '#22252A');
    switch (edge.style) {
      case 'medium':
        return `1.5px solid ${c}`;
      case 'thick':
        return `2.5px solid ${c}`;
      case 'dashed':
        return `1px dashed ${c}`;
      case 'dotted':
        return `1px dotted ${c}`;
      case 'double':
        return `3px double ${c}`;
      default:
        return `1px solid ${c}`;
    }
  };

  rules.push(`border-top:${mapEdge(cell.style.borders?.top)}`);
  rules.push(`border-right:${mapEdge(cell.style.borders?.right)}`);
  rules.push(`border-bottom:${mapEdge(cell.style.borders?.bottom)}`);
  rules.push(`border-left:${mapEdge(cell.style.borders?.left)}`);

  return rules.join(';');
}

/**
 * Generates a standalone, paginated vector HTML/SVG document ready for hidden `<iframe>`
 * printing or WebView2 `PrintToPdf` / `ShowPrintUI`. Always forces Light Paper colors.
 */
export function generatePrintDocumentHtml(
  snapshot: PrintSheetSnapshot,
  setup: PrintPageSetup = DEFAULT_PRINT_PAGE_SETUP,
  options: GeneratePrintHtmlOptions = {},
): string {
  const pagination = paginateSheetForPrint(snapshot, setup);
  const { paperWidthMm, paperHeightMm } = pagination;
  const totalCount = pagination.pages.length;
  const lo = Math.max(1, Math.min(totalCount, Math.trunc(options.startPage ?? 1)));
  const hiRaw = options.endPage && options.endPage > 0 ? Math.trunc(options.endPage) : totalCount;
  const hi = Math.max(lo, Math.min(totalCount, hiRaw));
  const pages = pagination.pages.slice(lo - 1, hi);
  const dateText = options.printDateText ?? new Date().toISOString().slice(0, 10);

  const normalizedMerges = snapshot.merges.map((m) => normalizeRange(m));
  const sortedDrawings =
    snapshot.drawings && snapshot.drawings.length > 0
      ? sortDrawingsByZOrder(snapshot.drawings)
      : [];
  const mediaUriCache = new Map<number, { readonly dataUri: string | null; readonly mime: string }>();

  let maxPageRow = snapshot.usedEndRow;
  let maxPageCol = snapshot.usedEndCol;
  if (sortedDrawings.length > 0) {
    for (const p of pages) {
      for (const r of p.repeatedRows) if (r > maxPageRow) maxPageRow = r;
      for (const r of p.bodyRows) if (r > maxPageRow) maxPageRow = r;
      for (const c of p.repeatedCols) if (c > maxPageCol) maxPageCol = c;
      for (const c of p.bodyCols) if (c > maxPageCol) maxPageCol = c;
    }
  }
  const rowAxisLookup =
    sortedDrawings.length > 0
      ? buildAxisContentOffsetLookup(snapshot.rowHeightsPx, snapshot.hiddenRows, maxPageRow, 30)
      : null;
  const colAxisLookup =
    sortedDrawings.length > 0
      ? buildAxisContentOffsetLookup(snapshot.colWidthsPx, snapshot.hiddenCols, maxPageCol, 120)
      : null;

  const pageBlocks: string[] = pages.map((page, pageIdx) => {
    const isLastPage = pageIdx === pages.length - 1;
    const allCols = [...page.repeatedCols, ...page.bodyCols];
    const allRows = [...page.repeatedRows, ...page.bodyRows];
    const colPosMap = new Map<number, number>();
    allCols.forEach((c, idx) => colPosMap.set(c, idx));
    const rowPosMap = new Map<number, number>();
    allRows.forEach((r, idx) => rowPosMap.set(r, idx));

    // Resolve merges strictly within this page's visible rows/cols (never crossing page boundary)
    const anchorSpan = new Map<
      string,
      { readonly rowSpan: number; readonly colSpan: number; readonly wPx: number; readonly hPx: number }
    >();
    const covered = new Set<string>();

    for (const m of normalizedMerges) {
      const pageMatchingRows = allRows.filter((r) => r >= m.startRow && r <= m.endRow);
      const pageMatchingCols = allCols.filter((c) => c >= m.startCol && c <= m.endCol);
      if (pageMatchingRows.length === 0 || pageMatchingCols.length === 0) continue;
      if (pageMatchingRows.length === 1 && pageMatchingCols.length === 1) continue;

      const anchorR = pageMatchingRows[0]!;
      const anchorC = pageMatchingCols[0]!;
      const wPx =
        pageMatchingCols.reduce((sum, c) => sum + (snapshot.colWidthsPx[c] ?? 120), 0) *
        page.scale;
      const hPx =
        pageMatchingRows.reduce((sum, r) => sum + (snapshot.rowHeightsPx[r] ?? 30), 0) *
        page.scale;

      anchorSpan.set(`${anchorR}:${anchorC}`, {
        rowSpan: pageMatchingRows.length,
        colSpan: pageMatchingCols.length,
        wPx,
        hPx,
      });

      for (const rr of pageMatchingRows) {
        for (const cc of pageMatchingCols) {
          if (rr !== anchorR || cc !== anchorC) {
            covered.add(`${rr}:${cc}`);
          }
        }
      }
    }

    const colGroupTags: string[] = [];
    if (setup.showHeadings) {
      colGroupTags.push(
        `<col style="width:${(PRINT_ROW_HEADING_WIDTH_PX * page.scale).toFixed(2)}px">`,
      );
    }
    for (const c of allCols) {
      const w = (snapshot.colWidthsPx[c] ?? 120) * page.scale;
      colGroupTags.push(`<col style="width:${w.toFixed(2)}px">`);
    }

    const trBlocks: string[] = [];

    if (setup.showHeadings) {
      const headH = (PRINT_COL_HEADING_HEIGHT_PX * page.scale).toFixed(2);
      const ths: string[] = [`<th class="rs-print-heading" style="height:${headH}px"></th>`];
      for (const c of allCols) {
        ths.push(
          `<th class="rs-print-heading" style="height:${headH}px">${colIndexToLetters(c)}</th>`,
        );
      }
      trBlocks.push(`<tr>${ths.join('')}</tr>`);
    }

    for (const r of allRows) {
      const rowH = (snapshot.rowHeightsPx[r] ?? 30) * page.scale;
      const tds: string[] = [];

      if (setup.showHeadings) {
        tds.push(
          `<th class="rs-print-heading rs-tabular-nums" style="height:${rowH.toFixed(2)}px">${r + 1}</th>`,
        );
      }

      for (const c of allCols) {
        const key = `${r}:${c}`;
        if (covered.has(key)) continue;

        const span = anchorSpan.get(key);
        const cell = snapshot.getCell(r, c);
        const wPx = span ? span.wPx : (snapshot.colWidthsPx[c] ?? 120) * page.scale;
        const hPx = span ? span.hPx : rowH;

        const spanAttrs =
          (span && span.rowSpan > 1 ? ` rowspan="${span.rowSpan}"` : '') +
          (span && span.colSpan > 1 ? ` colspan="${span.colSpan}"` : '');
        const numClass = cell.valueKind === 'number' ? ' class="rs-tabular-nums"' : '';
        const css = buildPrintCellStyle(
          cell,
          wPx,
          hPx,
          page.scale,
          setup.showGridlines,
          Boolean(setup.blackAndWhite),
        );

        const contentHtml = cell.checkbox
          ? renderVectorCheckboxSvg(
              cell.rawValue === true || cell.displayText.toUpperCase() === 'TRUE',
              page.scale,
            )
          : escapeHtml(cell.displayText);

        tds.push(
          `<td${spanAttrs}${numClass} data-row="${r}" data-col="${c}" style="${escapeHtml(css)}">${contentHtml}</td>`,
        );
      }

      trBlocks.push(`<tr data-print-row="${r}">${tds.join('')}</tr>`);
    }

    const headerText = expandHeaderFooterTokens(setup.headerTemplate, {
      pageNumber: page.pageNumber,
      totalPages: page.totalPages,
      dateText,
      workbookTitle: snapshot.workbookTitle,
      sheetName: snapshot.sheetName,
    });
    const effectiveFooterTemplate = setup.footerTemplate ?? '';
    const footerText = expandHeaderFooterTokens(effectiveFooterTemplate, {
      pageNumber: page.pageNumber,
      totalPages: page.totalPages,
      dateText,
      workbookTitle: snapshot.workbookTitle,
      sheetName: snapshot.sheetName,
    });

    const breakCss = isLastPage
      ? 'break-after:auto;page-break-after:auto;'
      : 'break-after:page;page-break-after:always;';

    const drawingsOverlayHtml =
      sortedDrawings.length > 0 && rowAxisLookup && colAxisLookup
        ? renderPageDrawingsOverlayHtml(
            sortedDrawings,
            page,
            setup.showHeadings,
            rowAxisLookup.offsets,
            rowAxisLookup.sizesOut,
            colAxisLookup.offsets,
            colAxisLookup.sizesOut,
            snapshot.getMediaAsset,
            mediaUriCache,
          )
        : '';

    const tableHtml = `<table class="rs-print-table"><colgroup>${colGroupTags.join('')}</colgroup><tbody>${trBlocks.join('')}</tbody></table>`;
    const bodyInnerHtml = drawingsOverlayHtml
      ? `<div class="rs-print-sheet-wrap" style="position:relative;display:inline-block;width:${page.contentWidthPx.toFixed(2)}px;height:${page.contentHeightPx.toFixed(2)}px;">${tableHtml}${drawingsOverlayHtml}</div>`
      : tableHtml;

    const bodyAlignStyle =
      (setup.centerHorizontally || setup.centerVertically)
        ? ` style="display:flex;justify-content:${setup.centerHorizontally ? 'center' : 'flex-start'};align-items:${setup.centerVertically ? 'center' : 'flex-start'};"`
        : '';

    return (
      `<section class="rs-print-page" data-page="${page.pageNumber}" style="width:${paperWidthMm}mm;min-height:${paperHeightMm}mm;padding:${setup.marginsMm.top}mm ${setup.marginsMm.right}mm ${setup.marginsMm.bottom}mm ${setup.marginsMm.left}mm;${breakCss}">` +
      (headerText
        ? `<header class="rs-print-hf rs-print-header">${escapeHtml(headerText)}</header>`
        : '') +
      `<div class="rs-print-body"${bodyAlignStyle}>${bodyInnerHtml}</div>` +
      (footerText
        ? `<footer class="rs-print-hf rs-print-footer rs-tabular-nums">${escapeHtml(footerText)}</footer>`
        : '') +
      `</section>`
    );
  });

  const docLang = options.locale
    ? options.locale.toLowerCase().startsWith('zh')
      ? 'zh-CN'
      : options.locale.toLowerCase().startsWith('en')
        ? 'en-US'
        : 'vi'
    : 'vi';

  return (
    `<!DOCTYPE html><html lang="${docLang}" data-rs-print="light-only"><head><meta charset="utf-8">` +
    `<title>${escapeHtml(snapshot.workbookTitle)} — ${escapeHtml(snapshot.sheetName)}</title>` +
    `<style>` +
    `@page{size:${paperWidthMm}mm ${paperHeightMm}mm;margin:0;}` +
    `:root{color-scheme:light only !important;--rs-print-font:'Inter','Be Vietnam Pro','Segoe UI',system-ui,-apple-system,'Microsoft YaHei UI','PingFang SC','Noto Sans SC',sans-serif;}` +
    `*,*::before,*::after{box-sizing:border-box;-webkit-print-color-adjust:exact !important;print-color-adjust:exact !important;}` +
    `html,body{margin:0;padding:0;background:#FFFFFF !important;color:#22252A !important;font-family:var(--rs-print-font);}` +
    `.rs-tabular-nums{font-variant-numeric:tabular-nums;font-feature-settings:"tnum" 1;}` +
    `.rs-print-page{display:flex;flex-direction:column;justify-content:space-between;background:#FFFFFF !important;color:#22252A !important;overflow:hidden;break-inside:avoid;}` +
    `.rs-print-body{flex:1 1 auto;}` +
    `.rs-print-hf{font-size:10px;line-height:15px;color:#565B62 !important;display:flex;justify-content:space-between;}` +
    `.rs-print-header{margin-bottom:3mm;}` +
    `.rs-print-footer{margin-top:3mm;justify-content:flex-end;}` +
    `.rs-print-table{border-collapse:collapse;table-layout:fixed;background:#FFFFFF !important;}` +
    `.rs-print-table tr,.rs-print-table td,.rs-print-table th{break-inside:avoid;page-break-inside:avoid;}` +
    `.rs-print-heading{background:#F6F3EF !important;color:#4A4F56 !important;font-size:10px;font-weight:600;line-height:1.4;text-align:center;border:0.75px solid #D8D2C9;padding:0 4px;}` +
    `</style></head><body>${pageBlocks.join('')}</body></html>`
  );
}

/**
 * Mounts an offscreen vector print `<iframe>` and triggers the browser / WebView2 system print dialog.
 * Cleans up the iframe automatically after printing completes.
 */
export function printVectorHtmlInIframe(
  html: string,
  hostDocument?: Document,
): HTMLIFrameElement | null {
  const doc = hostDocument ?? (typeof document !== 'undefined' ? document : undefined);
  if (!doc || !doc.body) {
    return null;
  }
  const iframe = doc.createElement('iframe');
  iframe.setAttribute('aria-hidden', 'true');
  iframe.setAttribute('title', 'RSpreadsheet Vector Print Frame');
  iframe.style.cssText =
    'position:fixed;right:0;bottom:0;width:0;height:0;border:0;opacity:0;pointer-events:none;';
  doc.body.appendChild(iframe);

  const cleanup = (): void => {
    setTimeout(() => {
      if (iframe.parentNode) {
        iframe.parentNode.removeChild(iframe);
      }
    }, 1_000);
  };

  const frameWin = iframe.contentWindow;
  const frameDoc = iframe.contentDocument ?? frameWin?.document;
  if (frameDoc && frameWin) {
    frameDoc.open();
    frameDoc.write(html);
    frameDoc.close();
    frameWin.onafterprint = cleanup;
    setTimeout(() => {
      try {
        frameWin.focus();
        frameWin.print();
      } finally {
        cleanup();
      }
    }, 40);
  }
  return iframe;
}
