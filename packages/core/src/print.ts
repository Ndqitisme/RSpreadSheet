/**
 * @rspreadsheet/core — Pagination Engine, Print Preview & Vector HTML/SVG Print Generator
 *
 * Implements docs/IO_AND_DESKTOP_DECISION.md §2.5 & docs/DESIGN.md §3.4(5):
 * - Page Setup (`A4` / `Letter` / `A3` / `Legal`, `Portrait` / `Landscape`,
 *   `Fit All Columns on One Page`, `Fit Sheet on One Page`, Repeat Header Rows/Cols, Gridlines, Headings)
 * - Strict Whole-Cell & Merge-Aware Pagination (NEVER slices a cell or fitable merged region across pages — TL1)
 * - Vector HTML/SVG Print Document Generator that ALWAYS bypasses Dark Mode (`CellInkMap`),
 *   forcing crisp white paper (`#FFFFFF`) and dark ink (`#22252A`) with `@page` rules and
 *   Vietnamese-safe self-hosted font stack (`Inter`, `Be Vietnam Pro`, `JetBrains Mono`, `line-height >= 1.45`).
 *
 * Licensed under MIT OR Apache-2.0.
 */

import { LIGHT_CANVAS_TOKENS, argbToHex, cssColorToArgb } from '@rspreadsheet/theme';
import type { CellRange } from '@rspreadsheet/plugin-sdk';
import { colIndexToLetters, normalizeRange } from './clipboard.js';
import type { PrintCellSnapshot, PrintSheetSnapshot } from './backend.js';

export type PrintPaperSize = 'A4' | 'Letter' | 'A3' | 'Legal';
export type PrintOrientation = 'portrait' | 'landscape';
export type PrintFitMode = 'actual' | 'fit-columns' | 'fit-sheet';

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
  readonly orientation: PrintOrientation;
  readonly fitMode: PrintFitMode;
  /** Zoom percentage `10..400` used when `fitMode === 'actual'`. Default: `100`. */
  readonly scalePercent: number;
  readonly marginsMm: PrintMarginsMm;
  /** Number of top rows (`0..N`) repeated at the top of every vertical printed page. */
  readonly repeatHeaderRows: number;
  /** Number of left columns (`0..N`) repeated at the left of every horizontal printed page. */
  readonly repeatHeaderCols: number;
  readonly showGridlines: boolean;
  readonly showHeadings: boolean;
  readonly printArea?: CellRange | null;
  /** Optional header template supporting Excel dynamic tokens (`&P`, `&N`, `&D`, `&F`, `&A`). */
  readonly headerTemplate?: string;
  /** Optional footer template supporting Excel dynamic tokens (`&P`, `&N`, `&D`, `&F`, `&A`). */
  readonly footerTemplate?: string;
}

export const PAPER_DIMENSIONS_MM: Readonly<
  Record<PrintPaperSize, { readonly widthMm: number; readonly heightMm: number }>
> = Object.freeze({
  A4: Object.freeze({ widthMm: 210, heightMm: 297 }),
  Letter: Object.freeze({ widthMm: 215.9, heightMm: 279.4 }),
  A3: Object.freeze({ widthMm: 297, heightMm: 420 }),
  Legal: Object.freeze({ widthMm: 215.9, heightMm: 355.6 }),
});

export const DEFAULT_PRINT_MARGINS_MM: PrintMarginsMm = Object.freeze({
  top: 19.05,
  right: 17.78,
  bottom: 19.05,
  left: 17.78,
  header: 7.62,
  footer: 7.62,
});

export const DEFAULT_PRINT_PAGE_SETUP: PrintPageSetup = Object.freeze({
  paperSize: 'A4',
  orientation: 'portrait',
  fitMode: 'fit-columns',
  scalePercent: 100,
  marginsMm: DEFAULT_PRINT_MARGINS_MM,
  repeatHeaderRows: 0,
  repeatHeaderCols: 0,
  showGridlines: true,
  showHeadings: false,
  headerTemplate: '&F — &A',
  footerTemplate: 'Trang &P / &N',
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
): { readonly widthMm: number; readonly heightMm: number } {
  const base = PAPER_DIMENSIONS_MM[paperSize] ?? PAPER_DIMENSIONS_MM.A4;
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
      const itemSize = Math.max(1, sizeOf(idx));

      // Check if `idx` starts a merged span along this axis; if so, prefer keeping the entire merge together!
      let mergeEnd = idx;
      for (const span of mergedSpans) {
        if (span.start <= idx && span.end > mergeEnd) {
          mergeEnd = span.end;
        }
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
  );

  const printableWidthMm = Math.max(
    30,
    paperWidthMm - setup.marginsMm.left - setup.marginsMm.right,
  );
  const headerReserveMm = setup.headerTemplate ? Math.max(6, setup.marginsMm.header) : 0;
  const footerReserveMm = setup.footerTemplate ? Math.max(6, setup.marginsMm.footer) : 0;
  const printableHeightMm = Math.max(
    30,
    paperHeightMm -
      setup.marginsMm.top -
      setup.marginsMm.bottom -
      headerReserveMm * 0.5 -
      footerReserveMm * 0.5,
  );

  const printableWidthPx = printableWidthMm * PX_PER_MM_96DPI;
  const printableHeightPx = printableHeightMm * PX_PER_MM_96DPI;

  const area = setup.printArea
    ? normalizeRange(setup.printArea)
    : {
        startRow: 0,
        startCol: 0,
        endRow: Math.max(0, snapshot.usedEndRow),
        endCol: Math.max(0, snapshot.usedEndCol),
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
  if (setup.fitMode === 'fit-columns') {
    scale =
      totalUnscaledWidth > printableWidthPx
        ? Math.max(0.1, printableWidthPx / totalUnscaledWidth)
        : 1.0;
  } else if (setup.fitMode === 'fit-sheet') {
    const sx = totalUnscaledWidth > 0 ? printableWidthPx / totalUnscaledWidth : 1;
    const sy = totalUnscaledHeight > 0 ? printableHeightPx / totalUnscaledHeight : 1;
    scale = Math.max(0.1, Math.min(1.0, sx, sy));
  }

  const unscaledColBudget =
    setup.fitMode === 'fit-columns' || setup.fitMode === 'fit-sheet'
      ? Number.POSITIVE_INFINITY
      : Math.max(40, printableWidthPx / scale - headingW - repeatedColsWidth);

  const unscaledRowBudget =
    setup.fitMode === 'fit-sheet'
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

  const colPages =
    bodyColCandidates.length === 0
      ? [[]]
      : sliceAxisWholeCells(bodyColCandidates, colSize, unscaledColBudget, colMergeSpans);
  const rowPages =
    bodyRowCandidates.length === 0
      ? [[]]
      : sliceAxisWholeCells(bodyRowCandidates, rowSize, unscaledRowBudget, rowMergeSpans);

  const rawSlices: Omit<PrintPageSlice, 'pageNumber' | 'totalPages'>[] = [];

  // Standard Excel Down-then-Over traversal
  for (const colGroup of colPages) {
    for (const rowGroup of rowPages) {
      const colsOnPage = [...repeatedCols, ...colGroup];
      const rowsOnPage = [...repeatedRows, ...rowGroup];
      if (colsOnPage.length === 0 && rowsOnPage.length === 0) continue;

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

/* ============================================================================
 * Vector HTML / SVG Print Document Generator (Always Light Paper — Never Dark Mode!)
 * ============================================================================ */

export interface GeneratePrintHtmlOptions {
  /** Ambient UI theme passed in to verify that Dark Mode is ALWAYS ignored for printing. */
  readonly activeUiTheme?: 'light' | 'dark';
  /** Fixed print date string for deterministic unit tests (defaults to localized today). */
  readonly printDateText?: string;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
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

function normalizePrintHex(color: string | undefined): string | undefined {
  if (!color) return undefined;
  try {
    const argb = cssColorToArgb(color);
    if (((argb >>> 24) & 0xff) === 0) return undefined;
    return argbToHex(argb, false);
  } catch {
    return undefined;
  }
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
): string {
  // CRITICAL RULE (docs/DESIGN.md §3.4(5) & IO_AND_DESKTOP_DECISION.md §2.5):
  // Print output ALWAYS uses raw stored workbook colors on pure white paper (#FFFFFF) with
  // InkOnLightFill (#22252A) default ink — completely ignoring Dark Mode CellInkMap!
  const defaultInk = LIGHT_CANVAS_TOKENS.inkOnLightFill; // #22252A
  const bgHex = normalizePrintHex(cell.style.bgColor) ?? '#FFFFFF';
  const fgHex =
    normalizePrintHex(cell.style.fgColor) ??
    (cell.valueKind === 'error' ? LIGHT_CANVAS_TOKENS.error : defaultInk);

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
    const cleanFont = cell.style.fontFamily.replace(/[";<>]/g, '').trim();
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
    const c = normalizePrintHex(edge.color) ?? '#22252A';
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
  const { paperWidthMm, paperHeightMm, pages } = pagination;
  const dateText = options.printDateText ?? new Date().toISOString().slice(0, 10);

  const normalizedMerges = snapshot.merges.map((m) => normalizeRange(m));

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
        const css = buildPrintCellStyle(cell, wPx, hPx, page.scale, setup.showGridlines);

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
    const footerText = expandHeaderFooterTokens(setup.footerTemplate, {
      pageNumber: page.pageNumber,
      totalPages: page.totalPages,
      dateText,
      workbookTitle: snapshot.workbookTitle,
      sheetName: snapshot.sheetName,
    });

    const breakCss = isLastPage
      ? 'break-after:auto;page-break-after:auto;'
      : 'break-after:page;page-break-after:always;';

    return (
      `<section class="rs-print-page" data-page="${page.pageNumber}" style="width:${paperWidthMm}mm;min-height:${paperHeightMm}mm;padding:${setup.marginsMm.top}mm ${setup.marginsMm.right}mm ${setup.marginsMm.bottom}mm ${setup.marginsMm.left}mm;${breakCss}">` +
      (headerText
        ? `<header class="rs-print-hf rs-print-header">${escapeHtml(headerText)}</header>`
        : '') +
      `<div class="rs-print-body"><table class="rs-print-table"><colgroup>${colGroupTags.join('')}</colgroup><tbody>${trBlocks.join('')}</tbody></table></div>` +
      (footerText
        ? `<footer class="rs-print-hf rs-print-footer rs-tabular-nums">${escapeHtml(footerText)}</footer>`
        : '') +
      `</section>`
    );
  });

  return (
    `<!DOCTYPE html><html lang="vi" data-rs-print="light-only"><head><meta charset="utf-8">` +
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
      try {
        iframe.remove();
      } catch {
        // Ignore already-removed iframe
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
